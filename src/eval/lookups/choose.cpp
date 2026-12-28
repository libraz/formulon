//
// CHOOSE: the scalar-index short circuit and the array-index compositor. See
// `lookups/classic.h` for the dispatch-table contract.

#include <algorithm>
#include <cstddef>
#include <cstdint>

#include "eval/array_alloc.h"
#include "eval/eval_context.h"
#include "eval/external_ref.h"
#include "eval/function_registry.h"
#include "eval/lazy_impls.h"
#include "eval/lookups/classic.h"
#include "eval/lookups/common.h"
#include "eval/lookups/selector.h"
#include "eval/special_forms_lazy.h"
#include "parser/ast.h"
#include "utils/arena.h"
#include "utils/error.h"
#include "utils/utf8_length.h"
#include "value.h"

namespace formulon {
namespace eval {

using lookup_selector::decode_index_cell;
using lookup_selector::DecodedIndex;
using lookup_selector::IndexAxisState;
using lookup_selector::IndexFault;
using lookup_selector::IndexSnap;
using lookup_selector::make_selector_view;
using lookup_selector::selector_at;
using lookup_selector::SelectorView;

// The longest computed text an array-index CHOOSE picks; a longer one is #VALUE!.
constexpr std::uint32_t kPickedTextUnits = 255U;

// Array-index CHOOSE compositor. The index has already been evaluated by the
// caller; every branch is evaluated exactly once, left-to-right, and selected
// cells are composed into one value array.
Value eval_choose_array_index_lazy(const parser::AstNode& call, const Value& index_value, Arena& arena,
                                   const FunctionRegistry& registry, const EvalContext& ctx) {
  const std::uint32_t arity = call.as_call_arity();
  if (arity < 2) {
    return Value::error(ErrorCode::Value);
  }
  if (!index_value.is_array()) {
    return Value::error(ErrorCode::Value);
  }

  const SelectorView index_selector = make_selector_view(index_value);

  // Array-index CHOOSE evaluates every branch once, left-to-right, then
  // selects cached scalar/array cells lane-by-lane. This is deliberately a
  // separate path from scalar CHOOSE: only the scalar form may skip
  // unselected branches.
  // Branches and their views live in the arena: a scalar branch's view points
  // at its Value, so the storage must not move.
  const std::uint32_t branch_count = arity - 1U;
  Value* branches = arena.create_array<Value>(branch_count);
  SelectorView* branch_views = arena.create_array<SelectorView>(branch_count);
  if (branches == nullptr || branch_views == nullptr) {
    return Value::error(ErrorCode::Num);
  }
  for (std::uint32_t i = 0; i < branch_count; ++i) {
    const parser::AstNode& arm = call.as_call_arg(i + 1U);
    branches[i] = eval_selected_arm(arm, arena, registry, ctx);
    if (branches[i].is_text() && !evaluates_to_reference(arm) &&
        utf16_units_in(branches[i].as_text()) > kPickedTextUnits) {
      branches[i] = Value::error(ErrorCode::Value);
    }
  }

  std::uint32_t out_rows = index_selector.rows;
  std::uint32_t out_cols = index_selector.cols;
  for (std::uint32_t i = 0; i < branch_count; ++i) {
    branch_views[i] = make_selector_view(branches[i]);
    out_rows = std::max(out_rows, branch_views[i].rows);
    out_cols = std::max(out_cols, branch_views[i].cols);
  }

  return build_derived_array_value(out_rows, out_cols, arena, [&](Value* output_cells) {
    for (std::uint32_t r = 0; r < out_rows; ++r) {
      for (std::uint32_t c = 0; c < out_cols; ++c) {
        const std::size_t output_index = static_cast<std::size_t>(r) * out_cols + c;
        const Value* index_cell = broadcast_cell(index_selector, r, c);
        if (index_cell == nullptr) {
          output_cells[output_index] = Value::error(ErrorCode::NA);
          continue;
        }
        const DecodedIndex decoded = decode_index_cell(*index_cell, IndexSnap::kNone);
        if (decoded.state == IndexAxisState::kError) {
          // Past the branches by any distance is #VALUE!, not INDEX's bounds #REF!.
          output_cells[output_index] =
              decoded.fault == IndexFault::kBeyond ? Value::error(ErrorCode::Value) : decoded.error;
          continue;
        }
        if (decoded.index < 1U || decoded.index > branch_count) {
          output_cells[output_index] = Value::error(ErrorCode::Value);
          continue;
        }

        const SelectorView& branch = branch_views[decoded.index - 1U];
        bool branch_missing = false;
        const Value selected = selector_at(branch, r, c, &branch_missing);
        if (branch_missing) {
          output_cells[output_index] = Value::error(ErrorCode::NA);
        } else {
          output_cells[output_index] = selected.to_picked_element();
        }
      }
    }
  });
}

// CHOOSE(index_num, value1, value2, ...)
//
// Evaluates `index_num`, truncates to int, and returns only the corresponding
// argument subtree (`CHOOSE(2, a, b, c)` returns `b` and never touches `a`
// or `c`). Out-of-range indices yield `#VALUE!`; a numeric coercion failure
// on `index_num` also yields `#VALUE!`. Errors in `index_num` propagate.
// Errors in the chosen value also propagate; unselected arguments are never
// evaluated for the scalar-index path.
Value eval_choose_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                       const EvalContext& ctx) {
  const SelectedBranch picked = select_choose_branch(call, arena, registry, ctx);
  switch (picked.kind) {
    case SelectedBranch::Kind::kArgument:
      return eval_selected_arm_ref(call.as_call_arg(picked.arg), arena, registry, ctx);
    case SelectedBranch::Kind::kArraySubject:
      return eval_choose_array_index_lazy(call, picked.value, arena, registry, ctx);
    case SelectedBranch::Kind::kResult:
      break;
  }
  return picked.value;
}

}  // namespace eval
}  // namespace formulon
