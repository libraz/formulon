//
// CHOOSE: the scalar-index short circuit and the array-index compositor. See
// `lookups/classic.h` for the dispatch-table contract.

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <vector>

#include "eval/array_alloc.h"
#include "eval/eval_context.h"
#include "eval/external_ref.h"
#include "eval/function_registry.h"
#include "eval/lookups/classic.h"
#include "eval/lookups/common.h"
#include "eval/lookups/selector.h"
#include "eval/special_forms_lazy.h"
#include "parser/ast.h"
#include "utils/arena.h"
#include "utils/error.h"
#include "value.h"

namespace formulon {
namespace eval {

using lookup_selector::decode_selector;
using lookup_selector::decoded_selector_at;
using lookup_selector::DecodedIndex;
using lookup_selector::IndexAxisState;
using lookup_selector::IndexSnap;
using lookup_selector::make_selector_view;
using lookup_selector::selector_at;
using lookup_selector::SelectorView;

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
  std::vector<Value> branches;
  branches.reserve(arity - 1U);
  for (std::uint32_t i = 1U; i < arity; ++i) {
    branches.push_back(eval_selected_arm(call.as_call_arg(i), arena, registry, ctx));
  }

  std::uint32_t out_rows = index_selector.rows;
  std::uint32_t out_cols = index_selector.cols;
  std::vector<SelectorView> branch_views;
  branch_views.reserve(branches.size());
  for (const Value& branch : branches) {
    branch_views.push_back(make_selector_view(branch));
    out_rows = std::max(out_rows, branch_views.back().rows);
    out_cols = std::max(out_cols, branch_views.back().cols);
  }

  Value* output_cells = nullptr;
  ArrayValue* output = allocate_derived_array_value(out_rows, out_cols, arena, output_cells);
  if (output == nullptr) {
    return Value::error(ErrorCode::Num);
  }

  const std::vector<DecodedIndex> decoded_indices = decode_selector(index_selector, IndexSnap::kNone);
  for (std::uint32_t r = 0; r < out_rows; ++r) {
    for (std::uint32_t c = 0; c < out_cols; ++c) {
      const std::size_t output_index = static_cast<std::size_t>(r) * out_cols + c;
      bool index_missing = false;
      const DecodedIndex& decoded = decoded_selector_at(index_selector, decoded_indices, r, c, &index_missing);
      if (index_missing) {
        output_cells[output_index] = Value::error(ErrorCode::NA);
        continue;
      }
      if (decoded.state == IndexAxisState::kError) {
        output_cells[output_index] = Value::error(decoded.error);
        continue;
      }
      if (decoded.index < 1U || decoded.index > branches.size()) {
        output_cells[output_index] = Value::error(ErrorCode::Value);
        continue;
      }

      const SelectorView& branch = branch_views[decoded.index - 1U];
      bool branch_missing = false;
      const Value selected = selector_at(branch, r, c, &branch_missing);
      if (branch_missing) {
        output_cells[output_index] = Value::error(ErrorCode::NA);
      } else {
        // The compositor, rather than scalar CHOOSE, owns this value-array
        // boundary. Promote reference blanks only after the selected cell
        // has been chosen so an unselected branch's cells cannot leak into
        // the output.
        output_cells[output_index] = promote_array_result_cell(selected);
      }
    }
  }
  return Value::array(output);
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
