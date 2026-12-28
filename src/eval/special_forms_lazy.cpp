//
// Lazy impls for the short-circuit "special form" family: `IF`,
// `IFERROR`, and `IFNA`. These are routed through the dispatch table in
// `tree_walker.cpp` via the `lazy_impls.h` extern declarations. See that
// header for the dispatch-table contract and the motivation for the
// split.

#include "eval/special_forms_lazy.h"

#include <cstddef>
#include <cstdint>
#include <iterator>
#include <optional>
#include <string_view>
#include <vector>

#include "eval/array_alloc.h"
#include "eval/coerce.h"
#include "eval/collation.h"
#include "eval/element_lift_scope.h"
#include "eval/error_origin.h"
#include "eval/eval_context.h"
#include "eval/eval_profile_scope.h"
#include "eval/external_ref.h"
#include "eval/group_element.h"
#include "eval/lazy_impls.h"
#include "eval/locale_text.h"
#include "eval/logical_coerce.h"
#include "eval/name_env.h"
#include "eval/omitted_arg.h"
#include "eval/picture_compare.h"
#include "eval/range_args.h"
#include "eval/range_resolvers.h"
#include "eval/tree_walker/broadcast.h"
#include "excel_locale.h"
#include "parser/ast.h"
#include "utils/arena.h"
#include "utils/strings.h"
#include "utils/utf8_length.h"
#include "value.h"

namespace formulon {
namespace eval {
namespace {

// The longest text an element limited by `to_limited_picked_element` may hold.
constexpr std::uint32_t kPickedTextUnits = 255U;

// The broadcast cell as an element of the result array, a blank as the number 0, or #N/A where the view has no cell.
Value picked_or_na(const Value* cell) {
  return cell == nullptr ? Value::error(ErrorCode::NA) : cell->to_picked_element();
}

LogicalCoerce logical_coerce_for_host(const Value& v, const EvalContext& ctx, bool* out_bool,
                                      ErrorCode* out_err) noexcept {
  if (ctx.excel_profile().host != ExcelHost::kWin365 || !v.is_text()) {
    return logical_coerce(v, out_bool, out_err);
  }
  const std::string_view raw = v.as_text();
  if (raw.empty()) {
    return LogicalCoerce::Skip;
  }
  const std::string_view text = strings::trim(raw);
  const LocaleFacts& facts = locale_facts(ctx.excel_profile());
  if (parse_locale_bool_text(text, facts, out_bool)) {
    return LogicalCoerce::HasValue;
  }
  *out_err = ErrorCode::Value;
  return LogicalCoerce::Error;
}

// Provenance bucket for a lazy-aggregate argument (COUNT / AND / OR).
// Excel's rules are provenance-sensitive: values arriving from a range,
// spill, array constant, or dynamic-array producer are treated differently
// from a direct scalar argument.
enum class LazyArgShape : std::uint8_t { Range, Scalar };

// Classification of a single COUNT / AND / OR argument. `cells` is populated
// for `Range` shape (row-major); `scalar` for `Scalar` shape (which may hold
// an error Value the caller decides to skip or propagate). `range_failed`
// flags a range resolution that surfaced an Excel error (`#REF!`, ...).
struct LazyAggArg {
  LazyArgShape shape = LazyArgShape::Scalar;
  std::vector<Value> cells;
  Value scalar = Value::blank();
  bool range_failed = false;
  ErrorCode range_error = ErrorCode::Value;
};

// Resolves a COUNT / AND / OR argument to its provenance bucket. A group cell
// among the range bucket's cells is read by `nested`.
//
// Every shape but one is delegated to `resolve_range_arg`, the engine's
// single range-argument resolver: it looks through LET `NameRef` bindings,
// expands `RangeOp` / single-cell `Ref` / `SpillRef` / `IntersectOp` and the
// range-shaped calls (`OFFSET` / `CHOOSE` / `IF` / `ROW` / `COLUMN`),
// evaluates an array constant `{...}` element-wise, and unwraps the
// `Value::Array` a dynamic-array producer (`SEQUENCE`, `FILTER`, `MUNIT`, a
// lambda helper, ...) returns. Its `from_scalar` flag is exactly the
// provenance distinction this family needs, so an argument shape taught to
// the resolver reaches COUNT / AND / OR without a change here.
//
// The exception is a reference union `(A1:A2, B1:B2)`, which denotes several
// rectangles and therefore has no `RangeResult` the resolver can return; its
// areas are concatenated below.
LazyAggArg resolve_lazy_agg_arg(const parser::AstNode& raw_arg, NestedElement nested, Arena& arena,
                                const FunctionRegistry& registry, const EvalContext& ctx) {
  LazyAggArg out;
  if (raw_arg.kind() == parser::NodeKind::UnionOp) {
    // Areas concatenate in order WITHOUT de-duplication, so an overlapping
    // area is counted twice (`COUNT((A1:A2, A1:A2))` doubles). Mirrors the
    // eager dispatcher's union handling: a failed area contributes a single
    // error cell, which COUNT skips (`propagate_errors = false`) and AND / OR
    // propagate. A LET binding never carries a union AST, so the passthrough
    // the resolver performs cannot reach this shape.
    out.shape = LazyArgShape::Range;
    if (const std::optional<ErrorCode> invalid = union_reference_error(raw_arg, ctx)) {
      out.cells.push_back(Value::error(*invalid));
      return out;
    }
    UnionAreas areas(raw_arg, arena, registry, ctx);
    if (const std::optional<ErrorCode> lone = areas.whole_error()) {
      out.cells.push_back(Value::error(*lone));
      return out;
    }
    for (std::uint32_t area = 0; area < areas.size(); ++area) {
      Expected<RangeResult, ErrorCode> area_result = areas.take(area);
      if (!area_result) {
        out.cells.push_back(Value::error(area_result.error()));
        continue;
      }
      std::vector<Value>& area_cells = area_result.value().cells;
      out.cells.insert(out.cells.end(), std::make_move_iterator(area_cells.begin()),
                       std::make_move_iterator(area_cells.end()));
    }
    return out;
  }

  auto resolved = resolve_range_arg(raw_arg, arena, registry, ctx);
  if (!resolved) {
    // A shape the resolver rejects and a propagated cell error arrive the
    // same way; both consumers treat them alike (COUNT skips, AND / OR
    // surface the code), so they share the one failure bucket.
    out.shape = LazyArgShape::Range;
    out.range_failed = true;
    out.range_error = resolved.error();
    return out;
  }
  RangeResult& result = resolved.value();
  // A bare scalar expression keeps direct-argument provenance. The resolver
  // guarantees a single cell alongside `from_scalar`; an empty rectangle
  // falls through to the range bucket, where it contributes nothing.
  if (result.from_scalar && !result.cells.empty()) {
    out.shape = LazyArgShape::Scalar;
    out.scalar = result.cells.front();
    return out;
  }
  out.shape = LazyArgShape::Range;
  out.cells.reserve(result.cells.size());
  for (const Value& cell : result.cells) {
    const ArrayValue* group = nested == NestedElement::kWalk ? cell.error_group_value() : nullptr;
    if (group != nullptr) {
      out.cells.insert(out.cells.end(), group->cells,
                       group->cells + static_cast<std::size_t>(group->rows) * group->cols);
    } else {
      out.cells.push_back(nested_stand_in(nested, cell));
    }
  }
  return out;
}

// Folds one AND / OR operand into `*result`. Returns false with `*failure`
// set when the operand is an error or fails the host-aware logical coercion.
bool fold_logical_operand(const Value& v, const EvalContext& ctx, bool is_and, bool* result, bool* any_value,
                          Value* failure) {
  if (v.is_error()) {
    *failure = v;
    return false;
  }
  bool coerced = false;
  ErrorCode err = ErrorCode::Value;
  const LogicalCoerce lc = logical_coerce_for_host(v, ctx, &coerced, &err);
  if (lc == LogicalCoerce::Error) {
    *failure = Value::error(err);
    return false;
  }
  if (lc == LogicalCoerce::Skip) {
    return true;
  }
  *any_value = true;
  *result = is_and ? (*result && coerced) : (*result || coerced);
  return true;
}

Value eval_and_or_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                       const EvalContext& ctx, bool is_and) {
  const std::uint32_t arity = call.as_call_arity();
  if (arity < 1U) {
    return Value::error(ErrorCode::Value);
  }
  bool result = is_and;
  bool any_value = false;
  Value failure = Value::blank();
  for (std::uint32_t i = 0; i < arity; ++i) {
    LazyAggArg resolved = resolve_lazy_agg_arg(call.as_call_arg(i), NestedElement::kNA, arena, registry, ctx);
    if (resolved.shape == LazyArgShape::Range) {
      if (resolved.range_failed) {
        return Value::error(resolved.range_error);
      }
      for (const Value& v : resolved.cells) {
        // Text / Blank cells arriving from a range or array are skipped
        // rather than coerced (Excel's range-provenance rule).
        if (v.is_text() || v.is_blank()) {
          continue;
        }
        if (!fold_logical_operand(v, ctx, is_and, &result, &any_value, &failure)) {
          return failure;
        }
      }
      continue;
    }
    // Direct scalar argument: coerce with the host-aware strict rule so
    // "TRUE" / "FALSE" text carries a bool and other text surfaces #VALUE!.
    if (!fold_logical_operand(resolved.scalar, ctx, is_and, &result, &any_value, &failure)) {
      return failure;
    }
  }
  if (!any_value) {
    return Value::error(ErrorCode::Value);
  }
  return Value::boolean(result);
}

// Views every arm of an array-broadcast IFS / SWITCH and widens `*rows` x
// `*cols` to cover them all. `slots` backs the views of the scalar arms, so
// it is sized before any view is taken: a reallocation would leave those
// views dangling.
std::vector<ArrayView> view_arms(const std::vector<Value>& values, std::vector<Value>* slots, std::uint32_t* rows,
                                 std::uint32_t* cols) {
  slots->assign(values.size(), Value::blank());
  std::vector<ArrayView> arms;
  arms.reserve(values.size());
  for (std::size_t i = 0; i < values.size(); ++i) {
    arms.push_back(as_array_view(values[i], &(*slots)[i]));
    widen_shape(arms.back(), rows, cols);
  }
  return arms;
}

// IF with an array condition, already materialised: no short-circuit; both
// arms are evaluated, broadcast with the binary operators' rules, and picked
// per output cell.
Value eval_if_array_cond_lazy(const parser::AstNode& call, const Value& cond, Arena& arena,
                              const FunctionRegistry& registry, const EvalContext& ctx) {
  const Value then_val = eval_selected_arm(call.as_call_arg(1), arena, registry, ctx);
  const Value else_val =
      call.as_call_arity() == 3 ? eval_selected_arm(call.as_call_arg(2), arena, registry, ctx) : Value::boolean(false);
  Value cond_slot = Value::blank();
  Value then_slot = Value::blank();
  Value else_slot = Value::blank();
  const ArrayView cv = as_array_view(cond, &cond_slot);
  const ArrayView tv = as_array_view(then_val, &then_slot);
  const ArrayView ev = as_array_view(else_val, &else_slot);

  std::uint32_t out_rows = cv.rows;
  std::uint32_t out_cols = cv.cols;
  widen_shape(tv, &out_rows, &out_cols);
  widen_shape(ev, &out_rows, &out_cols);

  return build_derived_array_value(out_rows, out_cols, arena, [&](Value* buf) {
    std::size_t i = 0;
    for (std::uint32_t r = 0; r < out_rows; ++r) {
      for (std::uint32_t c = 0; c < out_cols; ++c, ++i) {
        const Value* cc = broadcast_cell(cv, r, c);
        if (cc == nullptr) {
          buf[i] = Value::error(ErrorCode::NA);
          continue;
        }
        if (cc->is_error()) {
          buf[i] = *cc;
          continue;
        }
        auto b = coerce_to_bool(*cc);
        if (!b) {
          buf[i] = Value::error(b.error());
          continue;
        }
        const Value* pick = b.value() ? broadcast_cell(tv, r, c) : broadcast_cell(ev, r, c);
        buf[i] = picked_or_na(pick);
      }
    }
  });
}

}  // namespace

SelectedBranch select_if_branch(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                                const EvalContext& ctx) {
  const std::uint32_t arity = call.as_call_arity();
  if (arity != 2 && arity != 3) {
    return SelectedBranch::result(Value::error(ErrorCode::Value));
  }
  const Value cond = eval_node(call.as_call_arg(0), arena, registry, ctx);
  if (cond.is_error()) {
    return SelectedBranch::result(cond);
  }
  if (cond.is_array()) {
    return SelectedBranch::array_subject(0, cond);
  }
  auto coerced = coerce_to_bool(cond);
  if (!coerced) {
    return SelectedBranch::result(Value::error(coerced.error()));
  }
  if (coerced.value()) {
    return SelectedBranch::argument(1);
  }
  if (arity == 3) {
    return SelectedBranch::argument(2);
  }
  return SelectedBranch::result(Value::boolean(false));
}

SelectedBranch select_choose_branch(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                                    const EvalContext& ctx) {
  const std::uint32_t arity = call.as_call_arity();
  if (arity < 2) {
    return SelectedBranch::result(Value::error(ErrorCode::Value));
  }
  const Value idx_val = eval_node(call.as_call_arg(0), arena, registry, ctx);
  if (idx_val.is_error()) {
    return SelectedBranch::result(idx_val);
  }
  if (idx_val.is_array()) {
    return SelectedBranch::array_subject(0, idx_val);
  }
  auto idx = coerce_to_index_number(idx_val);
  if (!idx) {
    return SelectedBranch::result(Value::error(idx.error()));
  }
  if (!(idx.value() >= 1.0 && idx.value() <= static_cast<double>(arity - 1))) {
    return SelectedBranch::result(Value::error(ErrorCode::Value));
  }
  return SelectedBranch::argument(static_cast<std::uint32_t>(idx.value()));
}

// IF(cond, then, else?) - the picked arm alone is evaluated. When the third
// argument is omitted a false condition yields the boolean `FALSE`. An Array
// condition instead spills element-wise via `eval_if_array_cond_lazy`.
Value eval_if_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                   const EvalContext& ctx) {
  const SelectedBranch picked = select_if_branch(call, arena, registry, ctx);
  switch (picked.kind) {
    case SelectedBranch::Kind::kArgument:
      return eval_selected_arm_ref(call.as_call_arg(picked.arg), arena, registry, ctx);
    case SelectedBranch::Kind::kArraySubject:
      return eval_if_array_cond_lazy(call, picked.value, arena, registry, ctx);
    case SelectedBranch::Kind::kResult:
      break;
  }
  return picked.value;
}

namespace {

bool is_caught_error(const Value& value, bool na_only) {
  return value.is_error() && (!na_only || value.as_error() == ErrorCode::NA);
}

// IFERROR / IFNA over an array `primary`: each caught element takes the
// fallback's cell at its position, broadcast as IF broadcasts its arms. The
// fallback is evaluated only when some element is caught.
Value replace_array_errors(const parser::AstNode& call, const Value& primary, bool na_only, Arena& arena,
                           const FunctionRegistry& registry, const EvalContext& ctx) {
  // An array primary is read element by element, each element under the picked-text limit before any error is caught.
  const Value limited =
      map_array_with(*primary.as_array(), [](const Value& cell) { return to_limited_picked_element(cell); }, arena);
  if (limited.is_error()) {
    return limited;
  }
  Value primary_slot = Value::blank();
  const ArrayView pv = as_array_view(limited, &primary_slot);
  if (static_cast<std::uint64_t>(pv.rows) * pv.cols > 1U) {
    note_element_lift();
  }
  bool any_caught = false;
  for (std::uint32_t r = 0; r < pv.rows && !any_caught; ++r) {
    for (std::uint32_t c = 0; c < pv.cols && !any_caught; ++c) {
      const Value* cell = broadcast_cell(pv, r, c);
      any_caught = cell != nullptr && is_caught_error(*cell, na_only);
    }
  }
  if (!any_caught) {
    return primary.array_selected() ? limited.with_array_selected() : limited;
  }
  forget_error_origin();
  const Value fallback = eval_node(call.as_call_arg(1), arena, registry, ctx);
  Value fallback_slot = Value::blank();
  const ArrayView fv = as_array_view(fallback, &fallback_slot);
  std::uint32_t out_rows = pv.rows;
  std::uint32_t out_cols = pv.cols;
  widen_shape(fv, &out_rows, &out_cols);
  return build_derived_array_value(out_rows, out_cols, arena, [&](Value* buf) {
    std::size_t i = 0;
    for (std::uint32_t r = 0; r < out_rows; ++r) {
      for (std::uint32_t c = 0; c < out_cols; ++c, ++i) {
        const Value* cell = broadcast_cell(pv, r, c);
        if (cell == nullptr) {
          buf[i] = Value::error(ErrorCode::NA);
        } else if (!is_caught_error(*cell, na_only)) {
          buf[i] = *cell;
        } else {
          const Value* pick = broadcast_cell(fv, r, c);
          buf[i] = pick == nullptr ? Value::error(ErrorCode::NA) : to_limited_picked_element(*pick);
        }
      }
    }
  });
}

Value eval_error_handler_lazy(const parser::AstNode& call, bool na_only, Arena& arena, const FunctionRegistry& registry,
                              const EvalContext& ctx) {
  const Value primary = eval_node(call.as_call_arg(0), arena, registry, ctx);
  if (primary.is_array()) {
    return replace_array_errors(call, primary, na_only, arena, registry, ctx);
  }
  // A Blank result stays Blank (no 0 promotion), so ISBLANK(IFNA(<blank>, x)) matches IFERROR.
  if (!is_caught_error(primary, na_only)) {
    return primary;
  }
  // The caught error's origin goes with it; the fallback notes its own.
  forget_error_origin();
  return eval_node(call.as_call_arg(1), arena, registry, ctx);
}

}  // namespace

Value to_limited_picked_element(const Value& cell) {
  if (cell.is_text() && utf16_units_in(cell.as_text()) > kPickedTextUnits) {
    return Value::error(ErrorCode::Value);
  }
  return cell.to_picked_element();
}

// IFERROR(value, fallback) - returns `value` unchanged unless it is any
// error, in which case `fallback` is evaluated and returned. The fallback
// subtree is NOT evaluated when `value` is non-error (true short-circuit).
// If `fallback` itself raises an error it is propagated as-is.
Value eval_iferror_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                        const EvalContext& ctx) {
  if (call.as_call_arity() != 2) {
    return Value::error(ErrorCode::Value);
  }
  return eval_error_handler_lazy(call, /*na_only=*/false, arena, registry, ctx);
}

// IFNA(value, fallback) - returns `value` unchanged unless it is exactly
// `#N/A`, in which case `fallback` is evaluated and returned. All other
// errors (including `#DIV/0!`, `#REF!`, `#VALUE!`, `#NAME?`) propagate as
// `value`. The fallback subtree is NOT evaluated unless the trigger fires.
Value eval_ifna_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                     const EvalContext& ctx) {
  if (call.as_call_arity() != 2) {
    return Value::error(ErrorCode::Value);
  }
  return eval_error_handler_lazy(call, /*na_only=*/true, arena, registry, ctx);
}

Value eval_and_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                    const EvalContext& ctx) {
  return eval_and_or_lazy(call, arena, registry, ctx, /*is_and=*/true);
}

Value eval_or_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                   const EvalContext& ctx) {
  return eval_and_or_lazy(call, arena, registry, ctx, /*is_and=*/false);
}

// COUNT(value, ...) - Excel's rule is provenance-sensitive, so the per-arg
// AST shape decides what counts:
//   * Range argument (A1:B2 etc.): count only Number cells. Range-sourced
//     Bool / Text / Blank / Error are skipped.
//   * Single-cell Ref argument (e.g. `COUNT(B3)`): treat the referenced
//     cell identically to a range cell -- only Number counts. A Bool, Text,
//     Blank, or Error sitting in a referenced cell is skipped.
//   * Any other argument shape (number/bool/text literal, arithmetic
//     subexpression, function call producing a scalar): count if the
//     result is a Number or Bool, or if it is Text that `coerce_to_number`
//     parses to a finite value (so `COUNT("23")` -> 1 but
//     `COUNT("Hola")` -> 0). Blank / Error / Array / Lambda are skipped.
// Implementing this correctly requires per-arg AST inspection, which is
// why COUNT is routed through the lazy dispatch table. A direct-arg error
// is silently skipped (COUNT is registered with `propagate_errors = false`
// in the eager path; this lazy impl mirrors that behaviour).
Value eval_count_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                      const EvalContext& ctx) {
  const std::uint32_t arity = call.as_call_arity();
  if (arity < 1) {
    return Value::error(ErrorCode::Value);
  }
  double total = 0.0;
  for (std::uint32_t i = 0; i < arity; ++i) {
    // An omitted slot (`COUNT(3,,6)`) counts as the number 0.
    if (is_omitted_arg(call.as_call_arg(i))) {
      total += 1.0;
      continue;
    }
    LazyAggArg resolved = resolve_lazy_agg_arg(call.as_call_arg(i), NestedElement::kWalk, arena, registry, ctx);
    if (resolved.shape == LazyArgShape::Range) {
      // Range / array / spill provenance: only Number cells count. Bool /
      // Text / Blank / Error are skipped, and a resolution failure (#REF!)
      // is silently ignored (COUNT is registered `propagate_errors=false`).
      if (resolved.range_failed) {
        continue;
      }
      for (const Value& v : resolved.cells) {
        if (v.is_number()) {
          total += 1.0;
        }
      }
      continue;
    }
    // Direct (literal / expression) argument: Number and Bool count, and
    // Text counts when it parses as a finite number. Blank / Error / Lambda
    // are skipped.
    const Value& v = resolved.scalar;
    if (v.is_number() || v.is_boolean()) {
      total += 1.0;
      continue;
    }
    if (v.is_text()) {
      if (coerce_to_number(v)) {
        total += 1.0;
      }
    }
  }
  return Value::number(total);
}

// IFS from the first array condition onward. `first` is the argument index
// of that condition and `first_cond` its already-evaluated value; every
// earlier condition was a scalar that tested false, so none of them can win
// in any cell and none needs revisiting.
//
// From here there is no short-circuit: different cells take different
// branches, so every remaining condition and value is evaluated exactly once
// and broadcast. Each output cell walks the pairs in source order and takes
// the first condition that carries a true value, falling through to `#N/A` —
// the scalar rule applied cellwise, including its treatment of blank and
// empty-text conditions as false rather than as errors.
Value eval_ifs_array_cond(const parser::AstNode& call, std::uint32_t first, const Value& first_cond, Arena& arena,
                          const FunctionRegistry& registry, const EvalContext& ctx) {
  const std::uint32_t arity = call.as_call_arity();
  const std::size_t arm_count = static_cast<std::size_t>(arity - first);
  std::vector<Value> arm_values;
  arm_values.reserve(arm_count);
  arm_values.push_back(first_cond);
  for (std::uint32_t i = first + 1U; i < arity; ++i) {
    const parser::AstNode& arm = call.as_call_arg(i);
    const bool is_value = i % 2U == 1U;
    arm_values.push_back(is_value ? eval_selected_arm(arm, arena, registry, ctx)
                                  : eval_node(arm, arena, registry, ctx));
  }
  std::uint32_t out_rows = 1U;
  std::uint32_t out_cols = 1U;
  std::vector<Value> arm_slots;
  const std::vector<ArrayView> arms = view_arms(arm_values, &arm_slots, &out_rows, &out_cols);

  return build_derived_array_value(out_rows, out_cols, arena, [&](Value* buf) {
    std::size_t i = 0;
    for (std::uint32_t r = 0; r < out_rows; ++r) {
      for (std::uint32_t c = 0; c < out_cols; ++c, ++i) {
        Value picked = Value::error(ErrorCode::NA);
        bool decided = false;
        for (std::size_t arm = 0; arm + 1U < arm_count && !decided; arm += 2U) {
          const Value* cond_cell = broadcast_cell(arms[arm], r, c);
          if (cond_cell == nullptr) {
            decided = true;
            continue;
          }
          if (cond_cell->is_error()) {
            picked = *cond_cell;
            decided = true;
            continue;
          }
          bool truth = false;
          ErrorCode err = ErrorCode::Value;
          const LogicalCoerce lc = logical_coerce_for_host(*cond_cell, ctx, &truth, &err);
          if (lc == LogicalCoerce::Error) {
            picked = Value::error(err);
            decided = true;
            continue;
          }
          if (lc == LogicalCoerce::HasValue && truth) {
            const Value* value_cell = broadcast_cell(arms[arm + 1U], r, c);
            picked = picked_or_na(value_cell);
            decided = true;
          }
        }
        // A trailing unpaired condition has no value to return, so it cannot
        // win the cell — but an error inside it still reaches that cell,
        // matching the scalar path's evaluate-for-error-propagation rule.
        // Otherwise an exhausted walk keeps the `#N/A` initialiser.
        if (!decided && (arm_count % 2U) == 1U) {
          const Value* trailing = broadcast_cell(arms[arm_count - 1U], r, c);
          if (trailing != nullptr && trailing->is_error()) {
            picked = *trailing;
          }
        }
        buf[i] = picked;
      }
    }
  });
}

namespace {

// IFS(cond1, val1, ...) - Excel's multi-branch short-circuit: the first
// TRUE condition wins and its paired value is evaluated and returned; all
// remaining branches (both conditions AND values) are skipped. Errors in
// an evaluated condition propagate. When no condition matches (including
// the degenerate odd-arity case) the result is #N/A, matching Excel's
// documented "if none match" behaviour.
//
// Conditions use the *strict* logical coercion shared with AND / OR / XOR
// (`eval/logical_coerce.h`), NOT the generic `coerce_to_bool` used by IF:
//
//   * Bool / finite Number / "TRUE" / "FALSE" text (case-insensitive,
//     trimmed) carry a bool value.
//   * Numeric-text like "0" / "1" surfaces `#VALUE!` — this is the Mac
//     Excel 365 rule that distinguishes IFS from IF.
//   * Blank is treated as FALSE (IFS walks past blank conditions rather
//     than rejecting them).
//   * Empty text is also treated as FALSE, matching the AND-family "Skip"
//     path (IFS collapses Skip to the false branch so `IFS("", 1, TRUE, 2)`
//     hits the catchall instead of erroring).
//
// The coercion uses the host-aware `logical_coerce_for_host`, the same seam
// AND / OR route through, so a text condition is judged consistently with
// the rest of the logical family under the active Excel profile.
SelectedBranch select_ifs_branch(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                                 const EvalContext& ctx) {
  const std::uint32_t arity = call.as_call_arity();
  if (arity < 2) {
    return SelectedBranch::result(Value::error(ErrorCode::Value));
  }
  // Iterate in (cond, value) pairs. If the count is odd, the trailing
  // condition has no paired value; we still evaluate it for error
  // propagation, then fall through to #N/A.
  for (std::uint32_t i = 0; i + 1 < arity; i += 2) {
    const Value cond = eval_node(call.as_call_arg(i), arena, registry, ctx);
    if (cond.is_error()) {
      return SelectedBranch::result(cond);
    }
    if (cond.is_array()) {
      // The scan stays lazy until an array condition is actually reached,
      // so a scalar condition that already won never causes the later arms
      // to be evaluated.
      return SelectedBranch::array_subject(i, cond);
    }
    bool truth = false;
    ErrorCode err = ErrorCode::Value;
    const LogicalCoerce lc = logical_coerce_for_host(cond, ctx, &truth, &err);
    if (lc == LogicalCoerce::Error) {
      return SelectedBranch::result(Value::error(err));
    }
    // Skip (Blank / empty-text) is treated as FALSE: fall through to the
    // next branch.
    if (lc == LogicalCoerce::HasValue && truth) {
      return SelectedBranch::argument(i + 1);
    }
  }
  if ((arity % 2) == 1) {
    // Trailing unpaired condition: evaluate for error propagation only,
    // then fall through to #N/A regardless of its truth value.
    const Value trailing = eval_node(call.as_call_arg(arity - 1), arena, registry, ctx);
    if (trailing.is_error()) {
      return SelectedBranch::result(trailing);
    }
  }
  return SelectedBranch::result(Value::error(ErrorCode::NA));
}

}  // namespace

Value eval_ifs_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                    const EvalContext& ctx) {
  const SelectedBranch picked = select_ifs_branch(call, arena, registry, ctx);
  switch (picked.kind) {
    case SelectedBranch::Kind::kArgument:
      return eval_value_arm_ref(call.as_call_arg(picked.arg), arena, registry, ctx);
    case SelectedBranch::Kind::kArraySubject:
      return eval_ifs_array_cond(call, picked.arg, picked.value, arena, registry, ctx);
    case SelectedBranch::Kind::kResult:
      break;
  }
  return picked.value;
}

// Equality test for SWITCH. This is type-strict and deliberately NOT the
// `=` operator: text comparison is ASCII case-insensitive, cross-type pairs
// never match, and there is no numeric<->text coercion (SWITCH(23, "23")
// and SWITCH("23", 23) both miss). The one Excel special case is that a
// blank subject matches a numeric 0 case -- but NOT "" and NOT FALSE, which
// is where SWITCH diverges from the `=` operator (where blank="" is TRUE).
bool switch_equal(const Value& lhs, const Value& rhs) {
  // Blank subject / case: matches a numeric 0 only. `switch_equal` is called
  // as switch_equal(subject, case), but the rule is symmetric here so both
  // orders are handled for safety.
  if (lhs.kind() == ValueKind::Blank && rhs.kind() == ValueKind::Number) {
    return rhs.as_number() == 0.0;
  }
  if (rhs.kind() == ValueKind::Blank && lhs.kind() == ValueKind::Number) {
    return lhs.as_number() == 0.0;
  }
  if (lhs.kind() != rhs.kind()) {
    return false;
  }
  switch (lhs.kind()) {
    case ValueKind::Number:
      return lhs.as_number() == rhs.as_number();
    case ValueKind::Bool:
      return lhs.as_boolean() == rhs.as_boolean();
    case ValueKind::Text:
      return collate(lhs.as_text(), rhs.as_text(), current_eval_profile(), CollationStrength::kCompare) == 0;
    case ValueKind::Blank:
      return true;
    case ValueKind::Picture:
      return pictures_equal(lhs.as_picture(), rhs.as_picture());
    default:
      return false;
  }
}

// SWITCH from argument `first` onward, once the subject or the case there is
// an Array. `first_case`, when given, is that case already evaluated; every
// earlier case was a scalar that missed. Like the array-condition `IF`, there
// is NO short-circuit: a different arm wins per cell, so every remaining case,
// value and default subtree is evaluated exactly once and then
// broadcast against the subject with the binary operators' rules. Each
// output cell walks the (case, value) pairs in source order and takes the
// first `switch_equal` hit, falling back to the trailing default and then
// to `#N/A`, which is the scalar path's rule applied cellwise. A subject or
// case cell holding an error lands in that output cell only; a position an
// operand cannot supply is `#N/A`, exactly as `broadcast_binop` fills it.
Value eval_switch_array(const parser::AstNode& call, const Value& subject, std::uint32_t first, const Value* first_case,
                        Arena& arena, const FunctionRegistry& registry, const EvalContext& ctx) {
  const std::uint32_t arity = call.as_call_arity();
  const std::size_t arm_count = static_cast<std::size_t>(arity) - first;
  std::vector<Value> arm_values;
  arm_values.reserve(arm_count);
  for (std::uint32_t i = first; i < arity; ++i) {
    if (i == first && first_case != nullptr) {
      arm_values.push_back(*first_case);
      continue;
    }
    const parser::AstNode& arm = call.as_call_arg(i);
    const bool is_value = i % 2U == 0U || i + 1U == arity;
    arm_values.push_back(is_value ? eval_selected_arm(arm, arena, registry, ctx)
                                  : eval_node(arm, arena, registry, ctx));
  }
  Value subject_slot = Value::blank();
  const ArrayView sv = as_array_view(subject, &subject_slot);
  std::uint32_t out_rows = sv.rows;
  std::uint32_t out_cols = sv.cols;
  std::vector<Value> arm_slots;
  const std::vector<ArrayView> arms = view_arms(arm_values, &arm_slots, &out_rows, &out_cols);

  return build_derived_array_value(out_rows, out_cols, arena, [&](Value* buf) {
    std::size_t i = 0;
    for (std::uint32_t r = 0; r < out_rows; ++r) {
      for (std::uint32_t c = 0; c < out_cols; ++c, ++i) {
        const Value* subject_cell = broadcast_cell(sv, r, c);
        if (subject_cell == nullptr) {
          buf[i] = Value::error(ErrorCode::NA);
          continue;
        }
        if (subject_cell->is_error()) {
          buf[i] = *subject_cell;
          continue;
        }
        Value picked = Value::error(ErrorCode::NA);
        bool decided = false;
        std::size_t arm = 0;
        while (arm + 1U < arm_count) {
          const Value* case_cell = broadcast_cell(arms[arm], r, c);
          if (case_cell == nullptr) {
            picked = Value::error(ErrorCode::NA);
            decided = true;
            break;
          }
          if (case_cell->is_error()) {
            picked = *case_cell;
            decided = true;
            break;
          }
          if (switch_equal(*subject_cell, *case_cell)) {
            const Value* value_cell = broadcast_cell(arms[arm + 1U], r, c);
            picked = picked_or_na(value_cell);
            decided = true;
            break;
          }
          arm += 2U;
        }
        // An odd number of arms leaves a trailing default; an even number
        // leaves nothing, and the `#N/A` initialiser stands.
        if (!decided && arm < arm_count) {
          const Value* default_cell = broadcast_cell(arms[arm], r, c);
          picked = picked_or_na(default_cell);
        }
        buf[i] = picked;
      }
    }
  });
}

namespace {

// Picks the SWITCH value paired with the first matching case, or the default.
// `array_subject` names the argument the cellwise walk starts from and carries
// the subject; when an Array case started it, that case is in `*array_case`.
SelectedBranch select_switch_branch(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                                    const EvalContext& ctx, std::optional<Value>* array_case) {
  const std::uint32_t arity = call.as_call_arity();
  // Minimum useful form is SWITCH(expr, case, val): 3 args. A bare
  // SWITCH(expr) or SWITCH(expr, default) is rejected as an arity
  // violation (matches Excel's "You've entered too few arguments").
  if (arity < 3) {
    return SelectedBranch::result(Value::error(ErrorCode::Value));
  }
  const Value expr = eval_node(call.as_call_arg(0), arena, registry, ctx);
  if (expr.is_error()) {
    return SelectedBranch::result(expr);
  }
  if (expr.is_array()) {
    return SelectedBranch::array_subject(1, expr);
  }
  // Walk (case, value) pairs starting at index 1. If a trailing single
  // argument remains at the end it is the default.
  std::uint32_t i = 1;
  while (i + 1 < arity) {
    const Value case_val = eval_node(call.as_call_arg(i), arena, registry, ctx);
    if (case_val.is_error()) {
      return SelectedBranch::result(case_val);
    }
    if (case_val.is_array()) {
      *array_case = case_val;
      return SelectedBranch::array_subject(i, expr);
    }
    if (switch_equal(expr, case_val)) {
      return SelectedBranch::argument(i + 1);
    }
    i += 2;
  }
  if (i < arity) {
    // Trailing default argument.
    return SelectedBranch::argument(i);
  }
  return SelectedBranch::result(Value::error(ErrorCode::NA));
}

}  // namespace

// SWITCH(expr, case1, val1, ..., [default]) - first case that equals
// `expr` wins; only that branch's value subtree is evaluated. An extra
// trailing argument (odd arity after expr) is the default. No match and
// no default -> #N/A. Errors in `expr` or in any evaluated case expression
// propagate. An Array `expr` or an Array case instead spills element-wise via
// `eval_switch_array` above, which cannot short-circuit.
Value eval_switch_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                       const EvalContext& ctx) {
  std::optional<Value> array_case;
  const SelectedBranch picked = select_switch_branch(call, arena, registry, ctx, &array_case);
  switch (picked.kind) {
    case SelectedBranch::Kind::kArgument:
      return eval_value_arm_ref(call.as_call_arg(picked.arg), arena, registry, ctx);
    case SelectedBranch::Kind::kArraySubject:
      return eval_switch_array(call, picked.value, picked.arg, array_case ? &*array_case : nullptr, arena, registry,
                               ctx);
    case SelectedBranch::Kind::kResult:
      break;
  }
  return picked.value;
}

// ISOMITTED returns TRUE only when the argument resolves to a trailing
// optional LAMBDA parameter that the call site did not supply. The check
// is purely structural: the arg must be a bare `NameRef`, and that name
// must resolve in the active `NameEnv` to a binding whose `is_omitted`
// flag is set. Anything else — a literal, arithmetic, an unrelated name,
// or a populated optional slot — yields FALSE. Calls outside any LAMBDA
// invocation have no `NameEnv` (or one without the queried name) and
// therefore also yield FALSE, matching Mac Excel's "outside-lambda"
// behaviour.
//
// This is intentionally lazy: the eager dispatcher would flatten the
// argument to a Value before we could distinguish "omitted optional
// slot" from "regular binding bound to Blank".
Value eval_isomitted_lazy(const parser::AstNode& call, Arena& /*arena*/, const FunctionRegistry& /*registry*/,
                          const EvalContext& ctx) {
  if (call.as_call_arity() != 1U) {
    return Value::error(ErrorCode::Value);
  }
  const parser::AstNode& arg = call.as_call_arg(0);
  if (arg.kind() != parser::NodeKind::NameRef || !arg.as_name_sheet().empty()) {
    return Value::boolean(false);
  }
  const NameEnv* env = ctx.name_env();
  if (env == nullptr) {
    return Value::boolean(false);
  }
  return Value::boolean(env->lookup_omitted(arg.as_name()));
}

}  // namespace eval
}  // namespace formulon
