//
// Implementation of Formulon's aggregate built-in functions:
// SUM, SUMSQ, MIN, MAX, AVERAGE, PRODUCT, COUNT, COUNTA, CONCAT,
// CONCATENATE, LEN, and PERCENTOF. Most impls follow the same recipe as the
// rest of the builtin catalog: coerce arguments via `eval/coerce.h`,
// propagate the left-most coercion error, and return a `Value`. PERCENTOF
// is the exception — it must compute per-argument totals, so it lives at
// the bottom of this file as a lazy impl (registered via the central
// dispatch table in `tree_walker.cpp` rather than this file's registrar).

#include "eval/builtins/aggregate.h"

#include <cmath>
#include <cstddef>
#include <cstdint>
#include <string>
#include <vector>

#include "eval/builtins/numeric_helpers.h"
#include "eval/builtins/registration_helpers.h"
#include "eval/coerce.h"
#include "eval/error_origin.h"
#include "eval/eval_context.h"
#include "eval/eval_profile_scope.h"
#include "eval/function_registry.h"
#include "eval/lazy_impls.h"
#include "eval/name_env_resolve.h"
#include "eval/range_args.h"
#include "parser/ast.h"
#include "utils/arena.h"
#include "utils/error.h"
#include "utils/status_macros.h"
#include "utils/subnormal_flush.h"
#include "utils/text_ops.h"
#include "utils/utf8_length.h"
#include "value.h"

namespace formulon {
namespace eval {
namespace {

using builtins_detail::to_finite_value;

// Folds `args` through `ops` in order: the dense form of a reducer whose
// values the dispatcher can also stream (`FoldOps`).
Value fold_values(const FoldOps& ops, const Value* args, std::uint32_t arity) {
  FoldState state;
  Value err = Value::blank();
  for (std::uint32_t i = 0; i < arity; ++i) {
    if (!ops.step(state, args[i], &err)) {
      return err;
    }
  }
  return ops.finish(state);
}

// Coerces one argument to a number, or sets `*err` to the coercion error.
bool step_number(const Value& value, double* out, Value* err) {
  auto coerced = coerce_to_number(value);
  if (!coerced) {
    // An error input passes on as the value it is; text that does not coerce makes a fresh #VALUE!.
    *err = value.is_error() ? value : Value::error(coerced.error());
    return false;
  }
  *out = coerced.value();
  return true;
}

// SUM(value, ...) --------------------------------------------------------
// Excel's SUM coerces each argument to a number; non-coercible text yields
// #VALUE! and any error among the inputs propagates left-to-right. AVERAGE
// takes the same steps.
bool sum_step(FoldState& state, const Value& value, Value* err) {
  double x = 0.0;
  if (!step_number(value, &x, err)) {
    return false;
  }
  state.sum.add(x);
  state.count += 1.0;
  return true;
}

Value sum_finish(const FoldState& state) {
  return to_finite_value(state.sum.result());
}

constexpr FoldOps kSumFold{&sum_step, &sum_finish};

Value Sum(const Value* args, std::uint32_t arity, Arena& /*arena*/) {
  return fold_values(kSumFold, args, arity);
}

// CONCAT(value, ...) / CONCATENATE(value, ...) ---------------------------
// Each argument is rendered via `coerce_to_text`; left-most error wins. The
// spellings differ only past the text cap: CONCAT is #CALC!, CONCATENATE cuts
// the result as `&` does. Past the cap nothing is appended, but a later error
// argument still wins.
Expected<std::string, ErrorCode> join_texts(const Value* args, std::uint32_t arity) {
  std::string joined;
  for (std::uint32_t i = 0; i < arity; ++i) {
    ASSIGN_OR_RETURN(auto coerced, coerce_to_text(args[i]));
    if (joined.size() <= kUtf8BytesAtTextCap) {
      joined.append(coerced);
    }
  }
  return joined;
}

Value Concat(const Value* args, std::uint32_t arity, Arena& arena) {
  ASSIGN_OR_RETURN_WITH(auto joined, join_texts(args, arity), Value::error);
  if (utf16_units_in(joined) > kExcelTextCapUnits) {
    note_error_origin(CellErrorDetail{ErrorCode::Calc, CellErrorDetail::Shape::kIftab, 9U, 606U});
    return Value::error(ErrorCode::Calc);
  }
  return Value::text(arena.intern(joined));
}

Value Concatenate(const Value* args, std::uint32_t arity, Arena& arena) {
  ASSIGN_OR_RETURN_WITH(auto joined, join_texts(args, arity), Value::error);
  return Value::text(arena.intern(clip_to_text_cap(joined)));
}

// LEN(text) --------------------------------------------------------------
// Length counts UTF-16 units, or code points under a Mac profile (see
// `eval/eval_profile_scope.h`). The argument is coerced to text first.
Value Len(const Value* args, std::uint32_t /*arity*/, Arena& /*arena*/) {
  ASSIGN_OR_RETURN_WITH(auto coerced, coerce_to_text(args[0]), Value::error);
  const TextIndexUnit unit = current_text_index_unit();
  return Value::number(
      static_cast<double>(text_index_length(text_without_trailing_high_surrogate(coerced, unit), unit)));
}

// --- Aggregates ---------------------------------------------------------

// MIN / MAX steps. A literal non-numeric argument coerces via
// `coerce_to_number` and surfaces `#VALUE!` on failure. The caller's
// pre-evaluation has already short-circuited any argument that was itself
// an error. When every argument is filtered out by the range-vs-direct
// provenance rule (e.g. `=MIN(A1:A3)` over an empty / all-text range),
// Excel returns 0 rather than an error.
bool min_step(FoldState& state, const Value& value, Value* err) {
  double x = 0.0;
  if (!step_number(value, &x, err)) {
    return false;
  }
  if (!state.any || x < state.total) {
    state.total = x;
  }
  state.any = true;
  return true;
}

bool max_step(FoldState& state, const Value& value, Value* err) {
  double x = 0.0;
  if (!step_number(value, &x, err)) {
    return false;
  }
  if (!state.any || x > state.total) {
    state.total = x;
  }
  state.any = true;
  return true;
}

// MIN / MAX / PRODUCT result: 0 when nothing was taken.
Value total_finish(const FoldState& state) {
  return state.any ? to_finite_value(state.total) : Value::number(0.0);
}

constexpr FoldOps kMinFold{&min_step, &total_finish};
constexpr FoldOps kMaxFold{&max_step, &total_finish};

// MIN(value, ...) - smallest of the coerced numbers.
Value Min(const Value* args, std::uint32_t arity, Arena& /*arena*/) {
  return fold_values(kMinFold, args, arity);
}

// MAX(value, ...) - symmetric to MIN. Empty post-filter arity also returns 0.
Value Max(const Value* args, std::uint32_t arity, Arena& /*arena*/) {
  return fold_values(kMaxFold, args, arity);
}

// AVERAGE(value, ...) - arithmetic mean. The registry enforces min_arity=1
// on the pre-expansion argument count, but the provenance filter may drop
// every range-sourced value before this impl runs; in that case Excel
// reports #DIV/0!.
Value average_finish(const FoldState& state) {
  if (state.count == 0.0) {
    return Value::error(ErrorCode::Div0);
  }
  return to_finite_value(flush_subnormal(state.sum.result() / state.count));
}

constexpr FoldOps kAverageFold{&sum_step, &average_finish};

Value Average(const Value* args, std::uint32_t arity, Arena& /*arena*/) {
  return fold_values(kAverageFold, args, arity);
}

// PRODUCT(value, ...) - product of all args. Overflow to Inf -> `#NUM!`.
// When every argument was filtered out by the range-vs-direct provenance
// rule (e.g. `=PRODUCT(A1:A3)` over an empty / all-text range), Excel
// returns 0 rather than the mathematical identity 1. An omitted slot
// (`PRODUCT(3,,6)`) is skipped, not counted as 0.
bool product_step(FoldState& state, const Value& value, Value* err) {
  if (value.kind() == ValueKind::Blank) {
    return true;
  }
  double x = 0.0;
  if (!step_number(value, &x, err)) {
    return false;
  }
  // Excel starts from the first value, so a lone subnormal is not flushed.
  state.total = state.any ? flush_subnormal(state.total * x) : x;
  state.any = true;
  return true;
}

constexpr FoldOps kProductFold{&product_step, &total_finish};

Value Product(const Value* args, std::uint32_t arity, Arena& /*arena*/) {
  return fold_values(kProductFold, args, arity);
}

// SUMSQ(value, ...) - sum of squares. Follows the same provenance rule as
// SUM: direct scalar args coerce through `coerce_to_number` (so TRUE -> 1,
// "5" -> 5, "abc" -> #VALUE!), while Bool / Text / Blank cells sourced
// from a range are dropped before the impl runs (the dispatcher's
// `range_filter_numeric_only` flag). Any error in the argument list
// propagates left-to-right.
Value SumSq(const Value* args, std::uint32_t arity, Arena& /*arena*/) {
  double total = 0.0;
  for (std::uint32_t i = 0; i < arity; ++i) {
    ASSIGN_OR_RETURN_WITH(auto coerced, coerce_to_number(args[i]), Value::error);
    const double x = coerced;
    total += flush_subnormal(x * x);
  }
  return to_finite_value(total);
}

// --- Counting aggregators -----------------------------------------------
//
// COUNTA is registered with `propagate_errors = false`:
// Excel's COUNT family is specified in terms of which cells to "count"
// rather than which values to coerce, so an error inside a range must not
// short-circuit the whole call. That opt-out means the impl sees
// Error-typed values in its args array directly and must count them.
//
// COUNTBLANK needs a reference's declared size, so it is lazy too (see
// `eval_countblank_lazy` in `aggregate_lazy.cpp`). COUNT itself is routed
// through the lazy dispatch table (see `eval_count_lazy` in
// `special_forms_lazy.cpp`) because Excel counts Bool values differently
// depending on whether they are direct arguments or sourced from a range:
// `=COUNT(1, TRUE, 3)` is 3, but `=COUNT(A1:A3)` where A2 holds TRUE is 2.
// That provenance distinction requires per-arg
// AST inspection that the eager dispatcher's flattened values vector has
// already erased.

// COUNTA(value, ...) - count of non-Blank values. Numbers, booleans, text
// (including the empty string produced by a formula returning ""), and
// errors are all counted. Plain blanks and raw-reference blanks remain
// skipped; a blank explicitly owned by a derived value array counts as an
// occupied array cell.
bool counta_step(FoldState& state, const Value& value, Value* /*err*/) {
  if (counts_for_counta(value)) {
    state.count += 1.0;
  }
  return true;
}

Value count_finish(const FoldState& state) {
  return Value::number(state.count);
}

constexpr FoldOps kCountAFold{&counta_step, &count_finish};

Value CountA(const Value* args, std::uint32_t arity, Arena& /*arena*/) {
  return fold_values(kCountAFold, args, arity);
}

// SUM-style per-argument total used by PERCENTOF. Mirrors the eager SUM
// dispatch path's two provenance rules:
//
//   * For range-shaped args (`Ref` / `RangeOp` / `SpillRef`, plus the calls
//     returning a reference that `resolve_range_arg` reads), for inline
//     `{a;b;c}` array literals and for a computed array (`ROW(A1:A3)`),
//     Bool / Text / Blank cells are silently dropped. This is the same
//     filter that `range_filter_numeric_only` applies in `tree_walker.cpp`.
//   * For any other (scalar) arg, `coerce_to_number` runs: TRUE -> 1,
//     FALSE -> 0, blank -> 0, "5" -> 5, "abc" -> #VALUE!.
//
// On success writes the computed total to `*out_total`. On any error
// (range expansion failure, error cell inside a range, error scalar,
// non-coercible scalar text) writes the propagating Value to `*out_err`
// and returns `false`. Errors discovered while walking a range follow
// canonical row-major scan order, matching SUM and SUMPRODUCT.
//
// This is *not* a refactor of SUM: SUM rides the eager dispatcher because
// it produces a single total over its concatenated arg vector. PERCENTOF
// must compute per-argument totals (numerator vs. denominator), which the
// eager path collapses into one flat values vector — that boundary is the
// architectural reason this helper exists alongside SUM rather than being
// extracted from it.
bool sum_arg_for_percentof(const parser::AstNode& raw_arg, Arena& arena, const FunctionRegistry& registry,
                           const EvalContext& ctx, double* out_total, Value* out_err) {
  // A name bound to a reference (`=LET(r, A1:A3, PERCENTOF(r, A1:A10))`, or a defined name) is read as that
  // reference; a name bound to anything else takes the scalar-coerce branch.
  const parser::AstNode& arg_node = resolve_name_ast(raw_arg, ctx.name_env());
  const parser::NodeKind k = arg_node.kind();

  // The total is SUM's, cancellation included; a non-finite one is #NUM!.
  auto finish_total = [&](double total) {
    if (std::isnan(total) || std::isinf(total)) {
      *out_err = Value::error(ErrorCode::Num);
      return false;
    }
    *out_total = total;
    return true;
  };

  // An error cell reads as #NUM!; only Number cells contribute (Bool / Text / Blank are dropped).
  auto sum_cells = [&](const Value* cells, std::size_t count) {
    FinalStepSnapSum total;
    for (std::size_t i = 0; i < count; ++i) {
      if (cells[i].is_error()) {
        *out_err = Value::error(ErrorCode::Num);
        return false;
      }
      if (cells[i].is_number()) {
        total.add(cells[i].as_number());
      }
    }
    return finish_total(total.result());
  };

  // Range-shaped args (and the reference-producing calls that expand to
  // rectangles) go through `resolve_range_arg`; cells receive the
  // numeric-only provenance filter.
  const bool is_range_call = is_returned_reference(arg_node, ctx);
  Value direct = Value::blank();
  bool resolved_direct = false;
  if (k == parser::NodeKind::Ref || k == parser::NodeKind::RangeOp || k == parser::NodeKind::SpillRef ||
      k == parser::NodeKind::StructuredRef || k == parser::NodeKind::IntersectOp || is_range_call) {
    auto resolved = resolve_range_arg(arg_node, arena, registry, ctx);
    if (!resolved) {
      *out_err = Value::error(resolved.error());
      return false;
    }
    // A call or name yielding a plain value is a direct argument.
    if (resolved.value().from_scalar) {
      direct = resolved.value().cells.front();
      resolved_direct = true;
    } else {
      // An error cell of a reference reads as #NUM!; literal errors keep their code.
      return sum_cells(resolved.value().cells.data(), resolved.value().cells.size());
    }
  }

  // Inline array literal: walk in row-major order with the same range-like
  // filter (Bool / Text / Blank are dropped, errors propagate).
  if (k == parser::NodeKind::ArrayLiteral) {
    const std::uint32_t rows = arg_node.as_array_rows();
    const std::uint32_t cols = arg_node.as_array_cols();
    FinalStepSnapSum total;
    for (std::uint32_t r = 0; r < rows; ++r) {
      for (std::uint32_t c = 0; c < cols; ++c) {
        const Value v = eval_node(arg_node.as_array_element(r, c), arena, registry, ctx);
        // An error element reads as #NUM!, like an error cell.
        if (v.is_error()) {
          *out_err = Value::error(ErrorCode::Num);
          return false;
        }
        if (v.is_number()) {
          total.add(v.as_number());
        }
      }
    }
    return finish_total(total.result());
  }

  // Scalar argument: evaluate and coerce strictly (matching SUM's direct-
  // scalar branch). TRUE -> 1, "5" -> 5, "abc" -> #VALUE!, blank -> 0.
  const Value v = resolved_direct ? direct : eval_node(arg_node, arena, registry, ctx);
  if (v.is_error()) {
    *out_err = v;
    return false;
  }
  if (v.is_array()) {
    // A computed array takes the array-literal filter.
    const ArrayValue* arr = v.as_array();
    return sum_cells(arr->cells, static_cast<std::size_t>(arr->rows) * arr->cols);
  }
  auto coerced = coerce_to_number(v);
  if (!coerced) {
    *out_err = Value::error(coerced.error());
    return false;
  }
  const double total = coerced.value();
  return finish_total(total);
}

}  // namespace

// PERCENTOF(data_subset, data_all)
//
// Excel 365 (Sep 2024 GA) ratio aggregator. Returns
// `SUM(data_subset) / SUM(data_all)` with SUM-style coercion:
//
//   * Range-sourced cells: Bool / Text / Blank skipped silently.
//   * Inline `{...}` array literals: same filter as ranges.
//   * Direct scalar args: full `coerce_to_number` rules apply, so a direct
//     TRUE coerces to 1, "5" to 5, and "abc" to #VALUE!.
//
// Error precedence (left-to-right):
//   1. `data_subset` evaluation / coercion error -> that error.
//   2. `data_all` evaluation / coercion error    -> that error.
//   3. `SUM(data_all) == 0`                      -> #DIV/0!.
//
// WHY a lazy impl rather than the eager `accepts_ranges` registration the
// task brief proposes: the eager dispatcher in `tree_walker.cpp`
// concatenates every flattened argument into a single `values` vector
// before invoking the impl, so an eager PERCENTOF would have no way to
// distinguish where `data_subset` ends and `data_all` begins for a call
// like `=PERCENTOF(A1:A2, B1:B3)`. We need per-argument totals, hence
// lazy dispatch — the same architectural reason SUMPRODUCT and the *IFS
// family are lazy.
Value eval_percentof_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                          const EvalContext& ctx) {
  if (call.as_call_arity() != 2U) {
    return Value::error(ErrorCode::Value);
  }
  double numerator = 0.0;
  Value err = Value::blank();
  if (!sum_arg_for_percentof(call.as_call_arg(0), arena, registry, ctx, &numerator, &err)) {
    return err;
  }
  double denominator = 0.0;
  if (!sum_arg_for_percentof(call.as_call_arg(1), arena, registry, ctx, &denominator, &err)) {
    return err;
  }
  if (denominator == 0.0) {
    return Value::error(ErrorCode::Div0);
  }
  const double r = numerator / denominator;
  return to_finite_value(r);
}

void register_aggregate_builtins(FunctionRegistry& registry) {
  // SUM / MIN / MAX / AVERAGE / PRODUCT / SUMSQ are range-aware: a RangeOp
  // argument is flattened into scalar cell values by the dispatcher before
  // the impl runs. The `range_filter_numeric_only` flag mirrors Excel's
  // provenance rule: Bool / Text / Blank cells sourced from a range are
  // dropped silently, while direct scalar arguments continue through normal
  // coercion.
  static constexpr builtins_detail::BuiltinRegistration functions[] = {
      builtins_detail::nested(builtins_detail::grid_top_left(builtins_detail::with_fold(
                                  {"SUM", 1u, kVariadic, &Sum, true, true, true}, &kSumFold)),
                              NestedElement::kWalk),
      // CONCAT accepts ranges: cells are coerced to text in row-major order.
      {"CONCAT", 1u, kVariadic, &Concat, true, true},
      // CONCATENATE keeps legacy implicit-intersection semantics, so it is
      // intentionally not range-aware.
      {"CONCATENATE", 1u, kVariadic, &Concatenate},
      {"LEN", 1u, 1u, &Len},
      builtins_detail::nested(builtins_detail::grid_top_left(builtins_detail::with_fold(
                                  {"MIN", 1u, kVariadic, &Min, true, true, true}, &kMinFold)),
                              NestedElement::kNA),
      builtins_detail::nested(builtins_detail::grid_top_left(builtins_detail::with_fold(
                                  {"MAX", 1u, kVariadic, &Max, true, true, true}, &kMaxFold)),
                              NestedElement::kNA),
      builtins_detail::nested(builtins_detail::grid_top_left(builtins_detail::with_fold(
                                  {"AVERAGE", 1u, kVariadic, &Average, true, true, true}, &kAverageFold)),
                              NestedElement::kNA),
      builtins_detail::nested(builtins_detail::grid_top_left(builtins_detail::with_fold(
                                  {"PRODUCT", 1u, kVariadic, &Product, true, true, true}, &kProductFold)),
                              NestedElement::kNA),
      builtins_detail::nested({"SUMSQ", 1u, kVariadic, &SumSq, true, true, true}, NestedElement::kNA),
      builtins_detail::nested(builtins_detail::with_fold({"COUNTA", 1u, kVariadic, &CountA, false, true}, &kCountAFold),
                              NestedElement::kWalk),
  };
  builtins_detail::register_builtin_functions(registry, functions, sizeof(functions) / sizeof(functions[0]));

  // SUMPRODUCT is routed through the lazy dispatch table (see
  // `eval_sumproduct_lazy` in `shape_ops_lazy.cpp`) because it must
  // preserve each argument's (rows, cols) shape to shape-check parallel
  // rectangles, and must walk inline `{...}` array literals element by
  // element. Pre-evaluating every arg via the eager path would erase
  // both pieces of information.
  //
  // PERCENTOF (Excel 365, Sep 2024 GA) is also lazy: see
  // `eval_percentof_lazy` near the top of this file. It needs per-argument
  // SUM totals (numerator vs. denominator), which the eager dispatcher
  // collapses into a single concatenated `args[]` vector.

  // COUNT is registered as a lazy impl in `tree_walker.cpp`, not here,
  // because it needs per-arg AST shape to apply Excel's direct-vs-range
  // provenance rule for Bool values.
}

}  // namespace eval
}  // namespace formulon
