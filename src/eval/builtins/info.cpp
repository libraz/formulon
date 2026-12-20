//
// Implementation of Formulon's info-style built-in functions:
// ISNUMBER, ISTEXT, ISBLANK, ISLOGICAL, ISERROR, ISERR, ISNA, ISEVEN,
// ISODD, ISNONTEXT, ERROR.TYPE, N, T.
//
// The IS* family, plus ERROR.TYPE, must inspect error-typed
// arguments verbatim, so each is registered with
// `propagate_errors = false` to opt out of the dispatcher's default
// left-most-error short-circuit. `N` and `T` use the default (errors
// propagate before the body runs). ISEVEN / ISODD coerce through
// `coerce_to_number` and therefore *do* propagate errors.

#include "eval/builtins/info.h"

#include <cmath>
#include <cstdint>
#include <optional>

#include "eval/builtins/numeric_helpers.h"
#include "eval/builtins/registration_helpers.h"
#include "eval/coerce.h"
#include "eval/error_type_code.h"
#include "eval/function_registry.h"
#include "eval/group_element.h"
#include "utils/arena.h"
#include "utils/expected.h"
#include "utils/status_macros.h"
#include "value.h"

namespace formulon {
namespace eval {
namespace {

// --- Type predicates ----------------------------------------------------
//
// These functions are registered with `propagate_errors = false` so the
// dispatcher hands them error-typed inputs verbatim. Each returns a Bool
// based purely on the input's `ValueKind` (and, for ISERR / ISNA, the
// specific `ErrorCode`). None of them ever surface a formula error of
// their own beyond the registry's arity check.

// ISNUMBER(value) - true iff the input is a Number cell.
Value IsNumber(const Value* args, std::uint32_t /*arity*/, Arena& /*arena*/) {
  return Value::boolean(args[0].kind() == ValueKind::Number);
}

// ISTEXT(value) - true iff the input is a Text cell.
Value IsText(const Value* args, std::uint32_t /*arity*/, Arena& /*arena*/) {
  return Value::boolean(args[0].kind() == ValueKind::Text);
}

// ISBLANK(value) - true iff the input is the Blank scalar. Empty text
// (`""`) is NOT blank in Excel - `ISBLANK("")` returns FALSE.
Value IsBlank(const Value* args, std::uint32_t /*arity*/, Arena& /*arena*/) {
  return Value::boolean(args[0].kind() == ValueKind::Blank);
}

// ISLOGICAL(value) - true iff the input is a Bool. Numeric 0/1 do not
// count: only the actual TRUE/FALSE booleans qualify.
Value IsLogical(const Value* args, std::uint32_t /*arity*/, Arena& /*arena*/) {
  return Value::boolean(args[0].kind() == ValueKind::Bool);
}

// ISERROR(value) - true iff the input is any formula error, including
// `#N/A`. Combined with the cleared `propagate_errors` flag this lets
// callers branch on errors without first wrapping them in IFERROR.
Value IsError(const Value* args, std::uint32_t /*arity*/, Arena& /*arena*/) {
  return Value::boolean(args[0].kind() == ValueKind::Error);
}

// ISERR(value) - true iff the input is a formula error OTHER than `#N/A`.
// `ISERR(#N/A)` is FALSE; `ISERR(#DIV/0!)`, `ISERR(#REF!)`, etc. are TRUE.
Value IsErr(const Value* args, std::uint32_t /*arity*/, Arena& /*arena*/) {
  const Value& v = args[0];
  if (v.kind() != ValueKind::Error) {
    return Value::boolean(false);
  }
  return Value::boolean(v.as_error() != ErrorCode::NA);
}

// ISNA(value) - true iff the input is exactly `#N/A`. All other errors
// (and all non-error values) yield FALSE.
Value IsNa(const Value* args, std::uint32_t /*arity*/, Arena& /*arena*/) {
  const Value& v = args[0];
  if (v.kind() != ValueKind::Error) {
    return Value::boolean(false);
  }
  return Value::boolean(v.as_error() == ErrorCode::NA);
}

// --- Parity predicates --------------------------------------------------
//
// ISEVEN / ISODD reject Bool inputs with `#VALUE!` (Mac Excel 365 does
// *not* coerce TRUE/FALSE to 1/0 here, unlike most numeric contexts).
// All other inputs go through `coerce_to_number` (blank->0, numeric text
// parsed), then truncate toward zero and check the low bit. Non-numeric
// coercion failure surfaces as `#VALUE!`. An error argument coerces to its
// own error (no `propagate_errors = false` opt-out here).
//
// Example: `ISEVEN(-2.9)` truncates to `-2` -> TRUE. `ISEVEN(TRUE)` ->
// `#VALUE!`. `ISEVEN("3")` -> text "3" parses as number 3 -> FALSE.

// Shared helper: coerces and truncates, and returns whether the result is
// even. Returns Expected so the caller can propagate `#VALUE!` from a failed
// coercion or a rejected Bool argument, and `#NUM!` for a non-finite input.
Expected<bool, ErrorCode> truncated_is_even(const Value& v) {
  // Excel rejects Bool inputs to ISEVEN/ISODD outright, without the usual
  // TRUE->1 / FALSE->0 coercion.
  ASSIGN_OR_RETURN(auto coerced, builtins_detail::coerce_to_number_no_bool(v));
  const double x = coerced;
  if (!std::isfinite(x)) {
    return ErrorCode::Num;
  }
  // `std::fmod` preserves the low bit represented by a finite double without
  // narrowing through int64_t. The former conversion was undefined for
  // values outside int64_t (for example 1E20), despite such values being
  // valid Excel numbers.
  return std::fmod(std::trunc(x), 2.0) == 0.0;
}

// ISEVEN(value) - truncated integer of value is even. Errors propagate.
Value IsEven(const Value* args, std::uint32_t /*arity*/, Arena& /*arena*/) {
  ASSIGN_OR_RETURN_WITH(auto even, truncated_is_even(args[0]), Value::error);
  return Value::boolean(even);
}

// ISODD(value) - truncated integer of value is odd. Errors propagate.
Value IsOdd(const Value* args, std::uint32_t /*arity*/, Arena& /*arena*/) {
  ASSIGN_OR_RETURN_WITH(auto even, truncated_is_even(args[0]), Value::error);
  return Value::boolean(!even);
}

// --- ISNONTEXT(value) --------------------------------------------------
//
// TRUE iff the argument is NOT text. Blank / Number / Bool / Error all
// return TRUE. Only a Text-kind value returns FALSE. Registered with
// `propagate_errors = false` so `ISNONTEXT(#DIV/0!) = TRUE` (errors do
// NOT short-circuit through this function).
Value IsNonText(const Value* args, std::uint32_t /*arity*/, Arena& /*arena*/) {
  return Value::boolean(args[0].kind() != ValueKind::Text);
}

// --- ERROR.TYPE(value) --------------------------------------------------
//
// Maps an Excel error value to its documented integer code. Non-error
// inputs surface as `#N/A` (Excel's documented behaviour). Registered
// with `propagate_errors = false` so the error argument is passed
// through verbatim rather than short-circuited.
//
//   #NULL!         -> 1
//   #DIV/0!        -> 2
//   #VALUE!        -> 3
//   #REF!          -> 4
//   #NAME?         -> 5
//   #NUM!          -> 6
//   #N/A           -> 7
//   #GETTING_DATA  -> 8
//
// Formulon's current ErrorCode enum does not have a #GETTING_DATA variant;
// if one is added later the switch will need a new arm.
Value ErrorType(const Value* args, std::uint32_t /*arity*/, Arena& /*arena*/) {
  const Value& v = args[0];
  if (v.kind() != ValueKind::Error) {
    return Value::error(ErrorCode::NA);
  }
  // Newer Excel errors (Spill, Calc, Field, Blocked, Connect, External,
  // Busy, Python, Unknown) are not in the classic 1..8 ERROR.TYPE table
  // and Microsoft's ja-JP Excel 365 Mac surfaces varying codes for them
  // depending on build. We answer #N/A (matching the "non-standard
  // error -> N/A" safety rail) until the oracle corpus pins a definitive code.
  if (const std::optional<int> code = error_type_code(v.as_error())) {
    return Value::number(static_cast<double>(*code));
  }
  return Value::error(ErrorCode::NA);
}

}  // namespace

void register_info_builtins(FunctionRegistry& registry) {
  // The IS* family must inspect error-typed arguments verbatim, so each
  // entry clears `propagate_errors` to opt out of the dispatcher's default
  // left-most-error short-circuit. `N` and `T`, which read a reference
  // argument's first cell, are lazy (`eval_n_lazy` / `eval_t_lazy`), as is
  // `INFO`, which reads the book's location (`eval_info_lazy`).
  // ISNUMBER, ISTEXT, ISLOGICAL, ISNONTEXT, ISNA, ISEVEN, ISODD, ISERROR, ISERR and ERROR.TYPE read a
  // GROUPBY / PIVOTBY group cell as the group's top-left value.
  static constexpr builtins_detail::BuiltinRegistration functions[] = {
      builtins_detail::nested({"ISNUMBER", 1u, 1u, &IsNumber, false}, NestedElement::kTopLeft),
      builtins_detail::nested({"ISTEXT", 1u, 1u, &IsText, false}, NestedElement::kTopLeft),
      {"ISBLANK", 1u, 1u, &IsBlank, false},
      builtins_detail::nested({"ISLOGICAL", 1u, 1u, &IsLogical, false}, NestedElement::kTopLeft),
      builtins_detail::nested({"ISERROR", 1u, 1u, &IsError, false}, NestedElement::kTopLeft),
      builtins_detail::nested({"ISERR", 1u, 1u, &IsErr, false}, NestedElement::kTopLeft),
      builtins_detail::nested({"ISNA", 1u, 1u, &IsNa, false}, NestedElement::kTopLeft),
      // NA() injects #N/A explicitly; typically paired with IFNA / ISNA.
      {"NA", 0u, 0u, &builtins_detail::fixed_error_stub<ErrorCode::NA>},
      builtins_detail::nested(
          builtins_detail::grid_per_value(builtins_detail::analysis_toolpak({"ISEVEN", 1u, 1u, &IsEven})),
          NestedElement::kTopLeft),
      builtins_detail::nested(
          builtins_detail::grid_per_value(builtins_detail::analysis_toolpak({"ISODD", 1u, 1u, &IsOdd})),
          NestedElement::kTopLeft),
      builtins_detail::nested({"ISNONTEXT", 1u, 1u, &IsNonText, false}, NestedElement::kTopLeft),
      builtins_detail::nested({"ERROR.TYPE", 1u, 1u, &ErrorType, false}, NestedElement::kTopLeft),
  };
  builtins_detail::register_builtin_functions(registry, functions, sizeof(functions) / sizeof(functions[0]));
  // ROWS / COLUMNS / ROW / COLUMN are routed through the lazy dispatch
  // table in `tree_walker.cpp` (see `eval_rows_lazy` et al. in
  // `shape_ops_lazy.cpp`) because they must introspect each argument's
  // AST shape: a bare single-cell `Ref`, a `RangeOp`, and an inline
  // `{...}` `ArrayLiteral` all produce different answers, and the eager
  // dispatcher's pre-evaluation would erase that distinction. Zero-arg
  // ROW() / COLUMN() read the formula-cell anchor that the recalc driver
  // attaches to `EvalContext` via `with_formula_cell`.
}

}  // namespace eval
}  // namespace formulon
