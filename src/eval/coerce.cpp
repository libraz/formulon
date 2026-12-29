//
// Implementation of the scalar coercion helpers declared in `coerce.h`.

#include "eval/coerce.h"

#include <array>
#include <cmath>
#include <cstddef>
#include <cstdint>
#include <string>
#include <string_view>

#include "eval/date_text_parse.h"
#include "eval/eval_clock_scope.h"
#include "eval/eval_profile_scope.h"
#include "eval/locale_text.h"
#include "eval/number_parse.h"
#include "eval/x87_arith.h"
#include "excel_locale.h"
#include "utils/double_parse.h"
#include "utils/elementary_math.h"
#include "utils/expected.h"
#include "utils/status_macros.h"
#include "utils/strings.h"
#include "utils/subnormal_flush.h"
#include "utils/text_ops.h"
#include "utils/utf8_length.h"
#include "value.h"

namespace formulon {
namespace eval {

namespace {

// Largest integer exponent Excel evaluates by square-and-multiply; beyond it
// the power is exp(log(x) * y).
// @limit: internal
constexpr double kMaxSquaringExponent = 4294967294.0;

// @limit: internal
constexpr std::size_t kMaxTabulatedPowerOfTen = 308U;

using PowersOfTen = std::array<double, kMaxTabulatedPowerOfTen + 1U>;

// Correctly rounded 10^n, read from decimal text; squaring or repeated multiplication would round differently.
PowersOfTen read_powers_of_ten() {
  PowersOfTen powers{};
  std::string text;
  for (std::size_t n = 0; n < powers.size(); ++n) {
    text.assign("1e").append(std::to_string(n));
    powers[n] = parse_double_prefix(text).value;
  }
  return powers;
}

// 10^n for an exponent up to `kMaxTabulatedPowerOfTen`; a base of exactly 10 reads this instead of squaring. Filled by
// the first such power.
double power_of_ten(std::uint64_t n) {
  static const PowersOfTen kPowers = read_powers_of_ten();
  return kPowers[static_cast<std::size_t>(n)];
}

// Excel's power for a non-negative exponent, bit-exact on Mac Excel
// 365: an integer exponent up to `kMaxSquaringExponent` is right-to-left
// square-and-multiply with flushing multiplies (a base of 10 is tabulated), 0.5 is sqrt, and any other
// exponent is exp(log(x) * y) rather than a correctly rounded pow. `x87`
// selects the Windows evaluation, where each step rounds through a 64-bit
// significand first. A negative base reaches only the integer branches.
double excel_magnitude_pow(double base, double exp, bool x87) {
  if (exp == std::floor(exp) && exp <= kMaxSquaringExponent) {
    if (base == 10.0) {
      const auto n = static_cast<std::uint64_t>(exp);
      return n <= kMaxTabulatedPowerOfTen ? power_of_ten(n) : HUGE_VAL;
    }
    double result = 1.0;
    double square = base;
    for (auto n = static_cast<std::uint64_t>(exp); n != 0U; n >>= 1U) {
      if ((n & 1U) != 0U) {
        result = flush_subnormal(x87 ? x87_mul(result, square) : result * square);
      }
      square = flush_subnormal(x87 ? x87_mul(square, square) : square * square);
    }
    return result;
  }
  if (exp == 0.5) {
    return std::sqrt(base);
  }
  const double magnitude = std::fabs(base);
  const double r = x87 ? x87_exp(x87_mul(x87_ln(magnitude), exp)) : elementary::exp(elementary::log(magnitude) * exp);
  return base < 0.0 && std::fmod(exp, 2.0) == 1.0 ? -r : r;
}

// Power with the sign of the exponent resolved: a negative exponent is the
// flushed reciprocal of the positive power, `#DIV/0!` when that power is zero
// and 0 when it overflows.
Expected<double, ErrorCode> signed_exponent_pow(double base, double exp, bool x87) {
  if (exp >= 0.0) {
    return excel_magnitude_pow(base, exp, x87);
  }
  const double positive = excel_magnitude_pow(base, -exp, x87);
  if (positive == 0.0) {
    return ErrorCode::Div0;
  }
  if (std::isinf(positive)) {
    return 0.0;
  }
  return flush_subnormal(x87 ? x87_div(1.0, positive) : 1.0 / positive);
}

}  // namespace

Expected<double, ErrorCode> coerce_text_to_number(std::string_view text, bool* from_date_text) {
  if (from_date_text != nullptr) {
    *from_date_text = false;
  }
  // Implementation factored out of the Value-shaped overload's `Text`
  // arm so hot-path callers (criterion parsing) can avoid wrapping a
  // raw string_view in a `Value::text(...)` temporary. The trim / numeric
  // / percent / currency / date fallback ladder is byte-for-byte
  // identical to the original site so external behaviour is unchanged.
  if (numeric_text_too_long(text)) {
    return ErrorCode::Value;
  }
  const std::string_view trimmed = strings::trim(text);
  if (trimmed.empty()) {
    // Empty / whitespace-only text is #VALUE! in every numeric-coercion
    // context Mac Excel 365 was tested against (`=""+1`, `=SIN("")`,
    // `=EXP("")`, ... all yield #VALUE!). Blank cells still coerce to
    // 0 via the `ValueKind::Blank` branch in the Value-shaped overload;
    // only the explicit empty string is rejected here.
    return ErrorCode::Value;
  }
  // Layered numeric-coercion fallback, in order:
  //   1. decimal parse(trimmed)             - plain numeric fast path
  //   2. VALUE()-style locale parse          - grouping, parens, full-width,
  //                                            currency ({$, €} everywhere;
  //                                            ¥/￥ in Japanese, one side
  //                                            only), currency + percent
  //   3. date / datetime fallback (raw text) - DATEVALUE-style shapes
  //   4. #VALUE!
  // Currency handling lives entirely in step 2 (`parse_excel_number`) so
  // implicit coercion and the VALUE() builtin share one code path and agree
  // exactly (Excel accepts a currency marker on the leading OR trailing side
  // but not both; yen is Japanese-profile-only). The date fallback
  // keeps a leading blank, so `" 2024-01-10"` stays #VALUE! (see the
  // WhitespacePaddedDate rejection test).
  double parsed = 0.0;
  // The invariant fast path reads `.` as the decimal point, so it only
  // stands in for the locale parse where that is the profile's separator.
  const bool invariant_decimal = locale_facts(current_eval_profile()).decimal_separator == '.';
  if (invariant_decimal && parse_double_exact(trimmed, &parsed)) {
    const bool negative = trimmed.front() == '-';
    const std::string_view magnitude = trimmed.front() == '-' || trimmed.front() == '+' ? trimmed.substr(1) : trimmed;
    double converted = 0.0;
    if (!excel_text_number(magnitude, negative, 0, &converted)) {
      return ErrorCode::Value;
    }
    return converted;
  }
  // Locale-aware numeric forms that the fast paths above reject: thousands
  // grouping ("1,000"), accounting parentheses ("(100)" -> -100), full-width
  // digits/punctuation, and currency (with the one-side rule above). Excel
  // applies VALUE's normalisation to implicit coercion too, so `="1,000"+1`
  // is 1001 and `COUNTIF(range, ">1,000")` parses the criterion numerically.
  // `parse_excel_number` rejects NaN/Inf internally, so a success is always
  // finite. Runs on the raw (untrimmed) text because the normaliser does its
  // own ASCII/full-width trimming.
  double locale_parsed = 0.0;
  if (parse_excel_number(text, &locale_parsed)) {
    return locale_parsed;
  }
  // Mac Excel 365 accepts date / datetime text wherever a number is
  // expected: e.g. `=FLOOR(10, "2024-01-10")` coerces the second
  // argument to its serial (45301). Reuse the shared DATEVALUE /
  // TIMEVALUE / VALUE recogniser; only fires after the numeric fallbacks
  // have rejected the input so plain numerics keep their fast path.
  // Unlike VALUE, a leading blank makes the text no date (`" 1/2"+0` is
  // #VALUE!) while trailing ones are fine. A year-less date ("1/2") takes
  // the evaluation clock's year.
  date_parse::DateTimeText date_text{};
  if (date_parse::parse_date_time_text(text, date_parse::TextEdges::kKeepLead, &current_eval_year, &date_text)) {
    if (from_date_text != nullptr) {
      *from_date_text = date_text.has_date;
    }
    return date_text.value;
  }
  return ErrorCode::Value;
}

Expected<double, ErrorCode> coerce_to_number(const Value& v) {
  switch (v.kind()) {
    case ValueKind::Number: {
      const double d = v.as_number();
      if (std::isnan(d) || std::isinf(d)) {
        return ErrorCode::Num;
      }
      return d;
    }
    case ValueKind::Bool:
      return v.as_boolean() ? 1.0 : 0.0;
    case ValueKind::Blank:
      return 0.0;
    case ValueKind::Text:
      // Delegate to the string_view overload so the two entry points
      // share one implementation. Hot-path callers that already have
      // a `string_view` should call `coerce_text_to_number` directly to
      // avoid materialising a `Value::text(...)` temporary.
      return coerce_text_to_number(v.as_text());
    case ValueKind::Error:
      return v.as_error();
    case ValueKind::Array:
    case ValueKind::Ref:
    case ValueKind::Lambda:
    case ValueKind::Picture:
      return ErrorCode::Value;
  }
  return ErrorCode::Value;
}

Expected<double, ErrorCode> coerce_to_index_number(const Value& v) {
  ASSIGN_OR_RETURN(auto number, coerce_to_number(v));
  return truncate_index(number);
}

Expected<int, ErrorCode> coerce_to_truncated_int(const Value& v) {
  ASSIGN_OR_RETURN(auto number, coerce_to_index_number(v));
  // `coerce_to_index_number` yields a finite number; saturating keeps the narrowing defined.
  return truncate_saturated_int(number);
}

std::string_view clip_to_text_cap(std::string_view text) noexcept {
  // Each UTF-16 unit takes at least one byte, so a short text cannot exceed the cap.
  if (text.size() <= kExcelTextCapUnits || utf16_units_in(text) <= kExcelTextCapUnits) {
    return text;
  }
  return text.substr(0, utf16_to_byte_offset_floor(text, static_cast<std::uint32_t>(kExcelTextCapUnits)));
}

Expected<std::string, ErrorCode> coerce_to_text(const Value& v) {
  switch (v.kind()) {
    case ValueKind::Number:
      return locale_number_text(v.as_number());
    case ValueKind::Bool:
      return std::string(locale_bool_text(v.as_boolean()));
    case ValueKind::Blank:
      return std::string();
    case ValueKind::Text:
      return std::string(v.as_text());
    case ValueKind::Error:
      return v.as_error();
    case ValueKind::Array:
    case ValueKind::Ref:
    case ValueKind::Lambda:
    case ValueKind::Picture:
      return ErrorCode::Value;
  }
  return ErrorCode::Value;
}

namespace {

Expected<double, ErrorCode> apply_pow_with(double base, double exp, bool x87) {
  // Excel treats 0^0 as indeterminate and reports #NUM!, diverging from the
  // IEEE-754 pow convention of 1. Guarded explicitly before the std::pow
  // call so both the POWER() builtin and the `^` binary operator share the
  // same behaviour.
  if (base == 0.0 && exp == 0.0) {
    return ErrorCode::Num;
  }
  // A zero base with a negative exponent is `1 / 0^|exp|`, and Excel reports
  // it the way it reports any division by zero — `#DIV/0!`, matching the `/`
  // operator and MOD / QUOTIENT rather than the `#NUM!` that std::pow's
  // `+Inf` would otherwise be folded into below. The distinction is
  // load-bearing for `IFERROR` / `ISERR` / `ERROR.TYPE` routing.
  if (base == 0.0 && exp < 0.0) {
    return ErrorCode::Div0;
  }
  // A negative base with a non-integer exponent is an odd root when 1/exp
  // lies within half a unit of its 15th significant digit of an odd integer;
  // Excel then returns -exp(log(-base) * exp). Any other such exponent is #NUM!.
  if (base < 0.0 && std::isfinite(exp) && exp != std::floor(exp)) {
    const double root = 1.0 / exp;
    const double k = std::round(root);
    if (std::fmod(std::fabs(k), 2.0) != 1.0 ||
        std::fabs(root - k) > 0.5 * elementary::pow(10.0, std::floor(elementary::log10(std::fabs(k))) - 14.0)) {
      return ErrorCode::Num;
    }
    ASSIGN_OR_RETURN(auto odd_root, signed_exponent_pow(-base, exp, x87));
    if (std::isnan(odd_root) || std::isinf(odd_root)) {
      return ErrorCode::Num;
    }
    return -odd_root;
  }
  ASSIGN_OR_RETURN(auto p, signed_exponent_pow(base, exp, x87));
  const double r = p;
  // Overflow / underflow to Inf is #NUM!.
  if (std::isnan(r) || std::isinf(r)) {
    return ErrorCode::Num;
  }
  return r;
}

}  // namespace

Expected<double, ErrorCode> apply_pow(double base, double exp) {
  return apply_pow_with(base, exp, current_eval_profile().host == ExcelHost::kWin365);
}

Expected<double, ErrorCode> apply_pow_ieee(double base, double exp) {
  return apply_pow_with(base, exp, /*x87=*/false);
}

Expected<double, ErrorCode> matrix_strict_number(const Value& v) {
  // Number passes through raw (NaN / Inf included — matrix-strict callers
  // run their own finite-result guard at the end), Error propagates,
  // everything else (Bool, Blank, Text, Array, Ref, Lambda) is `#VALUE!`.
  switch (v.kind()) {
    case ValueKind::Number:
      return v.as_number();
    case ValueKind::Error:
      return v.as_error();
    case ValueKind::Bool:
    case ValueKind::Blank:
    case ValueKind::Text:
    case ValueKind::Array:
    case ValueKind::Ref:
    case ValueKind::Lambda:
    case ValueKind::Picture:
      return ErrorCode::Value;
  }
  return ErrorCode::Value;
}

Expected<std::vector<double>, ErrorCode> collect_numerics(const Value& v, NumericCollectPolicy policy) {
  // An Array iterates its row-major cells; any other kind is treated as a
  // 1-element input.
  std::uint32_t n = 1;
  const Value* cells = &v;
  if (v.kind() == ValueKind::Array) {
    n = v.as_array_rows() * v.as_array_cols();
    cells = v.as_array_cells();
  }
  return collect_numerics(cells, n, policy);
}

Expected<std::vector<double>, ErrorCode> collect_numerics(const Value* args, std::uint32_t count,
                                                          NumericCollectPolicy policy) {
  // Errors short-circuit at the first offending cell (when
  // `policy.error_on_error_cell` is set), matching the contract used by the
  // AVERAGE / SMALL / LARGE / "A" families.
  std::vector<double> out;
  out.reserve(count);
  for (std::uint32_t i = 0; i < count; ++i) {
    const Value& cell = args[i];
    switch (cell.kind()) {
      case ValueKind::Number:
        out.push_back(cell.as_number());
        break;
      case ValueKind::Bool:
        if (policy.include_bool) {
          out.push_back(cell.as_boolean() ? 1.0 : 0.0);
        }
        break;
      case ValueKind::Text:
        if (policy.include_text_numeric_literal) {
          auto coerced = coerce_to_number(cell);
          if (!coerced) {
            if (policy.error_on_text) {
              return std::move(coerced.error());
            }
            // Silent skip on unparseable text — matches the lenient
            // `SMALL` / `LARGE` direct-scalar path when paired with
            // `include_text_numeric_literal = true, error_on_text = false`.
            break;
          }
          out.push_back(coerced.value());
        }
        // include_text_numeric_literal = false: silently skip Text
        // cells. This is the default AVERAGE / SUM behaviour.
        break;
      case ValueKind::Error:
        if (policy.error_on_error_cell) {
          return cell.as_error();
        }
        // Silent skip — the caller (e.g. regression families) runs its
        // own error-propagation pass over the unflattened arrays
        // first, so a stray error here is dropped to avoid double-
        // propagation.
        break;
      case ValueKind::Blank:
        if (policy.blank_as_zero) {
          out.push_back(0.0);
        }
        break;
      case ValueKind::Picture:
        // A picture reads as a #VALUE! cell.
        if (policy.error_on_error_cell) {
          return ErrorCode::Value;
        }
        break;
      case ValueKind::Array:
      case ValueKind::Ref:
      case ValueKind::Lambda:
        // Always drop. Nested Array would only appear via lambda /
        // dynamic-array machinery that has its own flattening step.
        break;
    }
  }
  return out;
}

Expected<bool, ErrorCode> coerce_to_bool(const Value& v) {
  switch (v.kind()) {
    case ValueKind::Bool:
      return v.as_boolean();
    case ValueKind::Number: {
      const double d = v.as_number();
      if (std::isnan(d) || std::isinf(d)) {
        return ErrorCode::Num;
      }
      return !tests_as_zero(d);
    }
    case ValueKind::Blank:
      return false;
    case ValueKind::Text: {
      // Mac Excel 365 (ja-JP) accepts ONLY the literal strings "TRUE" /
      // "FALSE" (ASCII case-insensitive, no whitespace tolerance) wherever
      // a Bool is expected via this coercion path: e.g.
      // `=IF("TRUE", 1, 0)` -> 1, `=NOT("false")` -> TRUE,
      // `=BETA.DIST(..., "TRUE", ...)`. Everything else surfaces
      // `#VALUE!` — including numeric strings ("0", "1", "0.5"),
      // whitespace-padded forms ("  TRUE  "), localised truth-words
      // ("VRAI", "WAHR", "真"), and decorated forms ("TRUE!!"). This
      // matches the behaviour the text_to_bool_probes oracle suite
      // recorded against Mac Excel 365 (ja-JP, build 16.108.1) on
      // 2026-04-26 — see `tests/oracle/cases/text_to_bool_probes.yaml`.
      //
      // The contract is identical to the stricter `logical_coerce` helper
      // used by AND / OR / XOR / IFS (`eval/logical_coerce.h`) modulo the
      // Skip vs. HasValue distinction; the two helpers stay in sync.
      const std::string_view text = v.as_text();
      const LocaleFacts& facts = locale_facts(current_eval_profile());
      bool parsed = false;
      if (parse_locale_bool_text(text, facts, &parsed)) {
        return parsed;
      }
      return ErrorCode::Value;
    }
    case ValueKind::Error:
      return v.as_error();
    case ValueKind::Array:
    case ValueKind::Ref:
    case ValueKind::Lambda:
    case ValueKind::Picture:
      return ErrorCode::Value;
  }
  return ErrorCode::Value;
}

}  // namespace eval
}  // namespace formulon
