//
// Implementation of Excel's NUMBERSTRING(number, type): spells a non-negative
// integer in East Asian numerals. Only the ja-JP, ko-KR, zh-CN and zh-TW
// locales answer; every other locale yields #N/A. Types 1 and 2 read the
// number with unit characters in 4-digit groups; type 3 writes each digit
// positionally with the type-1 digit table.
//
// Per locale and type, a table fixes the digits, the in-group units, the group
// markers (10^4, 10^8, 10^12) and two reading rules:
//   * ja type 1 drops the digit 1 before a unit (but keeps it before a group
//     marker); every other reading writes it.
//   * zh readings write one zero digit for each run of zeros between two
//     non-zero digits, across group boundaries too.
// From 10^16 on, the count of 10^12 groups is written positionally.

#include <cmath>
#include <cstdint>
#include <string>
#include <string_view>

#include "eval/builtins/registration_helpers.h"
#include "eval/builtins/text_bahttext.h"
#include "eval/coerce.h"
#include "eval/eval_profile_scope.h"
#include "eval/function_registry.h"
#include "eval/text_format/rounding.h"
#include "excel_locale.h"
#include "utils/arena.h"
#include "utils/status_macros.h"
#include "value.h"

namespace formulon {
namespace eval {
namespace {

struct Reading {
  std::string_view digits[10];  // index 0 is the zero character
  std::string_view units[3];    // tens, hundreds, thousands
  std::string_view marks[3];    // 10^4, 10^8, 10^12
  bool omit_one;                // drop the 1 before a unit
  bool zero_marker;             // write a zero between non-zero digits
};

constexpr Reading kJaType1 = {
    {"〇", "一", "二", "三", "四", "五", "六", "七", "八", "九"}, {"十", "百", "千"}, {"万", "億", "兆"}, true, false};
constexpr Reading kJaType2 = {
    {"〇", "壱", "弐", "参", "四", "伍", "六", "七", "八", "九"}, {"拾", "百", "阡"}, {"萬", "億", "兆"}, false, false};
constexpr Reading kKoType1 = {
    {"영", "일", "이", "삼", "사", "오", "육", "칠", "팔", "구"}, {"십", "백", "천"}, {"만", "억", "조"}, false, false};
// Korean type 2 uses CJK compatibility ideographs for the characters spelled as \u escapes.
constexpr Reading kKoType2 = {{"\uF9B2", "壹", "貳", "\uF96B", "四", "伍", "\uF9D1", "七", "八", "九"},
                              {"\uF973", "百", "阡"},
                              {"萬", "億", "兆"},
                              false,
                              false};
constexpr Reading kZhCnType1 = {
    {"○", "一", "二", "三", "四", "五", "六", "七", "八", "九"}, {"十", "百", "千"}, {"万", "亿", "兆"}, false, true};
constexpr Reading kZhCnType2 = {
    {"零", "壹", "贰", "叁", "肆", "伍", "陆", "柒", "捌", "玖"}, {"拾", "佰", "仟"}, {"万", "亿", "兆"}, false, true};
constexpr Reading kZhTwType1 = {
    {"○", "一", "二", "三", "四", "五", "六", "七", "八", "九"}, {"十", "百", "千"}, {"萬", "億", "兆"}, false, true};
constexpr Reading kZhTwType2 = {
    {"零", "壹", "貳", "參", "肆", "伍", "陸", "柒", "捌", "玖"}, {"拾", "佰", "仟"}, {"萬", "億", "兆"}, false, true};

// Returns nullptr for a locale that has no NUMBERSTRING reading.
const Reading* select_reading(ExcelLocale locale, int type) noexcept {
  const bool one = type != 2;
  switch (locale) {
    case ExcelLocale::kJaJP:
      return one ? &kJaType1 : &kJaType2;
    case ExcelLocale::kKoKR:
      return one ? &kKoType1 : &kKoType2;
    case ExcelLocale::kZhCN:
      return one ? &kZhCnType1 : &kZhCnType2;
    case ExcelLocale::kZhTW:
      return one ? &kZhTwType1 : &kZhTwType2;
    default:
      return nullptr;
  }
}

// Decimal digits of the non-negative integer `n` (15 significant digits, then zeros).
std::string integer_digits(double n) {
  if (n == 0.0) {
    return "0";
  }
  const text_format::Exponential15 e = text_format::exponential15(n);
  std::string out;
  for (const char c : e.mantissa()) {
    if (c >= '0' && c <= '9') {
      out.push_back(c);
    }
  }
  // The mantissa always carries 15 digits; an integer has exactly exp10 + 1 of them.
  out.resize(static_cast<std::size_t>(e.exp10) + 1U, '0');
  return out;
}

// Writes the 4-digit group `g` (digits most significant first) followed by its marker.
// `seen_nonzero` / `pending_zero` carry the zero-run state across groups.
void append_group(const Reading& r, const char* g, std::size_t group_index, bool& seen_nonzero, bool& pending_zero,
                  std::string& out) {
  bool group_nonzero = false;
  for (int i = 0; i < 4; ++i) {
    const int d = g[i] - '0';
    if (d != 0) {
      group_nonzero = true;
    }
  }
  if (!group_nonzero) {
    pending_zero = seen_nonzero;
    return;
  }
  for (int i = 0; i < 4; ++i) {
    const int d = g[i] - '0';
    if (d == 0) {
      pending_zero = seen_nonzero;
      continue;
    }
    if (pending_zero && r.zero_marker) {
      out.append(r.digits[0]);
    }
    pending_zero = false;
    seen_nonzero = true;
    const int unit = 2 - i;  // g[0] is thousands -> units[2]; g[3] has no unit
    const bool has_unit = i != 3;
    if (!(r.omit_one && d == 1 && has_unit)) {
      out.append(r.digits[d]);
    }
    if (has_unit) {
      out.append(r.units[unit]);
    }
  }
  if (group_index > 0) {
    out.append(r.marks[group_index - 1]);
  }
  // Zeros at the end of a read group are absorbed by its unit or marker.
  pending_zero = false;
}

std::string spell_units(const Reading& r, const std::string& digits) {
  if (digits == "0") {
    return std::string(r.digits[0]);
  }
  std::string out;
  std::string rest = digits;
  bool seen_nonzero = false;
  bool pending_zero = false;
  // Above 10^16 the 10^12 count is positional; the lower 12 digits read normally.
  constexpr std::size_t kPositionalAbove = 16;
  if (digits.size() > kPositionalAbove) {
    const std::size_t head = digits.size() - 12U;
    for (std::size_t i = 0; i < head; ++i) {
      out.append(r.digits[digits[i] - '0']);
    }
    out.append(r.marks[2]);
    rest = digits.substr(head);
    seen_nonzero = true;
  }
  // Left-pad to a whole number of 4-digit groups.
  const std::size_t pad = (4U - rest.size() % 4U) % 4U;
  rest.insert(0, pad, '0');
  const std::size_t groups = rest.size() / 4U;
  for (std::size_t k = 0; k < groups; ++k) {
    append_group(r, rest.data() + k * 4U, groups - 1U - k, seen_nonzero, pending_zero, out);
  }
  return out;
}

std::string spell_positional(const Reading& r, const std::string& digits) {
  std::string out;
  for (const char c : digits) {
    out.append(r.digits[c - '0']);
  }
  return out;
}

Value Numberstring(const Value* args, std::uint32_t /*arity*/, Arena& arena) {
  for (std::uint32_t i = 0; i < 2; ++i) {
    if (args[i].is_error()) {
      return args[i];
    }
  }
  // win-* behaviour is an estimate from the Mac measurement (no Windows capture).
  const ExcelLocale locale = current_eval_profile().locale;
  if (locale != ExcelLocale::kJaJP && locale != ExcelLocale::kKoKR && locale != ExcelLocale::kZhCN &&
      locale != ExcelLocale::kZhTW) {
    return Value::error(ErrorCode::NA);
  }
  ASSIGN_OR_RETURN_WITH(const double number, coerce_to_number(args[0]), Value::error);
  ASSIGN_OR_RETURN_WITH(const double type_raw, coerce_to_number(args[1]), Value::error);
  if (!std::isfinite(number) || !std::isfinite(type_raw)) {
    return Value::error(ErrorCode::Num);
  }
  const double type_trunc = std::trunc(type_raw);
  if (type_trunc < 1.0 || type_trunc > 3.0 || number < 0.0) {
    return Value::error(ErrorCode::Num);
  }
  const int type = static_cast<int>(type_trunc);
  const std::string digits = integer_digits(text_format::round_display_decimal(number, 0));
  // Type 3 writes digits with the type-1 table.
  const Reading& r = *select_reading(locale, type == 2 ? 2 : 1);
  return Value::text(arena.intern(type == 3 ? spell_positional(r, digits) : spell_units(r, digits)));
}

}  // namespace

void register_numberstring_builtin(FunctionRegistry& registry) {
  static constexpr builtins_detail::BuiltinRegistration functions[] = {
      {"NUMBERSTRING", 2u, 2u, &Numberstring},
  };
  builtins_detail::register_builtin_functions(registry, functions, sizeof(functions) / sizeof(functions[0]));
}

}  // namespace eval
}  // namespace formulon
