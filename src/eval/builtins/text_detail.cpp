//
// Shared text-family helpers: DBCS byte widths, integer argument readers,
// FIND/SEARCH argument parsing and matching, and window argument reading.
//

#include "eval/builtins/text_detail.h"

#include <algorithm>
#include <string>
#include <utility>

#include "eval/coerce.h"
#include "eval/collated_wildcard.h"
#include "eval/dbcs_table.h"
#include "eval/eval_profile_scope.h"
#include "eval/wildcard.h"
#include "excel_locale.h"
#include "utils/status_macros.h"
#include "utils/text_ops.h"
#include "utils/utf8_length.h"

namespace formulon {
namespace eval {
namespace text_detail {

namespace {

// SEARCHB's `?` spans one SBCS character in ja and ko but any character in zh
// (locale_tokens.searchb_question_kanji).
bool question_spans_sbcs_only(DbcsCodepage codepage) noexcept {
  return codepage != DbcsCodepage::kGb2312;
}

}  // namespace

int dbcs_char_bytes(std::uint32_t codepoint, DbcsCodepage codepage) noexcept {
  // A lone surrogate (as a file can store one) costs one byte, as in Mac Excel ja-JP.
  if (codepoint <= 0x7Fu || (codepoint >= 0xD800u && codepoint <= 0xDFFFu)) {
    return 1;
  }
  if (codepoint <= 0xFFFFu) {
    const DbcsWidthToggles toggles = dbcs_width_toggles(codepage);
    if (toggles.count != 0) {
      const std::uint16_t* end = toggles.points + toggles.count;
      const auto flips = static_cast<std::size_t>(std::upper_bound(toggles.points, end, codepoint) - toggles.points);
      return 1 + static_cast<int>(flips & 1u);
    }
  }
  return 2;
}

Utf8Step next_utf8_step(std::string_view src, std::size_t i, DbcsCodepage codepage) noexcept {
  std::size_t bytes = 0;
  const std::uint32_t cp = decode_utf8_step(src, i, &bytes);
  // A malformed byte decodes to U+FFFD with a 1-byte advance and costs one DBCS byte.
  if (bytes == 1 && cp == 0xFFFDu) {
    return {0xFFFDu, 1u, 1};
  }
  return {cp, bytes, dbcs_char_bytes(cp, codepage)};
}

std::uint64_t dbcs_bytes_in(std::string_view s, DbcsCodepage codepage) noexcept {
  std::uint64_t bytes = 0;
  std::size_t i = 0;
  while (i < s.size()) {
    const Utf8Step step = next_utf8_step(s, i, codepage);
    bytes += static_cast<std::uint64_t>(step.dbcs_bytes);
    i += step.byte_len;
  }
  return bytes;
}

Expected<int, ErrorCode> read_snapped_int_arg(const Value& v, double min) {
  ASSIGN_OR_RETURN(auto d, coerce_to_number(v));
  if (d < min) {
    return ErrorCode::Value;
  }
  return truncate_saturated_int(snap_near_integer(d));
}

Expected<int, ErrorCode> read_optional_snapped_int_arg(const Value* args, std::uint32_t arity, std::uint32_t index,
                                                       double min, int default_value) {
  if (arity <= index) {
    return default_value;
  }
  return read_snapped_int_arg(args[index], min);
}

Expected<TextAndCount, ErrorCode> read_text_and_count(const Value* args, std::uint32_t arity) {
  ASSIGN_OR_RETURN(auto text, coerce_to_text(args[0]));
  ASSIGN_OR_RETURN(auto parsed, read_optional_snapped_int_arg(args, arity, 1u, 0.0, 1));
  return TextAndCount{std::move(text), parsed};
}

bool read_search_args(const Value* args, std::uint32_t arity, SearchUnit unit, SearchArgs* out, Value* out_result) {
  auto needle = coerce_to_text(args[0]);
  if (!needle) {
    *out_result = Value::error(needle.error());
    return false;
  }
  auto haystack = coerce_to_text(args[1]);
  if (!haystack) {
    *out_result = Value::error(haystack.error());
    return false;
  }
  auto parsed = read_optional_snapped_int_arg(args, arity, 2u, 1.0, 1);
  if (!parsed) {
    *out_result = Value::error(parsed.error());
    return false;
  }
  const int start = parsed.value();
  const TextIndexUnit index_unit =
      unit == SearchUnit::Positions ? current_text_index_unit() : TextIndexUnit::kUtf16Units;
  if (unit == SearchUnit::Positions) {
    haystack.value().resize(text_without_trailing_high_surrogate(haystack.value(), index_unit).size());
  }
  const std::uint64_t total = (unit == SearchUnit::DbcsByte)
                                  ? dbcs_bytes_in(haystack.value(), locale_facts(current_eval_profile()).dbcs_codepage)
                                  : static_cast<std::uint64_t>(text_index_length(haystack.value(), index_unit));
  if (start < 1 || static_cast<std::uint64_t>(start) > total + 1) {
    *out_result = Value::error(ErrorCode::Value);
    return false;
  }
  if (needle.value().empty()) {
    *out_result = Value::number(static_cast<double>(start));
    return false;
  }
  out->needle = std::move(needle.value());
  out->haystack = std::move(haystack.value());
  out->start = start;
  out->index_unit = index_unit;
  return true;
}

std::size_t find_folded(const std::string& haystack, const std::string& needle, std::size_t start_byte,
                        SearchUnit unit) {
  const ExcelProfile profile = current_eval_profile();
  const bool sbcs_question =
      unit == SearchUnit::DbcsByte && question_spans_sbcs_only(locale_facts(profile).dbcs_codepage);
  return collated_wildcard_find(needle, haystack, start_byte, profile, sbcs_question);
}

namespace {

Value find_utf16(const SearchArgs& args, bool folded) {
  const TextIndexUnit unit = args.index_unit;
  const std::size_t start_byte =
      text_index_to_byte_offset(args.haystack, static_cast<std::uint32_t>(args.start - 1), unit);
  const std::size_t pos = folded ? find_folded(args.haystack, args.needle, start_byte, SearchUnit::Utf16)
                                 : args.haystack.find(args.needle, start_byte);
  if (pos == std::string::npos) {
    return Value::error(ErrorCode::Value);
  }
  const std::uint32_t units = text_index_length(std::string_view(args.haystack).substr(0, pos), unit);
  return Value::number(static_cast<double>(units + 1));
}

}  // namespace

Value find_utf16_exact(const SearchArgs& args) {
  return find_utf16(args, /*folded=*/false);
}

Value find_utf16_folded(const SearchArgs& args) {
  return find_utf16(args, /*folded=*/true);
}

Expected<TextWindowArgs, ErrorCode> read_text_window_args(const Value* args, std::uint32_t arity, bool snap_start) {
  ASSIGN_OR_RETURN(auto text, coerce_to_text(args[0]));
  ASSIGN_OR_RETURN(auto start, snap_start ? read_snapped_int_arg(args[1], 1.0) : coerce_to_truncated_int(args[1]));
  ASSIGN_OR_RETURN(auto count, coerce_to_number(args[2]));
  std::string new_text;
  if (arity > 3) {
    ASSIGN_OR_RETURN(auto coerced, coerce_to_text(args[3]));
    new_text = std::move(coerced);
  }
  if (start < 1 || count < 0.0) {
    return ErrorCode::Value;
  }
  return TextWindowArgs{std::move(text), start, truncate_saturated_int(count), std::move(new_text)};
}

bool uses_dbcs_profile() noexcept {
  return locale_facts(current_eval_profile()).dbcs_codepage != DbcsCodepage::kNone;
}

Value capped_text(std::string_view text, Arena& arena) {
  if (text.size() > kExcelTextCapUnits && utf16_units_in(text) > kExcelTextCapUnits) {
    return Value::error(ErrorCode::Value);
  }
  return Value::text(arena.intern(text));
}

Value mapped_text(const Value* args, Arena& arena, std::string (*map)(std::string_view)) {
  auto text = coerce_to_text(args[0]);
  if (!text) {
    return Value::error(text.error());
  }
  return capped_text(map(text.value()), arena);
}

Value left_in(const std::string& text, int n, TextIndexUnit unit, Arena& arena) {
  if (n == 0) {
    return Value::text({});
  }
  return Value::text(arena.intern(text_index_substring(text, 0u, static_cast<std::uint32_t>(n), unit)));
}

Value right_in(const std::string& text, int n, TextIndexUnit unit, Arena& arena) {
  if (n == 0) {
    return Value::text({});
  }
  const std::uint32_t total = text_index_length(text, unit);
  const auto take = static_cast<std::uint32_t>(n);
  const std::uint32_t start = take >= total ? 0u : total - take;
  return Value::text(arena.intern(text_index_substring(text, start, take, unit)));
}

}  // namespace text_detail
}  // namespace eval
}  // namespace formulon
