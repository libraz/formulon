//
// Public entry point for the Excel TEXT() format-string engine declared in
// `number_format.h`. The design follows the two-phase approach described
// in the scope memo: (1) tokenize the format, splitting on `;` into up to
// four sections; (2) render a value through the section selected by its
// sign/zero/text classification.
//
// The tokenizer lives in `number_format_tokenizer.cpp`; rendering (numeric,
// date, and text) lives in `number_format_render.cpp`. Shared types are
// declared in the non-public `number_format_types.h`.

#include "eval/text_format/number_format.h"

#include <algorithm>
#include <array>
#include <cmath>
#include <cstddef>
#include <cstdint>
#include <iterator>
#include <memory>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "eval/eval_profile_scope.h"
#include "eval/text_format/format_localize.h"
#include "eval/text_format/number_format_scanner.h"
#include "eval/text_format/number_format_types.h"
#include "eval/text_format/render_date.h"
#include "eval/text_format/render_numeric.h"
#include "excel_locale.h"
#include "utils/strings.h"
#include "utils/subnormal_flush.h"
#include "utils/text_ops.h"

namespace formulon {
namespace text_format {
namespace {

using number_format_detail::CondOp;
using number_format_detail::Section;
using number_format_detail::Tok;
using number_format_detail::Token;

// A format code split into sections. The views in `raw` point into
// `normalized`, so a `ParsedFormat` is filled in place and never moved.
struct ParsedFormat {
  std::string normalized;
  bool spelling_valid = true;
  std::vector<std::string_view> raw;
  std::vector<Section> sections;
  // `valid_format` under the dialect it was parsed for, and `format_decimal_places` of `normalized`.
  bool valid = false;
  int decimal_places = 0;
};

void parse_format(std::string_view format, FormatDialect dialect, ParsedFormat& parsed) {
  const ExcelProfile profile = eval::current_eval_profile();
  // All section/string views and literal offsets below refer to this owned
  // invariant-syntax buffer for the duration of the render.
  number_format_detail::LocalizedFormat localized = number_format_detail::localize_format(format, dialect, profile);
  parsed.normalized = std::move(localized.text);
  parsed.spelling_valid = localized.valid;
  parsed.raw = number_format_detail::split_sections(parsed.normalized);
  // A TEXT() argument reads dates in the locale's letters; a stored code in the invariant ones.
  const FormatLetters& letters = dialect == FormatDialect::kLocalized ? locale_facts(profile).format_letters
                                                                      : number_format_detail::kInvariantFormatLetters;
  parsed.sections.reserve(parsed.raw.size());
  for (const auto& raw : parsed.raw) {
    Section s;
    s.stored_separators = dialect == FormatDialect::kStored;
    number_format_detail::tokenize_section(raw, s, letters,
                                           parsed.sections.empty() ? nullptr : &parsed.sections.front().tag);
    number_format_detail::classify(s, raw);
    parsed.sections.push_back(std::move(s));
  }
}

int format_decimal_places(std::string_view format);
bool valid_format(const ParsedFormat& parsed, FormatDialect dialect) noexcept;

// The parse of the last format this thread asked for, keyed on everything `parse_format` reads: the text, the dialect
// and the evaluation profile. A TEXT() over a range repeats one format per cell. The handle keeps a parse alive
// across a nested call that replaces the entry.
std::shared_ptr<const ParsedFormat> parse_format_cached(std::string_view format, FormatDialect dialect) {
  struct Entry {
    std::string format;
    FormatDialect dialect = FormatDialect::kLocalized;
    ExcelProfile profile;
    std::shared_ptr<const ParsedFormat> parsed;
  };
  thread_local Entry entry;
  const ExcelProfile profile = eval::current_eval_profile();
  if (entry.parsed != nullptr && entry.dialect == dialect && entry.profile.host == profile.host &&
      entry.profile.locale == profile.locale && entry.format == format) {
    return entry.parsed;
  }
  auto parsed = std::make_shared<ParsedFormat>();
  parse_format(format, dialect, *parsed);
  parsed->valid = valid_format(*parsed, dialect);
  parsed->decimal_places = format_decimal_places(parsed->normalized);
  entry.format.assign(format);
  entry.dialect = dialect;
  entry.profile = profile;
  entry.parsed = std::move(parsed);
  return entry.parsed;
}

// The most digit placeholders (`0`, `#`, `?`) following a decimal point in any section of a stored-dialect `format`;
// quoted text, escaped characters and bracketed parts are skipped.
int format_decimal_places(std::string_view format) {
  int most = 0;
  int run = 0;
  bool after_point = false;
  for (std::size_t i = 0; i < format.size(); ++i) {
    const char c = format[i];
    if (c == '"') {
      const std::size_t close = format.find('"', i + 1);
      i = close == std::string_view::npos ? format.size() : close;
    } else if (c == '\\') {
      ++i;
    } else if (c == '[') {
      const std::size_t close = format.find(']', i + 1);
      i = close == std::string_view::npos ? format.size() : close;
    } else if (c == ';') {
      after_point = false;
      run = 0;
    } else if (c == '.') {
      after_point = true;
      run = 0;
    } else if (after_point && (c == '0' || c == '#' || c == '?')) {
      most = std::max(most, ++run);
    } else {
      after_point = false;
      run = 0;
    }
  }
  return most;
}

// Whether a section holds an elapsed hour (`[h]`) beside an `AM/PM` or Chinese AM/PM marker.
bool elapsed_hour_beside_marker(const Section& section) noexcept {
  bool elapsed_hour = false;
  bool marker = false;
  for (const Token& tk : section.tokens) {
    elapsed_hour = elapsed_hour || tk.kind == Tok::DateElapsedH;
    marker = marker || tk.kind == Tok::AmPm || tk.kind == Tok::AmPmChinese;
  }
  return elapsed_hour && marker;
}

// Whether a section holds an elapsed unit (`[h]`, `[m]`, `[s]`) beside an `AM/PM`, `A/P` or Chinese AM/PM
// marker.
bool elapsed_time_beside_marker(const Section& section) noexcept {
  bool elapsed = false;
  bool marker = false;
  for (const Token& tk : section.tokens) {
    elapsed = elapsed || tk.kind == Tok::DateElapsedH || tk.kind == Tok::DateElapsedM || tk.kind == Tok::DateElapsedS;
    marker = marker || tk.kind == Tok::AmPm || tk.kind == Tok::AP || tk.kind == Tok::AmPmChinese;
  }
  return elapsed && marker;
}

// Whether TEXT refuses a section: a decimal point ahead of a date section's first date or time token, as entry
// does, and where the locale says so an elapsed hour beside an AM/PM marker.
bool text_refuses_section(const Section& section, const LocaleFacts& facts) noexcept {
  bool date = false;
  bool point_before_date = false;
  for (const Token& tk : section.tokens) {
    if (tk.kind == Tok::Point) {
      point_before_date = point_before_date || !date;
    } else if (tk.kind == Tok::FracSecDigits || number_format_detail::is_date_tok(tk.kind)) {
      date = true;
    }
  }
  return (date && point_before_date) || (facts.elapsed_hour_refuses_meridiem && elapsed_hour_beside_marker(section));
}

bool valid_format(const ParsedFormat& parsed, FormatDialect dialect) noexcept {
  if (!parsed.spelling_valid || parsed.sections.size() > 4U) {
    return false;
  }
  const LocaleFacts& facts = locale_facts(eval::current_eval_profile());
  const bool localized = dialect == FormatDialect::kLocalized;
  // A decimal comma beside `@` refuses the format.
  const bool comma_decimal = localized && facts.decimal_separator == ',';
  for (std::size_t i = 0; i < parsed.sections.size(); ++i) {
    if (comma_decimal && parsed.sections[i].is_text &&
        std::any_of(parsed.sections[i].tokens.begin(), parsed.sections[i].tokens.end(),
                    [](const Token& tk) { return tk.kind == Tok::Point; })) {
      return false;
    }
    const Section& section = parsed.sections[i];
    if (section.has_invalid_bracket || section.mixes_date_and_digits ||
        (section.has_wide_fill && localized && facts.wide_fill_refuses_text) ||
        (i >= 2U && section.cond_op != CondOp::kNone) ||
        // Excel refuses a file with such a pair, so a cell under a kept record draws as General.
        (localized ? text_refuses_section(section, facts) : elapsed_time_beside_marker(section))) {
      return false;
    }
  }
  return true;
}

// Returns true if `op(v, pred)` holds; `kNone` is the always-true
// unconditional sentinel.
bool cond_match(CondOp op, double pred, double v) {
  switch (op) {
    case CondOp::kGt:
      return v > pred;
    case CondOp::kGe:
      return v >= pred;
    case CondOp::kLt:
      return v < pred;
    case CondOp::kLe:
      return v <= pred;
    case CondOp::kEq:
      return v == pred;
    case CondOp::kNe:
      return v != pred;
    case CondOp::kNone:
      return true;
  }
  return false;
}

/// Returns true if the section's condition holds for `value`.
bool section_matches(const Section& section, double value) {
  return cond_match(section.cond_op, section.cond_value, value);
}

// The section a value renders with. `conditional` is set when a `[>N]` /
// `[<N]` / ... predicate on section 0 or 1 decided it (predicate matching then
// replaces sign-class dispatch); `predicate_matched` says the chosen arm's own
// predicate held.
struct SectionChoice {
  int chosen = 0;
  bool predicate_matched = false;
  bool conditional = false;
};

// Decides the section by Excel's rules:
//   1 section : apply to everything; text passes unformatted unless `@`
//               is present.
//   2 sections: section 0 = positive/zero; section 1 = negative.
//   3 sections: section 0 = positive; section 1 = negative; section 2 = zero.
//   4 sections: section 0 = positive; section 1 = negative; section 2 = zero;
//               section 3 = text.
// Returns false when a two-section predicate format has no arm for `value`.
// Each predicate branch states what an unconditional arm stands for.
bool choose_section(const std::vector<Section>& sections, double value, SectionChoice* out) {
  SectionChoice choice;
  const bool any_predicate =
      sections[0].cond_op != CondOp::kNone || (sections.size() >= 2 && sections[1].cond_op != CondOp::kNone);
  if (any_predicate) {
    choice.conditional = true;
    const bool first_predicate = sections[0].cond_op != CondOp::kNone;
    const bool second_predicate = sections.size() >= 2U && sections[1].cond_op != CondOp::kNone;
    if (sections.size() >= 3U) {
      // Unconditional arms 0/1 are implicit positive/negative predicates; section 2 is the raw fallback.
      const bool first_matches = first_predicate ? section_matches(sections[0], value) : value > 0.0;
      if (first_matches) {
        choice.chosen = 0;
        choice.predicate_matched = first_predicate;
      } else {
        const bool second_matches = second_predicate ? section_matches(sections[1], value) : value < 0.0;
        if (second_matches) {
          choice.chosen = 1;
          choice.predicate_matched = second_predicate;
        } else {
          choice.chosen = 2;
        }
      }
    } else if (sections.size() == 2U) {
      if (first_predicate && second_predicate) {
        if (section_matches(sections[0], value)) {
          choice.chosen = 0;
          choice.predicate_matched = true;
        } else if (section_matches(sections[1], value)) {
          choice.chosen = 1;
          choice.predicate_matched = true;
        } else {
          return false;
        }
      } else if (first_predicate) {
        if (section_matches(sections[0], value)) {
          choice.chosen = 0;
          choice.predicate_matched = true;
        } else {
          // The unconditional second arm is the fallback when the first arm carries the predicate.
          choice.chosen = 1;
        }
      } else {
        // An unconditional first arm is the implicit positive arm; zero belongs to neither arm.
        if (value > 0.0) {
          choice.chosen = 0;
        } else if (section_matches(sections[1], value)) {
          choice.chosen = 1;
          choice.predicate_matched = true;
        } else {
          return false;
        }
      }
    } else {
      // A lone predicate section still renders on a miss; the sign treatment tells the cases apart.
      choice.chosen = 0;
      choice.predicate_matched = section_matches(sections[0], value);
    }
  } else if (value > 0.0) {
    choice.chosen = 0;
  } else if (value < 0.0) {
    choice.chosen = sections.size() >= 2 ? 1 : 0;
  } else {
    choice.chosen = sections.size() >= 3 ? 2 : 0;
  }
  *out = choice;
  return true;
}

// Whether the chosen section renders the magnitude of `value` rather than the
// signed value. For section 1 (negative) Excel renders the magnitude and any
// explicit sign comes from that section's literals; the numeric walker
// prefixes a minus for negative input. Predicate dispatch chooses from the
// selected explicit or implicit arm, since section index alone does not
// determine it.
bool renders_magnitude(const std::vector<Section>& sections, const SectionChoice& choice, double value) {
  const Section& section = sections[static_cast<std::size_t>(choice.chosen)];
  if (!choice.conditional) {
    return choice.chosen == 1 || choice.chosen == 2;
  }
  if (!(value < 0.0)) {
    return false;
  }
  if (section.cond_op != CondOp::kNone) {
    if (choice.predicate_matched) {
      // Excel passes the magnitude for `<` at a threshold <= 0, and for `<=`/`=` at a threshold < 0.
      switch (section.cond_op) {
        case CondOp::kLt:
          return section.cond_value <= 0.0;
        case CondOp::kLe:
        case CondOp::kEq:
          return section.cond_value < 0.0;
        default:
          return false;
      }
    }
    if (sections.size() == 1U) {
      // A negative miss renders positively for negative-only or all-positive predicates; `=` stays signed.
      switch (section.cond_op) {
        case CondOp::kLt:
          return section.cond_value <= 0.0;
        case CondOp::kLe:
          return section.cond_value < 0.0;
        case CondOp::kGt:
        case CondOp::kGe:
          return section.cond_value <= 0.0;
        case CondOp::kNe:
          return section.cond_value < 0.0;
        case CondOp::kEq:
        case CondOp::kNone:
          return false;
      }
    }
    return false;
  }
  if (sections.size() >= 3U && choice.chosen == 1) {
    // Section 1 is the implicit negative-magnitude arm; section 2 is the raw fallback and keeps the sign.
    return true;
  }
  if (sections.size() == 2U && sections[0].cond_op != CondOp::kNone) {
    // Only a predicate covering every positive value makes the second arm the negative section.
    const CondOp first_op = sections[0].cond_op;
    return ((first_op == CondOp::kGt || first_op == CondOp::kGe) && sections[0].cond_value <= 0.0) ||
           (first_op == CondOp::kNe && sections[0].cond_value < 0.0);
  }
  return false;
}

}  // namespace

FormatStatus apply_format(double value, std::string_view format, std::string& out, bool date1904, FormatDialect dialect,
                          bool cap_decimals, CodeOrigin origin) {
  if (format.empty()) {
    return FormatStatus::kOk;
  }
  // Section choice and predicates use Excel's one-sided zero test.
  if (tests_as_zero(value)) {
    value = 0.0;
  }
  const std::shared_ptr<const ParsedFormat> held = parse_format_cached(format, dialect);
  const ParsedFormat& parsed = *held;
  if (!parsed.valid || (cap_decimals && parsed.decimal_places > kMaxFormatDecimalPlaces)) {
    return FormatStatus::kValueError;
  }
  const std::vector<std::string_view>& sections_raw = parsed.raw;
  const std::vector<Section>& sections = parsed.sections;
  if (sections.empty()) {
    return FormatStatus::kOk;
  }

  SectionChoice choice;
  if (!choose_section(sections, value, &choice)) {
    return FormatStatus::kOverflow;
  }
  const int chosen = choice.chosen;
  const Section& section = sections[static_cast<std::size_t>(chosen)];
  const std::string_view raw_fmt = sections_raw[static_cast<std::size_t>(chosen)];

  double render_value = renders_magnitude(sections, choice, value) ? std::fabs(value) : value;
  if (section.tag.system != number_format_detail::SystemFormat::kNone) {
    // `[$-F800]` / `[$-F400]` show the value in the system's own date or time
    // form, whatever else the section holds (locale_tokens.text_system_date_tag).
    if (value < 0.0) {
      return date1904 ? FormatStatus::kValueError : FormatStatus::kOverflow;
    }
    const ExcelProfile profile = eval::current_eval_profile();
    const std::string_view system = section.tag.system == number_format_detail::SystemFormat::kLongDate
                                        ? system_date_format(profile)
                                        : system_time_format(profile);
    return apply_format(value, system, out, date1904, FormatDialect::kStored);
  }
  if (section.is_text) {
    // A number selecting a text-only section (`@`, `"pre"@`) renders as General without its
    // literals, in the format's numeral system (locale_tokens.lcid_section_scope).
    std::string general = "General";
    if (const std::uint8_t numeral = sections.front().tag.numeral; numeral != 0) {
      general = std::string("[$-") + strings::hex_digit_upper(numeral >> 4U) + strings::hex_digit_upper(numeral) +
                "000000]General";
    }
    return apply_format(value, general, out, date1904, FormatDialect::kStored);
  }
  if (section.is_date) {
    // The calendar runs from serial 0 to 9999-12-31. The 1904 system also
    // shows a negative serial, as its magnitude behind a leading minus.
    const double max_serial = date_time::max_date_serial(date1904);
    // The last calendar day keeps its time fraction; the next whole day is out of range in either epoch.
    const bool out_of_range =
        date1904 ? std::fabs(render_value) >= max_serial + 1.0 : render_value < 0.0 || render_value >= max_serial + 1.0;
    if (out_of_range) {
      return FormatStatus::kOverflow;
    }
    const std::size_t out_size = out.size();
    if (render_value < 0.0) {
      out.push_back('-');
      render_value = -render_value;
    }
    const FormatStatus status =
        number_format_detail::render_date(section, raw_fmt, render_value, out, date1904, origin);
    if (status != FormatStatus::kOk) {
      out.resize(out_size);
    }
    return status;
  }
  return number_format_detail::render_numeric(section, raw_fmt, render_value, out);
}

FormatStatus apply_text_format(std::string_view text, std::string_view format, std::string& out,
                               FormatDialect dialect) {
  const std::shared_ptr<const ParsedFormat> held = parse_format_cached(format, dialect);
  const ParsedFormat& parsed = *held;
  // Even when the format has no text section and would otherwise pass the
  // original bytes through unchanged, Excel validates every section first.
  // This matters for text/bool TEXT values with a malformed numeric sibling
  // section (for example `@;[invalid]0`).
  if (!parsed.valid) {
    return FormatStatus::kValueError;
  }
  std::size_t chosen = 0;
  if (parsed.sections.size() >= 4U) {
    chosen = 3U;
  } else if (parsed.sections.size() != 1U || !parsed.sections[0].is_text) {
    out.append(text);
    return FormatStatus::kOk;
  }
  number_format_detail::render_text_section(parsed.raw[chosen], text, dialect == FormatDialect::kStored, out);
  return FormatStatus::kOk;
}

bool negative_section_has_color(std::string_view format, FormatDialect dialect) {
  const std::shared_ptr<const ParsedFormat> held = parse_format_cached(format, dialect);
  const ParsedFormat& parsed = *held;
  if (!parsed.spelling_valid || parsed.sections.empty()) {
    return false;
  }
  return parsed.sections[parsed.sections.size() >= 2U ? 1U : 0U].has_color;
}

bool is_text_format(std::string_view format, FormatDialect dialect) {
  const std::shared_ptr<const ParsedFormat> held = parse_format_cached(format, dialect);
  return held->valid && held->sections.size() == 1U && held->sections[0].is_text;
}

namespace {

bool is_clock_tok(Tok t) noexcept {
  switch (t) {
    case Tok::DateH:
    case Tok::DateHH:
    case Tok::DateMin:
    case Tok::DateMMMin:
    case Tok::DateS:
    case Tok::DateSS:
    case Tok::FracSecDigits:
    case Tok::DateElapsedH:
    case Tok::DateElapsedM:
    case Tok::DateElapsedS:
    case Tok::AmPm:
    case Tok::AP:
    case Tok::AmPmChinese:
      return true;
    default:
      return false;
  }
}

bool is_calendar_tok(Tok t) noexcept {
  switch (t) {
    case Tok::DateY2:
    case Tok::DateY4:
    case Tok::DateM:
    case Tok::DateMM:
    case Tok::DateMMM:
    case Tok::DateMMMM:
    case Tok::DateMMMMM:
    case Tok::DateD:
    case Tok::DateDD:
    case Tok::DateDDD:
    case Tok::DateDDDD:
    case Tok::DateAaa:
    case Tok::DateAaaa:
    case Tok::DateB2:
    case Tok::DateB4:
    case Tok::EraG:
    case Tok::EraGG:
    case Tok::EraGGG:
    case Tok::EraE:
    case Tok::EraEE:
      return true;
    default:
      return false;
  }
}

}  // namespace

bool shows_calendar_date(std::string_view format, FormatDialect dialect) {
  const std::shared_ptr<const ParsedFormat> held = parse_format_cached(format, dialect);
  if (!held->valid || held->sections.empty()) {
    return false;
  }
  const std::vector<Token>& tokens = held->sections[0].tokens;
  return std::any_of(tokens.begin(), tokens.end(), [](const Token& t) { return is_calendar_tok(t.kind); });
}

bool shows_date_or_time(std::string_view format, FormatDialect dialect) {
  const std::shared_ptr<const ParsedFormat> held = parse_format_cached(format, dialect);
  return held->valid && !held->sections.empty() && held->sections[0].is_date;
}

bool shows_time_of_day(std::string_view format, FormatDialect dialect) {
  const std::shared_ptr<const ParsedFormat> held = parse_format_cached(format, dialect);
  if (!held->valid || held->sections.empty()) {
    return false;
  }
  const std::vector<Token>& tokens = held->sections[0].tokens;
  return std::any_of(tokens.begin(), tokens.end(), [](const Token& t) { return is_clock_tok(t.kind); });
}

namespace {

// Whether a literal of `section` shows the locale's currency symbol. A `[$...]` symbol is another currency.
bool section_shows_local_currency(const Section& section, std::string_view raw) {
  const std::string_view local = locale_facts(eval::current_eval_profile()).currency.symbol;
  return !local.empty() && std::any_of(section.tokens.begin(), section.tokens.end(), [&](const Token& tk) {
    return tk.kind == Tok::Literal && tk.lit_end > tk.lit_begin &&
           !(tk.lit_begin >= 2U && raw.substr(tk.lit_begin - 2U, 2U) == "[$") &&
           raw.substr(tk.lit_begin, tk.lit_end - tk.lit_begin).find(local) != std::string_view::npos;
  });
}

bool opens_with_parenthesis(const Section& section, std::string_view raw) {
  for (const Token& tk : section.tokens) {
    if (number_format_detail::is_digit_placeholder(tk.kind)) {
      return false;
    }
    if (tk.kind == Tok::Literal && tk.lit_end > tk.lit_begin &&
        raw.substr(tk.lit_begin, tk.lit_end - tk.lit_begin).find('(') != std::string_view::npos) {
      return true;
    }
  }
  return false;
}

// The `D1`-`D9` code of a date section, empty for a combination without one.
std::string_view date_section_code(const Section& section) noexcept {
  // The year, month and day in the order they are written.
  std::string parts;
  bool era = false;
  bool hour = false;
  bool second = false;
  bool half_day = false;
  const auto add_part = [&parts](char part) {
    if (parts.find(part) == std::string::npos) {
      parts.push_back(part);
    }
  };
  for (const Token& tk : section.tokens) {
    switch (tk.kind) {
      case Tok::EraE:
      case Tok::EraEE:
        era = true;
        add_part('y');
        break;
      case Tok::DateY2:
      case Tok::DateY4:
      case Tok::DateB2:
      case Tok::DateB4:
        add_part('y');
        break;
      case Tok::DateM:
      case Tok::DateMM:
      case Tok::DateMMM:
      case Tok::DateMMMM:
        add_part('m');
        break;
      case Tok::DateD:
      case Tok::DateDD:
        add_part('d');
        break;
      case Tok::DateH:
      case Tok::DateHH:
        hour = true;
        break;
      case Tok::DateS:
      case Tok::DateSS:
        second = true;
        break;
      case Tok::AmPm:
      case Tok::AP:
        half_day = true;
        break;
      default:
        break;
    }
  }
  if (!parts.empty()) {
    if (locale_facts(eval::current_eval_profile()).cell_date_code_by_parts) {
      const bool month = parts.find('m') != std::string::npos;
      if (!month || parts.size() == 1U) {
        return {};
      }
      if (parts.size() == 3U) {
        return era ? "D4" : "D1";
      }
      return parts.find('y') != std::string::npos ? "D2" : "D3";
    }
    constexpr std::pair<std::string_view, std::string_view> kCodeOfOrder[] = {
        {"dmy", "D1"}, {"dm", "D2"}, {"my", "D3"}, {"mdy", "D4"}, {"md", "D5"}};
    for (const auto& [order, code] : kCodeOfOrder) {
      if (parts == order) {
        return code;
      }
    }
    return {};
  }
  // A locale tag leaves a date its code and takes it from a time.
  if (!hour || section.tag.present) {
    return {};
  }
  return half_day ? (second ? "D6" : "D7") : (second ? "D8" : "D9");
}

}  // namespace

bool positive_section_has_parenthesis(std::string_view format, FormatDialect dialect) {
  const std::shared_ptr<const ParsedFormat> held = parse_format_cached(format, dialect);
  return held->valid && !held->sections.empty() && opens_with_parenthesis(held->sections[0], held->raw[0]);
}

std::string cell_format_code(std::string_view format, FormatDialect dialect) {
  const std::shared_ptr<const ParsedFormat> held = parse_format_cached(format, dialect);
  if (!held->valid || held->sections.empty()) {
    return {};
  }
  const Section& section = held->sections[0];
  if (section.is_date) {
    return std::string(date_section_code(section));
  }
  const bool digits = std::any_of(section.tokens.begin(), section.tokens.end(),
                                  [](const Token& t) { return number_format_detail::is_digit_placeholder(t.kind); });
  if (!digits || section.is_text || section.has_general || section.is_fraction) {
    return {};
  }
  const auto decimals = section.fraction_zero_digits + section.fraction_opt_digits + section.fraction_pad_digits;
  std::string code;
  if (section.has_scientific) {
    code = "S";
  } else if (section.has_percent) {
    code = "P";
  } else if (decimals == 2 && section_shows_local_currency(section, held->raw[0])) {
    code = "C";
  } else {
    code = section.thousands_separator ? "," : "F";
  }
  code += std::to_string(decimals);
  if (negative_section_has_color(format, dialect)) {
    code.push_back('-');
  }
  if (opens_with_parenthesis(section, held->raw[0])) {
    code += "()";
  }
  return code;
}

namespace {

// The bare byte an unprotected one-byte literal holds, else '\0'.
char bare_byte(const Token& tk, std::string_view raw) noexcept {
  if (tk.kind != Tok::Literal || tk.protected_literal || tk.lit_end != tk.lit_begin + 1U ||
      tk.lit_begin >= raw.size()) {
    return '\0';
  }
  return raw[tk.lit_begin];
}

// Whether Excel's entry takes one section; `index` is its position, `raw` its text.
bool entry_accepts_section(const Section& section, std::string_view raw, std::size_t index, const LocaleFacts& facts) {
  const std::vector<Token>& toks = section.tokens;
  bool date = false;
  bool number = false;
  bool general = false;
  bool at = false;
  bool slash = false;
  bool percent = false;
  bool point = false;
  bool point_before_date = false;
  for (std::size_t k = 0; k < toks.size(); ++k) {
    const Tok kind = toks[k].kind;
    if (kind == Tok::Point) {
      point = true;
      point_before_date = point_before_date || !date;
    }
    if (kind == Tok::SciPlus || kind == Tok::SciMinus) {
      // A lower-case `e+` is an exponent where `r` is a date letter (ja-JP, zh-TW); elsewhere it is the year letter.
      if (raw[toks[k].lit_begin] == 'e' && facts.r_letter == RLetter::kLiteral) {
        date = true;
        continue;
      }
      const auto placeholder = [](const Token& t) { return number_format_detail::is_digit_placeholder(t.kind); };
      if (std::none_of(toks.begin(), toks.begin() + static_cast<std::ptrdiff_t>(k), placeholder) ||
          std::none_of(toks.begin() + static_cast<std::ptrdiff_t>(k) + 1, toks.end(), placeholder)) {
        return false;
      }
      number = true;
    } else if (number_format_detail::is_digit_placeholder(kind)) {
      number = true;
    } else if (kind == Tok::Percent) {
      percent = true;
    } else if (kind == Tok::GeneralNumber) {
      general = true;
    } else if (kind == Tok::At) {
      at = true;
    } else if (kind == Tok::AmPm || kind == Tok::AP || kind == Tok::AmPmChinese || kind == Tok::DateBlank) {
      continue;
    } else if (kind == Tok::FracSecDigits || number_format_detail::is_date_tok(kind)) {
      date = true;
    } else if (const char c = bare_byte(toks[k], raw); c != '\0') {
      if (c == 'B' && k + 1 < toks.size() &&
          (bare_byte(toks[k + 1], raw) == '1' || bare_byte(toks[k + 1], raw) == '2')) {
        ++k;  // `B1` / `B2` calendar switch.
      } else if (c == 'B' || c == 'N' || (c == 'R' && facts.r_letter != RLetter::kLiteral)) {
        return false;
      } else if (c >= '1' && c <= '9') {
        number = true;
      } else if (c == '/' && toks[k].fraction_slash_candidate) {
        slash = true;
      }
    }
  }
  // A `%` beside General is literal text; elsewhere it scales a number.
  number = number || (percent && !general);
  // A bare `.` ahead of a section's first date or time token, or in the text section, reads as a decimal point.
  if ((general && number) || (date && point_before_date) || (index == 3U && point)) {
    return false;
  }
  if ((date && number) || (at && (date || number || general)) || (index == 3U && (date || number))) {
    return false;
  }
  return !(slash && number && !section.is_fraction);
}

constexpr std::string_view kGeneralWord = "General";

// Whether `General`, in any case, starts at `i` with a letter right after it.
bool general_prefix_at(std::string_view format, std::size_t i) {
  return i + kGeneralWord.size() < format.size() &&
         strings::case_insensitive_starts_with(format.substr(i), kGeneralWord) &&
         strings::is_ascii_alpha(format[i + kGeneralWord.size()]);
}

// `format` as entry reads it: a full-width form the entry kept, other than `％`, and every `!` are literal text, where
// TEXT() would fold the one to its ASCII syntax and read the other as an escape of the next character.
std::string entry_reading(std::string_view format) {
  using number_format_detail::past_closer;
  using number_format_detail::utf8_scalar_width;
  std::string out;
  out.reserve(format.size() + 8U);
  std::size_t i = 0;
  while (i < format.size()) {
    const char c = format[i];
    std::size_t end = i + 1U;
    if (c == '"' || c == '[') {
      end = past_closer(format, i, c == '"' ? '"' : ']');
    } else if ((c == '\\' || c == '_' || c == '*') && i + 1U < format.size()) {
      end = i + 1U + utf8_scalar_width(format, i + 1U);
    } else if (c == '!') {
      out.push_back('\\');
    } else if (general_prefix_at(format, i)) {
      // Entry reads `General` as the keyword even when a letter follows it.
      out.append(format.substr(i, kGeneralWord.size()));
      out.append("\"\"");
      i += kGeneralWord.size();
      continue;
    } else if (static_cast<unsigned char>(c) >= 0x80U) {
      end = i + utf8_scalar_width(format, i);
      const std::string_view scalar = format.substr(i, end - i);
      // U+FF01..U+FF5E, the full-width forms of printable ASCII.
      const bool fullwidth_ascii = scalar.size() == 3U && scalar[0] == '\xEF' &&
                                   ((scalar[1] == '\xBC' && static_cast<unsigned char>(scalar[2]) >= 0x81U) ||
                                    (scalar[1] == '\xBD' && static_cast<unsigned char>(scalar[2]) <= 0x9EU));
      if (fullwidth_ascii && scalar != number_format_detail::kFullwidthPercent) {
        out.push_back('\\');
      }
    }
    out.append(format.substr(i, end - i));
    i = end;
  }
  return out;
}

// The double-quote glyphs “ ” „ ‟ 〝 〞 〟 ＂, by code point: entry reads each as a quote mark.
constexpr std::array<std::uint32_t, 8> kQuoteGlyphs{
    {0x201CU, 0x201DU, 0x201EU, 0x201FU, 0x301DU, 0x301EU, 0x301FU, 0xFF02U}};

bool is_quote_glyph(std::uint32_t cp) {
  return std::binary_search(kQuoteGlyphs.begin(), kQuoteGlyphs.end(), cp);
}

// How entry under one locale reads `”` and `＂`, measured with `0"a”`, `0”a"`, `0＂a＂`, `0"a＂` and `0＂a"` in each
// locale: `”` as `"` both opening and closing a quote, or as its own pair; `＂` as `"`, as an opener that `"` (or a
// `”` read as `"`) closes, or as its own pair.
enum class FullwidthQuote : unsigned char { kOwnPair, kOpener, kAscii };
struct QuoteGlyphReading {
  bool right_curly_ascii;
  FullwidthQuote fullwidth;
};

// Indexed by `ExcelLocale`.
constexpr QuoteGlyphReading kQuoteGlyphReadings[] = {
    {true, FullwidthQuote::kOpener},    // ja-JP
    {false, FullwidthQuote::kOwnPair},  // en-US
    {false, FullwidthQuote::kOwnPair},  // de-DE
    {false, FullwidthQuote::kOwnPair},  // fr-FR
    {false, FullwidthQuote::kAscii},    // zh-CN
    {false, FullwidthQuote::kAscii},    // ko-KR
    {false, FullwidthQuote::kOwnPair},  // th-TH
    {false, FullwidthQuote::kOwnPair},  // es-ES
    {false, FullwidthQuote::kOwnPair},  // es-MX
    {false, FullwidthQuote::kOwnPair},  // pt-BR
    {false, FullwidthQuote::kOwnPair},  // ru-RU
    {true, FullwidthQuote::kOpener},    // zh-TW
    {false, FullwidthQuote::kOwnPair},  // it-IT
    {false, FullwidthQuote::kOwnPair},  // nl-NL
};
static_assert(std::size(kQuoteGlyphReadings) == static_cast<std::size_t>(ExcelLocale::kNlNL) + 1U,
              "one quote glyph reading per ExcelLocale");

// A glyph Excel's entry reads as the ASCII character beside it, in every locale, sorted by code point: the full-width
// forms of refused ASCII syntax and letters, letters whose compatibility base is a refused format letter and the Thai
// date letters. A glyph no entry refused keeps its own reading.
struct EntryFold {
  std::uint32_t code_point;
  char ascii;
};
constexpr std::array<EntryFold, 114> kEntryFolds{{
    {0x00C8U, 'E'},   // È
    {0x00C9U, 'E'},   // É
    {0x00CAU, 'E'},   // Ê
    {0x00CBU, 'E'},   // Ë
    {0x00D0U, 'D'},   // Ð
    {0x00D1U, 'N'},   // Ñ
    {0x00DDU, 'Y'},   // Ý
    {0x00E8U, 'e'},   // è
    {0x00E9U, 'e'},   // é
    {0x00EAU, 'e'},   // ê
    {0x00EBU, 'e'},   // ë
    {0x00F0U, 'd'},   // ð
    {0x00F1U, 'n'},   // ñ
    {0x00FDU, 'y'},   // ý
    {0x00FFU, 'y'},   // ÿ
    {0x010EU, 'D'},   // Ď
    {0x010FU, 'd'},   // ď
    {0x0110U, 'D'},   // Đ
    {0x0111U, 'd'},   // đ
    {0x0112U, 'E'},   // Ē
    {0x0113U, 'e'},   // ē
    {0x0114U, 'E'},   // Ĕ
    {0x0115U, 'e'},   // ĕ
    {0x0116U, 'E'},   // Ė
    {0x0117U, 'e'},   // ė
    {0x0118U, 'E'},   // Ę
    {0x0119U, 'e'},   // ę
    {0x011AU, 'E'},   // Ě
    {0x011BU, 'e'},   // ě
    {0x011CU, 'G'},   // Ĝ
    {0x011DU, 'g'},   // ĝ
    {0x011EU, 'G'},   // Ğ
    {0x011FU, 'g'},   // ğ
    {0x0120U, 'G'},   // Ġ
    {0x0121U, 'g'},   // ġ
    {0x0122U, 'G'},   // Ģ
    {0x0123U, 'g'},   // ģ
    {0x0124U, 'H'},   // Ĥ
    {0x0125U, 'h'},   // ĥ
    {0x0126U, 'H'},   // Ħ
    {0x0127U, 'h'},   // ħ
    {0x0143U, 'N'},   // Ń
    {0x0144U, 'n'},   // ń
    {0x0145U, 'N'},   // Ņ
    {0x0146U, 'n'},   // ņ
    {0x0147U, 'N'},   // Ň
    {0x0148U, 'n'},   // ň
    {0x0154U, 'R'},   // Ŕ
    {0x0155U, 'r'},   // ŕ
    {0x0156U, 'R'},   // Ŗ
    {0x0157U, 'r'},   // ŗ
    {0x0158U, 'R'},   // Ř
    {0x0159U, 'r'},   // ř
    {0x015AU, 'S'},   // Ś
    {0x015BU, 's'},   // ś
    {0x015CU, 'S'},   // Ŝ
    {0x015DU, 's'},   // ŝ
    {0x015EU, 'S'},   // Ş
    {0x015FU, 's'},   // ş
    {0x0160U, 'S'},   // Š
    {0x0161U, 's'},   // š
    {0x0176U, 'Y'},   // Ŷ
    {0x0177U, 'y'},   // ŷ
    {0x0178U, 'Y'},   // Ÿ
    {0x017FU, 's'},   // ſ
    {0x0E0AU, 'h'},   // ช
    {0x0E14U, 'm'},   // ด
    {0x0E17U, 's'},   // ท
    {0x0E19U, 'm'},   // น
    {0x0E1BU, 'y'},   // ป
    {0x0E27U, 'd'},   // ว
    {0x210AU, 'g'},   // ℊ
    {0x210BU, 'H'},   // ℋ
    {0x210CU, 'H'},   // ℌ
    {0x210DU, 'H'},   // ℍ
    {0x210EU, 'h'},   // ℎ
    {0x210FU, 'h'},   // ℏ
    {0x2115U, 'N'},   // ℕ
    {0x211BU, 'R'},   // ℛ
    {0x211CU, 'R'},   // ℜ
    {0x211DU, 'R'},   // ℝ
    {0x212CU, 'B'},   // ℬ
    {0x212FU, 'e'},   // ℯ
    {0x2130U, 'E'},   // ℰ
    {0x2133U, 'M'},   // ℳ
    {0x2145U, 'D'},   // ⅅ
    {0x2146U, 'd'},   // ⅆ
    {0x2147U, 'e'},   // ⅇ
    {0xFF0AU, '*'},   // ＊
    {0xFF0FU, '/'},   // ／
    {0xFF20U, '@'},   // ＠
    {0xFF22U, 'B'},   // Ｂ
    {0xFF24U, 'D'},   // Ｄ
    {0xFF25U, 'E'},   // Ｅ
    {0xFF27U, 'G'},   // Ｇ
    {0xFF28U, 'H'},   // Ｈ
    {0xFF2DU, 'M'},   // Ｍ
    {0xFF2EU, 'N'},   // Ｎ
    {0xFF32U, 'R'},   // Ｒ
    {0xFF33U, 'S'},   // Ｓ
    {0xFF39U, 'Y'},   // Ｙ
    {0xFF3BU, '['},   // ［
    {0xFF3CU, '\\'},  // ＼
    {0xFF3FU, '_'},   // ＿
    {0xFF42U, 'b'},   // ｂ
    {0xFF44U, 'd'},   // ｄ
    {0xFF45U, 'e'},   // ｅ
    {0xFF47U, 'g'},   // ｇ
    {0xFF48U, 'h'},   // ｈ
    {0xFF4DU, 'm'},   // ｍ
    {0xFF4EU, 'n'},   // ｎ
    {0xFF52U, 'r'},   // ｒ
    {0xFF53U, 's'},   // ｓ
    {0xFF59U, 'y'},   // ｙ
}};

// The ASCII character entry reads `cp` as, else '\0'.
char entry_fold(std::uint32_t cp) {
  const auto it = std::lower_bound(kEntryFolds.begin(), kEntryFolds.end(), cp,
                                   [](const EntryFold& f, std::uint32_t v) { return f.code_point < v; });
  return it != kEntryFolds.end() && it->code_point == cp ? it->ascii : '\0';
}

// `format` with each glyph outside quotes, brackets and escapes replaced by the ASCII character entry reads it as, or
// nullopt when a double-quote glyph is left bare: entry_quote_reading leaves one only in a quote that never closes.
std::optional<std::string> entry_folded(std::string_view format) {
  std::string out;
  out.reserve(format.size());
  char closer = '\0';
  bool escaped = false;
  std::size_t i = 0;
  while (i < format.size()) {
    std::size_t width = 0;
    const std::uint32_t cp = decode_utf8_step(format, i, &width);
    const bool bare = closer == '\0' && !escaped;
    if (bare && is_quote_glyph(cp)) {
      return std::nullopt;
    }
    const char folded = bare && cp >= 0x80U ? entry_fold(cp) : '\0';
    const char c = folded != '\0' ? folded : format[i];
    if (folded != '\0') {
      out.push_back(folded);
    } else {
      out.append(format.substr(i, width));
    }
    i += width;
    if (escaped) {
      escaped = false;
    } else if (closer != '\0') {
      closer = c == closer ? '\0' : closer;
    } else if (c == '"' || c == '[') {
      closer = c == '"' ? '"' : ']';
    } else {
      escaped = c == '\\' || c == '_' || c == '*';
    }
  }
  return out;
}

}  // namespace

bool entry_accepts_format(std::string_view format) {
  const ExcelProfile profile = eval::current_eval_profile();
  const std::optional<std::string> folded = entry_folded(format);
  if (!folded.has_value()) {
    return false;
  }
  const std::shared_ptr<const ParsedFormat> held = parse_format_cached(entry_reading(*folded), FormatDialect::kStored);
  const ParsedFormat& parsed = *held;
  if (!parsed.spelling_valid || parsed.sections.size() > 4U) {
    return false;
  }
  const LocaleFacts& facts = locale_facts(profile);
  for (std::size_t i = 0; i < parsed.sections.size(); ++i) {
    const Section& section = parsed.sections[i];
    if (section.has_invalid_bracket || (i >= 2U && section.cond_op != CondOp::kNone) ||
        elapsed_time_beside_marker(section) || !entry_accepts_section(section, parsed.raw[i], i, facts)) {
      return false;
    }
  }
  return true;
}

std::vector<std::size_t> literal_comma_offsets(std::string_view section) {
  Section parsed;
  number_format_detail::tokenize_section(section, parsed, number_format_detail::kInvariantFormatLetters, nullptr);
  number_format_detail::classify(parsed, section);
  std::vector<std::size_t> offsets;
  for (const Token& tk : parsed.tokens) {
    if (tk.kind == Tok::Literal && !tk.protected_literal && tk.lit_end == tk.lit_begin + 1U &&
        section[tk.lit_begin] == ',') {
      offsets.push_back(tk.lit_begin);
    }
  }
  return offsets;
}

std::string entry_quote_reading(std::string_view format, ExcelLocale locale) {
  const QuoteGlyphReading reading = kQuoteGlyphReadings[static_cast<std::size_t>(locale)];
  // Whether `cp` closes a quote `"` opened, and whether it opens one.
  const auto closes_ascii = [&](std::uint32_t cp) {
    return cp == '"' || (reading.right_curly_ascii && cp == 0x201DU) ||
           (reading.fullwidth == FullwidthQuote::kAscii && cp == 0xFF02U);
  };
  const auto opens_ascii = [&](std::uint32_t cp) {
    return closes_ascii(cp) || (reading.fullwidth == FullwidthQuote::kOpener && cp == 0xFF02U);
  };
  std::string out;
  out.reserve(format.size());
  std::size_t i = 0;
  while (i < format.size()) {
    const char c = format[i];
    if (c == '\\' || c == '_' || c == '*') {
      const std::size_t next = i + 1U < format.size() ? number_format_detail::utf8_scalar_width(format, i + 1U) : 0U;
      out.append(format.substr(i, 1U + next));
      i += 1U + next;
      continue;
    }
    if (c == '[') {
      const std::size_t close = format.find(']', i + 1U);
      const std::size_t end = close == std::string_view::npos ? format.size() : close + 1U;
      out.append(format.substr(i, end - i));
      i = end;
      continue;
    }
    std::size_t width = 0;
    const std::uint32_t cp = decode_utf8_step(format, i, &width);
    const bool ascii_quote = opens_ascii(cp);
    if (!ascii_quote && !is_quote_glyph(cp)) {
      out.append(format.substr(i, width));
      i += width;
      continue;
    }
    const std::size_t text = i + width;
    std::size_t j = text;
    std::size_t close_width = 0;
    for (; j < format.size(); j += close_width) {
      const std::uint32_t d = decode_utf8_step(format, j, &close_width);
      if (ascii_quote ? closes_ascii(d) : d == cp) {
        break;
      }
    }
    if (j >= format.size()) {
      return std::string(format);
    }
    // A `"` in a glyph quote's text is held escaped, the text around it quoted.
    std::string_view rest = format.substr(text, j - text);
    for (std::size_t q = rest.find('"');; q = rest.find('"')) {
      const std::string_view run = rest.substr(0, q);
      if (!run.empty()) {
        out.push_back('"');
        out.append(run);
        out.push_back('"');
      }
      if (q == std::string_view::npos) {
        break;
      }
      out.append("\\\"");
      rest.remove_prefix(q + 1U);
    }
    if (j == text) {
      out.append("\"\"");
    }
    i = j + close_width;
  }
  return out;
}

EntryCurrencyReading entry_currency_reading(std::string_view format, ExcelProfile profile) {
  constexpr std::string_view kFullwidthDollar = "\xEF\xBC\x84";  // ＄
  const std::string_view symbol = locale_facts(profile).currency.symbol;
  EntryCurrencyReading out;
  out.entered.reserve(format.size());
  out.effective.reserve(format.size() + 8U);
  const auto kept = [&out](std::string_view text) {
    out.entered.append(text);
    out.effective.append(text);
  };
  const auto currency = [&out, symbol] {
    out.entered.push_back('$');
    out.effective.push_back('"');
    out.effective.append(symbol);
    out.effective.push_back('"');
  };
  std::size_t i = 0;
  while (i < format.size()) {
    const char c = format[i];
    if (c == '\\' || c == '_' || c == '*') {
      const std::size_t next = i + 1U < format.size() ? number_format_detail::utf8_scalar_width(format, i + 1U) : 0U;
      kept(format.substr(i, 1U + next));
      i += 1U + next;
    } else if (c == '"' || c == '[') {
      const std::size_t close = format.find(c == '"' ? '"' : ']', i + 1U);
      const std::size_t end = close == std::string_view::npos ? format.size() : close + 1U;
      const std::string_view token = format.substr(i, end - i);
      const std::string_view inner =
          c == '"' && close != std::string_view::npos ? token.substr(1U, token.size() - 2U) : "";
      if (inner == "$" || inner == kFullwidthDollar) {
        currency();
      } else {
        kept(token);
      }
      i = end;
    } else if (c == '$') {
      currency();
      ++i;
    } else if (format.substr(i, kFullwidthDollar.size()) == kFullwidthDollar) {
      currency();
      i += kFullwidthDollar.size();
    } else {
      const std::size_t width = number_format_detail::utf8_scalar_width(format, i);
      kept(format.substr(i, width));
      i += width;
    }
  }
  return out;
}

}  // namespace text_format
}  // namespace formulon
