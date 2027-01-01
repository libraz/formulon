//
// Scanning primitives consumed by the format-string tokenizer
// (`number_format_tokenizer.cpp`) and the section classifier
// (`number_format_section.cpp`). The scanning helpers are pure / `noexcept`;
// the public normalizer is the one deliberate allocation point that owns the
// syntax-normalized format view for a single TEXT() call.

#include "eval/text_format/number_format_scanner.h"

#include <cstddef>
#include <cstdint>
#include <cstdlib>
#include <string>
#include <string_view>

#include "eval/eval_profile_scope.h"
#include "eval/jp_fold.h"
#include "eval/text_format/number_format_types.h"
#include "excel_locale.h"
#include "utils/double_parse.h"
#include "utils/strings.h"
#include "utils/text_ops.h"

namespace formulon {
namespace text_format {
namespace number_format_detail {

namespace {

struct Utf8Scalar {
  std::uint32_t codepoint = 0;
  std::size_t width = 1;
  bool valid = false;
};

// On failure the caller copies just the original lead byte and continues,
// which is the safest recovery for a user-supplied format.
Utf8Scalar decode_utf8(std::string_view fmt, std::size_t i) noexcept {
  if (i >= fmt.size()) {
    return {};
  }
  const Utf8DecodeResult decoded = decode_first_utf8_codepoint(fmt.substr(i));
  if (!decoded.valid) {
    return {static_cast<std::uint8_t>(static_cast<unsigned char>(fmt[i])), 1, false};
  }
  return {decoded.codepoint, decoded.byte_len, true};
}

// Letters with a diacritic whose base letter is a date/time format letter.
struct DiacriticRange {
  std::uint32_t first;
  std::uint32_t last;
  char base;
};

constexpr DiacriticRange kDiacriticBases[] = {
    {0x00C0U, 0x00C5U, 'a'}, {0x00D0U, 0x00D0U, 'd'}, {0x00C8U, 0x00CBU, 'e'}, {0x00DDU, 0x00DDU, 'y'},
    {0x00E0U, 0x00E5U, 'a'}, {0x00E8U, 0x00EBU, 'e'}, {0x00F0U, 0x00F0U, 'd'}, {0x00FDU, 0x00FDU, 'y'},
    {0x00FFU, 0x00FFU, 'y'}, {0x0100U, 0x0105U, 'a'}, {0x010EU, 0x0111U, 'd'}, {0x0112U, 0x011BU, 'e'},
    {0x011CU, 0x0123U, 'g'}, {0x0124U, 0x0127U, 'h'}, {0x015AU, 0x0161U, 's'}, {0x0176U, 0x0178U, 'y'},
};

/// Returns the lowercase letter a diacritic-bearing `cp` folds to, or '\0'.
char diacritic_base(std::uint32_t cp) noexcept {
  for (const DiacriticRange& r : kDiacriticBases) {
    if (cp >= r.first && cp <= r.last) {
      return r.base;
    }
  }
  return '\0';
}

/// Returns the ASCII letter a full-width or diacritic `cp` stands for, or '\0'.
char folded_letter(std::uint32_t cp) noexcept {
  const char c = eval::fullwidth_ascii_to_ascii(cp);
  return c != '\0' ? c : diacritic_base(cp);
}

bool is_date_codepoint(std::uint32_t cp) noexcept {
  const char c = folded_letter(cp);
  return c == 'y' || c == 'Y' || c == 'm' || c == 'M' || c == 'd' || c == 'D' || c == 'h' || c == 'H' || c == 's' ||
         c == 'S' || c == 'g' || c == 'G' || c == 'e' || c == 'E' || c == 'b' || c == 'B';
}

bool is_a_codepoint(std::uint32_t cp) noexcept {
  return cp == 'a' || cp == 'A' || cp == 0xFF41U || cp == 0xFF21U || diacritic_base(cp) == 'a';
}

bool scalar_matches_ascii(std::string_view fmt, std::size_t i, char expected, std::size_t* width) noexcept {
  const Utf8Scalar scalar = decode_utf8(fmt, i);
  if (!scalar.valid) {
    return false;
  }
  if (expected == '/') {
    if (scalar.codepoint == '/') {
      *width = scalar.width;
      return true;
    }
    if (scalar.codepoint == 0xFF0FU) {
      *width = scalar.width;
      return true;
    }
    return false;
  }
  if (scalar.codepoint < 0x80U) {
    if (strings::ascii_to_lower(static_cast<char>(scalar.codepoint)) == strings::ascii_to_lower(expected)) {
      *width = scalar.width;
      return true;
    }
    return false;
  }
  const char fullwidth = eval::fullwidth_ascii_to_ascii(scalar.codepoint);
  if (fullwidth != '\0' && strings::ascii_to_lower(fullwidth) == strings::ascii_to_lower(expected)) {
    *width = scalar.width;
    return true;
  }
  return false;
}

// Returns the byte end of an ASCII/full-width spelling of `word` at `start`.
// The caller can then append the canonical ASCII word. This is used only for
// markers whose complete spelling is unambiguous; arbitrary full-width Latin
// text is intentionally left untouched.
bool match_marker(std::string_view fmt, std::size_t start, std::string_view word, std::size_t* end) noexcept {
  std::size_t i = start;
  for (const char expected : word) {
    std::size_t width = 0;
    if (!scalar_matches_ascii(fmt, i, expected, &width)) {
      return false;
    }
    i += width;
  }
  *end = i;
  return true;
}

bool match_dbnum(std::string_view fmt, std::size_t start, std::size_t* end, std::uint32_t* digit_codepoint) noexcept {
  std::size_t i = start;
  if (!match_marker(fmt, i, "dbnum", &i)) {
    return false;
  }
  const Utf8Scalar digit = decode_utf8(fmt, i);
  if (!digit.valid || digit.codepoint < '1' || digit.codepoint > '4') {
    const char c = eval::fullwidth_ascii_to_ascii(digit.codepoint);
    if (c < '1' || c > '4') {
      return false;
    }
  }
  i += digit.width;
  *end = i;
  *digit_codepoint = digit.codepoint;
  return true;
}

char syntax_ascii(std::uint32_t cp) noexcept {
  if (const char digit = eval::fullwidth_digit_to_ascii(cp); digit != '\0') {
    return digit;
  }
  const char c = eval::fullwidth_ascii_to_ascii(cp);
  switch (c) {
    case '#':
    case '?':
    case '.':
    case ',':
    case '%':
    case ';':
    case '[':
    case ']':
    case '<':
    case '>':
    case '=':
    case '+':
    case '-':
    case ':':
    case '/':
    case '\\':
    case '!':
    case '_':
    case '*':
    case '@':
    case '$':
      return c;
    default:
      return '\0';
  }
}

void append_raw(std::string& out, std::string_view fmt, std::size_t begin, std::size_t end) {
  out.append(fmt.data() + begin, end - begin);
}

}  // namespace

bool keyword_at(std::string_view s, std::size_t i, std::string_view word) noexcept {
  if (word.empty() || !strings::case_insensitive_starts_with(s.substr(i), word)) {
    return false;
  }
  const std::size_t end = i + word.size();
  return !strings::is_ascii_alpha(word.back()) || end >= s.size() || !strings::is_ascii_alpha(s[end]);
}

char letter_run(std::string_view body) noexcept {
  if (body.empty() || !strings::is_ascii_alpha(body.front())) {
    return '\0';
  }
  const char unit = strings::ascii_to_lower(body.front());
  for (const char c : body) {
    if (strings::ascii_to_lower(c) != unit) {
      return '\0';
    }
  }
  return unit;
}

std::size_t utf8_scalar_width(std::string_view fmt, std::size_t i) noexcept {
  return decode_utf8(fmt, i).width;
}

bool is_wide_fill_scalar(std::string_view fmt, std::size_t i) noexcept {
  struct Range {
    std::uint32_t lo;
    std::uint32_t hi;
  };
  static constexpr Range kWide[] = {
      {0x1100, 0x115F}, {0x2E80, 0x303E}, {0x3041, 0x33FF}, {0x3400, 0x4DBF}, {0x4E00, 0x9FFF},   {0xA000, 0xA4CF},
      {0xAC00, 0xD7A3}, {0xF900, 0xFAFF}, {0xFE30, 0xFE4F}, {0xFF01, 0xFF60}, {0x20000, 0x3FFFD},
  };
  const Utf8Scalar scalar = decode_utf8(fmt, i);
  if (!scalar.valid) {
    return false;
  }
  for (const Range& range : kWide) {
    if (scalar.codepoint >= range.lo && scalar.codepoint <= range.hi) {
      return true;
    }
  }
  return false;
}

std::string normalize_fullwidth_format_syntax(std::string_view fmt, std::string_view literal_glyphs) {
  std::string out;
  out.reserve(fmt.size());
  std::size_t i = 0;
  bool in_bracket = false;
  while (i < fmt.size()) {
    const Utf8Scalar scalar = decode_utf8(fmt, i);
    if (!scalar.valid) {
      out.push_back(fmt[i]);
      ++i;
      continue;
    }
    const std::size_t width = scalar.width;
    const std::uint32_t cp = scalar.codepoint;

    // A quoted string is opaque. In particular, full-width digits and
    // punctuation in a quoted label must remain exactly as supplied.
    if (cp == '"') {
      out.push_back('"');
      i += width;
      while (i < fmt.size()) {
        const Utf8Scalar quoted = decode_utf8(fmt, i);
        append_raw(out, fmt, i, i + quoted.width);
        i += quoted.width;
        if (quoted.valid && quoted.codepoint == '"') {
          break;
        }
      }
      continue;
    }

    // Escapes, underscore skips, and asterisk fills reserve/consume one
    // complete UTF-8 scalar. Their payload is always literal, even when it
    // happens to be a full-width syntax character.
    const char mapped_syntax = syntax_ascii(cp);
    if (cp == '\\' || cp == '!' || cp == '_' || cp == '*' || mapped_syntax == '\\' || mapped_syntax == '!' ||
        mapped_syntax == '_' || mapped_syntax == '*') {
      out.push_back(mapped_syntax != '\0' ? mapped_syntax : static_cast<char>(cp));
      i += width;
      if (i < fmt.size()) {
        const Utf8Scalar payload = decode_utf8(fmt, i);
        append_raw(out, fmt, i, i + payload.width);
        i += payload.width;
      }
      continue;
    }

    if (in_bracket) {
      // `[DBNum1]` is the one bracket directive whose full-width Latin
      // spelling is syntax. Keep other full-width Latin words opaque.
      std::size_t marker_end = i;
      std::uint32_t digit_codepoint = 0;
      if (match_dbnum(fmt, i, &marker_end, &digit_codepoint)) {
        out.append("DBNum");
        const char digit_ascii = digit_codepoint >= '1' && digit_codepoint <= '4'
                                     ? static_cast<char>(digit_codepoint)
                                     : eval::fullwidth_ascii_to_ascii(digit_codepoint);
        out.push_back(digit_ascii);
        i = marker_end;
        continue;
      }
    } else {
      // AM/PM and A/P are multi-scalar markers. Match before considering a
      // lone full-width A as syntax; Excel treats that lone A as literal text.
      std::size_t marker_end = i;
      // The letters keep the case they are typed in.
      const auto letter = [](std::uint32_t letter_cp) {
        return letter_cp < 0x80U ? static_cast<char>(letter_cp) : eval::fullwidth_ascii_to_ascii(letter_cp);
      };
      if (match_marker(fmt, i, "AM/PM", &marker_end)) {
        for (std::size_t at = i; at < marker_end;) {
          const Utf8Scalar marker = decode_utf8(fmt, at);
          out.push_back(letter(marker.codepoint));
          at += marker.width;
        }
        i = marker_end;
        continue;
      }
      if (match_marker(fmt, i, "A/P", &marker_end)) {
        const Utf8Scalar first = decode_utf8(fmt, i);
        const Utf8Scalar slash = decode_utf8(fmt, i + first.width);
        out.push_back(letter(first.codepoint));
        out.push_back('/');
        out.push_back(letter(decode_utf8(fmt, i + first.width + slash.width).codepoint));
        i = marker_end;
        continue;
      }

      // Weekday `aaa`/`aaaa` is the only full-width or diacritic A run accepted as a
      // date token. A or AA remain literal full-width text.
      if (is_a_codepoint(cp)) {
        std::size_t run_end = i;
        std::size_t run = 0;
        while (run_end < fmt.size()) {
          const Utf8Scalar a = decode_utf8(fmt, run_end);
          if (!a.valid || !is_a_codepoint(a.codepoint)) {
            break;
          }
          run_end += a.width;
          ++run;
        }
        if (run >= 3) {
          out.append(run, 'a');
          i = run_end;
          continue;
        }
      }
    }

    // A full-width scientific E is syntax only when it follows a digit
    // placeholder. This prevents a literal full-width E from being silently
    // converted while still accepting `0.00Ｅ＋00`.
    if (!in_bracket && (cp == 0xFF25U || cp == 'E') && !out.empty() &&
        (out.back() == '0' || out.back() == '#' || out.back() == '?')) {
      std::size_t sign_end = i + width;
      const Utf8Scalar sign = decode_utf8(fmt, sign_end);
      const bool fullwidth_sign = sign.valid && (sign.codepoint == 0xFF0BU || sign.codepoint == 0xFF0DU);
      const char sign_ascii = sign.codepoint == 0xFF0BU   ? '+'
                              : sign.codepoint == 0xFF0DU ? '-'
                                                          : static_cast<char>(sign.codepoint);
      // A kept full-width sign is text, so `0.00E＋00` is no exponent there (locale_tokens.text_fullwidth_*).
      const bool kept_sign = fullwidth_sign && literal_glyphs.find(sign_ascii) != std::string_view::npos;
      if ((fullwidth_sign && !kept_sign) || (sign.valid && (sign.codepoint == '+' || sign.codepoint == '-'))) {
        out.push_back('E');
        out.push_back(sign_ascii);
        i = sign_end + sign.width;
        continue;
      }
    }

    // Outside opaque payloads, the ASCII punctuation and digits in the
    // full-width block are format syntax. Bracket state is tracked after the
    // fold so full-width brackets can delimit a normalised bracket body.
    const char syntax = syntax_ascii(cp);
    if (syntax != '\0' && !in_bracket && literal_glyphs.find(syntax) != std::string_view::npos) {
      append_raw(out, fmt, i, i + width);
      i += width;
      continue;
    }
    if (syntax != '\0') {
      out.push_back(syntax);
      if (syntax == '[') {
        in_bracket = true;
      } else if (syntax == ']') {
        in_bracket = false;
      }
      i += width;
      continue;
    }

    if (cp == '[') {
      out.push_back('[');
      in_bracket = true;
      i += width;
      continue;
    }
    if (cp == ']') {
      out.push_back(']');
      in_bracket = false;
      i += width;
      continue;
    }

    // Full-width date/time codes (`ｙ ｍ ｄ ｈ ｓ ｇ ｅ ｂ`, either case) always fold to
    // their ASCII letter, whatever the neighbours. Other full-width letters, `Ａ` included, stay literal.
    if (is_date_codepoint(cp)) {
      out.push_back(strings::ascii_to_lower(folded_letter(cp)));
      i += width;
      continue;
    }

    append_raw(out, fmt, i, i + width);
    i += width;
  }
  return out;
}

bool is_date_letter(char c) noexcept {
  return c == 'y' || c == 'Y' || c == 'm' || c == 'M' || c == 'd' || c == 'D' || c == 'h' || c == 'H' || c == 's' ||
         c == 'S';
}

std::size_t scan_run(std::string_view fmt, std::size_t& i, char letter) noexcept {
  const char upper = strings::ascii_to_upper(letter);
  const char lower = strings::ascii_to_lower(letter);
  std::size_t start = i;
  while (i < fmt.size() && (fmt[i] == upper || fmt[i] == lower)) {
    ++i;
  }
  return i - start;
}

std::size_t scan_run_exact(std::string_view fmt, std::size_t& i, char letter) noexcept {
  const std::size_t start = i;
  while (i < fmt.size() && fmt[i] == letter) {
    ++i;
  }
  return i - start;
}

namespace {

// Highest index the indexed form accepts; `Color57` is rejected.
// @limit: excel
constexpr int kMaxColorIndex = 56;

// Reads one decimal digit at `body[i]`, accepting the ASCII digits and their
// full-width forms U+FF10..U+FF19 alike (Excel folds full-width ASCII across
// the whole format string, and the color index inherits that). Advances `i`
// past the digit and returns its value, or -1 when `i` is not on a digit.
int take_digit(std::string_view body, std::size_t& i) noexcept {
  const char c = body[i];
  if (strings::is_ascii_digit(c)) {
    ++i;
    return c - '0';
  }
  if (i + 2 < body.size() && static_cast<unsigned char>(body[i]) == 0xEFU &&
      static_cast<unsigned char>(body[i + 1]) == 0xBCU) {
    const unsigned char lo = static_cast<unsigned char>(body[i + 2]);
    if (lo >= 0x90U && lo <= 0x99U) {
      i += 3;
      return static_cast<int>(lo - 0x90U);
    }
  }
  return -1;
}

}  // namespace

bool is_color_specifier(std::string_view body) noexcept {
  // The en-US colour names are the stored spelling.
  for (const std::string_view name : locale_facts(mac_365_en_us_profile()).color_names) {
    if (strings::case_insensitive_starts_with(body, name)) {
      return true;
    }
  }
  const std::string_view prefix = kStoredColorIndexPrefix;
  if (!strings::case_insensitive_starts_with(body, prefix)) {
    return false;
  }
  // The index prefix then optional blanks then the index. Trailing bytes
  // after the digit run are ignored the same way they are after a name.
  std::size_t i = prefix.size();
  while (i < body.size() && (body[i] == ' ' || body[i] == '\t')) {
    ++i;
  }
  int value = 0;
  int digits = 0;
  while (i < body.size()) {
    const int d = take_digit(body, i);
    if (d < 0) {
      break;
    }
    ++digits;
    // The run is greedy, so a value that has already overshot can only grow:
    // `色12345` is out of range, not index 1 with `2345` trailing.
    value = value * 10 + d;
    if (value > kMaxColorIndex) {
      return false;
    }
  }
  // Leading zeros are fine (`色001`), an index of zero is not.
  return digits > 0 && value >= 1;
}

int parse_cond_directive(std::string_view body, CondOp* out_op, double* out_value) noexcept {
  std::size_t k = 0;
  while (k < body.size() && (body[k] == ' ' || body[k] == '\t')) {
    ++k;
  }
  if (k >= body.size()) {
    return 0;
  }
  CondOp op = CondOp::kNone;
  // Match longest operator first (so `>=`/`<=`/`<>` win over `>`/`<`/`=`).
  if (k + 1 < body.size() && body[k] == '>' && body[k + 1] == '=') {
    op = CondOp::kGe;
    k += 2;
  } else if (k + 1 < body.size() && body[k] == '<' && body[k + 1] == '=') {
    op = CondOp::kLe;
    k += 2;
  } else if (k + 1 < body.size() && body[k] == '<' && body[k + 1] == '>') {
    op = CondOp::kNe;
    k += 2;
  } else if (body[k] == '>') {
    op = CondOp::kGt;
    k += 1;
  } else if (body[k] == '<') {
    op = CondOp::kLt;
    k += 1;
  } else if (body[k] == '=') {
    op = CondOp::kEq;
    k += 1;
  } else {
    return 0;
  }
  // Parse the remaining bytes, minus trailing blanks, as one number.
  if (k >= body.size()) {
    return -1;
  }
  std::string_view number = body.substr(k);
  while (!number.empty() && (number.back() == ' ' || number.back() == '\t')) {
    number.remove_suffix(1);
  }
  double v = 0.0;
  if (!parse_double_exact(number, &v)) {
    return -1;
  }
  *out_op = op;
  *out_value = v;
  return 1;
}

int parse_dbnum_directive(std::string_view body) noexcept {
  // Expected form: `dbnumN` where N is `1` to `4`.
  if (body.size() != 6 || !strings::case_insensitive_starts_with(body, "dbnum")) {
    return 0;
  }
  const char d = body[5];
  return d >= '1' && d <= '4' ? d - '0' : 0;
}

namespace {

// Parses hex digits, keeping the low 32 bits of a longer run; false for anything else.
bool parse_tag_hex(std::string_view text, std::uint32_t* out) noexcept {
  if (text.empty()) {
    return false;
  }
  std::uint32_t value = 0;
  for (const char c : text) {
    const int digit = strings::hex_digit_value(c);
    if (digit < 0) {
      return false;
    }
    value = (value << 4U) | static_cast<std::uint32_t>(digit);
  }
  *out = value;
  return true;
}

void set_tag_language(std::uint16_t lcid, FormatTag* tag) noexcept {
  // LCIDs below 0x400 name no language (locale_tokens.lcid_parse_variants).
  constexpr std::uint16_t kFirstLanguage = 0x0400;
  if (lcid >= kFirstLanguage) {
    tag->language_set = true;
    tag->language = tag_language_for_lcid(lcid, eval::current_eval_profile().host);
  }
}

}  // namespace

bool parse_format_tag(std::string_view spec, FormatTag* tag) noexcept {
  constexpr std::uint32_t kLanguageMask = 0xFFFF;
  constexpr std::uint32_t kSystemDate = 0xF800;
  constexpr std::uint32_t kSystemTime = 0xF400;
  constexpr std::string_view kSysDate = "x-sysdate";
  constexpr std::string_view kSysTime = "x-systime";
  constexpr std::string_view kPrivateUse = "-x-";
  constexpr std::string_view kGannen = "-x-gannen";
  if (spec.empty()) {
    return true;
  }
  // A language name that also reads as hex (`de`) is the name.
  std::uint32_t value = 0;
  const ExcelHost host = eval::current_eval_profile().host;
  if (tag_language_for_name(spec, host) == nullptr && parse_tag_hex(spec, &value)) {
    const std::uint32_t language = value & kLanguageMask;
    if (language == kSystemDate || language == kSystemTime) {
      tag->system = language == kSystemDate ? SystemFormat::kLongDate : SystemFormat::kTime;
      return true;
    }
    tag->numeral = static_cast<std::uint8_t>(value >> 24U);
    tag->calendar = static_cast<std::uint8_t>(value >> 16U);
    set_tag_language(static_cast<std::uint16_t>(language), tag);
    return true;
  }
  // A name is ASCII and starts with a subtag; a `,` needs a suffix (locale_tokens.lcid_parse_variants).
  std::string_view name = spec.substr(0, spec.find(','));
  if (name.empty() || name.front() == '-' || name.size() + 1U == spec.size()) {
    return false;
  }
  for (const char c : name) {
    if (static_cast<unsigned char>(c) >= 0x80U) {
      return false;
    }
  }
  if (strings::case_insensitive_eq(name, kSysDate) || strings::case_insensitive_eq(name, kSysTime)) {
    tag->system = strings::case_insensitive_eq(name, kSysDate) ? SystemFormat::kLongDate : SystemFormat::kTime;
    return true;
  }
  if (strings::case_insensitive_contains(name, kSysDate) || strings::case_insensitive_contains(name, kSysTime)) {
    return false;
  }
  std::uint32_t suffix = 0;
  if (name.size() < spec.size() && !parse_tag_hex(spec.substr(name.size() + 1U), &suffix)) {
    return true;
  }
  const bool gannen = strings::case_insensitive_contains(name, kGannen);
  // Private-use subtags (`-x-...`) do not change the language.
  for (std::size_t k = 0; k + kPrivateUse.size() <= name.size(); ++k) {
    if (strings::case_insensitive_starts_with(name.substr(k), kPrivateUse)) {
      name = name.substr(0, k);
      break;
    }
  }
  const TagLanguage* language = tag_language_for_name(name, host);
  if (language == nullptr) {
    return true;
  }
  // The suffix packs the numeral system above the calendar (`th-TH,107`).
  tag->language_set = true;
  tag->language = language;
  tag->gannen = gannen;
  tag->calendar = static_cast<std::uint8_t>(suffix);
  tag->numeral = static_cast<std::uint8_t>(suffix >> 8U);
  return true;
}

bool is_date_tok(Tok t) noexcept {
  switch (t) {
    case Tok::DateY2:
    case Tok::DateY4:
    case Tok::DateMOrMin:
    case Tok::DateMMM:
    case Tok::DateMMMM:
    case Tok::DateMMMMM:
    case Tok::DateD:
    case Tok::DateDD:
    case Tok::DateDDD:
    case Tok::DateDDDD:
    case Tok::DateH:
    case Tok::DateHH:
    case Tok::DateS:
    case Tok::DateSS:
    case Tok::DateElapsedH:
    case Tok::DateElapsedM:
    case Tok::DateElapsedS:
    case Tok::AmPm:
    case Tok::AP:
    case Tok::AmPmChinese:
    case Tok::EraG:
    case Tok::EraGG:
    case Tok::EraGGG:
    case Tok::EraE:
    case Tok::EraEE:
    case Tok::DateAaa:
    case Tok::DateAaaa:
    case Tok::DateB2:
    case Tok::DateB4:
    case Tok::DateBlank:
    case Tok::DateM:
    case Tok::DateMM:
    case Tok::DateMin:
    case Tok::DateMMMin:
      return true;
    default:
      return false;
  }
}

}  // namespace number_format_detail
}  // namespace text_format
}  // namespace formulon
