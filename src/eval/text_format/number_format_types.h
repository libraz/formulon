//
// Internal header -- do not include outside `src/eval/text_format/`.
//
// Shared token / section type definitions and helper prototypes used by the
// `number_format_tokenizer.cpp` and `number_format_render.cpp` translation
// units. The public API lives in `number_format.h`; everything here is an
// implementation detail and may change without notice.

#ifndef FORMULON_EVAL_TEXT_FORMAT_NUMBER_FORMAT_TYPES_H_
#define FORMULON_EVAL_TEXT_FORMAT_NUMBER_FORMAT_TYPES_H_

#include <cstddef>
#include <cstdint>
#include <string>
#include <string_view>
#include <vector>

#include "eval/text_format/number_format.h"
#include "excel_locale.h"

namespace formulon {
namespace text_format {
namespace number_format_detail {

// UTF-8 spellings of the full-width characters a format string may keep.
inline constexpr std::string_view kFullwidthPercent = "\xEF\xBC\x85";
inline constexpr std::string_view kFullwidthSlash = "\xEF\xBC\x8F";
inline constexpr std::string_view kFullwidthColon = "\xEF\xBC\x9A";

// Keep the historic detail-namespace spelling available to number_format.cpp;
// the single definition lives beside FormatLetters in excel_locale.h.
using ::formulon::kInvariantFormatLetters;

// --- Token representation ----------------------------------------------

enum class Tok : std::uint8_t {
  DigitZero,      // `0`
  DigitOpt,       // `#`
  DigitPad,       // `?`
  Point,          // `.`
  Comma,          // `,`
  Percent,        // `%`
  SciPlus,        // `E+` or `e+`
  SciMinus,       // `E-` or `e-`
  At,             // `@`
  DateY2,         // `yy`
  DateY4,         // `yyyy`
  DateMOrMin,     // `m` or `mm` (month or minute; disambiguated in pass 2)
  DateMMM,        // `mmm` (month name short)
  DateMMMM,       // `mmmm` (month name long)
  DateMMMMM,      // `mmmmm` (month name first letter; run length >= 5)
  DateD,          // `d`
  DateDD,         // `dd`
  DateDDD,        // `ddd` (weekday short)
  DateDDDD,       // `dddd` (weekday long)
  DateH,          // `h`
  DateHH,         // `hh`
  DateS,          // `s`
  DateSS,         // `ss`
  DateElapsedH,   // `[h]` / `[hh]` etc.
  DateElapsedM,   // `[m]` / `[mm]`
  DateElapsedS,   // `[s]` / `[ss]`
  AmPm,           // `AM/PM` / `am/pm`
  AP,             // `A/P` / `a/p`
  AmPmChinese,    // `上午/下午`
  EraG,           // `g` -- single-letter Roman era abbrev (R/H/S/T/M).
  EraGG,          // `gg` -- single-kanji era abbrev (令/平/昭/大/明).
  EraGGG,         // `ggg` (or longer run) -- full kanji era name.
  EraE,           // `e` -- era year (1- or 2-digit, no leading zero).
  EraEE,          // `ee` (or longer run) -- era year zero-padded to 2 digits.
  DateAaa,        // `aaa` -- 1-char ja-JP weekday (月/火/水/木/金/土/日).
  DateAaaa,       // `aaaa` (or longer run) -- full ja-JP weekday (月曜日 etc.).
  DateB2,         // `b` / `bb` -- Buddhist-era year, 2 digits.
  DateB4,         // `bbb` (or longer run) -- Buddhist-era year.
  DateBlank,      // it-IT `x` -- a date code that renders nothing.
  FracSecDigits,  // `.0` / `.00` / ... when following a second token
  Literal,        // Arbitrary passthrough bytes (quoted / escaped / other)
  Space,          // `_X` underscore-skip: emits a single space placeholder.
  GeneralNumber,  // `General` keyword: renders value via format_double().
  DateM,          // After disambiguation: month.
  DateMM,         // After disambiguation: 2-digit month.
  DateMin,        // After disambiguation: minute.
  DateMMMin,      // After disambiguation: 2-digit minute.
};

/// True for the digit placeholders `0`, `#` and `?`.
inline bool is_digit_placeholder(Tok k) {
  return k == Tok::DigitZero || k == Tok::DigitOpt || k == Tok::DigitPad;
}

struct Token {
  Tok kind = Tok::Literal;
  // Length hint used for date tokens to carry the run length encoded in the
  // format (e.g. yyyy vs yy, hh vs h). Also reused by FracSecDigits to store
  // the fractional-digit count. Keep this wide enough for a user-supplied
  // fractional-second run; the renderer caps arithmetic precision separately.
  std::size_t width = 0;
  // Byte range inside the section text (Literal, Percent, SciPlus and
  // SciMinus). `lit_begin <= lit_end`; empty slices contribute no output.
  std::size_t lit_begin = 0;
  std::size_t lit_end = 0;
  // A literal copied from a quoted or escaped payload cannot introduce a
  // structural fraction slash. The tokenizer sets this on those payloads so
  // the classifier can distinguish `?/"/"?` from `?/?`.
  bool protected_literal = false;
  // True only for an unquoted, unescaped `/` byte. Fraction classification
  // uses this marker instead of treating every literal slash as structural.
  bool fraction_slash_candidate = false;
};

// What a `[$-...]` tag switches for its section (`NNCCLLLL`: numeral system,
// calendar, language; or a named tag such as `ja-JP` or `x-sysdate`).
enum class SystemFormat : std::uint8_t {
  kNone = 0,
  kLongDate,
  kTime,
};

struct FormatTag {
  // A `[$-...]` tag, whatever its spec: `b` / `bbbb` write the Gregorian year.
  bool present = false;
  // The tag names a language; `language` is null when its spellings are not modelled.
  bool language_set = false;
  const TagLanguage* language = nullptr;
  std::uint8_t calendar = 0;
  std::uint8_t numeral = 0;
  // `-x-gannen`: era year 1 is written 元 after an era name.
  bool gannen = false;
  SystemFormat system = SystemFormat::kNone;
};

// Conditional comparison operator extracted from a `[op N]` section prefix.
// Excel allows at most one such directive per section. When `kNone`, the
// section is unconditional and dispatches via the standard sign-class rules.
enum class CondOp : std::uint8_t {
  kNone = 0,
  kGt,  // `[>N]`
  kGe,  // `[>=N]`
  kLt,  // `[<N]`
  kLe,  // `[<=N]`
  kEq,  // `[=N]`
  kNe,  // `[<>N]`
};

struct Section {
  std::vector<Token> tokens;

  // Set by the tokenizer when a `[...]` bracket specifier is none of the
  // recognised forms: the elapsed-time markers (`[h]`, `[m]`, `[s]`), a
  // locale currency code (`[$...]`), a colour (`[赤]`, `[色12]`), a
  // `[DBNumN]` directive, or a conditional predicate. Excel rejects TEXT
  // with an unrecognised bracket — including a colour spelled in another
  // dialect, such as `[Red]` in a TEXT() argument — so `apply_format`
  // surfaces `#VALUE!` whenever this flag is set on any section it would
  // have rendered.
  bool has_invalid_bracket = false;

  // Set when a date or time token, AM/PM included, shares the section with a digit placeholder. TEXT() and cell
  // display reject such a section; a code typed into a cell is judged by its own grammar.
  bool mixes_date_and_digits = false;
  // Set when an `*X` fill uses a wide character. TEXT() rejects such a format where the locale refuses it
  // (`LocaleFacts::wide_fill_refuses_text`); cell display ignores it.
  bool has_wide_fill = false;

  // Set when the section carries a colour qualifier in the parse dialect.
  bool has_color = false;
  // Set for a stored code: in a date section `.` draws itself and a record's `/` the locale date separator.
  bool stored_separators = false;

  // Digit style of a `[DBNumN]` directive, th-TH's `t` or a numeral-system
  // tag; null for ASCII digits.
  const DbnumStyle* digit_style = nullptr;
  // The style comes from a numeral-system tag, which keeps General's scientific form.
  bool digit_style_from_tag = false;

  // The section's `[$-...]` tag; a second one in a section is invalid.
  FormatTag tag;

  // Conditional-section directive (`[>1000]`, `[<=0]`, etc.). When `cond_op`
  // is non-`kNone`, `apply_format` consults the predicate `value <op> cond_value`
  // to decide whether this section matches. At most one predicate per section.
  CondOp cond_op = CondOp::kNone;
  double cond_value = 0.0;

  // Precomputed summary for numeric classification. Populated by `classify`.
  bool is_date = false;
  bool is_text = false;
  // Set if the section contains at least one `General` keyword token. The
  // renderer emits `format_double(abs(value))` for such tokens; no digit
  // accounting is performed (General is self-contained).
  bool has_general = false;
  int integer_zero_digits = 0;
  int integer_opt_digits = 0;
  int integer_pad_digits = 0;
  int fraction_zero_digits = 0;
  int fraction_opt_digits = 0;
  int fraction_pad_digits = 0;
  bool has_percent = false;
  // Count of `,` tokens that follow the section's last digit placeholder,
  // whether that placeholder is in the integer or in the fractional part;
  // each divides the scaled value by 1000.
  int trailing_comma_scale = 0;
  // Whether any `,` appears between two digit tokens in the integer part
  // (enables thousands separators).
  bool thousands_separator = false;
  // Scientific exponent sign handling, if present.
  bool has_scientific = false;
  // Number of fractional-second digits (after `[s]/s/ss` + `.0...`).
  int frac_sec_digits = 0;

  // --- Fraction format (`# ?/?`, `# ??/??`, etc.) ----------------------
  // When `is_fraction` is true the section renders `value` as an
  // (optional integer + ) numerator / denominator triple computed by a
  // bounded continued-fraction search. The token-stream-walk path is
  // bypassed; literals before the integer group, between integer and
  // numerator, and after the denominator are still emitted from `tokens`.
  bool is_fraction = false;
  // Placeholder widths control padding. Only the denominator width sets
  // the rational-approximation cap (10^N - 1, bounded to seven digits).
  int fraction_int_max_digits = 0;
  int fraction_den_max_digits = 0;
  // Inclusive token-index bounds for each digit-placeholder run. When
  // `fraction_int_max_digits == 0` the integer group is absent and
  // `fraction_int_begin == fraction_int_end`.
  int fraction_int_begin = 0;
  int fraction_int_end = 0;
  int fraction_num_begin = 0;
  int fraction_num_end = 0;
  int fraction_den_begin = 0;
  int fraction_den_end = 0;
  // Index of the `/` literal token between numerator and denominator.
  int fraction_slash_index = -1;
  // A raw denominator containing a non-zero digit is a checked fixed integer
  // denominator (`# ?/8`, `# ?/08`, `# ?/16`). An all-zero run and placeholder
  // denominators remain bounded variable searches; quoted/escaped fixed
  // denominators are invalid formats.
  bool fraction_fixed_denominator = false;
  std::uint64_t fraction_fixed_denominator_value = 1;
};

// --- Tokenizer entry points (implemented in number_format_tokenizer.cpp) ---

// Splits `fmt` into up to 4 sections on unquoted `;`. Each section is
// returned as a string_view over `fmt`. Quoted (`"..."`) and escaped (`\x`
// / `!x`) characters are skipped so that `;` inside a literal does not
// split.
std::vector<std::string_view> split_sections(std::string_view fmt);

// Tokenizes one section of an invariant-syntax code (see `localize_format`),
// reading date letters through `letters`. Writes the token list into
// `out.tokens` and surfaces invalid bracket qualifiers (unknown colour names,
// malformed conditional tests, etc.) through `out.has_invalid_bracket`.
// `format_tag` is the first section's tag when tokenizing a later section.
void tokenize_section(std::string_view fmt, Section& out, const FormatLetters& letters,
                      const FormatTag* format_tag = nullptr);

// Populate the numeric/date summary on `section`. Also detect fractional
// seconds `.0...` that immediately follow a second token (used to format
// sub-second precision). `fmt` is the original format byte-source from
// which `tokenize_section` recorded literal-token spans; the fraction
// detector inspects single-byte literals (`/` and ` `) to recognise
// fraction formats like `# ?/?`.
void classify(Section& section, std::string_view fmt) noexcept;

// --- Renderer entry points -------------------------------------------
//
// Each renderer family owns its own header so apply_format() can include
// only the variants it actually needs:
//   * `render_numeric.h`  -> standard numeric / `General` (delegates to
//                            fractions via `render_fraction.h`).
//   * `render_date.h`     -> date / time tokens.
//   * `render_fraction.h` -> `# ?/?` style fractions.
//   * The text-section walker `render_text_section` lives in
//     `number_format_render.cpp` and is declared just below.

// Render the text section by walking the raw format bytes. `original` is
// substituted for every unquoted `@` token. A separator draws the locale's
// own unless `stored_separators`. Body lives in
// `number_format_render.cpp`.
void render_text_section(std::string_view fmt, std::string_view original, bool stored_separators, std::string& out);

// Whether the `General` keyword, in any case, stands at `fmt[i]`: a longer word such as `Generally` is no keyword.
inline constexpr std::size_t kGeneralKeywordLength = 7U;
bool general_keyword_at(std::string_view fmt, std::size_t i) noexcept;

}  // namespace number_format_detail
}  // namespace text_format
}  // namespace formulon

#endif  // FORMULON_EVAL_TEXT_FORMAT_NUMBER_FORMAT_TYPES_H_
