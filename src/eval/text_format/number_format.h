//
// Excel TEXT() format-string engine.
//
// `apply_format(value, format, out)` renders `value` through `format`
// following the Excel 365 surface documented in
// https://support.microsoft.com/en-us/office/number-format-codes-5026bbd6-.
// The implemented subset is:
//
//   Number tokens:  `0`, `#`, `?`, `.`, `,`, `%`, `E+/E-/e+/e-`, sign,
//                   and proper/improper fractions such as `# ?/?`.
//   Date tokens:    `y`/`yy`/`yyyy`, `m`/`mm`/`mmm`/`mmmm`, `d`/`dd`/`ddd`/
//                   `dddd`, `h`/`hh`, `m`/`mm` (minute), `s`/`ss`, `.0*`
//                   fractional seconds, `AM/PM` / `A/P`, `[h]`/`[m]`/`[s]`
//                   elapsed brackets.
//   Literal:        `"..."`, `\x`, and the ja-JP `!x` escape, plus any
//                   character that does not match a token (so e.g. `円`, `-`,
//                   ` ` pass through).
//   Section split:  `;` (up to 4 sections: positive; negative; zero; text),
//                   and conditional selectors such as `[>100]`.
//   Digit styles:    `[DBNum1]`, `[DBNum2]`, `[DBNum3]`.
//   Discarded:      `[赤]` / `[Red]` / ... colour specifiers, currency
//                   locale prefixes like `[$-409]` (treated as inert).
//                   Colour names follow the code's `FormatDialect`: the
//                   active locale for a TEXT() argument, and canonical
//                   English names for a stored cell format.
//   Text-section:   `@` substitutes the original text input in the text
//                   section of the format.
//
// Deferred (documented as divergences via `tests/divergence.yaml` if they
// trip the oracle): wareki eras and locale/currency directives whose locale
// semantics require an Excel-compatible locale database.
//
// Rendering reads the active evaluation profile for locale-dependent
// tokens. Each evaluator or display entry point scopes that profile.

#ifndef FORMULON_EVAL_TEXT_FORMAT_NUMBER_FORMAT_H_
#define FORMULON_EVAL_TEXT_FORMAT_NUMBER_FORMAT_H_

#include <cstddef>
#include <string>
#include <string_view>
#include <vector>

#include "excel_locale.h"

namespace formulon {
namespace text_format {

/// Spelling of a format code. A TEXT() format argument is written in the UI
/// locale (`[赤]`, `G/標準`); a cell's stored code (styles.xml / XLSB) is the
/// locale-independent canonical form (`[Red]`, `[Color10]`, `General`).
/// Colour names are accepted only in the dialect's own spelling, exactly as
/// Excel rejects `=TEXT(5,"[Red]0")` on a ja-JP host.
/// Where a stored code shown in a cell comes from.
enum class CodeOrigin : int {
  /// A record of the book's own: a date section's `/` draws the locale's date separator.
  kRecord,
  /// A built-in id's own code in the locale, drawn as written.
  kBuiltin,
  /// Built-in time id 18 or 19: the only cell formats whose AM/PM draws the locale's names, not the letters.
  kBuiltinTime,
};

enum class FormatDialect : int {
  kLocalized = 0,
  kStored = 1,
};

/// Return codes for `apply_format`. The engine surfaces failures to the
/// caller rather than throwing; callers that only need Excel's TEXT()
/// semantics map every non-`kOk` value to `#VALUE!`.
enum class FormatStatus : int {
  kOk = 0,
  /// The format code is malformed (e.g. an unrecognised bracket).
  kValueError = 1,
  /// The code is valid but the value has no rendering in it: a date or time
  /// section given a serial outside the workbook's calendar range, a value no
  /// conditional arm accepts, or numeric scaling/normalization overflowed to
  /// a non-finite value.
  kOverflow = 2,
};

/// The most decimal places a TEXT() / FIXED() argument may ask for.
// @limit: excel
constexpr int kMaxFormatDecimalPlaces = 127;

/// Renders the numeric scalar `value` through `format`, appending the result
/// to `out`. An empty `format` yields an empty result.
///
/// The caller supplies a finite `value` (non-NaN, non-Inf); no coercion is
/// performed. The format string is interpreted as UTF-8 bytes; quoted literal
/// text and non-token bytes are copied verbatim.
/// `date1904` selects the workbook date epoch for date/time tokens (the
/// serial->calendar conversion shifts by 1462 days under the 1904 system).
/// Callers that render a value from a date1904 workbook (the TEXT builtin)
/// must pass the workbook flag; the pure-numeric callers leave it false.
/// `cap_decimals` applies TEXT()'s limit of 127 decimal places per section.
/// `origin` says where a stored `format` shown in a cell comes from.
FormatStatus apply_format(double value, std::string_view format, std::string& out, bool date1904 = false,
                          FormatDialect dialect = FormatDialect::kLocalized, bool cap_decimals = false,
                          CodeOrigin origin = CodeOrigin::kRecord);

/// Renders the text value `text` through the text section of `format`: the
/// fourth section, or a single section containing `@`, with `@` replaced by
/// `text`. A format without a text section shows `text` unchanged. An empty
/// `text` is still a text value and takes the text section.
FormatStatus apply_text_format(std::string_view text, std::string_view format, std::string& out,
                               FormatDialect dialect = FormatDialect::kLocalized);

/// True when the section of `format` that renders negative numbers (the
/// second section, or the only one) carries a colour qualifier spelled in
/// `dialect`.
bool negative_section_has_color(std::string_view format, FormatDialect dialect);

/// True when `format` is a text format: a single section holding `@` and no
/// numeric or date token. Entry into a cell showing one stores what is
/// entered as text.
bool is_text_format(std::string_view format, FormatDialect dialect);

/// True when the first section of `format` shows a calendar date: a year,
/// month, day, weekday or era token.
bool shows_calendar_date(std::string_view format, FormatDialect dialect);

/// True when the first section of `format` shows a date or a time: a calendar,
/// clock, elapsed-time or AM/PM token.
bool shows_date_or_time(std::string_view format, FormatDialect dialect);

/// True when the first section of `format` shows a time of day: an hour,
/// minute, second, fraction of a second, elapsed-time or AM/PM token.
bool shows_time_of_day(std::string_view format, FormatDialect dialect);

/// The CELL("format") code of `format`: `F2`, `,0-`, `C2`, `P1`, `S2` or `D1`-`D9`. A trailing `-` marks a coloured
/// negative section and `()` a positive one in parentheses. Empty for General and every format the codes do not name.
std::string cell_format_code(std::string_view format, FormatDialect dialect);

/// True when the section of `format` that renders positive numbers holds an opening parenthesis before its digits.
bool positive_section_has_parenthesis(std::string_view format, FormatDialect dialect);

/// True when Excel takes the stored-dialect `format` as a code typed in the
/// evaluation profile's locale. Excel refuses a section that mixes a date or
/// time token with a number token, an exponent missing a digit placeholder on
/// either side, `General` beside a digit, `@` beside either, a bare `.` ahead
/// of a section's first date or time token or in the text section, a date or
/// number token in the text section, an elapsed unit beside an AM/PM or A/P
/// marker, and a format letter that forms no token.
/// A bare glyph entry reads as ASCII is judged as that character: the
/// full-width forms of refused syntax and letters, accented and letterlike
/// forms of refused format letters and the Thai date letters. A bare
/// double-quote glyph is refused. A code no measured row decides is taken.
bool entry_accepts_format(std::string_view format);

/// The byte offsets of the commas a stored-dialect number section renders as
/// literal text, as the renderer classifies them: a comma that opens the
/// section or directly follows a quoted or escaped literal.
std::vector<std::size_t> literal_comma_offsets(std::string_view section);

/// `format` as entry reads its double-quote glyphs: each of “ ” „ ‟ 〝 〞 〟 ＂
/// opens a quote only the same glyph closes, its text kept as typed and the
/// quote written with `"`; a `"` in that text is held as `\"`. Under ja-JP and
/// zh-TW `”` reads as `"` and `＂` opens a quote `"` or `”` closes; under
/// zh-CN and ko-KR `＂` reads as `"`. A quote that never closes leaves
/// `format` as typed, its glyph bare.
std::string entry_quote_reading(std::string_view format, ExcelLocale locale);

/// A code entered under a profile, in its two views once its currency signs
/// are read.
struct EntryCurrencyReading {
  /// What the code reads back as: each currency sign a bare `$`.
  std::string entered;
  /// What the code renders and saves as: each currency sign the profile's
  /// currency symbol, quoted (`"¥"` under ja-JP).
  std::string effective;
};

/// `format` with its currency signs read as entry reads them: a bare `$` or
/// `＄`, or a quote holding exactly one of them, is the profile's currency.
/// A sign escaped, after `_` or `*`, in brackets or in longer quoted text is
/// kept as typed.
EntryCurrencyReading entry_currency_reading(std::string_view format, ExcelProfile profile);

}  // namespace text_format
}  // namespace formulon

#endif  // FORMULON_EVAL_TEXT_FORMAT_NUMBER_FORMAT_H_
