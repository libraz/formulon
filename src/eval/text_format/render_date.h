//
// Internal header -- do not include outside `src/eval/text_format/`.
//
// Date / time rendering for the Excel TEXT() engine. Covers the calendar
// tokens (`y`, `m`, `d`, weekday, ja-JP era), the clock tokens (`h`, `m`,
// `s`, elapsed brackets, fractional seconds), and the AM/PM / A/P
// indicators.

#ifndef FORMULON_EVAL_TEXT_FORMAT_RENDER_DATE_H_
#define FORMULON_EVAL_TEXT_FORMAT_RENDER_DATE_H_

#include <string>
#include <string_view>

#include "eval/text_format/number_format_types.h"
#include "utils/date_time.h"

namespace formulon {
namespace text_format {
namespace number_format_detail {

// Render the date/time section for the given serial. `date1904` selects the
// workbook date epoch for the serial->calendar conversion (1462-day shift);
// it is trailing + defaulted so pure-1900 callers need no change. Rounding
// that carries past the final representable calendar day returns overflow
// before appending any output. `builtin_time_meridiem` writes the locale's names for the built-in time ids.
FormatStatus render_date(const Section& section, std::string_view fmt, double serial, std::string& out,
                         bool date1904 = false, bool builtin_time_meridiem = false);

}  // namespace number_format_detail
}  // namespace text_format
}  // namespace formulon

#endif  // FORMULON_EVAL_TEXT_FORMAT_RENDER_DATE_H_
