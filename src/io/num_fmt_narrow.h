//
// Characters Excel replaces in a number-format code. Excel reads a bare literal
// it narrows as its ASCII or half-width counterpart, the same way when the code
// is entered and when a file is opened, and per UI locale: the full-width digits
// and punctuation in the East Asian locales, the ideographic comma and full stop
// in ja-JP. Entry under ja-JP also reads `￥` as `\`. Quoted text, bracketed
// tokens and the character after `\`, `_` or `*` are kept.

#ifndef FORMULON_IO_NUM_FMT_NARROW_H_
#define FORMULON_IO_NUM_FMT_NARROW_H_

#include <string>
#include <string_view>

#include "excel_profile.h"

namespace formulon::io {

/// When Excel reads the code: as entered, or from a file it opens.
enum class NumFmtReading : unsigned char { kEntry, kLoad };

/// `code` with each bare literal `locale` narrows replaced by what Excel reads
/// it as; on load a date or time section is kept.
std::string narrow_num_fmt_literals(std::string_view code, ExcelLocale locale, NumFmtReading reading);

}  // namespace formulon::io

#endif  // FORMULON_IO_NUM_FMT_NARROW_H_
