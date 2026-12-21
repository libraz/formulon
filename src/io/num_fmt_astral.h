//
// Astral characters in a number-format code. Excel saves an escaped astral as
// a backslash before each UTF-16 unit (.xlsb `\<hi>\<lo>`, .xlsx
// `\_xhhhh_\_xhhhh_`); the model holds one backslash and the character, so a
// code compares, folds and renders as one character. A lone surrogate is held
// in its 3-byte UTF-8 form, as the readers yield it.

#ifndef FORMULON_IO_NUM_FMT_ASTRAL_H_
#define FORMULON_IO_NUM_FMT_ASTRAL_H_

#include <string>
#include <string_view>

namespace formulon::io {

/// The .xlsx `formatCode` text with each surrogate escape `_xD800_`..`_xDFFF_`
/// decoded to its 3-byte form; every other `_xHHHH_`, and the `_x005F_` that
/// escapes the next one, is kept as written.
std::string decode_format_code_surrogates(std::string_view text);

/// `code` with each backslash, high surrogate, backslash, low surrogate joined
/// into a backslash and the character. A lone unit, or a pair without the
/// backslash between, is left as read.
std::string join_escaped_astrals(std::string_view code);

/// The inverse of `join_escaped_astrals`: each backslash and astral character
/// becomes a backslash before each of its two units.
std::string split_escaped_astrals(std::string_view code);

/// The .xlsx `formatCode` text of `code`: escaped astrals split, and each lone
/// surrogate written as `_xhhhh_`.
std::string xlsx_format_code_text(std::string_view code);

}  // namespace formulon::io

#endif  // FORMULON_IO_NUM_FMT_ASTRAL_H_
