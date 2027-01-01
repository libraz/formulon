//
// Number-format codes Excel displays built-in format ids with in each UI
// locale. A file stores only the id, so these codes are for rendering and
// never for writing.

#ifndef FORMULON_NUM_FMT_LOCALE_H_
#define FORMULON_NUM_FMT_LOCALE_H_

#include <cstdint>
#include <optional>
#include <string>
#include <string_view>

#include "excel_profile.h"

namespace formulon {

/// Stored-dialect code Excel renders built-in `id` with under `profile`; empty
/// for an id that has no built-in code (rendered as General). The locale's separators, month names
/// and currency glyphs are applied by the renderer; this supplies the code's
/// shape.
std::string_view localized_builtin_num_fmt(std::uint16_t id, ExcelProfile profile) noexcept;

/// True when `id` is a built-in format with a code in at least one locale.
bool is_builtin_num_fmt_id(std::uint16_t id) noexcept;

/// The id whose code `profile` shows for built-in `id`: `id` itself, or the
/// Latin counterpart of an East Asian date id or Thai-digit id the locale
/// does not have.
std::uint16_t shown_builtin_num_fmt_id(std::uint16_t id, ExcelProfile profile) noexcept;

/// Code a chart cache stores for built-in `id` under `profile`, whatever
/// record the file carries for the id: the en-US code with literals escaped and
/// the locale's currency symbol quoted, East Asian date ids and th-TH's
/// Thai-digit ids in the locale's own spelling. Empty for an id without a code.
/// Measured on Mac; a `win-*` profile, `win-365-ja_JP` included, is an estimate
/// from the Mac measurement.
std::string cached_builtin_num_fmt(std::uint16_t id, ExcelProfile profile);

/// Lowest built-in id (above General) whose cache code under `profile` is
/// `code`; maps a cached format back to the id to render it by.
std::optional<std::uint16_t> builtin_num_fmt_id_for_cached_code(std::string_view code, ExcelProfile profile);

/// Built-in id a number format `code` typed into a cell under `profile` selects:
/// the lowest id whose code Excel's NumberFormat reads as `code` (the en-US code
/// for ids 0-22 and 37-49 in every locale), never the locale's rendering. A
/// `\` before `-`, `(`, `)`, `.` or a space reads as the bare character.
/// Measured on Mac; a `win-*` profile is an estimate from the Mac measurement.
std::optional<std::uint16_t> builtin_num_fmt_id_for_entry(std::string_view code, ExcelProfile profile);

/// The code Excel's NumberFormat reads for built-in id `id` under `profile` in a
/// book that declares no record for it: the en-US code for ids 0-22 and 37-49,
/// the locale's own for its ids, a lower id's code for an id that reads as it.
/// Empty for an id with no built-in code; the view is static and NUL-terminated.
/// A code it returns selects, on entry, an id whose reading it is. Measured on
/// Mac; `win-*` is an estimate.
std::string_view builtin_num_fmt_reading(std::uint16_t id, ExcelProfile profile) noexcept;

/// `code` with the `\` dropped before each character of `bare_after`, outside quoted text and brackets. With
/// `keep_exponent_sign`, a sign after a bare `E` or `e` keeps its `\`.
std::string drop_code_escapes(std::string_view code, std::string_view bare_after, bool keep_exponent_sign);

}  // namespace formulon

#endif  // FORMULON_NUM_FMT_LOCALE_H_
