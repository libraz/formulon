//
// Japanese era (和暦) classification helpers shared by:
//
//   * `eval/text_format/number_format_render.cpp` — TEXT() format codes
//     `g` / `gg` / `ggg` and the era-year computation embedded in those
//     pipelines.
//   * `pivot/field_grouping.cpp` — era-year group items of a date field
//     grouped with `CalendarSystem::Japanese`.
//
// The boundary anchors are the Mac Excel 365 ja-JP oracle values; do not
// adjust without re-verifying against the oracle. The text parser reads the
// same table (`kEras`) for its era names, letters and anchors.

#ifndef FORMULON_UTILS_JAPANESE_ERA_H_
#define FORMULON_UTILS_JAPANESE_ERA_H_

#include <array>

namespace formulon {
namespace japanese_era {

/// Per-era metadata. `roman` / `kanji1` / `kanji2` are byte literals owned
/// by the implementation (static storage); callers may take and copy
/// pointers freely. The string contents:
///
/// * `roman`: 1-byte ASCII abbreviation used by the format code `g`
///   (`R` / `H` / `S` / `T` / `M`).
/// * `kanji1`: 3-byte UTF-8 single-kanji abbreviation used by `gg`
///   (`令` / `平` / `昭` / `大` / `明`).
/// * `kanji2`: 6-byte UTF-8 full era name used by `ggg`
///   (`令和` / `平成` / `昭和` / `大正` / `明治`).
struct EraInfo {
  int start_year;
  unsigned start_month;
  unsigned start_day;
  int year_anchor;  ///< Gregorian year corresponding to era year 1.
  const char* roman;
  const char* kanji1;
  const char* kanji2;
};

/// All eras, newest first; the last entry (Meiji) is the classification
/// fallback. `kanji1` / `kanji2` are the UTF-8 single-kanji and full-name forms.
inline constexpr std::array<EraInfo, 5> kEras = {{
    {2019, 5u, 1u, 2019, "R", "\xE4\xBB\xA4", "\xE4\xBB\xA4\xE5\x92\x8C"},
    {1989, 1u, 8u, 1989, "H", "\xE5\xB9\xB3", "\xE5\xB9\xB3\xE6\x88\x90"},
    {1926, 12u, 25u, 1926, "S", "\xE6\x98\xAD", "\xE6\x98\xAD\xE5\x92\x8C"},
    {1912, 7u, 30u, 1912, "T", "\xE5\xA4\xA7", "\xE5\xA4\xA7\xE6\xAD\xA3"},
    {1868, 1u, 25u, 1868, "M", "\xE6\x98\x8E", "\xE6\x98\x8E\xE6\xB2\xBB"},
}};

/// Returns the era spanning the given Gregorian (year, month, day).
///
/// Boundaries (Mac Excel 365 ja-JP):
///
///   * 1868-01-25 .. 1912-07-29 -> Meiji
///   * 1912-07-30 .. 1926-12-24 -> Taisho
///   * 1926-12-25 .. 1989-01-07 -> Showa
///   * 1989-01-08 .. 2019-04-30 -> Heisei
///   * 2019-05-01 onward         -> Reiwa
///
/// Pre-Meiji dates fall through to Meiji's anchor; the era-year math then
/// produces a non-positive result, mirroring how Mac Excel renders such
/// inputs (no validation).
const EraInfo& classify_era(int year, unsigned month, unsigned day) noexcept;

}  // namespace japanese_era
}  // namespace formulon

#endif  // FORMULON_UTILS_JAPANESE_ERA_H_
