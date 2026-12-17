//
// Japanese era classification. Anchors come from the Mac Excel 365 ja-JP
// oracle; see header for the boundary table.

#include "utils/japanese_era.h"

namespace formulon {
namespace japanese_era {

const EraInfo& classify_era(int year, unsigned month, unsigned day) noexcept {
  // The first era whose start is not after (year, month, day), compared
  // lexicographically.
  for (const EraInfo& era : kEras) {
    const bool before_start = year != era.start_year     ? year < era.start_year
                              : month != era.start_month ? month < era.start_month
                                                         : day < era.start_day;
    if (!before_start) {
      return era;
    }
  }
  // Pre-Meiji: still classified as Meiji (anchor 1868). Mac Excel does
  // not validate, so an Edo-period serial would emit a non-positive era
  // year; this mirrors the parser's lenient behaviour in
  // `date_text_parse.cpp`.
  return kEras.back();
}

}  // namespace japanese_era
}  // namespace formulon
