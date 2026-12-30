// Perpendicular extent of a band-limited structural edit, and the direction rows rotate inside one.

#ifndef FORMULON_UTILS_BAND_H_
#define FORMULON_UTILS_BAND_H_

#include <cstdint>

namespace formulon {

/// Closed interval of rows (for a vertical shift) or columns (for a horizontal
/// one) that an Insert Cells / Delete Cells edit is confined to.
struct Band {
  std::uint32_t first;
  std::uint32_t last;
};

/// Which end row of a window of rows rotating inside a band moves to the other end; every other window row steps
/// one row towards the end it leaves.
enum class RowRotation : std::uint8_t {
  kLastToFirst,  ///< The last row moves up to the first; the rows above it move down one.
  kFirstToLast,  ///< The first row moves down to the last; the rows below it move up one.
};

}  // namespace formulon

#endif  // FORMULON_UTILS_BAND_H_
