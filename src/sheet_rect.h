//
// A 0-based inclusive cell rectangle on one sheet of the workbook.

#ifndef FORMULON_SHEET_RECT_H_
#define FORMULON_SHEET_RECT_H_

#include <cstddef>
#include <cstdint>

namespace formulon {

/// A rectangle of cells on one sheet (0-based, inclusive).
struct SheetRect {
  std::size_t sheet = 0;
  std::uint32_t top = 0;
  std::uint32_t left = 0;
  std::uint32_t bottom = 0;
  std::uint32_t right = 0;
};

/// Number of cells in `r`; 0 when the rectangle is empty (top > bottom or left > right).
inline std::uint64_t cell_count(const SheetRect& r) {
  if (r.top > r.bottom || r.left > r.right) {
    return 0;
  }
  return (static_cast<std::uint64_t>(r.bottom) - r.top + 1U) * (static_cast<std::uint64_t>(r.right) - r.left + 1U);
}

}  // namespace formulon

#endif  // FORMULON_SHEET_RECT_H_
