#pragma once

#include <cstddef>
#include <string>
#include <vector>

namespace formulon::io::xlsb {

/// The error a fixed-width field read gives when the record ends inside a field `width` bytes wide.
inline const char* FieldReadMessage(std::size_t width) {
  return width == 1U   ? "xlsb u8 read out of range"
         : width == 2U ? "xlsb u16 read out of range"
         : width == 4U ? "xlsb u32 read out of range"
                       : "xlsb double read out of range";
}

/// The field-read error a record of fields `widths` cut to `size` bytes gives; empty when the cut keeps every field.
inline std::string CutFieldMessage(const std::vector<std::size_t>& widths, std::size_t size) {
  std::size_t end = 0;
  for (const std::size_t width : widths) {
    end += width;
    if (size < end) {
      return FieldReadMessage(width);
    }
  }
  return "";
}

}  // namespace formulon::io::xlsb
