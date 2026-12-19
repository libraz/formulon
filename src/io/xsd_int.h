//
// The integer lexicons of the sheet reader: the XSD `unsignedInt` lexer
// (`utils/xsd_int.h`) under `io::`, and the `outlineLevel` cast.
//
// The DOM sheet reader, the streaming SAX sheet reader and the cell parser
// all read through these. The OOXML reader picks between the DOM and the SAX
// path purely by sheet size (`kSaxThresholdBytes`), so sharing the lexers is
// what keeps that dispatch an implementation detail.

#ifndef FORMULON_IO_XSD_INT_H_
#define FORMULON_IO_XSD_INT_H_

#include <cstddef>
#include <cstdint>
#include <string_view>

#include "utils/xsd_int.h"

namespace formulon {
namespace io {

using formulon::parse_xsd_nonneg_int;

/// Saturating cast from a possibly-signed string to `std::uint8_t`: optional
/// leading whitespace and sign, then digits. Used for `outlineLevel`; OOXML
/// caps the value at 7 but we accept up to 255 defensively and clamp
/// negatives and garbage to 0.
inline std::uint8_t parse_outline_level(std::string_view text) noexcept {
  std::size_t i = 0;
  while (i < text.size() && (text[i] == ' ' || (text[i] >= '\t' && text[i] <= '\r'))) {
    ++i;
  }
  bool negative = false;
  if (i < text.size() && (text[i] == '+' || text[i] == '-')) {
    negative = text[i] == '-';
    ++i;
  }
  std::uint32_t n = 0;
  for (; i < text.size() && text[i] >= '0' && text[i] <= '9'; ++i) {
    if (n < 255U) {
      n = (n * 10U) + static_cast<std::uint32_t>(text[i] - '0');
    }
  }
  if (negative || n == 0U) {
    return 0U;
  }
  return n >= 255U ? 255U : static_cast<std::uint8_t>(n);
}

/// C string form of `parse_outline_level(std::string_view)`; null reads as 0.
inline std::uint8_t parse_outline_level(const char* text) noexcept {
  return text == nullptr ? 0U : parse_outline_level(std::string_view(text));
}

}  // namespace io
}  // namespace formulon

#endif  // FORMULON_IO_XSD_INT_H_
