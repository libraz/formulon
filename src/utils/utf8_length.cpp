//
// Implementation of `utf16_units_in`. See `utf8_length.h` for the contract.

#include "utils/utf8_length.h"

#include <cstddef>
#include <cstdint>
#include <string_view>

#include "utils/text_ops.h"

namespace formulon {

std::uint32_t utf16_units_in(std::string_view s) noexcept {
  std::uint32_t units = 0;
  std::size_t i = 0;
  while (i < s.size()) {
    std::size_t step = 0;
    const std::uint32_t cp = decode_utf8_step(s, i, &step);
    // Surrogate-pair codepoints (>0xFFFF) take two UTF-16 units; everything
    // else (including the U+FFFD replacement emitted on malformed input
    // since it's <= 0xFFFF) takes a single unit. This matches the prior
    // line-by-line implementation byte-for-byte.
    units += utf16_width(cp);
    i += step;
  }
  return units;
}

}  // namespace formulon
