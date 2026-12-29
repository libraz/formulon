#include "io/xlsb/rgce_walk.h"

#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>

#include "io/xlsb/record.h"

namespace formulon::io::xlsb {
namespace detail {

/// Payload bytes of the token at `p`, or nothing for one this walk does
/// not step over (array constants, mem areas, reserved Ptgs).
std::optional<std::size_t> TokenSize(const std::uint8_t* p, std::size_t left) {
  const std::uint8_t tag = p[0];
  if (tag >= 0x80U) {
    return std::nullopt;
  }
  if (tag < 0x20U) {
    if (tag >= 0x03U && tag <= 0x16U) {
      return 0U;
    }
    switch (tag) {
      case 0x17U:
        return left >= 3U ? std::optional<std::size_t>(2U + 2U * load_u16(p + 1)) : std::nullopt;
      case 0x19U:
        if (left < 4U) {
          return std::nullopt;
        }
        return (p[1] & 0x04U) != 0U ? 3U + 2U * (load_u16(p + 2) + 1U) : 3U;
      case 0x1CU:
      case 0x1DU:
        return 1U;
      case 0x1EU:
        return 2U;
      case 0x1FU:
        return 8U;
      default:
        return std::nullopt;
    }
  }
  switch (tag & 0x1FU) {
    case 0x01U:
    case 0x09U:
      return 2U;
    case 0x02U:
      return 3U;
    case 0x03U:
      return 4U;
    case 0x04U:
    case 0x0AU:
    case 0x0CU:
    case 0x19U:
      return 6U;
    case 0x05U:
    case 0x0BU:
    case 0x0DU:
      return 12U;
    case 0x1AU:
    case 0x1CU:
      return 8U;
    case 0x1BU:
    case 0x1DU:
      return 14U;
    default:
      return std::nullopt;
  }
}

bool RgceCursor::Load() {
  const std::optional<std::size_t> token = TokenSize(rgce + i, cce - i);
  if (!token || *token > cce - i - 1U) {
    return false;
  }
  size = *token;
  return true;
}

}  // namespace detail

using detail::RgceCursor;

std::optional<std::uint32_t> frt_formula_size_field(const std::uint8_t* rgce, std::size_t cce) {
  std::size_t relative = 0;
  for (RgceCursor cur{rgce, cce}; !cur.Done(); cur.Advance()) {
    if (!cur.Load()) {
      return std::nullopt;
    }
    const std::uint8_t kind = cur.Kind();
    relative += cur.Op() >= 0x20U && (kind == 0x0CU || kind == 0x0DU) ? 1U : 0U;
  }
  return static_cast<std::uint32_t>(cce + 2U * relative);
}

std::optional<std::uint32_t> legacy_cf_formula_size_field(const std::uint8_t* rgce, std::size_t cce) {
  std::size_t extra = 0;
  for (RgceCursor cur{rgce, cce}; !cur.Done(); cur.Advance()) {
    if (!cur.Load()) {
      return std::nullopt;
    }
    const std::uint8_t kind = cur.Kind();
    if (cur.Op() >= 0x20U) {
      extra += kind == 0x04U || kind == 0x05U || kind == 0x0CU || kind == 0x0DU ? 2U
               : kind == 0x03U || kind == 0x19U                                 ? 4U
                                                                                : 0U;
    }
  }
  return static_cast<std::uint32_t>(cce + extra);
}

std::optional<std::string> rgce_operand_classes(const std::uint8_t* rgce, std::size_t cce) {
  std::string out;
  for (RgceCursor cur{rgce, cce}; !cur.Done(); cur.Advance()) {
    if (!cur.Load()) {
      return std::nullopt;
    }
    if (cur.Op() >= 0x20U) {
      out.push_back(static_cast<char>(cur.Op() & 0x60U));
    }
  }
  return out;
}

}  // namespace formulon::io::xlsb
