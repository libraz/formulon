//
// BrtColor encoding shared by the styles and conditional-formatting
// writers: [flags (fValidRGB bit 0, XColorType bits 1..7), index,
// tint:i16, r, g, b, a].

#ifndef FORMULON_IO_XLSB_BRT_COLOR_H_
#define FORMULON_IO_XLSB_BRT_COLOR_H_

#include <algorithm>
#include <array>
#include <cmath>
#include <cstdint>

#include "styles.h"

namespace formulon {
namespace io {
namespace xlsb {

/// `XColorType` values.
inline constexpr std::uint8_t kBrtColorTypeAuto = 0;
inline constexpr std::uint8_t kBrtColorTypeIndexed = 1;
inline constexpr std::uint8_t kBrtColorTypeRgb = 2;
inline constexpr std::uint8_t kBrtColorTypeTheme = 3;
/// The system palette slot Excel writes beside an automatic colour.
inline constexpr std::uint8_t kBrtColorAutoIndex = 0x40U;
/// The system-background slot Excel pairs with `kBrtColorAutoIndex` in a
/// fill that specifies neither colour.
inline constexpr std::uint8_t kBrtColorBackgroundIndex = 0x41U;
/// The index byte Excel writes beside a literal RGB colour.
inline constexpr std::uint8_t kBrtColorRgbIndex = 0xFFU;
/// Scales a tint to its stored i16 fraction, truncated toward zero as Excel
/// stores it; NaN stores no tint.
inline std::int16_t encode_brt_tint(double tint) {
  if (std::isnan(tint)) {
    return 0;
  }
  return static_cast<std::int16_t>(std::clamp(std::trunc(tint * kTintScale), -kTintScale, kTintScale));
}

/// The tint a stored i16 fraction stands for.
inline double decode_brt_tint(std::uint16_t raw) {
  return static_cast<double>(static_cast<std::int16_t>(raw)) / kTintScale;
}

/// Decodes the indexed (1), literal-RGB (2) and theme (3) `XColorType`
/// selectors of a BrtColor, with the stored tint `tint_raw`, into `spec`;
/// `argb` is the literal RGBA word. Returns false, leaving `spec` untouched,
/// for the automatic selector and for any undefined one, which readers spell
/// differently.
inline bool decode_brt_color_selector(std::uint8_t type, std::uint8_t index, std::uint16_t tint_raw, std::uint32_t argb,
                                      ColorSpec& spec) {
  switch (type) {
    case kBrtColorTypeIndexed:
      spec.kind = ColorSpec::Kind::kIndexed;
      spec.indexed = index;
      break;
    case kBrtColorTypeRgb:
      spec.kind = ColorSpec::Kind::kRgb;
      spec.rgb = argb;
      break;
    case kBrtColorTypeTheme:
      spec.kind = ColorSpec::Kind::kTheme;
      spec.theme = index;
      break;
    default:
      return false;
  }
  spec.tint = decode_brt_tint(tint_raw);
  return true;
}

/// Encodes `spec`, keeping a theme / indexed / auto selector and the tint of
/// any of them; the RGBA bytes are `argb`, literal for an RGB selector and a
/// fallback otherwise.
/// Bit 7 of the flags byte stays clear: the reserved type 0x41 it would
/// produce makes Excel reject the whole part.
inline std::array<std::uint8_t, 8> encode_brt_color(std::uint32_t argb, const ColorSpec& spec) {
  std::uint8_t type = kBrtColorTypeRgb;
  std::uint8_t index = kBrtColorRgbIndex;
  const std::int16_t tint = spec.kind == ColorSpec::Kind::kNone ? 0 : encode_brt_tint(spec.tint);
  switch (spec.kind) {
    case ColorSpec::Kind::kTheme:
      type = kBrtColorTypeTheme;
      index = static_cast<std::uint8_t>(std::min<std::uint32_t>(spec.theme, 0xFFU));
      break;
    case ColorSpec::Kind::kIndexed:
      type = kBrtColorTypeIndexed;
      index = static_cast<std::uint8_t>(std::min<std::uint32_t>(spec.indexed, 0xFFU));
      break;
    case ColorSpec::Kind::kAuto:
      type = kBrtColorTypeAuto;
      index = kBrtColorAutoIndex;
      break;
    case ColorSpec::Kind::kNone:
    case ColorSpec::Kind::kRgb:
      break;
  }
  const auto raw = static_cast<std::uint16_t>(tint);
  return {static_cast<std::uint8_t>((static_cast<unsigned>(type) << 1U) | 0x01U),
          index,
          static_cast<std::uint8_t>(raw & 0xFFU),
          static_cast<std::uint8_t>(raw >> 8U),
          static_cast<std::uint8_t>((argb >> 16U) & 0xFFU),
          static_cast<std::uint8_t>((argb >> 8U) & 0xFFU),
          static_cast<std::uint8_t>(argb & 0xFFU),
          static_cast<std::uint8_t>((argb >> 24U) & 0xFFU)};
}

}  // namespace xlsb
}  // namespace io
}  // namespace formulon

#endif  // FORMULON_IO_XLSB_BRT_COLOR_H_
