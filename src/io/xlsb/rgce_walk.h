//
// Stepping over the tokens of an `.xlsb` rgce: the token sizes, a cursor
// over them, and the size fields and operand classes the CF and DV records
// keep beside a formula. A token the walk cannot step over (array constants,
// mem areas, reserved Ptgs) ends it with nothing.

#ifndef FORMULON_IO_XLSB_RGCE_WALK_H_
#define FORMULON_IO_XLSB_RGCE_WALK_H_

#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>

namespace formulon::io::xlsb {

/// The cbFmla Excel stores beside a BrtBeginCFRule14 formula: `cce` plus 2
/// per PtgRefN / PtgAreaN (3-D and absolute tokens add nothing). Nothing
/// when `rgce` holds a token this walk cannot step over.
std::optional<std::uint32_t> frt_formula_size_field(const std::uint8_t* rgce, std::size_t cce);

/// The cbFmla Excel stores beside a legacy BrtBeginCFRule / BrtCFVO formula: `cce` plus 2 per PtgRef / PtgArea /
/// PtgRefN / PtgAreaN, absolute or relative, plus 4 per PtgName or PtgNameX. Nothing when `rgce` holds a token this
/// walk cannot step over.
std::optional<std::uint32_t> legacy_cf_formula_size_field(const std::uint8_t* rgce, std::size_t cce);

/// The operand class of each class-bearing token of `rgce` (0x20, 0x40 or 0x60), one byte each in token order.
/// Nothing when `rgce` holds a token this walk cannot step over.
std::optional<std::string> rgce_operand_classes(const std::uint8_t* rgce, std::size_t cce);

namespace detail {

/// Payload bytes of the token at `p`, or nothing for one this walk does
/// not step over (array constants, mem areas, reserved Ptgs).
std::optional<std::size_t> TokenSize(const std::uint8_t* p, std::size_t left);

/// Steps over the tokens of an rgce: `Load` sizes the token at `i`, `Advance` moves past it.
struct RgceCursor {
  const std::uint8_t* rgce;
  std::size_t cce;
  std::size_t i = 0;
  std::size_t size = 0;

  bool Done() const { return i >= cce; }
  std::uint8_t Op() const { return rgce[i]; }
  std::uint8_t Kind() const { return rgce[i] & 0x1FU; }
  void Advance() { i += 1U + size; }
  /// False when the token at `i` cannot be stepped over.
  bool Load();
};

}  // namespace detail
}  // namespace formulon::io::xlsb

#endif  // FORMULON_IO_XLSB_RGCE_WALK_H_
