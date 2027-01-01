
#include "io/xlsb/styles_writer.h"

#include <algorithm>
#include <array>
#include <cmath>
#include <cstddef>
#include <cstdint>
#include <limits>
#include <optional>
#include <string>
#include <string_view>
#include <tuple>
#include <utility>
#include <vector>

#include "cell_style_save_plan.h"
#include "io/color_spec_xml.h"
#include "io/dxf_save_plan.h"
#include "io/num_fmt_astral.h"
#include "io/num_fmt_save_plan.h"
#include "io/xlsb/brt_color.h"
#include "io/xlsb/dxf_props.h"
#include "io/xlsb/dxf_record_slots.h"
#include "io/xlsb/frt_records.h"
#include "io/xlsb/guid_text.h"
#include "io/xlsb/record.h"
#include "io/xlsb/record_ids.h"
#include "io/xlsb/record_writer.h"
#include "io/xlsb/xf_flags.h"
#include "io/xml_utils.h"
#include "pugixml.hpp"
#include "sheet_layout.h"
#include "utils/index_sort.h"
#include "utils/status_macros.h"
#include "utils/strings.h"
#include "utils/xsd_bool.h"

namespace formulon {
namespace io {
namespace xlsb {
namespace {

// The structural record ids live in the XLSB record-name table.  Keeping them
// here, rather than pretending every style-only record is understood by the
// sheet reader, avoids widening its public record enum unnecessarily.
constexpr std::uint16_t kBrtBeginStyleSheet = 278;
constexpr std::uint16_t kBrtEndStyleSheet = 279;
constexpr std::uint16_t kBrtBeginFills = 603;
constexpr std::uint16_t kBrtEndFills = 604;
constexpr std::uint16_t kBrtBeginFonts = 611;
constexpr std::uint16_t kBrtEndFonts = 612;
constexpr std::uint16_t kBrtBeginBorders = 613;
constexpr std::uint16_t kBrtEndBorders = 614;
constexpr std::uint16_t kBrtBeginFmts = 615;
constexpr std::uint16_t kBrtEndFmts = 616;
constexpr std::uint16_t kBrtBeginStyles = 619;
constexpr std::uint16_t kBrtEndStyles = 620;

// @limit: excel
constexpr double kMinFontTwips = 20.0;
// @limit: excel
constexpr double kMaxFontTwips = 8191.0;

std::uint16_t FontHeightTwips(double points) {
  const double twips = std::round(points * kTwipsPerPoint);
  if (!std::isfinite(twips)) {
    return 220U;
  }
  return static_cast<std::uint16_t>(std::clamp(twips, kMinFontTwips, kMaxFontTwips));
}

/// True when `FontHeightTwips` writes `points` as it is, not a stand-in or a clamped size.
bool FontHeightIsWritten(double points) {
  const double twips = std::round(points * kTwipsPerPoint);
  return std::isfinite(twips) && twips >= kMinFontTwips && twips <= kMaxFontTwips;
}

void EmitColor(std::vector<std::uint8_t>& payload, std::uint32_t argb, const ColorSpec& spec) {
  const auto bytes = encode_brt_color(argb, spec);
  payload.insert(payload.end(), bytes.begin(), bytes.end());
}

/// An unset colour as the automatic colour, which reads back unset in a fill and as `auto` on a line.
void EmitColorOrAutomatic(std::vector<std::uint8_t>& payload, std::uint32_t argb, const ColorSpec& spec) {
  if (spec.kind != ColorSpec::Kind::kNone) {
    EmitColor(payload, argb, spec);
    return;
  }
  ColorSpec automatic;
  automatic.kind = ColorSpec::Kind::kAuto;
  EmitColor(payload, 0U, automatic);
}

/// A pattern fill's two colours. Excel writes the system foreground / background pair for a fill that names
/// neither.
void EmitPatternColors(std::vector<std::uint8_t>& payload, const FillRecord& fill) {
  if (fill.fg.kind != ColorSpec::Kind::kNone || fill.bg.kind != ColorSpec::Kind::kNone) {
    EmitColorOrAutomatic(payload, fill.fg_argb, fill.fg);
    EmitColorOrAutomatic(payload, fill.bg_argb, fill.bg);
    return;
  }
  ColorSpec palette;
  palette.kind = ColorSpec::Kind::kIndexed;
  palette.indexed = kBrtColorAutoIndex;
  EmitColor(payload, 0xFF000000U, palette);
  palette.indexed = kBrtColorBackgroundIndex;
  EmitColor(payload, 0xFFFFFFFFU, palette);
}

void EmitFont(std::vector<std::uint8_t>& out, const FontRecord& font) {
  std::vector<std::uint8_t> payload;
  emit_u16(payload, FontHeightTwips(font.size));
  // Excel mirrors a bold weight in grbit bit 0.
  std::uint16_t flags = font.bold ? 0x0001U : 0U;
  if (font.italic)
    flags |= 0x0002U;
  if (font.strike)
    flags |= 0x0008U;
  if (font.outline)
    flags |= 0x0010U;
  if (font.shadow)
    flags |= 0x0020U;
  if (font.condense)
    flags |= 0x0040U;
  if (font.extend)
    flags |= 0x0080U;
  emit_u16(payload, flags);
  emit_u16(payload, font.bold ? 700U : 400U);
  emit_u16(payload, font.vert_align == 1U ? 1U : (font.vert_align == 2U ? 2U : 0U));
  emit_u8(payload, kDxfUnderlineWire[std::min<std::uint8_t>(font.underline, 4U)]);
  emit_u8(payload, font.has_family ? font.family : 0U);
  emit_u8(payload, font.has_charset ? font.charset : 0U);
  emit_u8(payload, 0U);
  if ((font.color.kind == ColorSpec::Kind::kNone && font.color_argb == 0xFF000000U) ||
      font.color.kind == ColorSpec::Kind::kAuto) {
    // A font without `<color>` or with an automatic one is saved as automatic with a zero RGB.
    ColorSpec automatic;
    automatic.kind = ColorSpec::Kind::kAuto;
    EmitColor(payload, 0U, automatic);
  } else {
    EmitColor(payload, font.color_argb, font.color);
  }
  emit_u8(payload, font.scheme);  // bFontScheme shares the shared model's ordinals
  emit_xlwidestring(payload, font.name.empty() ? std::string_view("Calibri") : std::string_view(font.name));
  emit_record(out, static_cast<std::uint16_t>(XlsbRecordType::BrtFont), payload);
}

/// Gradient type, then degree, left, right, top, bottom: the order BrtFill
/// and XFPropGradient share.
void EmitGradientGeometry(std::vector<std::uint8_t>& payload, const GradientFill& gradient) {
  emit_u32(payload, gradient.path ? 1U : 0U);
  emit_double(payload, gradient.path ? 0.0 : gradient.degree);
  for (double edge : {gradient.left, gradient.right, gradient.top, gradient.bottom}) {
    emit_double(payload, gradient.path ? edge : 0.0);
  }
}

void EmitFill(std::vector<std::uint8_t>& out, const FillRecord& fill) {
  std::vector<std::uint8_t> payload;
  if (fill.has_gradient) {
    // fls 0x28: the pattern colours are ignored, the gradient tail is live.
    emit_u32(payload, kBrtFillGradient);
    EmitColor(payload, fill.fg_argb, fill.fg);
    EmitColor(payload, fill.bg_argb, fill.bg);
    EmitGradientGeometry(payload, fill.gradient);
    const std::size_t stops = fill.gradient.stops.size();
    emit_u32(payload, static_cast<std::uint32_t>(stops));
    for (std::size_t i = 0; i < stops; ++i) {
      // GradientStop (2.5.68): BrtColor, then Xnum position.
      const GradientStop& stop = fill.gradient.stops[i];
      EmitColor(payload, stop.argb, stop.color);
      emit_double(payload, stop.position);
    }
    emit_record(out, static_cast<std::uint16_t>(XlsbRecordType::BrtFill), payload);
    return;
  }
  emit_u32(payload, fill.pattern <= 18U ? fill.pattern : 0U);
  EmitPatternColors(payload, fill);
  emit_u32(payload, 0U);  // non-gradient fill
  for (int i = 0; i < 5; ++i) {
    emit_double(payload, 0.0);
  }
  emit_u32(payload, 0U);  // no gradient stops
  emit_record(out, static_cast<std::uint16_t>(XlsbRecordType::BrtFill), payload);
}

void EmitBorderSide(std::vector<std::uint8_t>& payload, const BorderSide& side) {
  emit_u8(payload, std::min<std::uint8_t>(side.style, 13U));
  emit_u8(payload, 0U);
  if (side.style == 0U && side.color.kind == ColorSpec::Kind::kNone) {
    // Excel's side without a line: an automatic colour with a zero index and RGB.
    payload.insert(payload.end(), {0x01U, 0x00U, 0x00U, 0x00U, 0x00U, 0x00U, 0x00U, 0x00U});
    return;
  }
  EmitColorOrAutomatic(payload, side.color_argb, side.color);
}

void EmitBorder(std::vector<std::uint8_t>& out, const BorderRecord& border) {
  std::vector<std::uint8_t> payload;
  emit_u8(payload, static_cast<std::uint8_t>((border.diagonal_down ? 1U : 0U) | (border.diagonal_up ? 2U : 0U)));
  EmitBorderSide(payload, border.top);
  EmitBorderSide(payload, border.bottom);
  EmitBorderSide(payload, border.left);
  EmitBorderSide(payload, border.right);
  EmitBorderSide(payload, border.diagonal);
  emit_record(out, static_cast<std::uint16_t>(XlsbRecordType::BrtBorder), payload);
}

/// Whether the unmodelled `<xf>` attributes `extra_attrs` set `pivotButton`.
bool StatesPivotButton(const std::string& extra_attrs) {
  if (extra_attrs.empty()) {
    return false;
  }
  const std::string xml = "<xf" + extra_attrs + "/>";
  pugi::xml_document doc;
  return doc.load_buffer(xml.data(), xml.size()) && read_xsd_bool(doc.first_child(), "pivotButton", false);
}

// `parent` is the written ixfeParent, absent for a style xf; `parent_xf` is that
// style xf's record, null for a style xf.
// An index past its u16 field, or a parent equal to the no-parent sentinel,
// refuses the save.
Expected<void, Error> EmitXf(std::vector<std::uint8_t>& out, const CellXf& xf, std::optional<std::uint32_t> parent,
                             const CellXf* parent_xf) {
  constexpr std::uint32_t kFieldMax = std::numeric_limits<std::uint16_t>::max();
  if ((parent.has_value() && *parent >= kXfNoParent) || xf.font_index > kFieldMax || xf.fill_index > kFieldMax ||
      xf.border_index > kFieldMax) {
    return not_writable("styles_index", 0U);
  }
  std::vector<std::uint8_t> payload;
  emit_u16(payload, parent.has_value() ? static_cast<std::uint16_t>(*parent) : kXfNoParent);
  emit_u16(payload, xf.num_fmt_id);
  emit_u16(payload, static_cast<std::uint16_t>(xf.font_index));
  emit_u16(payload, static_cast<std::uint16_t>(xf.fill_index));
  emit_u16(payload, static_cast<std::uint16_t>(xf.border_index));
  // `trot` and `indent` are u8 fields; the OOXML reader already rejects an
  // out-of-range `textRotation` / `indent`, so the clamp only guards an xf
  // built in memory.
  emit_u8(payload, static_cast<std::uint8_t>(std::min<std::uint32_t>(xf.text_rotation, 255U)));
  emit_u8(payload, static_cast<std::uint8_t>(std::min<std::uint32_t>(xf.indent, 255U)));
  // Every field of the flags word is unconditional on the wire, so the
  // effective value is emitted whether or not the source `<xf>` spelled it
  // out: `CellXf`'s `has_*` bits record how OOXML wrote a value, not
  // whether the value applies.
  std::uint16_t flags = static_cast<std::uint16_t>(
      (static_cast<std::uint16_t>(xf.horizontal_align) & kXfHorizontalAlignMask) |
      ((static_cast<std::uint16_t>(xf.vertical_align) << kXfVerticalAlignShift) & kXfVerticalAlignMask) |
      ((std::min<std::uint32_t>(xf.reading_order, 3U) << kXfReadingOrderShift) & kXfReadingOrderMask));
  if (xf.wrap_text)
    flags |= kXfWrapText;
  if (xf.justify_last_line)
    flags |= kXfJustifyLastLine;
  if (xf.shrink_to_fit)
    flags |= kXfShrinkToFit;
  // An absent `<protection>` means the schema defaults apply, so a locked,
  // non-hidden cell is what the wire has to say.
  if (!xf.has_protection || xf.locked)
    flags |= kXfLocked;
  if (xf.has_protection && xf.hidden)
    flags |= kXfHidden;
  if (xf.quote_prefix)
    flags |= kXfQuotePrefix;
  if (StatesPivotButton(xf.extra_attrs))
    flags |= kXfPivotButton;
  emit_u16(payload, flags);
  std::uint16_t apply = 0U;
  if (parent_xf == nullptr) {
    // A named-style xf sets the bit of each group the style excludes.
    if (!xf.apply_number_format)
      apply |= kXfApplyNumberFormat;
    if (!xf.apply_font)
      apply |= kXfApplyFont;
    if (!xf.apply_alignment)
      apply |= kXfApplyAlignment;
    if (!xf.apply_border)
      apply |= kXfApplyBorder;
    if (!xf.apply_fill)
      apply |= kXfApplyFill;
    if (!xf.apply_protection)
      apply |= kXfApplyProtection;
  } else {
    const CellXfApplyFlags groups = effective_apply_flags(xf, *parent_xf);
    if (groups.number_format)
      apply |= kXfApplyNumberFormat;
    if (groups.font)
      apply |= kXfApplyFont;
    if (groups.alignment)
      apply |= kXfApplyAlignment;
    if (groups.border)
      apply |= kXfApplyBorder;
    if (groups.fill)
      apply |= kXfApplyFill;
    if (groups.protection)
      apply |= kXfApplyProtection;
  }
  emit_u16(payload, apply);
  emit_record(out, static_cast<std::uint16_t>(XlsbRecordType::BrtXF), payload);
  return Expected<void, Error>::Ok();
}

/// The XFProps of one BrtDXF; `fits` turns false once a property outgrows its
/// u16 size field.
struct DxfProps {
  std::vector<std::uint8_t> bytes;
  std::uint16_t count = 0;
  bool fits = true;
};

// Returns `entries`, or a one-element default-initialised collection staged in
// `storage` when `entries` is empty; `storage` must outlive the result. The
// default is built in place rather than taken as a parameter, because binding
// a caller's temporary to a reference parameter of a reference-returning
// function is what -Wdangling-reference reports, whether or not that reference
// can actually escape.
/// One XFProp of a BrtDXF: u16 type, u16 total size, then `data`.
void AppendProp(DxfProps& props, std::uint16_t type, const std::vector<std::uint8_t>& data) {
  if (4U + data.size() > std::numeric_limits<std::uint16_t>::max()) {
    props.fits = false;
    return;
  }
  emit_u16(props.bytes, type);
  emit_u16(props.bytes, static_cast<std::uint16_t>(4U + data.size()));
  props.bytes.insert(props.bytes.end(), data.begin(), data.end());
  ++props.count;
}

/// A wide string with a u16 length rather than XLWideString's u32 one.
std::vector<std::uint8_t> ShortWideString(std::string_view text) {
  std::vector<std::uint8_t> out;
  emit_xlwidestring(out, text);
  // Drop the high half of the u32 prefix.
  out.erase(out.begin() + 2, out.begin() + 4);
  return out;
}

std::vector<std::uint8_t> ColorProp(std::uint32_t argb, const ColorSpec& spec) {
  std::vector<std::uint8_t> data;
  EmitColor(data, argb, spec);
  return data;
}

/// A dxf as Excel writes it: fill, font, number format, border, each only
/// where the dxf states it. Alignment and protection are left out: Excel
/// discards them from a CF dxf, so they have no property. `num_fmt` is the
/// number format it is written with. A property too long for its size field
/// refuses the save.
Expected<void, Error> EmitDxf(std::vector<std::uint8_t>& out, const DifferentialFormat& dxf,
                              const NumFmtSavePlan::Record& num_fmt) {
  DxfProps props;
  if (dxf.has_fill && dxf.fill.has_gradient) {
    // XFProps forbids a pattern (type 0) beside a gradient (types 3 / 4).
    const GradientFill& gradient = dxf.fill.gradient;
    std::vector<std::uint8_t> geometry;
    EmitGradientGeometry(geometry, gradient);
    AppendProp(props, kDxfPropFillGradient, geometry);
    for (std::size_t i = 0; i < gradient.stops.size(); ++i) {
      const GradientStop& stop = gradient.stops[i];
      std::vector<std::uint8_t> data;
      emit_u16(data, 0U);
      emit_double(data, stop.position);
      EmitColor(data, stop.argb, stop.color);
      AppendProp(props, kDxfPropGradientStop, data);
    }
  } else if (dxf.has_fill) {
    const FillRecord& fill = dxf.fill;
    if (fill.pattern_stated) {
      AppendProp(props, kDxfPropFillPattern, {static_cast<std::uint8_t>(fill.pattern <= 18U ? fill.pattern : 0U)});
    }
    if (fill.fg.kind != ColorSpec::Kind::kNone) {
      AppendProp(props, kDxfPropFillFg, ColorProp(fill.fg_argb, fill.fg));
    }
    if (fill.bg.kind != ColorSpec::Kind::kNone) {
      AppendProp(props, kDxfPropFillBg, ColorProp(fill.bg_argb, fill.bg));
    }
  }
  if (dxf.has_font) {
    const FontRecord& font = dxf.font;
    // 0xFF000000 is the "automatic" sentinel an unstated colour carries.
    if (font.color.kind != ColorSpec::Kind::kNone || font.color_argb != 0xFF000000U) {
      AppendProp(props, kDxfPropFontColor, ColorProp(font.color_argb, font.color));
    }
    if (!font.name.empty()) {
      AppendProp(props, kDxfPropFontName, ShortWideString(font.name));
    }
    // A stated toggle is written even when off: a dxf `val="0"` clears it.
    if (font.has_bold) {
      std::vector<std::uint8_t> weight;
      emit_u16(weight, font.bold ? 700U : 400U);
      AppendProp(props, kDxfPropFontWeight, weight);
    }
    if (font.underline != 0U) {
      AppendProp(props, kDxfPropUnderline, {kDxfUnderlineWire[std::min<std::uint8_t>(font.underline, 4U)], 0x00});
    }
    if (font.vert_align == 1U || font.vert_align == 2U) {
      AppendProp(props, kDxfPropVertAlign, {font.vert_align, 0x00});
    }
    const std::tuple<std::uint16_t, bool, bool> toggles[] = {
        {kDxfPropItalic, font.has_italic, font.italic},       {kDxfPropStrike, font.has_strike, font.strike},
        {kDxfPropOutline, font.has_outline, font.outline},    {kDxfPropShadow, font.has_shadow, font.shadow},
        {kDxfPropCondense, font.has_condense, font.condense}, {kDxfPropExtend, font.has_extend, font.extend}};
    for (const auto& [type, stated, on] : toggles) {
      if (stated) {
        AppendProp(props, type, {static_cast<std::uint8_t>(on ? 1U : 0U)});
      }
    }
    if (font.has_size) {
      std::vector<std::uint8_t> twips;
      emit_u32(twips, FontHeightTwips(font.size));
      AppendProp(props, kDxfPropFontSize, twips);
    }
  }
  if (dxf.has_num_fmt) {
    std::vector<std::uint8_t> id;
    emit_u16(id, num_fmt.id);
    AppendProp(props, kDxfPropNumFmtId, id);
    AppendProp(props, kDxfPropNumFmtCode, ShortWideString(split_escaped_astrals(num_fmt.code)));
  }
  if (dxf.has_border) {
    const BorderRecord& border = dxf.border;
    const std::pair<std::uint16_t, const BorderSide*> sides[] = {{kDxfPropBorderTop, &border.top},
                                                                 {kDxfPropBorderBottom, &border.bottom},
                                                                 {kDxfPropBorderLeft, &border.left},
                                                                 {kDxfPropBorderRight, &border.right},
                                                                 {kDxfPropBorderDiagonal, &border.diagonal}};
    for (const auto& [type, side] : sides) {
      if (side->style == 0U) {
        continue;
      }
      ColorSpec auto_color;
      auto_color.kind = ColorSpec::Kind::kAuto;
      const bool stated = side->color.kind != ColorSpec::Kind::kNone;
      std::vector<std::uint8_t> data = ColorProp(stated ? side->color_argb : 0U, stated ? side->color : auto_color);
      emit_u16(data, std::min<std::uint8_t>(side->style, 13U));
      AppendProp(props, type, data);
    }
    if (border.diagonal_down) {
      AppendProp(props, kDxfPropDiagonalDown, {0x01});
    }
    if (border.diagonal_up) {
      AppendProp(props, kDxfPropDiagonalUp, {0x01});
    }
  }
  if (!props.fits) {
    return not_writable("dxf_text", 0U);
  }
  std::vector<std::uint8_t> payload;
  emit_u16(payload, 0x8000U);
  emit_u16(payload, 0U);
  emit_u16(payload, props.count);
  payload.insert(payload.end(), props.bytes.begin(), props.bytes.end());
  emit_record(out, kBrtDxf, payload);
  return Expected<void, Error>::Ok();
}

template <typename T>
const std::vector<T>& Normalized(const std::vector<T>& entries, std::vector<T>& storage) {
  if (!entries.empty())
    return entries;
  storage.assign(1U, T{});
  return storage;
}

void EmitStyle(std::vector<std::uint8_t>& out, const CellStyleRecord& style) {
  std::vector<std::uint8_t> payload;
  emit_u32(payload, style.xf_id);
  // A built-in id or level the byte fields cannot hold writes the style as a custom one, never as the built-in its
  // low byte would name.
  constexpr std::uint32_t kByteMax = std::numeric_limits<std::uint8_t>::max();
  const bool level_fits = style.i_level <= kByteMax;
  const bool builtin = style.builtin_id <= kByteMax && level_fits;
  std::uint16_t flags =
      static_cast<std::uint16_t>((builtin ? 1U : 0U) | (style.hidden ? 2U : 0U) | (style.custom_builtin ? 4U : 0U));
  emit_u16(payload, flags);
  emit_u8(payload, builtin ? static_cast<std::uint8_t>(style.builtin_id) : 0U);
  emit_u8(payload, level_fits ? static_cast<std::uint8_t>(style.i_level) : 0U);
  emit_xlwidestring(payload, style.name);
  emit_record(out, kBrtStyle, payload);
}

/// The 16-byte uid of a custom table style: its `xr9:uid`, else the one Excel assigns, u32s 0, 0x11, 0xFFFFFFFF and
/// the style's position among those written.
std::array<std::uint8_t, kGuidBytes> TableStyleUid(const CustomTableStyle& style, std::uint32_t position) {
  std::array<std::uint8_t, kGuidBytes> guid{};
  constexpr std::string_view kKey = " xr9:uid=\"";
  const std::size_t at = style.extra_attrs.find(kKey);
  const std::size_t start = at == std::string::npos ? at : at + kKey.size();
  const std::size_t end = start == std::string::npos ? start : style.extra_attrs.find('"', start);
  if (end != std::string::npos && ParseGuid(std::string_view(style.extra_attrs).substr(start, end - start), guid)) {
    return guid;
  }
  guid = {};
  guid[4] = 0x11U;
  for (std::size_t b = 0; b < 4U; ++b) {
    guid[8U + b] = 0xFFU;
    guid[12U + b] = static_cast<std::uint8_t>((position >> (8U * b)) & 0xFFU);
  }
  return guid;
}

/// The custom table styles block, which Excel always writes: the defaults in effect, then each writable style behind
/// its revision-uid wrapper with its elements in type order. An element's dxf is its saved index for the `nth`
/// reference to that model dxf in the styles part, counted in model element order as the uses were registered.
void EmitTableStyles(std::vector<std::uint8_t>& out, const StylesTable& table, const DxfSavePlan* plan) {
  const TableStylesSection& section = table.table_styles;
  std::vector<const CustomTableStyle*> written;
  for (const CustomTableStyle& style : section.styles) {
    if (table_style_is_written(style)) {
      written.push_back(&style);
    }
  }
  std::vector<std::uint8_t> payload;
  emit_u32(payload, static_cast<std::uint32_t>(written.size()));
  emit_xlwidestring(payload, section.effective_table_default());
  emit_xlwidestring(payload, section.effective_pivot_default());
  emit_record(out, kBrtBeginTableStyles, payload);
  std::vector<std::uint32_t> nth(table.dxfs.size(), 0U);
  const DxfPartKey styles_part{-1, DxfPartType::kStyles, 0U};
  for (std::size_t i = 0; i < written.size(); ++i) {
    const CustomTableStyle& style = *written[i];
    const auto guid = TableStyleUid(style, static_cast<std::uint32_t>(i));
    emit_acuid(out, kTableStyleUidBeginPayload, guid);
    payload.clear();
    emit_u16(payload, static_cast<std::uint16_t>((style.pivot ? kTableStyleIsPivot : 0U) |
                                                 (style.table ? kTableStyleIsTable : 0U)));
    emit_u32(payload, static_cast<std::uint32_t>(style.elements.size()));
    emit_xlwidestring(payload, style.name);
    emit_record(out, kBrtBeginTableStyle, payload);
    // (type, size, saved dxf) per element, in model order, then written in type order.
    std::vector<std::array<std::uint32_t, 3>> elements;
    for (const TableStyleElement& element : style.elements) {
      const std::uint32_t model = *element.dxf_id;
      const std::uint32_t saved =
          plan != nullptr && model < nth.size() ? plan->saved(styles_part, model, nth[model]++).value_or(model) : model;
      elements.push_back({table_style_element_type(element.type), element.size, saved});
    }
    sort_by_index(elements, [](const auto& a, const auto& b) { return a[0] < b[0]; });
    for (const auto& element : elements) {
      payload.clear();
      for (const std::uint32_t field : element) {
        emit_u32(payload, field);
      }
      emit_record(out, kBrtTableStyleElement, payload);
    }
    emit_empty_record(out, kBrtEndTableStyle);
  }
  emit_empty_record(out, kBrtEndTableStyles);
}

}  // namespace

void emit_font_record(std::vector<std::uint8_t>& out, const FontRecord& font) {
  EmitFont(out, font);
}

std::uint32_t table_style_element_type(std::string_view type) {
  const auto found = std::find(kTableStyleElementTypes.begin(), kTableStyleElementTypes.end(), type);
  return static_cast<std::uint32_t>(found - kTableStyleElementTypes.begin());
}

bool table_style_is_written(const CustomTableStyle& style) {
  if (!style.pivot && !style.table) {
    return false;
  }
  return std::all_of(style.elements.begin(), style.elements.end(), [](const TableStyleElement& element) {
    return element.dxf_id.has_value() && table_style_element_type(element.type) < kTableStyleElementTypes.size();
  });
}

namespace {

/// Appends a BrtMRUColor per `<mruColors>` colour of the retained `<colors>`; returns the elements of `colors_xml`
/// that have no record, an unparsable fragment counting as one.
std::size_t EncodeRecentColors(const std::string& colors_xml, std::vector<std::uint8_t>& block) {
  if (colors_xml.empty()) {
    return 0U;
  }
  pugi::xml_document doc;
  const pugi::xml_node colors =
      doc.load_buffer(colors_xml.data(), colors_xml.size()) ? doc.child("colors") : pugi::xml_node();
  if (!colors) {
    return 1U;
  }
  constexpr std::uint32_t kIndexMax = std::numeric_limits<std::uint8_t>::max();
  std::size_t dropped = 0U;
  for (const pugi::xml_node list : colors.children()) {
    if (std::string_view(list.name()) != "mruColors") {
      dropped += list.type() == pugi::node_element ? 1U : 0U;
      continue;
    }
    for (const pugi::xml_node color : list.children("color")) {
      const ColorSpec spec = read_color_spec(color);
      if (spec.kind == ColorSpec::Kind::kNone || spec.theme > kIndexMax || spec.indexed > kIndexMax) {
        ++dropped;
        continue;
      }
      const auto bytes = encode_brt_color(spec.kind == ColorSpec::Kind::kRgb ? spec.rgb : 0xFF000000U, spec);
      emit_record(block, kBrtMRUColor, ByteSpan{bytes.data(), bytes.size()});
    }
  }
  return dropped;
}

/// The element children of the root of `xml`; an unparsable fragment counts as one.
std::size_t ElementChildren(const std::string& xml, const char* root, bool (*kept)(const pugi::xml_node&)) {
  if (xml.empty()) {
    return 0U;
  }
  pugi::xml_document doc;
  const pugi::xml_node node = doc.load_buffer(xml.data(), xml.size()) ? doc.child(root) : pugi::xml_node();
  if (!node) {
    return 1U;
  }
  std::size_t count = 0U;
  for (const pugi::xml_node child : node.children()) {
    count += child.type() == pugi::node_element && !kept(child) ? 1U : 0U;
  }
  return count;
}

/// An `<ext>` declaring only the built-in default slicer or timeline style, which reads back the same without it.
bool DeclaresBuiltinDefaultStyle(const pugi::xml_node& ext) {
  const pugi::xml_node only = ext.first_child();
  if (only.type() != pugi::node_element || only.next_sibling() || only.first_child()) {
    return false;
  }
  const std::string_view name = only.name();
  const auto is_default = [&only](const char* attr, std::string_view builtin) {
    const pugi::xml_attribute value = only.attribute(attr);
    return only.first_attribute() == value && !value.next_attribute() && (!value || value.value() == builtin);
  };
  return (strings::ends_with(name, ":slicerStyles") && is_default("defaultSlicerStyle", "SlicerStyleLight1")) ||
         (strings::ends_with(name, ":timelineStyles") && is_default("defaultTimelineStyle", "TimeSlicerStyleLight1"));
}

/// True when a border states children or attributes BrtBorder and the dxf border properties have no field for.
bool BorderHasUnwrittenFields(const BorderRecord& border) {
  return !border.leading_children_xml.empty() || !border.trailing_children_xml.empty() || !border.extra_attrs.empty();
}

/// True when the kept attributes `attrs` hold one besides namespace declarations and `written`.
bool HoldsUnwrittenAttribute(const std::string& attrs, std::string_view written) {
  if (attrs.empty()) {
    return false;
  }
  const std::string xml = "<a" + attrs + "/>";
  pugi::xml_document doc;
  if (!doc.load_buffer(xml.data(), xml.size())) {
    return true;
  }
  for (const pugi::xml_attribute& attr : doc.first_child().attributes()) {
    const std::string_view name = attr.name();
    if (name != written && !is_namespace_declaration(name)) {
      return true;
    }
  }
  return false;
}

/// The fields of the style records `write_styles_bin` has no place for: a border's `<start>` / `<end>` /
/// `<vertical>` / `<horizontal>` and unmodelled attributes, a dxf font's family, charset and scheme, a dxf's alignment
/// and protection, an xf's relative indent and trailing
/// children, a built-in style id or level past its byte, and the unmodelled attributes of the table styles.
std::size_t UnwrittenStyleFields(const StylesTable& table) {
  std::size_t count = 0;
  for (const FontRecord& font : table.fonts) {
    count += FontHeightIsWritten(font.size) ? 0U : 1U;
  }
  for (const BorderRecord& border : table.borders) {
    count += BorderHasUnwrittenFields(border) ? 1U : 0U;
  }
  for (const DifferentialFormat& dxf : table.dxfs) {
    count += dxf.has_border && BorderHasUnwrittenFields(dxf.border) ? 1U : 0U;
    count += !dxf.alignment_xml.empty() || !dxf.protection_xml.empty() ? 1U : 0U;
    count += dxf.has_font && (dxf.font.has_family || dxf.font.has_charset || dxf.font.scheme != 0U) ? 1U : 0U;
    count += dxf.has_font && dxf.font.has_size && !FontHeightIsWritten(dxf.font.size) ? 1U : 0U;
  }
  for (const std::vector<CellXf>* xfs : {&table.cell_xfs, &table.cell_style_xfs}) {
    for (const CellXf& xf : *xfs) {
      count += (xf.has_relative_indent && xf.relative_indent != 0) || !xf.trailing_children_xml.empty() ? 1U : 0U;
    }
  }
  constexpr std::uint32_t kByteMax = std::numeric_limits<std::uint8_t>::max();
  for (const CellStyleRecord& style : table.cell_styles) {
    count +=
        style.builtin_id != CellStyleRecord::kBuiltinIdNone && (style.builtin_id > kByteMax || style.i_level > kByteMax)
            ? 1U
            : 0U;
  }
  const TableStylesSection& section = table.table_styles;
  count += HoldsUnwrittenAttribute(section.extra_attrs, {}) ? 1U : 0U;
  for (const CustomTableStyle& style : section.styles) {
    count += HoldsUnwrittenAttribute(style.extra_attrs, "xr9:uid") ? 1U : 0U;
    for (const TableStyleElement& element : style.elements) {
      count += HoldsUnwrittenAttribute(element.extra_attrs, {}) ? 1U : 0U;
    }
  }
  return count;
}

}  // namespace

std::size_t unwritten_styles(const StylesTable& table) {
  std::vector<std::uint8_t> scratch;
  return table.unknown_top_level_xml.size() + EncodeRecentColors(table.colors_xml, scratch) +
         ElementChildren(table.ext_lst_xml, "extLst", DeclaresBuiltinDefaultStyle) + UnwrittenStyleFields(table);
}

Expected<std::vector<std::uint8_t>, Error> write_styles_bin(const StylesTable& table, const DxfSavePlan* plan,
                                                            const CellStyleSavePlan* style_plan,
                                                            const FontSavePlan* font_plan,
                                                            const std::vector<FontRecord>* appended_fonts,
                                                            const NumFmtSavePlan* num_fmt_plan) {
  std::vector<std::uint8_t> out;
  out.reserve(256U + table.fonts.size() * 40U + table.fills.size() * 64U + table.borders.size() * 56U +
              table.cell_xfs.size() * 20U);
  const std::vector<std::uint8_t> empty;
  emit_record(out, kBrtBeginStyleSheet, empty);

  std::optional<NumFmtSavePlan> loaded_num_fmts;
  if (num_fmt_plan == nullptr) {
    num_fmt_plan = &loaded_num_fmts.emplace(NumFmtSavePlan::loaded(table));
  }
  emit_count_record(out, kBrtBeginFmts, num_fmt_plan->records().size());
  for (const NumFmtSavePlan::Record& fmt : num_fmt_plan->records()) {
    std::vector<std::uint8_t> payload;
    emit_u16(payload, fmt.id);
    emit_xlwidestring(payload, split_escaped_astrals(fmt.code));
    emit_record(out, static_cast<std::uint16_t>(XlsbRecordType::BrtFmt), payload);
  }
  emit_record(out, kBrtEndFmts, empty);

  std::vector<FontRecord> font_default;
  const std::vector<FontRecord>& fonts =
      Normalized(font_plan != nullptr ? font_plan->fonts() : table.fonts, font_default);
  const std::size_t appended = appended_fonts != nullptr ? appended_fonts->size() : 0U;
  emit_count_record(out, kBrtBeginFonts, fonts.size() + appended);
  for (const FontRecord& font : fonts)
    EmitFont(out, font);
  for (std::size_t i = 0; i < appended; ++i)
    EmitFont(out, (*appended_fonts)[i]);
  emit_record(out, kBrtEndFonts, empty);

  std::vector<FillRecord> fill_default;
  const std::vector<FillRecord>& fills = Normalized(table.fills, fill_default);
  emit_count_record(out, kBrtBeginFills, fills.size());
  for (const FillRecord& fill : fills)
    EmitFill(out, fill);
  emit_record(out, kBrtEndFills, empty);

  std::vector<BorderRecord> border_default;
  const std::vector<BorderRecord>& borders = Normalized(table.borders, border_default);
  emit_count_record(out, kBrtBeginBorders, borders.size());
  for (const BorderRecord& border : borders)
    EmitBorder(out, border);
  emit_record(out, kBrtEndBorders, empty);

  const auto saved = [num_fmt_plan](const CellXf& xf) {
    CellXf written = xf;
    written.num_fmt_id = num_fmt_plan->xf_num_fmt_id(xf.num_fmt_id);
    return written;
  };
  std::vector<CellXf> style_xfs =
      table.cell_style_xfs.empty() ? std::vector<CellXf>{cell_style_xf_or_default(table, 0U)} : table.cell_style_xfs;
  for (CellXf& xf : style_xfs) {
    xf = saved(xf);
  }
  if (style_plan != nullptr) {
    emit_count_record(out, static_cast<std::uint16_t>(XlsbRecordType::BrtBeginCellStyleXFs),
                      style_plan->style_xf_order().size());
    for (const std::uint32_t x : style_plan->style_xf_order())
      RETURN_IF_ERROR(EmitXf(out, style_xfs[x], std::nullopt, nullptr));
  } else {
    emit_count_record(out, static_cast<std::uint16_t>(XlsbRecordType::BrtBeginCellStyleXFs), style_xfs.size());
    for (const CellXf& xf : style_xfs)
      RETURN_IF_ERROR(EmitXf(out, xf, std::nullopt, nullptr));
  }
  emit_record(out, static_cast<std::uint16_t>(XlsbRecordType::BrtEndCellStyleXFs), empty);

  std::vector<CellXf> cell_default;
  const std::vector<CellXf>& cell_xfs = Normalized(table.cell_xfs, cell_default);
  if (style_plan != nullptr && !table.cell_xfs.empty()) {
    emit_count_record(out, static_cast<std::uint16_t>(XlsbRecordType::BrtBeginCellXFs),
                      style_plan->cell_xf_order().size());
    for (const std::uint32_t c : style_plan->cell_xf_order()) {
      const std::uint32_t parent = style_plan->cell_xf_parent(cell_xfs[c].xf_id);
      RETURN_IF_ERROR(EmitXf(out, saved(cell_xfs[c]), parent, &style_xfs[style_plan->style_xf_order()[parent]]));
    }
  } else {
    emit_count_record(out, static_cast<std::uint16_t>(XlsbRecordType::BrtBeginCellXFs), cell_xfs.size());
    for (const CellXf& xf : cell_xfs) {
      const std::uint32_t parent = style_plan != nullptr ? style_plan->cell_xf_parent(xf.xf_id) : xf.xf_id;
      const std::uint32_t model_parent =
          style_plan != nullptr ? style_plan->style_xf_order()[parent] : (parent < style_xfs.size() ? parent : 0U);
      RETURN_IF_ERROR(EmitXf(out, saved(xf), parent, &style_xfs[model_parent]));
    }
  }
  emit_record(out, static_cast<std::uint16_t>(XlsbRecordType::BrtEndCellXFs), empty);

  // The collection is mandatory. A plan always holds Normal; without one, a
  // book with no named styles gets a synthetic Normal on style-XF 0, which is
  // always present because it was normalised above.
  if (style_plan != nullptr) {
    emit_count_record(out, kBrtBeginStyles, style_plan->cell_styles().size());
    for (const CellStyleRecord& style : style_plan->cell_styles())
      EmitStyle(out, style);
  } else if (table.cell_styles.empty()) {
    emit_count_record(out, kBrtBeginStyles, 1U);
    std::vector<std::uint8_t> payload;
    emit_u32(payload, 0U);
    emit_u16(payload, 0U);
    emit_u8(payload, 0U);
    emit_u8(payload, 0U);
    emit_xlwidestring(payload, "Normal");
    emit_record(out, kBrtStyle, payload);
  } else {
    emit_count_record(out, kBrtBeginStyles, table.cell_styles.size());
    for (const CellStyleRecord& style : table.cell_styles)
      EmitStyle(out, style);
  }
  emit_record(out, kBrtEndStyles, empty);
  const DxfSavePlan identity = plan == nullptr ? identity_dxf_plan(table.dxfs.size()) : DxfSavePlan();
  const std::vector<std::uint32_t>& order = plan == nullptr ? identity.order() : plan->order();
  // Excel writes the dxf list even when it is empty.
  emit_count_record(out, kBrtBeginDxfs, order.size());
  for (const std::uint32_t index : order) {
    RETURN_IF_ERROR(EmitDxf(out, table.dxfs[index], num_fmt_plan->dxf_num_fmt(index, table.dxfs[index])));
  }
  emit_record(out, kBrtEndDxfs, empty);
  EmitTableStyles(out, table, plan);
  std::vector<std::uint8_t> recent;
  EncodeRecentColors(table.colors_xml, recent);
  const bool has_palette = !table.indexed_colors.empty() || !recent.empty();
  if (has_palette) {
    emit_record(out, kBrtBeginColorPalette, empty);
  }
  if (!table.indexed_colors.empty()) {
    emit_record(out, kBrtBeginIndexedColors, empty);
    for (const std::uint32_t argb : table.indexed_colors) {
      const std::uint8_t rgba[4] = {static_cast<std::uint8_t>(argb >> 16U), static_cast<std::uint8_t>(argb >> 8U),
                                    static_cast<std::uint8_t>(argb), static_cast<std::uint8_t>(argb >> 24U)};
      emit_record(out, kBrtIndexedColor, ByteSpan{rgba, sizeof(rgba)});
    }
    emit_record(out, kBrtEndIndexedColors, empty);
  }
  if (!recent.empty()) {
    emit_record(out, kBrtBeginMRUColors, empty);
    out.insert(out.end(), recent.begin(), recent.end());
    emit_record(out, kBrtEndMRUColors, empty);
  }
  if (has_palette) {
    emit_record(out, kBrtEndColorPalette, empty);
  }
  emit_record(out, kBrtEndStyleSheet, empty);
  return out;
}

std::optional<std::size_t> styles_bin_dxf_count(const std::vector<std::uint8_t>& raw) {
  const std::vector<FramedRecord> recs = split_records(raw);
  if (recs.empty() && !raw.empty()) {
    return std::nullopt;
  }
  std::optional<std::size_t> begin;
  std::size_t count = 0;
  for (std::size_t i = 0; i < recs.size(); ++i) {
    if (recs[i].type == kBrtBeginDxfs) {
      if (begin.has_value() || recs[i].payload.size < 4U) {
        return std::nullopt;
      }
      begin = i;
    } else if (recs[i].type == kBrtDxf) {
      if (!begin.has_value() || i != *begin + 1U + count) {
        return std::nullopt;
      }
      ++count;
    }
  }
  return count;
}

Expected<std::vector<std::uint8_t>, Error> compact_styles_bin(const std::vector<std::uint8_t>& raw,
                                                              const DxfSavePlan& plan) {
  if (!styles_bin_dxf_count(raw).has_value()) {
    return make_error(FormulonErrorCode::kIoXlsbRecordCorrupt, "xlsb styles part's dxf list is not one block",
                      "context=xlsb_styles_dxfs");
  }
  ASSIGN_OR_RETURN(const auto src, rewrite_dxf_slots(raw, plan, DxfPartKey{-1, DxfPartType::kStyles, 0U}));
  const std::vector<FramedRecord> recs = split_records(src);
  std::vector<const FramedRecord*> dxfs;
  for (const FramedRecord& rec : recs) {
    if (rec.type == kBrtDxf) {
      dxfs.push_back(&rec);
    }
  }
  for (const std::uint32_t index : plan.order()) {
    if (index >= dxfs.size()) {
      return make_error(FormulonErrorCode::kIoXlsbRecordCorrupt, "xlsb styles part holds fewer dxfs than the plan",
                        "context=xlsb_styles_dxfs");
    }
  }
  std::vector<std::uint8_t> out;
  out.reserve(src.size());
  for (const FramedRecord& rec : recs) {
    if (rec.type == kBrtDxf) {
      continue;
    }
    append_record(out, src, rec);
    if (rec.type == kBrtBeginDxfs) {
      // The count is the payload's first u32; the record's framing bytes are kept.
      const std::size_t payload_at = static_cast<std::size_t>(rec.payload.data - src.data());
      store_u32(out.data() + out.size() - (rec.end - payload_at), static_cast<std::uint32_t>(plan.saved_count()));
      for (const std::uint32_t index : plan.order()) {
        append_record(out, src, *dxfs[index]);
      }
    }
  }
  return out;
}

namespace {

// A BrtDxf payload with the code of its custom number format escaped, every other property byte-equal; nullopt when
// nothing changes or the payload does not read whole. A code the u16 property size cannot hold escaped is kept.
std::optional<std::vector<std::uint8_t>> EscapedDxfPayload(ByteSpan payload, ExcelLocale locale) {
  struct Prop {
    std::uint16_t type;
    ByteSpan data;
  };
  ByteSpan p = payload;
  const Expected<std::uint16_t, Error> flags = read_u16(p);
  const Expected<std::uint16_t, Error> reserved = flags.has_value() ? read_u16(p) : flags;
  const Expected<std::uint16_t, Error> count = reserved.has_value() ? read_u16(p) : reserved;
  if (!count.has_value()) {
    return std::nullopt;
  }
  std::vector<Prop> props;
  std::optional<std::uint16_t> id;
  for (std::uint16_t i = 0; i < count.value(); ++i) {
    const Expected<std::uint16_t, Error> type = read_u16(p);
    const Expected<std::uint16_t, Error> size = type.has_value() ? read_u16(p) : type;
    if (!size.has_value() || size.value() < 4U || size.value() - 4U > p.size) {
      return std::nullopt;
    }
    const ByteSpan data{p.data, static_cast<std::size_t>(size.value()) - 4U};
    p.data += data.size;
    p.size -= data.size;
    if (type.value() == kDxfPropNumFmtId && data.size >= 2U) {
      ByteSpan d = data;
      id = read_u16(d).value();
    }
    props.push_back(Prop{type.value(), data});
  }
  if (!id.has_value() || *id < kFirstCustomNumFmtId) {
    return std::nullopt;
  }
  std::vector<std::uint8_t> out(payload.data, payload.data + 6U);
  bool changed = false;
  for (const Prop& prop : props) {
    std::vector<std::uint8_t> data(prop.data.data, prop.data.data + prop.data.size);
    if (prop.type == kDxfPropNumFmtCode) {
      ByteSpan d = prop.data;
      const Expected<std::string, Error> stored = read_short_widestring(d);
      const std::string code = stored.has_value() ? join_escaped_astrals(stored.value()) : std::string();
      const std::string escaped = escape_num_fmt_literals(code, locale);
      std::vector<std::uint8_t> written = ShortWideString(split_escaped_astrals(escaped));
      if (stored.has_value() && escaped != code && 4U + written.size() <= 0xFFFFU) {
        data = std::move(written);
        changed = true;
      }
    }
    emit_u16(out, prop.type);
    emit_u16(out, static_cast<std::uint16_t>(4U + data.size()));
    out.insert(out.end(), data.begin(), data.end());
  }
  out.insert(out.end(), p.data, p.data + p.size);
  return changed ? std::optional<std::vector<std::uint8_t>>(std::move(out)) : std::nullopt;
}

}  // namespace

std::vector<std::uint8_t> escape_styles_bin_num_fmts(const std::vector<std::uint8_t>& raw, ExcelLocale locale) {
  const std::vector<FramedRecord> recs = split_records(raw);
  std::vector<std::uint8_t> out;
  bool changed = false;
  for (const FramedRecord& rec : recs) {
    ByteSpan p = rec.payload;
    const Expected<std::uint16_t, Error> id = rec.type == static_cast<std::uint16_t>(XlsbRecordType::BrtFmt)
                                                  ? read_u16(p)
                                                  : Expected<std::uint16_t, Error>(std::uint16_t{0});
    if (id.has_value() && id.value() >= kFirstCustomNumFmtId) {
      const Expected<std::string, Error> name = read_xlwidestring(p);
      const std::string code = name.has_value() ? join_escaped_astrals(name.value()) : std::string();
      const std::string escaped = escape_num_fmt_literals(code, locale);
      if (name.has_value() && escaped != code) {
        std::vector<std::uint8_t> payload;
        emit_u16(payload, id.value());
        emit_xlwidestring(payload, split_escaped_astrals(escaped));
        // Any bytes after the code follow it unchanged.
        payload.insert(payload.end(), p.data, p.data + p.size);
        emit_record(out, rec.type, payload);
        changed = true;
        continue;
      }
    }
    if (rec.type == kBrtDxf) {
      if (std::optional<std::vector<std::uint8_t>> escaped = EscapedDxfPayload(rec.payload, locale)) {
        emit_record(out, kBrtDxf, *escaped);
        changed = true;
        continue;
      }
    }
    append_record(out, raw, rec);
  }
  return changed ? out : raw;
}

std::vector<std::uint8_t> drop_builtin_named_table_styles(const std::vector<std::uint8_t>& raw) {
  const std::vector<FramedRecord> recs = split_records(raw);
  std::vector<bool> dropped(recs.size(), false);
  std::uint32_t dropped_styles = 0;
  for (std::size_t i = 0; i < recs.size(); ++i) {
    if (recs[i].type != kBrtBeginTableStyle) {
      continue;
    }
    ByteSpan p = recs[i].payload;
    if (!read_u16(p).has_value() || !read_u32(p).has_value()) {
      continue;
    }
    const Expected<std::string, Error> name = read_xlwidestring(p);
    if (!name.has_value() || builtin_style_family(name.value()) == BuiltinStyleFamily::kNone) {
      continue;
    }
    std::size_t last = i;
    while (last < recs.size() && recs[last].type != kBrtEndTableStyle) {
      ++last;
    }
    if (last == recs.size()) {
      return raw;
    }
    std::size_t first = i;
    // The uid wrapper Excel writes before each style goes with it.
    if (i >= 3 && recs[i - 3].type == kAcBegin && recs[i - 2].type == kUid && recs[i - 1].type == kAcEnd) {
      first = i - 3;
    }
    std::fill(dropped.begin() + static_cast<std::ptrdiff_t>(first),
              dropped.begin() + static_cast<std::ptrdiff_t>(last) + 1, true);
    ++dropped_styles;
    i = last;
  }
  if (dropped_styles == 0U) {
    return raw;
  }
  std::vector<std::uint8_t> out;
  out.reserve(raw.size());
  for (std::size_t i = 0; i < recs.size(); ++i) {
    if (dropped[i]) {
      continue;
    }
    if (recs[i].type == kBrtBeginTableStyles) {
      ByteSpan p = recs[i].payload;
      const Expected<std::uint32_t, Error> count = read_u32(p);
      if (count.has_value()) {
        std::vector<std::uint8_t> payload;
        emit_u32(payload, count.value() >= dropped_styles ? count.value() - dropped_styles : 0U);
        payload.insert(payload.end(), p.data, p.data + p.size);
        emit_record(out, kBrtBeginTableStyles, payload);
        continue;
      }
    }
    append_record(out, raw, recs[i]);
  }
  return out;
}

}  // namespace xlsb
}  // namespace io
}  // namespace formulon
