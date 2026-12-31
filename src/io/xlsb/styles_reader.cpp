//
// Implementation of the `xl/styles.bin` reader. See
// `io/xlsb/styles_reader.h` for the contract.
//
// Record shapes below were derived from a real Excel-365-produced
// `xl/styles.bin` (byte-level verification, not transcribed from a
// third-party summary):
//
//   BrtFmt   (44): u16 ifmt, u32 cch, cch x UTF-16LE code units.
//   BrtXF    (47): 8 x u16 — [ixfeParent, numFmtId, fontId, fillId,
//                  borderId, trot|indent, flags, xfGrbitAtr]; the two
//                  bit fields are laid out in `io/xlsb/xf_flags.h`.
//                  Appears once per entry in both the `<cellStyleXfs>`
//                  block (bracketed by BrtBeginCellStyleXFs /
//                  BrtEndCellStyleXFs) and the `<cellXfs>` block
//                  (bracketed by BrtBeginCellXFs / BrtEndCellXFs); which
//                  block a given BrtXF belongs to is tracked by the most
//                  recently seen Begin marker.
//   BrtColor (—):  8 bytes — flags(fValidRGB in bit 0, XColorType in bits
//                  1..7), palette/theme index, i16 tint scaled to
//                  +-32767, then red, green, blue, alpha.
//   BrtFont  (43): u16 dyHeight (twips), u16 grbit, u16 bls (weight),
//                  u16 sss (vertical alignment), u8 uls (underline),
//                  u8 bFamily, u8 bCharSet, u8 unused, BrtColor,
//                  u8 bFontScheme, XLWideString name.
//   BrtFill  (45): u32 fls (pattern; 0x28 gradient), BrtColor foreground,
//                  BrtColor background, then the gradient tail (u32 type,
//                  5 x Xnum, u32 cNumStop, GradientStop x cNumStop).
//   BrtBorder(46): u8 diagonal flags (bit 0 down, bit 1 up), then five
//                  sides in the order top, bottom, left, right,
//                  diagonal, each u8 style + u8 unused + BrtColor.
//   BrtDXF  (507): u16 flags, u16 reserved, u16 property count, then typed
//                  properties (ids and layouts in `io/xlsb/dxf_props.h`).
//
// Every one of these is decoded into the shared `StylesTable`, so a
// `.xlsb`-sourced workbook hands its consumers the same font / fill /
// border / alignment attributes an `.xlsx`-sourced one does. The record
// layouts are symmetric with `io/xlsb/styles_writer.cpp`, which emits them.

#include "io/xlsb/styles_reader.h"

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <string>
#include <tuple>
#include <utility>
#include <vector>

#include "io/color_spec_xml.h"
#include "io/num_fmt_astral.h"
#include "io/styles_reader.h"
#include "io/xlsb/brt_color.h"
#include "io/xlsb/dxf_props.h"
#include "io/xlsb/record.h"
#include "io/xlsb/record_ids.h"
#include "io/xlsb/xf_flags.h"
#include "io/xml_utils.h"
#include "sheet_layout.h"
#include "utils/resource_budget.h"
#include "utils/status_macros.h"

namespace formulon {
namespace io {
namespace xlsb {
namespace {

// Which `<cellXfs>`-family table is currently being populated. `BrtXF`
// records outside both brackets (should not happen in a well-formed
// part, but bounds-checked input requires a defined behaviour) are
// dropped rather than misattributed.
enum class XfTarget { kNone, kCellStyleXfs, kCellXfs };

/// Bytes in a `BrtColor`: flags, index, the i16 tint, then red, green, blue and alpha.
constexpr std::size_t kBrtColorSize = 8U;

/// Bytes in a `BrtFont` before its colour: four u16 fields, then underline, family, charset and a reserved byte.
constexpr std::size_t kBrtFontHeadSize = 12U;

/// Decodes an 8-byte `BrtColor` into the shared `(argb, ColorSpec)` pair.
///
/// `XColorType` (bits 1..7 of the flags byte) selects how the entry is to
/// be read: `0` automatic, `1` legacy palette index, `2` literal RGB, `3`
/// theme index with a tint. The RGB triple is present whatever the
/// selector says, so `argb` is filled for every selector and stays a
/// compatibility fallback for the non-RGB ones, exactly as the OOXML
/// reader treats `<color rgb="...">` alongside `theme` / `indexed`.
///
/// The automatic selector on the automatic palette slot is the encoding
/// of an absent `<color>`, and resolves to `kNone` with `unset_argb` --
/// the same state the OOXML reader leaves behind when the element is
/// missing -- so the two containers describe such a record identically.
/// An automatic selector on any other slot is a genuine `auto="1"`.
///
/// The writer does not produce that spelling: a `kNone` spec still
/// carries an ARGB the OOXML writer would serialise as `rgb="..."`, so
/// `styles_writer.cpp` emits it as literal RGB rather than as the absent
/// idiom. Reading Excel's spelling is therefore a widening, not a
/// round-trip pair.
Expected<void, Error> DecodeColor(ByteSpan& p, std::uint32_t unset_argb, std::uint32_t& argb, ColorSpec& spec) {
  if (p.size < kBrtColorSize) {
    return make_error(FormulonErrorCode::kIoXlsbRecordTruncated, "xlsb BrtColor truncated",
                      "context=xlsb_styles_reader");
  }
  const std::uint8_t flags = p.data[0];
  const std::uint8_t index = p.data[1];
  const std::uint16_t tint = load_u16(p.data + 2);
  argb = pack_argb(p.data[7], p.data[4], p.data[5], p.data[6]);
  p.data += kBrtColorSize;
  p.size -= kBrtColorSize;
  switch (static_cast<std::uint32_t>(flags >> 1U)) {
    case 0U:
      if (index == kBrtColorAutoIndex) {
        spec.kind = ColorSpec::Kind::kNone;
        argb = unset_argb;
      } else {
        spec.kind = ColorSpec::Kind::kAuto;
      }
      break;
    default:
      // A selector outside the four defined values names no colour this
      // model can reproduce; leave the spec unset so the writer emits no
      // `<color>` element rather than an invented one.
      if (!decode_brt_color_selector(static_cast<std::uint8_t>(flags >> 1U), index, tint, argb, spec)) {
        spec.kind = ColorSpec::Kind::kNone;
      }
      break;
  }
  return Expected<void, Error>::Ok();
}

Expected<void, Error> DecodeFont(ByteSpan payload, StylesTable& table) {
  if (payload.size < kBrtFontHeadSize) {
    return make_error(FormulonErrorCode::kIoXlsbRecordTruncated, "xlsb BrtFont fields truncated",
                      "context=xlsb_styles_reader");
  }
  const std::uint8_t* head = payload.data;
  const std::uint16_t height = load_u16(head);
  const std::uint16_t grbit = load_u16(head + 2);
  const std::uint16_t weight = load_u16(head + 4);
  const std::uint16_t vert_align = load_u16(head + 6);
  const std::uint8_t underline = head[8];
  const std::uint8_t family = head[9];
  const std::uint8_t charset = head[10];
  ByteSpan p{payload.data + kBrtFontHeadSize, payload.size - kBrtFontHeadSize};
  FontRecord rec;
  rec.size = static_cast<double>(height) / kTwipsPerPoint;
  // `grbit` carries italic in bit 1, strikethrough in bit 3 and outline,
  // shadow, condense and extend in bits 4 to 7. Weight is
  // its own field (400 normal, 700 bold), and Excel sets grbit bit 0
  // alongside a bold weight, so bold is read from `bls` and the redundant
  // flag bit ignored. The presence bits follow the OOXML reader's rule --
  // Excel writes `<b/>` only when the toggle is on -- so a font read from
  // an `.xlsb` converts to the same `<font>` element as its `.xlsx` twin.
  rec.bold = weight >= 550U;
  rec.has_bold = rec.bold;
  rec.italic = (grbit & 0x0002U) != 0U;
  rec.has_italic = rec.italic;
  rec.strike = (grbit & 0x0008U) != 0U;
  rec.has_strike = rec.strike;
  rec.outline = (grbit & 0x0010U) != 0U;
  rec.has_outline = rec.outline;
  rec.shadow = (grbit & 0x0020U) != 0U;
  rec.has_shadow = rec.shadow;
  rec.condense = (grbit & 0x0040U) != 0U;
  rec.has_condense = rec.condense;
  rec.extend = (grbit & 0x0080U) != 0U;
  rec.has_extend = rec.extend;
  switch (underline) {
    case 0x01U:
      rec.underline = 1U;  // single
      break;
    case 0x02U:
      rec.underline = 2U;  // double
      break;
    case 0x21U:
      rec.underline = 3U;  // singleAccounting
      break;
    case 0x22U:
      rec.underline = 4U;  // doubleAccounting
      break;
    default:
      rec.underline = 0U;
      break;
  }
  switch (vert_align) {
    case 1U:
      rec.vert_align = 1U;  // superscript
      break;
    case 2U:
      rec.vert_align = 2U;  // subscript
      break;
    default:
      rec.vert_align = 0U;  // baseline
      break;
  }
  // `bFamily` / `bCharSet` are mandatory fields with no presence bit of
  // their own. `0` is both "not specified" and a legal value; the OOXML
  // side distinguishes the two by element presence, and Excel omits the
  // element for `0`, so treat `0` as absent to keep the two paths equal.
  rec.has_family = family != 0U;
  rec.family = family;
  rec.has_charset = charset != 0U;
  rec.charset = charset;
  RETURN_IF_ERROR(DecodeColor(p, /*unset_argb=*/rec.color_argb, rec.color_argb, rec.color));
  auto scheme_or = read_u8(p);
  if (!scheme_or) {
    return make_error(FormulonErrorCode::kIoXlsbRecordTruncated, "xlsb BrtFont scheme truncated",
                      "context=xlsb_styles_reader");
  }
  // `bFontScheme` shares the shared model's ordinals (0=none, 1=major,
  // 2=minor). Anything else is a value this build cannot name, and
  // writing back a link Excel would not resolve is worse than dropping it.
  rec.scheme = scheme_or.value() <= 2U ? scheme_or.value() : 0U;
  ASSIGN_OR_RETURN(auto name, read_xlwidestring(p));
  rec.name = std::move(name);
  table.fonts.push_back(std::move(rec));
  return Expected<void, Error>::Ok();
}

/// Decodes a colour whose presence is known from elsewhere: a dxf property, a gradient stop, or the colour of a border
/// side that draws a line. The automatic selector is a real `auto` colour there, with its tint, rather than the
/// absent-element idiom.
Expected<void, Error> DecodeStatedColor(ByteSpan& p, std::uint32_t unset_argb, std::uint32_t& argb, ColorSpec& spec) {
  const bool automatic = p.size >= kBrtColorSize && (p.data[0] >> 1U) == 0U;
  const double tint = automatic ? decode_brt_tint(load_u16(p.data + 2)) : 0.0;
  RETURN_IF_ERROR(DecodeColor(p, unset_argb, argb, spec));
  if (automatic) {
    spec.kind = ColorSpec::Kind::kAuto;
    spec.tint = tint;
  }
  return Expected<void, Error>::Ok();
}

/// Decodes a colour of a pattern fill: automatic is the absent element unless it carries a tint.
Expected<void, Error> DecodePatternColor(ByteSpan& p, std::uint32_t& argb, ColorSpec& spec) {
  const bool tinted = p.size >= kBrtColorSize && load_u16(p.data + 2) != 0U;
  return tinted ? DecodeStatedColor(p, /*unset_argb=*/0U, argb, spec) : DecodeColor(p, /*unset_argb=*/0U, argb, spec);
}

/// Reads the gradient type and its degree, left, right, top, bottom Xnums,
/// the layout BrtFill and XFPropGradient share. Only the fields the type
/// uses are kept, matching what an OOXML `<gradientFill>` can state.
Expected<void, Error> DecodeGradientGeometry(ByteSpan& p, GradientFill& gradient) {
  // A u32 type, then five Xnum doubles.
  constexpr std::size_t kGeometrySize = 4U + 5U * sizeof(double);
  if (p.size < kGeometrySize) {
    // The error a field-by-field read gives: the type, then the first double the bytes cut.
    return read_out_of_range(p.size < 4U ? 4U : sizeof(double));
  }
  const std::uint32_t type = load_u32(p.data);
  const double degree = load_f64(p.data + 4);
  const double left = load_f64(p.data + 12);
  const double right = load_f64(p.data + 20);
  const double top = load_f64(p.data + 28);
  const double bottom = load_f64(p.data + 36);
  p.data += kGeometrySize;
  p.size -= kGeometrySize;
  gradient.path = type == 1U;
  if (gradient.path) {
    gradient.left = left;
    gradient.right = right;
    gradient.top = top;
    gradient.bottom = bottom;
  } else {
    gradient.degree = degree;
  }
  return Expected<void, Error>::Ok();
}

/// The refusal of a gradient holding `requested` stops, past `kMaxGradientStops`.
Error GradientStopLimit(std::size_t requested) {
  return make_error(FormulonErrorCode::kSecurityResourceLimit, "xlsb gradient fill holds too many stops",
                    limit_context("gradient_stops", requested, kMaxGradientStops));
}

/// BrtFill with `fls` 0x28 ([MS-XLSB] 2.4.681): the pattern colours are
/// ignored, then the geometry, `cNumStop`, and GradientStop (2.5.68) entries.
Expected<void, Error> DecodeGradientFill(ByteSpan& p, FillRecord& rec) {
  std::uint32_t ignored_argb = 0;
  ColorSpec ignored;
  for (int i = 0; i < 2; ++i) {
    RETURN_IF_ERROR(DecodeColor(p, /*unset_argb=*/0U, ignored_argb, ignored));
  }
  rec.has_gradient = true;
  RETURN_IF_ERROR(DecodeGradientGeometry(p, rec.gradient));
  ASSIGN_OR_RETURN(const std::uint32_t stops, read_u32(p));
  if (stops > kMaxGradientStops) {
    return GradientStopLimit(stops);
  }
  for (std::uint32_t i = 0; i < stops; ++i) {
    GradientStop stop;
    RETURN_IF_ERROR(DecodeStatedColor(p, /*unset_argb=*/0U, stop.argb, stop.color));
    ASSIGN_OR_RETURN(stop.position, read_double(p));
    rec.gradient.stops.push_back(stop);
  }
  return Expected<void, Error>::Ok();
}

Expected<void, Error> DecodeFill(ByteSpan payload, StylesTable& table) {
  ByteSpan p = payload;
  auto pattern_or = read_u32(p);
  if (!pattern_or) {
    return make_error(FormulonErrorCode::kIoXlsbRecordTruncated, "xlsb BrtFill pattern truncated",
                      "context=xlsb_styles_reader");
  }
  FillRecord rec;
  if (pattern_or.value() == kBrtFillGradient) {
    RETURN_IF_ERROR(DecodeGradientFill(p, rec));
    table.fills.push_back(std::move(rec));
    return Expected<void, Error>::Ok();
  }
  // Any other `fls` beyond the 19 OOXML pattern values degrades to "no
  // pattern", as an unrecognised `patternType` does on the OOXML side.
  rec.pattern = pattern_or.value() <= 18U ? static_cast<std::uint8_t>(pattern_or.value()) : std::uint8_t{0};
  // A `none` fill carries the placeholder indexed 64 / 65 pair on the wire
  // but no `<fgColor>` / `<bgColor>` in OOXML. Leaving the colours unset
  // keeps the converted `<fill>` identical to the one Excel writes.
  if (rec.pattern != 0U) {
    RETURN_IF_ERROR(DecodePatternColor(p, rec.fg_argb, rec.fg));
    RETURN_IF_ERROR(DecodePatternColor(p, rec.bg_argb, rec.bg));
    // The system background is how the record says the fill chose no background. Excel's .xlsx states it only beside
    // a tinted foreground, and states no foreground either when that is the system one.
    if (rec.bg.kind == ColorSpec::Kind::kIndexed && rec.bg.indexed == kBrtColorBackgroundIndex && rec.fg.tint == 0.0) {
      rec.bg = ColorSpec{};
      rec.bg_argb = 0U;
      if (rec.fg.kind == ColorSpec::Kind::kIndexed && rec.fg.indexed == kBrtColorAutoIndex) {
        rec.fg = ColorSpec{};
        rec.fg_argb = 0U;
      }
    }
  }
  table.fills.push_back(std::move(rec));
  return Expected<void, Error>::Ok();
}

Expected<void, Error> DecodeBorderSide(ByteSpan& p, BorderSide& side) {
  // A side is a style byte and a reserved byte ahead of its colour.
  if (p.size < 2U) {
    return make_error(FormulonErrorCode::kIoXlsbRecordTruncated, "xlsb BrtBorder side truncated",
                      "context=xlsb_styles_reader");
  }
  const std::uint8_t style = p.data[0];
  p.data += 2;
  p.size -= 2;
  // Styles above the 14 OOXML ordinals have no name to serialise to, so
  // they read as `none`, matching `ParseBorderStyle`'s unknown-string case.
  side.style = style <= 13U ? style : std::uint8_t{0};
  std::uint32_t argb = 0;
  ColorSpec spec;
  RETURN_IF_ERROR(DecodeStatedColor(p, /*unset_argb=*/0U, argb, spec));
  // A `none` side has no `<color>` child in OOXML; the wire always carries
  // one, so drop it rather than emit a colour Excel never wrote.
  if (side.style != 0U) {
    side.color_argb = argb;
    side.color = spec;
  }
  return Expected<void, Error>::Ok();
}

Expected<void, Error> DecodeBorder(ByteSpan payload, StylesTable& table) {
  ByteSpan p = payload;
  auto flags_or = read_u8(p);
  if (!flags_or) {
    return make_error(FormulonErrorCode::kIoXlsbRecordTruncated, "xlsb BrtBorder flags truncated",
                      "context=xlsb_styles_reader");
  }
  BorderRecord rec;
  rec.diagonal_down = (flags_or.value() & 0x01U) != 0U;
  rec.diagonal_up = (flags_or.value() & 0x02U) != 0U;
  for (BorderSide* side : {&rec.top, &rec.bottom, &rec.left, &rec.right, &rec.diagonal}) {
    RETURN_IF_ERROR(DecodeBorderSide(p, *side));
  }
  table.borders.push_back(rec);
  return Expected<void, Error>::Ok();
}

Expected<void, Error> DecodeFmt(ByteSpan payload, StylesTable& table) {
  ByteSpan p = payload;
  ASSIGN_OR_RETURN(auto ifmt, read_u16(p));
  ASSIGN_OR_RETURN(auto name, read_xlwidestring(p));
  NumFmtRecord rec;
  rec.id = ifmt;
  rec.format_string_index = static_cast<std::uint32_t>(table.num_fmt_strings.size());
  rec.loaded = true;
  table.num_fmt_strings.push_back(join_escaped_astrals(name));
  table.num_fmts.push_back(rec);
  return Expected<void, Error>::Ok();
}

// BrtStyle record id and its flag bits (fBuiltIn, fHidden, fCustom).
constexpr std::uint16_t kStyleBuiltin = 0x01U;
constexpr std::uint16_t kStyleHidden = 0x02U;
constexpr std::uint16_t kStyleCustom = 0x04U;

Expected<void, Error> DecodeStyle(ByteSpan payload, StylesTable& table) {
  // ixfe u32, the flags u16, the built-in id and outline level u8s, then the name.
  if (payload.size < 8U) {
    return read_out_of_range(payload.size < 4U ? 4U : payload.size < 6U ? 2U : 1U);
  }
  const std::uint32_t xf_id = load_u32(payload.data);
  const std::uint16_t flags = load_u16(payload.data + 4);
  const std::uint8_t builtin_id = payload.data[6];
  const std::uint8_t i_level = payload.data[7];
  ByteSpan p{payload.data + 8, payload.size - 8U};
  ASSIGN_OR_RETURN(auto name, read_xlwidestring(p));
  CellStyleRecord rec;
  rec.name = std::move(name);
  rec.xf_id = xf_id;
  rec.builtin_id = (flags & kStyleBuiltin) != 0U ? builtin_id : CellStyleRecord::kBuiltinIdNone;
  rec.i_level = i_level;
  rec.hidden = (flags & kStyleHidden) != 0U;
  rec.custom_builtin = (flags & kStyleCustom) != 0U;
  table.cell_styles.push_back(std::move(rec));
  return Expected<void, Error>::Ok();
}

/// Bytes in a `BrtXF` payload: five u16 indices, two u8 fields, then the two u16 bit fields.
constexpr std::size_t kXfRecordSize = 16U;

Expected<void, Error> DecodeXf(ByteSpan payload, XfTarget target, StylesTable& table) {
  // 8 x u16: [ixfeParent, numFmtId, fontId, fillId, borderId,
  // trot|indent, flags, xfGrbitAtr]. Field positions are in
  // `io/xlsb/xf_flags.h`, shared with the writer.
  if (payload.size < kXfRecordSize) {
    // The error a field-by-field read gives: the first field the record cuts is a u8 only at bytes 10 and 11.
    return read_out_of_range(payload.size == 10U || payload.size == 11U ? 1U : 2U);
  }
  const std::uint8_t* p = payload.data;
  const std::uint16_t parent = load_u16(p);
  const std::uint16_t num_fmt_id = load_u16(p + 2);
  const std::uint16_t font_id = load_u16(p + 4);
  const std::uint16_t fill_id = load_u16(p + 6);
  const std::uint16_t border_id = load_u16(p + 8);
  const std::uint8_t text_rotation = p[10];
  const std::uint8_t indent = p[11];
  const std::uint16_t flags = load_u16(p + 12);
  const std::uint16_t apply = load_u16(p + 14);
  CellXf xf;
  xf.num_fmt_id = num_fmt_id;
  xf.font_index = font_id;
  xf.fill_index = fill_id;
  xf.border_index = border_id;
  // A `BrtXF` states every field unconditionally, so the OOXML presence
  // bits are derived from the value rather than read: a field holding its
  // schema default is what Excel writes as an omitted attribute, and the
  // `Has*` predicates in `styles.h` apply the same rule to the
  // four attributes whose default is indistinguishable from their value.
  // Reproducing it is what makes a converted `.xlsx` carry the same `<xf>`
  // Excel's own `.xlsx` export of the workbook does.
  xf.horizontal_align = static_cast<std::uint8_t>(flags & kXfHorizontalAlignMask);
  xf.vertical_align = static_cast<std::uint8_t>((flags & kXfVerticalAlignMask) >> kXfVerticalAlignShift);
  xf.wrap_text = (flags & kXfWrapText) != 0U;
  xf.justify_last_line = (flags & kXfJustifyLastLine) != 0U;
  xf.shrink_to_fit = (flags & kXfShrinkToFit) != 0U;
  xf.has_shrink_to_fit = xf.shrink_to_fit;
  // The two-bit field's fourth value names no `readingOrder` and reads as the context order, as an unknown fill
  // pattern reads as none.
  const std::uint32_t reading_order = (flags & kXfReadingOrderMask) >> kXfReadingOrderShift;
  xf.reading_order = reading_order <= 2U ? reading_order : 0U;
  xf.has_reading_order = xf.reading_order != 0U;
  xf.text_rotation = text_rotation;
  xf.has_text_rotation = xf.text_rotation != 0U;
  xf.indent = indent;
  xf.has_indent = xf.indent != 0U;
  xf.quote_prefix = (flags & kXfQuotePrefix) != 0U;
  if ((flags & kXfPivotButton) != 0U) {
    xf.extra_attrs = " pivotButton=\"1\"";
  }
  xf.locked = (flags & kXfLocked) != 0U;
  xf.hidden = (flags & kXfHidden) != 0U;
  // `<protection>` is absent exactly when both halves hold their schema
  // default (locked, not hidden); anything else has to be spelled out, and
  // then both attributes are stated.
  xf.has_protection = !xf.locked || xf.hidden;
  xf.has_locked = xf.has_protection;
  xf.has_hidden = xf.has_protection;
  // On a named-style xf a set bit excludes the group; on a cell xf it applies it.
  const auto groups = static_cast<std::uint16_t>(target == XfTarget::kCellStyleXfs ? ~apply : apply);
  xf.apply_number_format = (groups & kXfApplyNumberFormat) != 0U;
  xf.apply_font = (groups & kXfApplyFont) != 0U;
  xf.apply_fill = (groups & kXfApplyFill) != 0U;
  xf.apply_border = (groups & kXfApplyBorder) != 0U;
  xf.apply_alignment = (groups & kXfApplyAlignment) != 0U;
  xf.apply_protection = (groups & kXfApplyProtection) != 0U;
  switch (target) {
    case XfTarget::kCellStyleXfs:
      // `ixfeParent` on a named-style xf names no record; OOXML omits
      // `xfId` there, which the model spells as the default 0.
      table.cell_style_xfs.push_back(std::move(xf));
      break;
    case XfTarget::kCellXfs:
      if (parent != kXfNoParent) {
        xf.xf_id = parent;
      }
      table.cell_xfs.push_back(std::move(xf));
      break;
    case XfTarget::kNone:
      // A `BrtXF` outside any bracket has no destination table; drop it
      // rather than guessing. Real Excel output never hits this path.
      break;
  }
  return Expected<void, Error>::Ok();
}

/// Wire underline value -> `FontRecord::underline` ordinal; unnamed values read as none.
std::uint8_t UnderlineOrdinal(std::uint16_t wire) {
  for (std::uint8_t ordinal = 1U; ordinal < sizeof(kDxfUnderlineWire); ++ordinal) {
    if (kDxfUnderlineWire[ordinal] == wire) {
      return ordinal;
    }
  }
  return 0U;
}

Expected<void, Error> DecodeDxfBorderSide(ByteSpan& d, BorderSide& side) {
  std::uint32_t argb = 0;
  ColorSpec spec;
  RETURN_IF_ERROR(DecodeStatedColor(d, /*unset_argb=*/0U, argb, spec));
  ASSIGN_OR_RETURN(auto style_or, read_u16(d));
  side.present = true;
  side.style = style_or <= 13U ? static_cast<std::uint8_t>(style_or) : std::uint8_t{0};
  if (side.style != 0U) {
    side.color_argb = argb;
    side.color = spec;
  }
  return Expected<void, Error>::Ok();
}

/// Applies one BrtDXF property to `dxf`; `d` is the property data. A type
/// outside the known table is skipped, as an undecoded record is.
Expected<void, Error> ApplyDxfProp(std::uint16_t type, ByteSpan d, DifferentialFormat& dxf) {
  FontRecord& font = dxf.font;
  FillRecord& fill = dxf.fill;
  BorderRecord& border = dxf.border;
  switch (type) {
    case kDxfPropFillPattern: {
      ASSIGN_OR_RETURN(const std::uint8_t pattern, read_u8(d));
      dxf.has_fill = true;
      fill.pattern = pattern <= 18U ? pattern : std::uint8_t{0};
      fill.pattern_stated = true;
      break;
    }
    case kDxfPropFillFg:
      dxf.has_fill = true;
      return DecodeStatedColor(d, /*unset_argb=*/0U, fill.fg_argb, fill.fg);
    case kDxfPropFillBg:
      dxf.has_fill = true;
      return DecodeStatedColor(d, /*unset_argb=*/0U, fill.bg_argb, fill.bg);
    case kDxfPropFillGradient:
      dxf.has_fill = true;
      fill.has_gradient = true;
      return DecodeGradientGeometry(d, fill.gradient);
    case kDxfPropGradientStop: {
      ASSIGN_OR_RETURN(const std::uint16_t unused, read_u16(d));
      static_cast<void>(unused);
      GradientStop stop;
      ASSIGN_OR_RETURN(stop.position, read_double(d));
      RETURN_IF_ERROR(DecodeStatedColor(d, /*unset_argb=*/0U, stop.argb, stop.color));
      dxf.has_fill = true;
      fill.has_gradient = true;
      if (fill.gradient.stops.size() >= kMaxGradientStops) {
        return GradientStopLimit(fill.gradient.stops.size() + 1U);
      }
      fill.gradient.stops.push_back(stop);
      break;
    }
    case kDxfPropFontColor:
      dxf.has_font = true;
      return DecodeStatedColor(d, /*unset_argb=*/font.color_argb, font.color_argb, font.color);
    case kDxfPropBorderTop:
      dxf.has_border = true;
      return DecodeDxfBorderSide(d, border.top);
    case kDxfPropBorderBottom:
      dxf.has_border = true;
      return DecodeDxfBorderSide(d, border.bottom);
    case kDxfPropBorderLeft:
      dxf.has_border = true;
      return DecodeDxfBorderSide(d, border.left);
    case kDxfPropBorderRight:
      dxf.has_border = true;
      return DecodeDxfBorderSide(d, border.right);
    case kDxfPropBorderDiagonal:
      dxf.has_border = true;
      return DecodeDxfBorderSide(d, border.diagonal);
    case kDxfPropDiagonalUp:
    case kDxfPropDiagonalDown: {
      ASSIGN_OR_RETURN(const std::uint8_t flag, read_u8(d));
      dxf.has_border = true;
      (type == kDxfPropDiagonalUp ? border.diagonal_up : border.diagonal_down) = flag != 0U;
      break;
    }
    case kDxfPropFontName: {
      ASSIGN_OR_RETURN(auto name, read_short_widestring(d));
      dxf.has_font = true;
      font.name = std::move(name);
      break;
    }
    case kDxfPropFontWeight: {
      ASSIGN_OR_RETURN(const std::uint16_t weight, read_u16(d));
      dxf.has_font = true;
      font.has_bold = true;
      font.bold = weight >= 550U;
      break;
    }
    case kDxfPropUnderline: {
      ASSIGN_OR_RETURN(const std::uint16_t wire, read_u16(d));
      dxf.has_font = true;
      font.underline = UnderlineOrdinal(wire);
      break;
    }
    case kDxfPropVertAlign: {
      ASSIGN_OR_RETURN(const std::uint16_t align, read_u16(d));
      dxf.has_font = true;
      font.vert_align = (align == 1U || align == 2U) ? static_cast<std::uint8_t>(align) : std::uint8_t{0};
      break;
    }
    case kDxfPropItalic: {
      ASSIGN_OR_RETURN(const std::uint8_t flag, read_u8(d));
      dxf.has_font = true;
      font.has_italic = true;
      font.italic = flag != 0U;
      break;
    }
    case kDxfPropStrike: {
      ASSIGN_OR_RETURN(const std::uint8_t flag, read_u8(d));
      dxf.has_font = true;
      font.has_strike = true;
      font.strike = flag != 0U;
      break;
    }
    case kDxfPropOutline:
    case kDxfPropShadow:
    case kDxfPropCondense:
    case kDxfPropExtend: {
      ASSIGN_OR_RETURN(const std::uint8_t flag, read_u8(d));
      dxf.has_font = true;
      auto [stated, on] = type == kDxfPropOutline    ? std::tie(font.has_outline, font.outline)
                          : type == kDxfPropShadow   ? std::tie(font.has_shadow, font.shadow)
                          : type == kDxfPropCondense ? std::tie(font.has_condense, font.condense)
                                                     : std::tie(font.has_extend, font.extend);
      stated = true;
      on = flag != 0U;
      break;
    }
    case kDxfPropFontSize: {
      ASSIGN_OR_RETURN(const std::uint32_t twips, read_u32(d));
      dxf.has_font = true;
      font.has_size = true;
      font.size = static_cast<double>(twips) / kTwipsPerPoint;
      break;
    }
    case kDxfPropNumFmtId: {
      ASSIGN_OR_RETURN(const std::uint16_t id, read_u16(d));
      dxf.has_num_fmt = true;
      dxf.num_fmt_id = id;
      dxf.num_fmt_loaded = true;
      break;
    }
    case kDxfPropNumFmtCode: {
      ASSIGN_OR_RETURN(auto code, read_short_widestring(d));
      dxf.has_num_fmt = true;
      dxf.num_fmt_code = join_escaped_astrals(code);
      dxf.num_fmt_loaded = true;
      break;
    }
    default:
      break;
  }
  return Expected<void, Error>::Ok();
}

Expected<void, Error> DecodeDxf(ByteSpan payload, StylesTable& table) {
  // The leading flags and reserved words carry nothing the model holds; the property count follows them.
  if (payload.size < 6U) {
    return read_out_of_range(2U);
  }
  const std::uint16_t count = load_u16(payload.data + 4);
  ByteSpan p{payload.data + 6, payload.size - 6U};
  DifferentialFormat dxf;
  // A differential font without `<sz>` leaves the size unchanged, and a fill
  // without the pattern property leaves the pattern out.
  dxf.font.has_size = false;
  dxf.fill.pattern_stated = false;
  // A differential border states only the edges it has a property for.
  for (BorderSide* side :
       {&dxf.border.left, &dxf.border.right, &dxf.border.top, &dxf.border.bottom, &dxf.border.diagonal}) {
    side->present = false;
  }
  for (std::uint16_t i = 0; i < count; ++i) {
    // Each property opens with its u16 type and its u16 size, header included.
    if (p.size < 4U) {
      return read_out_of_range(2U);
    }
    const std::uint16_t type = load_u16(p.data);
    const std::uint16_t size = load_u16(p.data + 2);
    p.data += 4;
    p.size -= 4U;
    if (size < 4U || static_cast<std::size_t>(size) - 4U > p.size) {
      return make_error(FormulonErrorCode::kIoXlsbRecordTruncated, "xlsb BrtDXF property truncated",
                        "context=xlsb_styles_reader");
    }
    const ByteSpan data{p.data, static_cast<std::size_t>(size) - 4U};
    p.data += data.size;
    p.size -= data.size;
    RETURN_IF_ERROR(ApplyDxfProp(type, data, dxf));
  }
  table.dxfs.push_back(std::move(dxf));
  return Expected<void, Error>::Ok();
}

}  // namespace

namespace {

/// Decodes the custom table styles block: BrtBeginTableStyles (count, default table and PivotTable style names),
/// then per style BrtBeginTableStyle (u16 flags, u32 element count, name) and its BrtTableStyleElement records (u32
/// type, u32 size, u32 dxf). An element of an unknown type is left out.
Expected<void, Error> DecodeTableStyleRecord(const XlsbRecord& rec, StylesTable& table) {
  ByteSpan p = rec.payload;
  TableStylesSection& section = table.table_styles;
  if (rec.type == kBrtBeginTableStyles) {
    ASSIGN_OR_RETURN(const std::uint32_t count, read_u32(p));
    (void)count;
    ASSIGN_OR_RETURN(section.default_table_style, read_xlwidestring(p));
    ASSIGN_OR_RETURN(section.default_pivot_style, read_xlwidestring(p));
    section.present = true;
  } else if (rec.type == kBrtBeginTableStyle) {
    ASSIGN_OR_RETURN(const std::uint16_t flags, read_u16(p));
    ASSIGN_OR_RETURN(const std::uint32_t count, read_u32(p));
    (void)count;
    CustomTableStyle& style = section.styles.emplace_back();
    ASSIGN_OR_RETURN(style.name, read_xlwidestring(p));
    style.pivot = (flags & kTableStyleIsPivot) != 0U;
    style.table = (flags & kTableStyleIsTable) != 0U;
  } else if (rec.type == kBrtTableStyleElement && !section.styles.empty()) {
    // The type, size and dxf index, each a u32.
    if (p.size < 12U) {
      return read_out_of_range(4U);
    }
    const std::uint32_t type = load_u32(p.data);
    const std::uint32_t size = load_u32(p.data + 4);
    const std::uint32_t dxf = load_u32(p.data + 8);
    if (type < kTableStyleElementTypes.size()) {
      TableStyleElement& element = section.styles.back().elements.emplace_back();
      element.type = std::string(kTableStyleElementTypes[type]);
      element.size = size;
      element.dxf_id = dxf;
    }
  }
  return Expected<void, Error>::Ok();
}

/// Appends the `<color>` element a BrtMRUColor describes to `out`.
Expected<void, Error> DecodeRecentColor(ByteSpan payload, std::string& out) {
  std::uint32_t argb = 0U;
  ColorSpec spec;
  RETURN_IF_ERROR(DecodeColor(payload, /*unset_argb=*/0xFF000000U, argb, spec));
  if (spec.kind == ColorSpec::Kind::kNone) {
    spec.kind = ColorSpec::Kind::kAuto;
  }
  out.append("<color");
  append_color_spec_attrs(out, spec, argb);
  out.append("/>");
  return Expected<void, Error>::Ok();
}

}  // namespace

Expected<StylesTable, Error> read_styles_bin(ByteSpan bytes) {
  StylesTable table;
  std::string recent_colors;
  XfTarget xf_target = XfTarget::kNone;
  ByteSpan cursor = bytes;
  while (cursor.size > 0) {
    ASSIGN_OR_RETURN(auto rec_or, read_record(cursor));
    const XlsbRecord& rec = rec_or;
    if (rec.type == kBrtBeginTableStyles || rec.type == kBrtBeginTableStyle || rec.type == kBrtTableStyleElement) {
      RETURN_IF_ERROR(DecodeTableStyleRecord(rec, table));
      continue;
    }
    if (rec.type == kBrtDxf) {
      RETURN_IF_ERROR(DecodeDxf(rec.payload, table));
      continue;
    }
    if (rec.type == kBrtStyle) {
      RETURN_IF_ERROR(DecodeStyle(rec.payload, table));
      continue;
    }
    if (rec.type == kBrtMRUColor) {
      RETURN_IF_ERROR(DecodeRecentColor(rec.payload, recent_colors));
      continue;
    }
    if (rec.type == kBrtIndexedColor) {
      // A short entry still takes its slot, so later palette indexes stay aligned.
      std::uint8_t c[4] = {0U, 0U, 0U, 0xFFU};
      std::copy_n(rec.payload.data, std::min<std::size_t>(rec.payload.size, 4U), c);
      table.indexed_colors.push_back((std::uint32_t{c[3]} << 24U) | (std::uint32_t{c[0]} << 16U) |
                                     (std::uint32_t{c[1]} << 8U) | std::uint32_t{c[2]});
      continue;
    }
    switch (static_cast<XlsbRecordType>(rec.type)) {
      case XlsbRecordType::BrtFmt: {
        RETURN_IF_ERROR(DecodeFmt(rec.payload, table));
        break;
      }
      case XlsbRecordType::BrtFont: {
        RETURN_IF_ERROR(DecodeFont(rec.payload, table));
        break;
      }
      case XlsbRecordType::BrtFill: {
        RETURN_IF_ERROR(DecodeFill(rec.payload, table));
        break;
      }
      case XlsbRecordType::BrtBorder: {
        RETURN_IF_ERROR(DecodeBorder(rec.payload, table));
        break;
      }
      case XlsbRecordType::BrtBeginCellStyleXFs:
        xf_target = XfTarget::kCellStyleXfs;
        break;
      case XlsbRecordType::BrtEndCellStyleXFs:
        xf_target = XfTarget::kNone;
        break;
      case XlsbRecordType::BrtBeginCellXFs:
        xf_target = XfTarget::kCellXfs;
        break;
      case XlsbRecordType::BrtEndCellXFs:
        xf_target = XfTarget::kNone;
        break;
      case XlsbRecordType::BrtXF: {
        RETURN_IF_ERROR(DecodeXf(rec.payload, xf_target, table));
        break;
      }
      default:
        break;
    }
  }
  if (!recent_colors.empty()) {
    table.colors_xml = "<colors><mruColors>" + recent_colors + "</mruColors></colors>";
  }
  // Empty-document contract mirrors `io::read_styles`: every consumer
  // indexes `cell_xfs[xf_index]` / `fonts[font_index]` / etc. without a
  // bounds check once `xf_index` itself has been validated, so a part
  // that carried none of the relevant records still needs a resolvable
  // default row in each vector.
  if (table.fonts.empty()) {
    table.fonts.push_back(FontRecord{});
  }
  if (table.fills.empty()) {
    table.fills.push_back(FillRecord{});
  }
  if (table.borders.empty()) {
    table.borders.push_back(BorderRecord{});
  }
  if (table.cell_xfs.empty()) {
    table.cell_xfs.push_back(CellXf{});
  }
  normalize_style_indices(table);
  return table;
}

}  // namespace xlsb
}  // namespace io
}  // namespace formulon
