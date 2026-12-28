//
// Implementation of the styles writer.

#include "io/styles_writer.h"

#include <cmath>
#include <cstddef>
#include <cstdint>
#include <cstring>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "cell_style_save_plan.h"
#include "color_resolve.h"
#include "io/color_spec_xml.h"
#include "io/dxf_save_plan.h"
#include "io/num_fmt_astral.h"
#include "io/num_fmt_save_plan.h"
#include "io/ooxml_defs.h"
#include "io/styles_reader.h"
#include "io/styles_vocab.h"
#include "io/xml_utils.h"
#include "styles.h"
#include "utils/number_text.h"
#include "utils/xsd_bool.h"

namespace formulon {
namespace io {
namespace {

// The XML declaration comes from `xml_utils.h`, which every part writer
// shares so the prologue stays byte-identical across the package.

void AppendArgb(std::string& out, std::uint32_t argb) {
  char buf[12];
  format_hex(buf, sizeof(buf), argb, 8, true);
  out.append(buf);
}

/// Emits a self-closing colour element (`<color>`, `<fgColor>`, or
/// `<bgColor>`) from a colour spec, using `tag` as the element name.
///
/// When the spec carries no explicit kind (`kNone`) — e.g. a record built
/// programmatically through the bindings that sets only its sibling
/// `*_argb` field — emits `rgb="<fallback>"`. For every non-`kNone` kind,
/// the selector is authoritative and the sibling is not used to resolve a
/// theme, indexed, or auto colour.
void AppendColor(std::string& out, const char* tag, const ColorSpec& spec, std::uint32_t fallback_argb) {
  out.push_back('<');
  out.append(tag);
  append_color_spec_attrs(out, spec, fallback_argb);
  out.append("/>");
}

const char* HorizontalAlignName(std::uint8_t v) {
  return kHorizontalAlignNames[v < kHorizontalAlignCount ? v : 0];
}

const char* VerticalAlignName(std::uint8_t v) {
  return kVerticalAlignNames[v < kVerticalAlignCount ? v : 2];
}

const char* FontSchemeName(std::uint8_t v) {
  // 0 = no theme link; emit no element.
  return v != 0 && v < kFontSchemeCount ? kFontSchemeNames[v] : nullptr;
}

/// Emits the trailing `<family>` / `<charset>` / `<scheme>` children in the
/// order Excel writes them, so a re-saved `<font>` is byte-comparable with
/// its source. A zero family or charset is absent and is not written.
void AppendFontFamilyCharsetScheme(std::string& out, const FontRecord& f) {
  if (f.has_family && f.family != 0U) {
    out.append("<family");
    append_xml_attr_uint(out, "val", f.family);
    out.append("/>");
  }
  if (f.has_charset && f.charset != 0U) {
    out.append("<charset");
    append_xml_attr_uint(out, "val", f.charset);
    out.append("/>");
  }
  if (const char* sname = FontSchemeName(f.scheme); sname != nullptr) {
    out.append("<scheme");
    append_xml_attr(out, "val", sname);
    out.append("/>");
  }
}

const char* FillPatternName(std::uint8_t v) {
  return kFillPatternNames[v < kFillPatternCount ? v : 0];
}

const char* BorderStyleName(std::uint8_t v) {
  // 0 = none; emit no style attribute.
  return v != 0 && v < kBorderStyleCount ? kBorderStyleNames[v] : nullptr;
}

// A differential border (`keeps_absent`) writes only the sides it states; the `<borders>` list writes all five.
void AppendBorderSide(std::string& out, const char* tag, const BorderSide& side, bool keeps_absent) {
  if (keeps_absent && !side.present && side.style == 0 && !has_color(side.color, side.color_argb)) {
    return;
  }
  out.append("<");
  out.append(tag);
  const char* style = BorderStyleName(side.style);
  if (style != nullptr) {
    append_xml_attr(out, "style", style);
  }
  if (has_color(side.color, side.color_argb)) {
    out.append(">");
    AppendColor(out, "color", side.color, side.color_argb);
    out.append("</");
    out.append(tag);
    out.append(">");
  } else {
    out.append("/>");
  }
}

// Inline style fragments (used by both `<dxf>` records and, for fills and
// borders, the section writers). Declared ahead of the section writers that
// reuse them; defined below alongside the other fragment emitters.
void AppendFillFragment(std::string& out, const FillRecord& fill);
void AppendBorderFragment(std::string& out, const BorderRecord& b, bool keeps_absent);

// A cell font writes true bare and omits false; a dxf font keeps an explicit false as `val="0"`, which turns
// the flag off over the cell's font (Excel 16.118).
void AppendFontToggle(std::string& out, std::string_view name, bool was_explicit, bool value, bool keeps_false) {
  if (!value && !(was_explicit && keeps_false)) {
    return;
  }
  out.push_back('<');
  out.append(name);
  if (!value) {
    emit_xsd_bool_attr(out, "val", false);
  }
  out.append("/>");
}

/// `<u>` / `<vertAlign>`: a set value writes its name; value 0 (none / baseline) is written only where an explicit
/// false would be (see AppendFontToggle).
template <std::size_t N>
void AppendFontEnum(std::string& out, std::string_view name, const char* const (&names)[N], bool was_explicit,
                    std::uint8_t value, bool keeps_false) {
  if (value >= N || (value == 0U && !(was_explicit && keeps_false))) {
    return;
  }
  out.push_back('<');
  out.append(name);
  append_xml_attr(out, "val", names[value]);
  out.append("/>");
}

void AppendFontCondenseExtendOutlineShadow(std::string& out, const FontRecord& f, bool keeps_false) {
  AppendFontToggle(out, "condense", f.has_condense, f.condense, keeps_false);
  AppendFontToggle(out, "extend", f.has_extend, f.extend, keeps_false);
  AppendFontToggle(out, "outline", f.has_outline, f.outline, keeps_false);
  AppendFontToggle(out, "shadow", f.has_shadow, f.shadow, keeps_false);
}

void AppendFontSize(std::string& out, double size) {
  const double emitted_size = std::isfinite(size) && size >= 0.0 ? size : FontRecord{}.size;
  out.append("<sz");
  append_xml_attr_number(out, "val", emitted_size);
  out.append("/>");
}

void AppendNumFmts(std::string& out, const NumFmtSavePlan& num_fmt_plan) {
  const std::vector<NumFmtSavePlan::Record>& records = num_fmt_plan.records();
  if (records.empty()) {
    return;
  }
  append_xml_open_counted(out, "  <numFmts", records.size());
  out.push_back('\n');
  for (const NumFmtSavePlan::Record& n : records) {
    out.append("    <numFmt");
    append_xml_attr_uint(out, "numFmtId", n.id);
    append_xml_attr(out, "formatCode", xlsx_format_code_text(n.code));
    out.append("/>\n");
  }
  out.append("  </numFmts>\n");
}

// The record counts a styles part actually emits. Every section falls
// back to a single synthesised default when its vector is empty, so the
// emitted count is `max(1, size())` and index 0 always resolves.
struct StyleTableCounts {
  std::size_t fonts;
  std::size_t fills;
  std::size_t borders;
  std::size_t cell_style_xfs;
};

StyleTableCounts EmittedCounts(const StylesTable& table) {
  const auto at_least_one = [](std::size_t n) { return n == 0U ? std::size_t{1} : n; };
  return StyleTableCounts{at_least_one(table.fonts.size()), at_least_one(table.fills.size()),
                          at_least_one(table.borders.size()), at_least_one(table.cell_style_xfs.size())};
}

// Opens a `<fonts>` / `<fills>` / `<borders>` list. The list always carries
// at least one entry (the default), so the count is never 0.
void AppendRecordListOpen(std::string& out, std::string_view tag, std::size_t record_count) {
  out.append("  <");
  append_xml_open_counted(out, tag, record_count == 0U ? std::size_t{1} : record_count);
  out.push_back('\n');
}

/// Font children in schema order. An empty `f.name` emits `default_name` (omitted when that is empty);
/// `keeps_false` writes an explicit false flag as `val="0"` (see AppendFontToggle).
void AppendFontBody(std::string& out, const FontRecord& f, bool always_size, std::string_view default_name,
                    std::string_view name_tag, bool keeps_false) {
  AppendFontToggle(out, "b", f.has_bold, f.bold, keeps_false);
  AppendFontToggle(out, "i", f.has_italic, f.italic, keeps_false);
  AppendFontToggle(out, "strike", f.has_strike, f.strike, keeps_false);
  AppendFontCondenseExtendOutlineShadow(out, f, keeps_false);
  AppendFontEnum(out, "u", kUnderlineNames, f.has_underline, f.underline, keeps_false);
  AppendFontEnum(out, "vertAlign", kVertAlignNames, f.has_vert_align, f.vert_align, keeps_false);
  if (always_size || f.has_size) {
    AppendFontSize(out, f.size);
  }
  // No `<color>` leaves the colour automatic / unchanged; 0xFF000000 is the sentinel an unstated colour carries.
  if (f.color.kind != ColorSpec::Kind::kNone || f.color_argb != 0xFF000000U) {
    AppendColor(out, "color", f.color, f.color_argb);
  }
  const std::string_view name = f.name.empty() ? default_name : std::string_view(f.name);
  if (!name.empty()) {
    out.push_back('<');
    out.append(name_tag);
    append_xml_attr(out, "val", name);
    out.append("/>");
  }
  AppendFontFamilyCharsetScheme(out, f);
}

void AppendFonts(std::string& out, const std::vector<FontRecord>& fonts) {
  AppendRecordListOpen(out, "fonts", fonts.size());
  if (fonts.empty()) {
    out.append("    <font><sz val=\"11\"/><name val=\"Calibri\"/></font>\n");
  } else {
    for (const FontRecord& f : fonts) {
      // Excel saves a cell font's automatic colour as no colour.
      FontRecord unstated;
      if (f.color.kind == ColorSpec::Kind::kAuto) {
        unstated = f;
        unstated.color = ColorSpec{};
        unstated.color_argb = 0xFF000000U;
      }
      out.append("    <font>");
      AppendFontBody(out, f.color.kind == ColorSpec::Kind::kAuto ? unstated : f, /*always_size=*/true, "Calibri",
                     "name", /*keeps_false=*/false);
      out.append("</font>\n");
    }
  }
  out.append("  </fonts>\n");
}

void AppendFills(std::string& out, const StylesTable& table) {
  AppendRecordListOpen(out, "fills", table.fills.size());
  if (table.fills.empty()) {
    out.append("    <fill><patternFill patternType=\"none\"/></fill>\n");
  } else {
    for (const FillRecord& fill : table.fills) {
      out.append("    ");
      AppendFillFragment(out, fill);
      out.append("\n");
    }
  }
  out.append("  </fills>\n");
}

void AppendBorders(std::string& out, const StylesTable& table) {
  AppendRecordListOpen(out, "borders", table.borders.size());
  if (table.borders.empty()) {
    out.append("    <border/>\n");
  } else {
    for (const BorderRecord& b : table.borders) {
      out.append("    ");
      AppendBorderFragment(out, b, /*keeps_absent=*/false);
      out.push_back('\n');
    }
  }
  out.append("  </borders>\n");
}

// Emits one `<xf>`. `bounds` carries the record counts this same styles
// part is emitting for `<fonts>` / `<fills>` / `<borders>` /
// `<cellStyleXfs>`; every id is checked against them because a malformed
// in-memory reference must not produce a dangling OOXML relationship.
// Keeping this normalization local to serialization leaves the caller's
// model byte-for-byte unchanged.
// `xf_id` is the written `xfId`, absent for a `<cellStyleXfs>` entry. `parent`
// is the style xf a cell xf names, null for a style xf, which writes `apply*="0"` for each group it excludes.
void AppendXfBody(std::string& out, const CellXf& xf, std::optional<std::uint32_t> xf_id, const CellXf* parent,
                  const StyleTableCounts& bounds) {
  const auto in_bounds = [](std::uint32_t index, std::size_t count) { return index < count ? index : 0U; };
  out.append("    <xf");
  append_xml_attr_uint(out, "numFmtId", xf.num_fmt_id);
  append_xml_attr_uint(out, "fontId", in_bounds(xf.font_index, bounds.fonts));
  append_xml_attr_uint(out, "fillId", in_bounds(xf.fill_index, bounds.fills));
  append_xml_attr_uint(out, "borderId", in_bounds(xf.border_index, bounds.borders));
  if (xf_id.has_value()) {
    append_xml_attr_uint(out, "xfId", *xf_id);
  }
  auto append_apply = [&out](const char* name, bool value) {
    if (value) {
      emit_xsd_bool_attr(out, name, true);
    }
  };
  if (parent == nullptr) {
    auto append_excluded = [&out](const char* name, bool included) {
      if (!included) {
        emit_xsd_bool_attr(out, name, false);
      }
    };
    append_excluded("applyNumberFormat", xf.apply_number_format);
    append_excluded("applyFont", xf.apply_font);
    append_excluded("applyFill", xf.apply_fill);
    append_excluded("applyBorder", xf.apply_border);
    append_excluded("applyAlignment", xf.apply_alignment);
    append_excluded("applyProtection", xf.apply_protection);
  } else {
    const CellXfApplyFlags apply = effective_apply_flags(xf, *parent);
    append_apply("applyNumberFormat", apply.number_format);
    append_apply("applyFont", apply.font);
    append_apply("applyFill", apply.fill);
    append_apply("applyBorder", apply.border);
    append_apply("applyAlignment", apply.alignment);
    append_apply("applyProtection", apply.protection);
  }
  append_apply("quotePrefix", xf.quote_prefix);
  out.append(xf.extra_attrs);
  const bool has_alignment = HasAlignment(xf);
  if (!has_alignment && !xf.has_protection && xf.trailing_children_xml.empty()) {
    out.append("/>\n");
    return;
  }
  out.append(">");
  if (has_alignment) {
    append_alignment_element(out, xf);
  }
  if (xf.has_protection) {
    // Child order in CT_Xf is alignment then protection.
    append_protection_element(out, xf);
  }
  out.append(xf.trailing_children_xml);
  out.append("</xf>\n");
}

// `xf` with the number-format id the save writes it with.
CellXf SavedXf(const CellXf& xf, const NumFmtSavePlan& num_fmt_plan) {
  CellXf written = xf;
  written.num_fmt_id = num_fmt_plan.xf_num_fmt_id(xf.num_fmt_id);
  return written;
}

void AppendCellStyleXfs(std::string& out, const StylesTable& table, const CellStyleSavePlan* style_plan,
                        const NumFmtSavePlan& num_fmt_plan) {
  // OOXML packages produced by Excel always carry the base named-style xf,
  // even when the in-memory model has never declared a named style. Keep
  // this normalization local to the writer so serializing a table remains a
  // const operation and callers can still observe an empty model afterwards.
  if (table.cell_style_xfs.empty()) {
    out.append("  <cellStyleXfs count=\"1\">\n");
    out.append("    <xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/>\n");
    out.append("  </cellStyleXfs>\n");
    return;
  }
  append_xml_open_counted(out, "  <cellStyleXfs",
                          style_plan != nullptr ? style_plan->style_xf_order().size() : table.cell_style_xfs.size());
  out.push_back('\n');
  const StyleTableCounts bounds = EmittedCounts(table);
  if (style_plan != nullptr) {
    for (const std::uint32_t x : style_plan->style_xf_order()) {
      AppendXfBody(out, SavedXf(table.cell_style_xfs[x], num_fmt_plan), std::nullopt, nullptr, bounds);
    }
  } else {
    for (const CellXf& xf : table.cell_style_xfs) {
      AppendXfBody(out, SavedXf(xf, num_fmt_plan), std::nullopt, nullptr, bounds);
    }
  }
  out.append("  </cellStyleXfs>\n");
}

void AppendCellXfs(std::string& out, const StylesTable& table, const CellStyleSavePlan* style_plan,
                   const NumFmtSavePlan& num_fmt_plan) {
  std::size_t count = table.cell_xfs.size();
  if (count == 0U) {
    count = 1U;
  } else if (style_plan != nullptr) {
    count = style_plan->cell_xf_order().size();
  }
  append_xml_open_counted(out, "  <cellXfs", count);
  out.push_back('\n');
  if (table.cell_xfs.empty()) {
    out.append("    <xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/>\n");
  } else {
    const StyleTableCounts bounds = EmittedCounts(table);
    if (style_plan != nullptr) {
      for (const std::uint32_t c : style_plan->cell_xf_order()) {
        const CellXf& xf = table.cell_xfs[c];
        const std::uint32_t parent = style_plan->cell_xf_parent(xf.xf_id);
        const CellXf parent_xf =
            SavedXf(cell_style_xf_or_default(table, style_plan->style_xf_order()[parent]), num_fmt_plan);
        AppendXfBody(out, SavedXf(xf, num_fmt_plan), parent, &parent_xf, bounds);
      }
    } else {
      for (const CellXf& xf : table.cell_xfs) {
        const std::uint32_t parent = xf.xf_id < bounds.cell_style_xfs ? xf.xf_id : 0U;
        const CellXf parent_xf = SavedXf(cell_style_xf_or_default(table, parent), num_fmt_plan);
        AppendXfBody(out, SavedXf(xf, num_fmt_plan), parent, &parent_xf, bounds);
      }
    }
  }
  out.append("  </cellXfs>\n");
}

void AppendCellStyle(std::string& out, const CellStyleRecord& cs, std::uint32_t xf_id) {
  out.append("    <cellStyle");
  append_xml_attr(out, "name", cs.name);
  append_xml_attr_uint(out, "xfId", xf_id);
  if (cs.builtin_id != CellStyleRecord::kBuiltinIdNone) {
    append_xml_attr_uint(out, "builtinId", cs.builtin_id);
  }
  if (cs.i_level != 0U) {
    append_xml_attr_uint(out, "iLevel", cs.i_level);
  }
  if (cs.hidden) {
    emit_xsd_bool_attr(out, "hidden", true);
  }
  if (cs.custom_builtin) {
    emit_xsd_bool_attr(out, "customBuiltin", true);
  }
  out.append("/>\n");
}

void AppendCellStyles(std::string& out, const StylesTable& table, const CellStyleSavePlan* style_plan) {
  if (style_plan != nullptr) {
    append_xml_open_counted(out, "  <cellStyles", style_plan->cell_styles().size());
    out.push_back('\n');
    for (const CellStyleRecord& cs : style_plan->cell_styles()) {
      AppendCellStyle(out, cs, cs.xf_id);
    }
    out.append("  </cellStyles>\n");
    return;
  }
  // A synthesized cellStyleXfs base requires a matching Normal style. If
  // callers supplied other styles while leaving the xf table empty, retain
  // those records and append Normal so their source ordering is unchanged.
  const bool synthesize_normal = table.cell_style_xfs.empty();
  bool has_normal = false;
  if (synthesize_normal) {
    for (const CellStyleRecord& cs : table.cell_styles) {
      if (cs.name == "Normal") {
        has_normal = true;
        break;
      }
    }
  }
  if (table.cell_styles.empty() && !synthesize_normal) {
    return;
  }
  const std::size_t extra = synthesize_normal && !has_normal ? 1U : 0U;
  append_xml_open_counted(out, "  <cellStyles", table.cell_styles.size() + extra);
  out.push_back('\n');
  const std::size_t style_xf_count = table.cell_style_xfs.empty() ? 1U : table.cell_style_xfs.size();
  for (const CellStyleRecord& cs : table.cell_styles) {
    AppendCellStyle(out, cs, cs.xf_id < style_xf_count ? cs.xf_id : 0U);
  }
  if (extra != 0U) {
    out.append("    <cellStyle name=\"Normal\" xfId=\"0\" builtinId=\"0\"/>\n");
  }
  out.append("  </cellStyles>\n");
}

/// Emits `<tableStyles>` when the source carried it or a custom style exists.
void AppendTableStyles(std::string& out, const StylesTable& table) {
  const TableStylesSection& section = table.table_styles;
  if (!section.present && section.styles.empty()) {
    return;
  }
  out.append("  <tableStyles");
  append_xml_attr_uint(out, "count", section.styles.size());
  if (!section.default_table_style.empty()) {
    append_xml_attr(out, "defaultTableStyle", section.default_table_style);
  }
  if (!section.default_pivot_style.empty()) {
    append_xml_attr(out, "defaultPivotStyle", section.default_pivot_style);
  }
  out.append(section.extra_attrs);
  if (section.styles.empty()) {
    out.append("/>\n");
    return;
  }
  out.append(">\n");
  for (const CustomTableStyle& style : section.styles) {
    out.append("    <tableStyle");
    append_xml_attr(out, "name", style.name);
    if (!style.pivot) {
      emit_xsd_bool_attr(out, "pivot", false);
    }
    if (!style.table) {
      emit_xsd_bool_attr(out, "table", false);
    }
    append_xml_attr_uint(out, "count", style.elements.size());
    out.append(style.extra_attrs);
    if (style.elements.empty()) {
      out.append("/>\n");
      continue;
    }
    out.append(">");
    for (const TableStyleElement& element : style.elements) {
      out.append("<tableStyleElement");
      append_xml_attr(out, "type", element.type);
      if (element.size != 1U) {
        append_xml_attr_uint(out, "size", element.size);
      }
      if (element.dxf_id.has_value()) {
        append_xml_attr_uint(out, "dxfId", *element.dxf_id);
      }
      out.append(element.extra_attrs);
      out.append("/>");
    }
    out.append("</tableStyle>\n");
  }
  out.append("  </tableStyles>\n");
}

/// Emits `<colors>`: the `<indexedColors>` palette followed by the other
/// retained children (`colors_xml` is a `<colors>` element holding them).
void AppendColors(std::string& out, const StylesTable& table) {
  constexpr std::string_view kOpen = "<colors>";
  constexpr std::string_view kClose = "</colors>";
  if (table.indexed_colors.empty() && table.colors_xml.empty()) {
    return;
  }
  out.append("  <colors>");
  if (!table.indexed_colors.empty()) {
    out.append("<indexedColors>");
    for (const std::uint32_t argb : table.indexed_colors) {
      out.append("<rgbColor rgb=\"");
      AppendArgb(out, argb);
      out.append("\"/>");
    }
    out.append("</indexedColors>");
  }
  if (table.colors_xml.size() > kOpen.size() + kClose.size()) {
    out.append(table.colors_xml, kOpen.size(), table.colors_xml.size() - kOpen.size() - kClose.size());
  }
  out.append("</colors>\n");
}

/// Appends `f` as a `<font>`, or with `tag` and `name_tag` as a rich-text run's `<rPr>` / `<rFont>`.
void AppendFontFragment(std::string& out, const FontRecord& f, std::string_view tag = "font",
                        std::string_view name_tag = "name") {
  out.push_back('<');
  out.append(tag);
  out.push_back('>');
  AppendFontBody(out, f, /*always_size=*/false, /*default_name=*/{}, name_tag, /*keeps_false=*/true);
  out.append("</");
  out.append(tag);
  out.push_back('>');
}

void append_double_bits(std::string& out, double value) {
  std::uint64_t bits = 0;
  std::memcpy(&bits, &value, sizeof(bits));
  for (int shift = 0; shift < 64; shift += 8) {
    out.push_back(static_cast<char>((bits >> shift) & 0xFFU));
  }
}

void AppendGradientFill(std::string& out, const GradientFill& gradient) {
  out.append("<gradientFill");
  if (gradient.path) {
    append_xml_attr(out, "type", "path");
  }
  if (gradient.degree != 0.0) {
    append_xml_attr_number(out, "degree", gradient.degree);
  }
  if (gradient.left != 0.0) {
    append_xml_attr_number(out, "left", gradient.left);
  }
  if (gradient.right != 0.0) {
    append_xml_attr_number(out, "right", gradient.right);
  }
  if (gradient.top != 0.0) {
    append_xml_attr_number(out, "top", gradient.top);
  }
  if (gradient.bottom != 0.0) {
    append_xml_attr_number(out, "bottom", gradient.bottom);
  }
  if (gradient.stops.empty()) {
    out.append("/>");
    return;
  }
  out.append(">");
  for (const GradientStop& stop : gradient.stops) {
    out.append("<stop");
    append_xml_attr_number(out, "position", stop.position);
    out.append(">");
    AppendColor(out, "color", stop.color, stop.argb);
    out.append("</stop>");
  }
  out.append("</gradientFill>");
}

void AppendFillFragment(std::string& out, const FillRecord& fill) {
  if (fill.has_gradient) {
    out.append("<fill>");
    AppendGradientFill(out, fill.gradient);
    out.append("</fill>");
    return;
  }
  out.append("<fill><patternFill");
  if (fill.pattern_stated) {
    append_xml_attr(out, "patternType", FillPatternName(fill.pattern));
  }
  const bool has_fg = has_color(fill.fg, fill.fg_argb);
  const bool has_bg = has_color(fill.bg, fill.bg_argb);
  if (has_fg || has_bg) {
    out.append(">");
    if (has_fg) {
      AppendColor(out, "fgColor", fill.fg, fill.fg_argb);
    }
    if (has_bg) {
      AppendColor(out, "bgColor", fill.bg, fill.bg_argb);
    }
    out.append("</patternFill>");
  } else {
    out.append("/>");
  }
  out.append("</fill>");
}

/// `keeps_absent` is the differential form: it also keeps a stated `diagonalUp` / `diagonalDown` false, as a dxf font
/// keeps a stated false toggle.
void AppendBorderFragment(std::string& out, const BorderRecord& b, bool keeps_absent) {
  out.append("<border");
  if (b.diagonal_up || (b.has_diagonal_up && keeps_absent)) {
    emit_xsd_bool_attr(out, "diagonalUp", b.diagonal_up);
  }
  if (b.diagonal_down || (b.has_diagonal_down && keeps_absent)) {
    emit_xsd_bool_attr(out, "diagonalDown", b.diagonal_down);
  }
  out.append(b.extra_attrs);
  out.append(">");
  out.append(b.leading_children_xml);
  AppendBorderSide(out, "left", b.left, keeps_absent);
  AppendBorderSide(out, "right", b.right, keeps_absent);
  AppendBorderSide(out, "top", b.top, keeps_absent);
  AppendBorderSide(out, "bottom", b.bottom, keeps_absent);
  AppendBorderSide(out, "diagonal", b.diagonal, keeps_absent);
  out.append(b.trailing_children_xml);
  out.append("</border>");
}

// `num_fmt` is the number format the dxf is written with; null: its own.
void AppendDxfBody(std::string& out, const DifferentialFormat& dxf, const NumFmtSavePlan::Record* num_fmt = nullptr) {
  if (dxf.has_font) {
    AppendFontFragment(out, dxf.font);
  }
  if (dxf.has_num_fmt) {
    out.append("<numFmt");
    append_xml_attr_uint(out, "numFmtId", num_fmt != nullptr ? num_fmt->id : dxf.num_fmt_id);
    append_xml_attr(out, "formatCode", xlsx_format_code_text(num_fmt != nullptr ? num_fmt->code : dxf.num_fmt_code));
    out.append("/>");
  }
  if (dxf.has_fill) {
    AppendFillFragment(out, dxf.fill);
  }
  // CT_Dxf child order: font, numFmt, fill, alignment, border, protection.
  // The captured `<alignment>` / `<protection>` are re-emitted verbatim
  // at their schema positions.
  out.append(dxf.alignment_xml);
  if (dxf.has_border) {
    AppendBorderFragment(out, dxf.border, /*keeps_absent=*/true);
  }
  out.append(dxf.protection_xml);
}

/// Writes the model dxfs `dxf_plan` saves, in its order (a model dxf may
/// repeat); every one under a null plan.
void AppendDxfs(std::string& out, const StylesTable& table, const DxfSavePlan* dxf_plan,
                const NumFmtSavePlan& num_fmt_plan) {
  const std::size_t count = dxf_plan != nullptr ? dxf_plan->saved_count() : table.dxfs.size();
  if (count == 0U) {
    return;
  }
  append_xml_open_counted(out, "  <dxfs", count);
  out.push_back('\n');
  for (std::size_t i = 0; i < count; ++i) {
    out.append("    <dxf>");
    const std::size_t index = dxf_plan != nullptr ? dxf_plan->order()[i] : i;
    const NumFmtSavePlan::Record num_fmt = num_fmt_plan.dxf_num_fmt(index, table.dxfs[index]);
    AppendDxfBody(out, table.dxfs[index], &num_fmt);
    out.append("</dxf>\n");
  }
  out.append("  </dxfs>\n");
}

}  // namespace

void append_alignment_element(std::string& out, const CellXf& xf) {
  const char* halign = HorizontalAlignName(xf.horizontal_align);
  const char* valign = VerticalAlignName(xf.vertical_align);
  out.append("<alignment");
  if (HasHorizontalAlign(xf) && halign != nullptr) {
    append_xml_attr(out, "horizontal", halign);
  }
  if (HasVerticalAlign(xf) && valign != nullptr) {
    append_xml_attr(out, "vertical", valign);
  }
  if (HasWrapText(xf)) {
    emit_xsd_bool_attr(out, "wrapText", xf.wrap_text);
  }
  if (HasJustifyLastLine(xf)) {
    emit_xsd_bool_attr(out, "justifyLastLine", xf.justify_last_line);
  }
  if (xf.has_text_rotation) {
    append_xml_attr_uint(out, "textRotation", xf.text_rotation);
  }
  if (xf.has_indent) {
    append_xml_attr_uint(out, "indent", xf.indent);
  }
  if (xf.has_relative_indent) {
    append_xml_attr_int(out, "relativeIndent", xf.relative_indent);
  }
  if (xf.has_shrink_to_fit) {
    emit_xsd_bool_attr(out, "shrinkToFit", xf.shrink_to_fit);
  }
  if (xf.has_reading_order) {
    append_xml_attr_uint(out, "readingOrder", xf.reading_order);
  }
  out.append("/>");
}

void append_protection_element(std::string& out, const CellXf& xf) {
  out.append("<protection");
  if (HasLocked(xf)) {
    emit_xsd_bool_attr(out, "locked", xf.locked);
  }
  if (HasHidden(xf)) {
    emit_xsd_bool_attr(out, "hidden", xf.hidden);
  }
  out.append("/>");
}

std::string dxf_body_fragment(const DifferentialFormat& dxf) {
  std::string out;
  AppendDxfBody(out, dxf);
  return out;
}

std::string font_fragment(const FontRecord& font) {
  std::string out;
  AppendFontFragment(out, font);
  return out;
}

void append_run_properties(std::string& out, const FontRecord& font) {
  AppendFontFragment(out, font, "rPr", "rFont");
}

std::string fill_fragment(const FillRecord& fill) {
  std::string out;
  AppendFillFragment(out, fill);
  return out;
}

std::uint32_t unwritable_gradient_numbers(const FillRecord& fill) {
  if (!fill.has_gradient) {
    return 0U;
  }
  const GradientFill& g = fill.gradient;
  std::uint32_t count = 0;
  for (const double v : {g.degree, g.left, g.right, g.top, g.bottom}) {
    count += std::isfinite(v) ? 0U : 1U;
  }
  for (const GradientStop& stop : g.stops) {
    count += std::isfinite(stop.position) ? 0U : 1U;
  }
  return count;
}

std::uint32_t unwritable_gradient_numbers(const StylesTable& table) {
  std::uint32_t count = 0;
  for (const FillRecord& fill : table.fills) {
    count += unwritable_gradient_numbers(fill);
  }
  for (const DifferentialFormat& dxf : table.dxfs) {
    count += dxf.has_fill ? unwritable_gradient_numbers(dxf.fill) : 0U;
  }
  return count;
}

std::string fill_identity(const FillRecord& fill) {
  std::string key = fill_fragment(fill);
  if (unwritable_gradient_numbers(fill) == 0U) {
    return key;
  }
  // The fragment leaves a non-finite member out; its bits keep it apart from a fill stating the default there.
  const GradientFill& g = fill.gradient;
  key.push_back('\0');
  for (const double v : {g.degree, g.left, g.right, g.top, g.bottom}) {
    append_double_bits(key, v);
  }
  for (const GradientStop& stop : g.stops) {
    append_double_bits(key, stop.position);
  }
  return key;
}

std::string border_fragment(const BorderRecord& border) {
  std::string out;
  AppendBorderFragment(out, border, /*keeps_absent=*/true);
  return out;
}

std::uint32_t intern_border(StylesTable& table, BorderRecord candidate) {
  const std::string key = border_fragment(candidate);
  for (std::size_t i = 0; i < table.borders.size(); ++i) {
    if (border_fragment(table.borders[i]) == key) {
      return static_cast<std::uint32_t>(i);
    }
  }
  table.borders.push_back(std::move(candidate));
  return static_cast<std::uint32_t>(table.borders.size() - 1U);
}

std::string write_styles(const StylesTable& table, const DxfSavePlan* dxf_plan, const CellStyleSavePlan* style_plan,
                         const FontSavePlan* font_plan, const NumFmtSavePlan* num_fmt_plan) {
  std::optional<NumFmtSavePlan> loaded_num_fmts;
  if (num_fmt_plan == nullptr) {
    num_fmt_plan = &loaded_num_fmts.emplace(NumFmtSavePlan::loaded(table));
  }
  std::string out;
  out.reserve(1024);
  out.append(kXmlDecl);
  out.append("<styleSheet xmlns=\"");
  out.append(kNsSpreadsheetMl);
  out.append("\"");
  out.append(table.root_extra_attrs);
  out.append(">\n");
  AppendNumFmts(out, *num_fmt_plan);
  AppendFonts(out, font_plan != nullptr ? font_plan->fonts() : table.fonts);
  AppendFills(out, table);
  AppendBorders(out, table);
  AppendCellStyleXfs(out, table, style_plan, *num_fmt_plan);
  AppendCellXfs(out, table, style_plan, *num_fmt_plan);
  AppendCellStyles(out, table, style_plan);
  AppendDxfs(out, table, dxf_plan, *num_fmt_plan);
  AppendTableStyles(out, table);
  AppendColors(out, table);
  for (const std::string& raw : table.unknown_top_level_xml) {
    out.append("  ");
    out.append(raw);
    out.push_back('\n');
  }
  if (!table.ext_lst_xml.empty()) {
    out.append("  ");
    out.append(table.ext_lst_xml);
    out.push_back('\n');
  }
  out.append("</styleSheet>\n");
  return out;
}

namespace {

/// A dxf's `<alignment>` as the writer emits it, so attribute order and lexical form do not split records; a stored
/// element the model cannot read back whole stays keyed by its text.
std::string alignment_key(const std::string& alignment_xml) {
  if (alignment_xml.empty()) {
    return {};
  }
  CellXf alignment;
  if (!read_alignment_xml(alignment_xml, &alignment)) {
    return "raw:" + alignment_xml;
  }
  std::string key;
  append_alignment_element(key, alignment);
  return key;
}

/// A dxf's `<protection>`, keyed like `alignment_key`.
std::string protection_key(const std::string& protection_xml) {
  if (protection_xml.empty()) {
    return {};
  }
  CellXf protection;
  if (!read_protection_xml(protection_xml, &protection)) {
    return "raw:" + protection_xml;
  }
  std::string key;
  append_protection_element(key, protection);
  return key;
}

}  // namespace

bool dxf_records_equal(const DifferentialFormat& a, const DifferentialFormat& b) {
  return a.has_font == b.has_font && (!a.has_font || font_fragment(a.font) == font_fragment(b.font)) &&
         a.has_fill == b.has_fill && (!a.has_fill || fill_identity(a.fill) == fill_identity(b.fill)) &&
         a.has_border == b.has_border && (!a.has_border || border_fragment(a.border) == border_fragment(b.border)) &&
         a.has_num_fmt == b.has_num_fmt &&
         (!a.has_num_fmt || (a.num_fmt_id == b.num_fmt_id && a.num_fmt_code == b.num_fmt_code)) &&
         alignment_key(a.alignment_xml) == alignment_key(b.alignment_xml) &&
         protection_key(a.protection_xml) == protection_key(b.protection_xml);
}

std::uint32_t intern_dxf(StylesTable& table, DifferentialFormat candidate) {
  for (std::size_t i = 0; i < table.dxfs.size(); ++i) {
    if (dxf_records_equal(table.dxfs[i], candidate)) {
      return static_cast<std::uint32_t>(i);
    }
  }
  table.dxfs.push_back(std::move(candidate));
  return static_cast<std::uint32_t>(table.dxfs.size() - 1U);
}

}  // namespace io
}  // namespace formulon
