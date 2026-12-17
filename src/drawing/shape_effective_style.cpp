#include "drawing/shape_effective_style.h"

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "chart/chart_xml.h"
#include "color_resolve.h"
#include "drawing/drawing_edit_internal.h"
#include "drawing/drawing_geometry.h"
#include "drawing/drawing_xml.h"
#include "drawing/shape_text_body.h"
#include "font_metrics.h"
#include "io/ooxml/part_dom.h"
#include "io/theme_part.h"
#include "io/xml_utils.h"
#include "passthrough_part.h"
#include "pugixml.hpp"
#include "utils/status_macros.h"

namespace formulon {
namespace {

using pugi::xml_node;

/// Width of a line the style leaves out and `a:ln` states without `@w`: 0.75 pt.
constexpr std::int64_t kDefaultLineWidthEmu = kEmuPerPoint * 3 / 4;
/// Size of text whose run and paragraph mark state none.
constexpr double kDefaultFontSizePt = 11.0;
/// Style matrix index from which `a:fillRef` addresses the background fill list.
constexpr std::uint32_t kBgFillBase = 1001;

/// One entry of a format-scheme fill list, or the paint of a line-list entry.
struct FillStyle {
  enum class Kind : std::uint8_t { kNone, kPlaceholder, kFixed, kOther };
  Kind kind = Kind::kNone;
  std::vector<ColorTransform> transforms;  ///< `kPlaceholder`: the transforms of `phClr`.
  DrawingColor color;                      ///< `kFixed`.
};

/// One entry of the format-scheme line list.
struct LineStyle {
  FillStyle paint;
  ChartLine shape;  ///< Width, dash and ends as written; its paint members are not used.
};

/// The fill, line and background-fill lists of a theme's `a:fmtScheme`.
struct ThemeFormatScheme {
  std::vector<LineStyle> lines;
  std::vector<FillStyle> fills, bg_fills;
};

/// The paint a fill element states, read as a format-scheme entry.
FillStyle read_fill_style(const Workbook& wb, const xml_node& fill) {
  FillStyle out;
  const std::string_view name = local_name(fill);
  if (name == "noFill") {
    return out;
  }
  out.kind = FillStyle::Kind::kOther;
  if (name != "solidFill") {
    return out;
  }
  const xml_node clr = child_local(fill, "");
  if (local_name(clr) == "schemeClr" && std::string_view(clr.attribute("val").value()) == "phClr") {
    for (xml_node t = child_local(clr, ""); t; t = t.next_sibling()) {
      if (t.type() != pugi::node_element) {
        continue;
      }
      ColorTransform transform;
      transform.name = std::string(local_name(t));
      if (const pugi::xml_attribute val = t.attribute("val")) {
        transform.value = io::parse_xml_i32(val.value());
        if (!transform.value) {
          return out;
        }
      }
      out.transforms.push_back(std::move(transform));
    }
    out.kind = FillStyle::Kind::kPlaceholder;
    return out;
  }
  if (std::optional<DrawingColor> color = drawing_color::read_drawing_color(wb, clr, {})) {
    out.kind = FillStyle::Kind::kFixed;
    out.color = std::move(*color);
  }
  return out;
}

/// The paint of a line-list entry: its first fill element, none when it states no paint.
FillStyle read_line_paint(const Workbook& wb, const xml_node& ln) {
  for (xml_node child = child_local(ln, ""); child; child = child.next_sibling()) {
    const std::string_view name = local_name(child);
    if (child.type() == pugi::node_element &&
        (name == "noFill" || name == "solidFill" || name == "gradFill" || name == "pattFill")) {
      return read_fill_style(wb, child);
    }
  }
  return FillStyle{};
}

LineStyle read_line_style(const Workbook& wb, const xml_node& ln) {
  LineStyle out;
  out.paint = read_line_paint(wb, ln);
  // The shared outline reader takes the element holding `a:ln`.
  pugi::xml_document holder;
  holder.append_child("spPr").append_copy(ln);
  out.shape = read_paint_line(wb, holder.first_child());
  return out;
}

// Appends the entries of the fill list `list` (a `fillStyleLst` or `bgFillStyleLst`) to `out`.
void read_fill_list(const Workbook& wb, const xml_node& list, std::vector<FillStyle>& out) {
  for (xml_node fill = child_local(list, ""); fill; fill = fill.next_sibling()) {
    if (fill.type() == pugi::node_element) {
      out.push_back(read_fill_style(wb, fill));
    }
  }
}

void read_format_scheme(const Workbook& wb, const xml_node& fmt, ThemeFormatScheme& out) {
  read_fill_list(wb, child_local(fmt, "fillStyleLst"), out.fills);
  read_fill_list(wb, child_local(fmt, "bgFillStyleLst"), out.bg_fills);
  for (const xml_node& ln : children_local(child_local(fmt, "lnStyleLst"), "ln")) {
    out.lines.push_back(read_line_style(wb, ln));
  }
}

/// The `a:fmtScheme` of a parsed theme document, or a null node.
xml_node fmt_scheme_of(const pugi::xml_document& doc) {
  return child_local(child_local(doc.document_element(), "themeElements"), "fmtScheme");
}

/// The workbook theme's format scheme; the default theme's when the part is absent, does not parse or has none.
ThemeFormatScheme load_format_scheme(const Workbook& wb) {
  ThemeFormatScheme out;
  pugi::xml_document doc;
  const std::string path = io::theme_part_path(wb);
  const PassthroughPart* part = io::ooxml::find_passthrough_part(wb, path);
  if (part != nullptr && io::load_xml_buffer(doc, part->bytes, "theme", path)) {
    if (const xml_node fmt = fmt_scheme_of(doc)) {
      read_format_scheme(wb, fmt, out);
      return out;
    }
  }
  const std::string xml = io::build_default_theme_xml();
  doc.load_string(xml.c_str());
  read_format_scheme(wb, fmt_scheme_of(doc), out);
  return out;
}

/// The list entry a style-matrix index addresses, the last entry past the end; null for index 0 or an empty list.
template <class T>
const T* style_entry(const std::vector<T>& list, std::uint32_t index) {
  if (index == 0 || list.empty()) {
    return nullptr;
  }
  return &list[std::min<std::size_t>(index - 1U, list.size() - 1U)];
}

/// `@idx` of a style reference; 0 (no entry) when the reference is absent or the index unreadable.
std::uint32_t ref_index(const xml_node& ref) {
  return io::parse_xml_u32_attr_strict(ref.attribute("idx")).value_or(0U);
}

/// The value of the first `alpha` transform, as a solid fill's `a:alpha` reads.
std::optional<std::uint32_t> alpha_of(const std::vector<ColorTransform>& transforms) {
  for (const ColorTransform& t : transforms) {
    if (t.name == "alpha" && t.value) {
      return static_cast<std::uint32_t>(*t.value);
    }
  }
  return std::nullopt;
}

/// A solid paint, or none / other.
struct Paint {
  std::optional<DrawingColor> color;
  std::optional<std::uint32_t> alpha;
  bool none = false;
  bool other = false;
};

/// `ref`'s colour with `entry`'s transforms appended, rendered once; flattened to its rendered Rgb when the
/// combined list is longer than `kMaxTransforms`, and unset when such a list does not render.
std::optional<DrawingColor> placeholder_color(const Workbook& wb, const DrawingColor& ref,
                                              const std::vector<ColorTransform>& entry) {
  DrawingColor out = ref;
  out.transforms.insert(out.transforms.end(), entry.begin(), entry.end());
  const std::uint32_t base = ref.base.kind == ColorSpec::Kind::kTheme
                                 ? resolve_color(wb, ref.base, ColorContext::kFont).argb | 0xFF000000U
                                 : ref.base.rgb | 0xFF000000U;
  const ResolvedPaint rendered = drawing_color::resolve_transforms(base, out.transforms);
  out.resolved_argb = rendered.argb;
  out.resolved_alpha = rendered.alpha;
  if (out.transforms.size() <= drawing_color::kMaxTransforms) {
    return out;
  }
  if (!rendered.argb) {
    return std::nullopt;
  }
  DrawingColor flat;
  flat.base.kind = ColorSpec::Kind::kRgb;
  flat.base.rgb = *rendered.argb;
  flat.resolved_argb = rendered.argb;
  flat.resolved_alpha = rendered.alpha;
  return flat;
}

/// The paint a scheme entry gives a style reference.
Paint entry_paint(const Workbook& wb, const FillStyle& entry, const xml_node& ref) {
  Paint out;
  switch (entry.kind) {
    case FillStyle::Kind::kNone:
      out.none = true;
      return out;
    case FillStyle::Kind::kOther:
      out.other = true;
      return out;
    case FillStyle::Kind::kFixed:
      out.color = entry.color;
      out.alpha = alpha_of(entry.color.transforms);
      return out;
    case FillStyle::Kind::kPlaceholder:
      break;
  }
  const std::optional<DrawingColor> ref_color = drawing_color::read_drawing_color(wb, child_local(ref, ""), {});
  if (ref_color) {
    out.color = placeholder_color(wb, *ref_color, entry.transforms);
  }
  if (!out.color) {
    out.other = true;
    return out;
  }
  out.alpha = alpha_of(ref_color->transforms);
  if (!out.alpha) {
    out.alpha = alpha_of(entry.transforms);
  }
  return out;
}

/// Copies `paint` onto the paint members of a fill or line record.
template <class Record>
void set_paint(Record& out, const Paint& paint) {
  out.color = paint.color;
  out.alpha = paint.alpha;
  out.none = paint.none;
  out.other = paint.other;
}

ChartFill style_fill(const Workbook& wb, const ThemeFormatScheme& scheme, const xml_node& fill_ref) {
  ChartFill out;
  const std::uint32_t index = ref_index(fill_ref);
  const FillStyle* entry =
      index >= kBgFillBase ? style_entry(scheme.bg_fills, index - kBgFillBase + 1U) : style_entry(scheme.fills, index);
  if (entry == nullptr) {
    out.none = true;
    return out;
  }
  set_paint(out, entry_paint(wb, *entry, fill_ref));
  return out;
}

ChartLine style_line(const Workbook& wb, const ThemeFormatScheme& scheme, const xml_node& ln_ref) {
  const LineStyle* entry = style_entry(scheme.lines, ref_index(ln_ref));
  if (entry == nullptr) {
    ChartLine none;
    none.none = true;
    return none;
  }
  ChartLine out = entry->shape;
  set_paint(out, entry_paint(wb, entry->paint, ln_ref));
  return out;
}

/// The style's line with each member `a:ln` states laid over it.
ChartLine effective_line(const Workbook& wb, const ThemeFormatScheme& scheme, const xml_node& sp_pr,
                         const xml_node& style) {
  ChartLine out = style_line(wb, scheme, child_local(style, "lnRef"));
  if (const xml_node ln = child_local(sp_pr, "ln")) {
    const bool style_none = out.none;
    const ChartLine stated = read_paint_line(wb, sp_pr);
    if (stated.width_emu) {
      out.width_emu = stated.width_emu;
    } else if (style_none) {
      out.width_emu = kDefaultLineWidthEmu;
    }
    if (stated.none || stated.other || stated.color) {
      const bool solid = !stated.none && !stated.other;
      out.color = solid ? stated.color : std::nullopt;
      out.alpha = solid ? stated.alpha : std::nullopt;
      out.none = stated.none;
      out.other = !stated.none && stated.other;
    }
    if (stated.dash) {
      out.dash = stated.dash;
      out.dash_name = stated.dash_name;
    }
    if (child_local(ln, "headEnd")) {
      out.head_end = stated.head_end;
    }
    if (child_local(ln, "tailEnd")) {
      out.tail_end = stated.tail_end;
    }
  }
  if (out.none) {
    ChartLine none;
    none.none = true;
    return none;
  }
  return out;
}

ChartFill effective_fill(const Workbook& wb, const ThemeFormatScheme& scheme, const xml_node& sp_pr,
                         const xml_node& style) {
  ChartFill stated = read_paint_fill(wb, sp_pr);
  if (stated.none || stated.other || stated.color) {
    return stated;
  }
  return style_fill(wb, scheme, child_local(style, "fillRef"));
}

std::uint8_t font_scheme_of(const xml_node& font_ref) {
  const std::string_view idx = font_ref.attribute("idx").value();
  return idx == "major" ? kFontSchemeMajor : idx == "minor" ? kFontSchemeMinor : std::uint8_t{0};
}

DrawingColor black() {
  DrawingColor out;
  out.base.kind = ColorSpec::Kind::kRgb;
  out.base.rgb = 0xFF000000U;
  out.resolved_argb = 0xFF000000U;
  out.resolved_alpha = 100000U;
  return out;
}

}  // namespace

Expected<std::optional<ShapeEffectiveStyle>, Error> shape_effective_style(const Workbook& wb, std::size_t sheet,
                                                                          std::uint32_t object_id) {
  ASSIGN_OR_RETURN(std::string path, sheet_drawing_path(wb, sheet));
  if (path.empty()) {
    return std::optional<ShapeEffectiveStyle>{};
  }
  pugi::xml_document doc;
  RETURN_IF_ERROR(load_drawing_part(wb, path, doc));
  const xml_node anchor = find_drawing_object(doc.document_element(), object_id, drawing_edit::is_shape_kind);
  const xml_node content = anchor_content(anchor);
  const DrawingObjectKind kind = content_kind(content);
  if (!anchor || (kind != DrawingObjectKind::kShape && kind != DrawingObjectKind::kConnector)) {
    return std::optional<ShapeEffectiveStyle>{};
  }
  const ThemeFormatScheme scheme = load_format_scheme(wb);
  const xml_node sp_pr = child_local(content, "spPr");
  const xml_node style = child_local(content, "style");
  const xml_node font_ref = child_local(style, "fontRef");

  ShapeEffectiveStyle out;
  out.fill = effective_fill(wb, scheme, sp_pr, style);
  out.line = effective_line(wb, scheme, sp_pr, style);
  out.font_scheme = font_scheme_of(font_ref);
  const ShapeTextProps text = read_text_props(wb, content);
  out.font_size_pt = text.font_size_pt.value_or(kDefaultFontSizePt);
  if (text.font_color) {
    out.font_color = *text.font_color;
  } else if (std::optional<DrawingColor> style_color =
                 drawing_color::read_drawing_color(wb, child_local(font_ref, ""), {})) {
    out.font_color = std::move(*style_color);
  } else {
    out.font_color = black();
  }
  return std::optional<ShapeEffectiveStyle>{std::move(out)};
}

}  // namespace formulon
