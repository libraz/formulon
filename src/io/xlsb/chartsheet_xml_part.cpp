// Reading and in-place editing of a `<chartsheet>` part's XML; every byte outside
// the edited element or attributes is kept.

#include <algorithm>
#include <array>
#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <string_view>
#include <vector>

#include "io/color_spec_xml.h"
#include "io/ooxml/print_settings_parse.h"
#include "io/xlsb/chartsheet_records.h"
#include "io/xlsb/chartsheet_records_internal.h"
#include "io/xml_utils.h"
#include "pugixml.hpp"
#include "sheet.h"
#include "sheet_layout.h"
#include "utils/a1_ref.h"
#include "utils/xsd_bool.h"

namespace formulon {
namespace io {
namespace xlsb {

using detail::same_tab_color;
using detail::sheet_pr_attrs;
using detail::sheet_pr_attrs_of;
using detail::SheetPrAttrs;
using detail::valid_zoom;

namespace detail {

SheetPrAttrs sheet_pr_attrs(const pugi::xml_node& sheet_pr) {
  SheetPrAttrs attrs;
  attrs.published = read_xsd_bool(sheet_pr, "published", true);
  attrs.code_name = sheet_pr.attribute("codeName").value();
  return attrs;
}

bool same_tab_color(const ColorSpec& a, const ColorSpec& b) {
  if (a.kind != b.kind) {
    return false;
  }
  switch (a.kind) {
    case ColorSpec::Kind::kRgb:
      return a.rgb == b.rgb && a.tint == b.tint;
    case ColorSpec::Kind::kTheme:
      return a.theme == b.theme && a.tint == b.tint;
    case ColorSpec::Kind::kIndexed:
      return a.indexed == b.indexed && a.tint == b.tint;
    case ColorSpec::Kind::kAuto:
    case ColorSpec::Kind::kNone:
      break;
  }
  return true;
}

SheetPrAttrs sheet_pr_attrs_of(const std::string& fragment) {
  pugi::xml_document doc;
  if (fragment.empty() || !doc.load_buffer(fragment.data(), fragment.size())) {
    return SheetPrAttrs{};
  }
  return sheet_pr_attrs(doc.document_element());
}

}  // namespace detail

namespace {

// `<sheetProtection>` stating `protection`.
std::string protection_element(const ChartsheetProtection& protection) {
  std::string xml = "<sheetProtection";
  if (!protection.legacy_password_hash.empty()) {
    append_xml_attr(xml, "password", protection.legacy_password_hash);
  }
  if (!protection.algorithm_name.empty()) {
    append_xml_attr(xml, "algorithmName", protection.algorithm_name);
  }
  if (!protection.hash_value.empty()) {
    append_xml_attr(xml, "hashValue", protection.hash_value);
  }
  if (!protection.salt_value.empty()) {
    append_xml_attr(xml, "saltValue", protection.salt_value);
  }
  if (protection.spin_count != 0U) {
    append_xml_attr_uint(xml, "spinCount", protection.spin_count);
  }
  if (protection.content_locked) {
    xml.append(" content=\"1\"");
  }
  if (protection.objects_locked) {
    xml.append(" objects=\"1\"");
  }
  xml.append("/>");
  return xml;
}

// `<pageSetup>` as a chartsheet states it: Excel always writes `orientation`, in its schema position.
std::string page_setup_with_orientation(const std::string& fragment) {
  pugi::xml_document doc;
  if (fragment.empty() || !doc.load_buffer(fragment.data(), fragment.size()) || !doc.document_element() ||
      doc.document_element().attribute("orientation")) {
    return fragment;
  }
  pugi::xml_node node = doc.document_element();
  ooxml::set_chartsheet_orientation(node, "portrait");
  return raw_xml(node);
}

/// One attribute of a start tag: its raw text with the whitespace before it, its name and its value.
struct TagAttribute {
  std::string_view raw;
  std::string_view name;
  std::string_view value;
};

/// The first start tag of an element in a chartsheet part (any namespace prefix), split into its attributes.
struct StartTag {
  std::size_t begin = 0;
  std::size_t end = 0;
  std::string_view head;
  std::vector<TagAttribute> attributes;
  std::string_view tail;
};

std::optional<StartTag> first_start_tag(std::string_view xml, std::string_view element) {
  constexpr std::string_view kNameEnd = " \t\r\n/>";
  for (std::size_t at = xml.find('<'); at != std::string_view::npos; at = xml.find('<', at + 1U)) {
    const std::size_t name_end = xml.find_first_of(kNameEnd, at + 1U);
    if (name_end == std::string_view::npos) {
      return std::nullopt;
    }
    std::string_view name = xml.substr(at + 1U, name_end - at - 1U);
    if (const std::size_t colon = name.find(':'); colon != std::string_view::npos) {
      name.remove_prefix(colon + 1U);
    }
    if (name != element) {
      continue;
    }
    StartTag tag;
    tag.begin = at;
    tag.head = xml.substr(at, name_end - at);
    std::size_t pos = name_end;
    while (true) {
      const std::size_t start = pos;
      pos = xml.find_first_not_of(" \t\r\n", pos);
      if (pos == std::string_view::npos) {
        return std::nullopt;
      }
      if (xml[pos] == '/' || xml[pos] == '>') {
        const std::size_t close = xml.find('>', pos);
        if (close == std::string_view::npos) {
          return std::nullopt;
        }
        tag.tail = xml.substr(start, close + 1U - start);
        tag.end = close + 1U;
        return tag;
      }
      const std::size_t eq = xml.find('=', pos);
      const std::size_t quote = eq == std::string_view::npos ? eq : xml.find_first_of("\"'", eq);
      const std::size_t value_end = quote == std::string_view::npos ? quote : xml.find(xml[quote], quote + 1U);
      if (value_end == std::string_view::npos) {
        return std::nullopt;
      }
      const std::size_t name_stop = xml.find_first_of(" \t\r\n=", pos);
      tag.attributes.push_back(TagAttribute{xml.substr(start, value_end + 1U - start), xml.substr(pos, name_stop - pos),
                                            xml.substr(quote + 1U, value_end - quote - 1U)});
      pos = value_end + 1U;
    }
  }
  return std::nullopt;
}

ChartsheetView view_of(const StartTag& tag) {
  ChartsheetView view;
  for (const TagAttribute& attr : tag.attributes) {
    if (attr.name == "zoomScale") {
      std::size_t pos = 0;
      std::uint32_t value = 0;
      const bool whole = a1::parse_uint(attr.value, &pos, &value) && pos == attr.value.size();
      view.zoom_scale = whole ? valid_zoom(value) : SheetView::kDefaultZoomScale;
    } else if (attr.name == "zoomToFit") {
      view.zoom_to_fit = parse_xsd_bool(attr.value, false);
    } else if (attr.name == "tabSelected") {
      view.tab_selected = parse_xsd_bool(attr.value, false);
    }
  }
  return view;
}

// `<tabColor>` stating `color`, with the namespace prefix (`x:` or empty) of the element holding it.
std::string tab_color_xml(const ColorSpec& color, std::string_view prefix) {
  std::string xml = "<";
  xml.append(prefix);
  xml.append("tabColor");
  if (color.kind == ColorSpec::Kind::kAuto || color.kind == ColorSpec::Kind::kNone) {
    xml.append(" auto=\"1\"");
  } else {
    append_color_spec_attrs(xml, color, 0U);
  }
  return xml + "/>";
}

// The namespace prefix of a start tag's element, with its colon; empty when it has none.
std::string_view tag_prefix(const StartTag& tag) {
  const std::string_view name = tag.head.substr(1U);
  const std::size_t colon = name.find(':');
  return colon == std::string_view::npos ? std::string_view() : name.substr(0, colon + 1U);
}

// The offset past the closing tag of `tag`'s element; npos when there is none.
std::size_t closing_tag_end(std::string_view xml, const StartTag& tag) {
  const std::size_t close = xml.find("</" + std::string(tag.head.substr(1U)), tag.end);
  const std::size_t close_end = close == std::string_view::npos ? close : xml.find('>', close);
  return close_end == std::string_view::npos ? close_end : close_end + 1U;
}

}  // namespace

std::optional<ChartsheetView> chartsheet_view_from_xml(std::string_view xml) {
  const std::optional<StartTag> tag = first_start_tag(xml, "sheetView");
  if (!tag) {
    return std::nullopt;
  }
  return view_of(*tag);
}

std::optional<ChartsheetProtection> chartsheet_protection_from_xml(std::string_view xml) {
  pugi::xml_document doc;
  if (!doc.load_buffer(xml.data(), xml.size())) {
    return std::nullopt;
  }
  const pugi::xml_node root = doc.document_element();
  if (local_name(root) != "chartsheet") {
    return std::nullopt;
  }
  for (const pugi::xml_node child : root.children()) {
    if (child.type() != pugi::node_element || local_name(child) != "sheetProtection") {
      continue;
    }
    ChartsheetProtection out;
    out.algorithm_name = child.attribute("algorithmName").value();
    out.hash_value = child.attribute("hashValue").value();
    out.salt_value = child.attribute("saltValue").value();
    out.spin_count = attr_u32(child, "spinCount", 0U);
    out.legacy_password_hash = child.attribute("password").value();
    out.content_locked = read_xsd_bool(child, "content", false);
    out.objects_locked = read_xsd_bool(child, "objects", false);
    return out;
  }
  return std::nullopt;
}

std::string chartsheet_xml_with_view(std::string_view xml, ChartsheetView view) {
  const std::optional<StartTag> tag = first_start_tag(xml, "sheetView");
  if (!tag || view_of(*tag) == view) {
    return std::string(xml);
  }
  // tabSelected and zoomScale go where the first of them or workbookViewId stood, zoomToFit last: Excel's order.
  std::string lead;
  if (view.tab_selected) {
    lead.append(" tabSelected=\"1\"");
  }
  if (view.zoom_scale != SheetView::kDefaultZoomScale) {
    append_xml_attr_uint(lead, "zoomScale", view.zoom_scale);
  }
  std::string out(xml.substr(0, tag->begin));
  out.append(tag->head);
  bool lead_placed = false;
  for (const TagAttribute& attr : tag->attributes) {
    const bool restated = attr.name == "tabSelected" || attr.name == "zoomScale";
    if (attr.name == "zoomToFit") {
      continue;
    }
    if (!lead_placed && (restated || attr.name == "workbookViewId")) {
      out.append(lead);
      lead_placed = true;
    }
    if (!restated) {
      out.append(attr.raw);
    }
  }
  if (!lead_placed) {
    out.append(lead);
  }
  if (view.zoom_to_fit) {
    out.append(" zoomToFit=\"1\"");
  }
  out.append(tag->tail);
  out.append(xml.substr(tag->end));
  return out;
}

std::string chartsheet_xml_with_tab_color(std::string_view xml, const ColorSpec& color) {
  pugi::xml_document doc;
  if (!doc.load_buffer(xml.data(), xml.size()) || local_name(doc.document_element()) != "chartsheet" ||
      same_tab_color(ooxml::read_tab_color(child_local(doc.document_element(), "sheetPr")), color)) {
    return std::string(xml);
  }
  const std::optional<StartTag> sheet_pr = first_start_tag(xml, "sheetPr");
  if (!sheet_pr) {
    // `<sheetPr>` leads the chartsheet's content.
    const std::optional<StartTag> root = first_start_tag(xml, "chartsheet");
    if (!root || root->tail.find('/') != std::string_view::npos) {
      return std::string(xml);
    }
    const std::string_view prefix = tag_prefix(*root);
    std::string out(xml.substr(0, root->end));
    out.append("<").append(prefix).append("sheetPr>").append(tab_color_xml(color, prefix));
    out.append("</").append(prefix).append("sheetPr>");
    out.append(xml.substr(root->end));
    return out;
  }
  const std::string_view name = sheet_pr->head.substr(1U);
  std::size_t rest = sheet_pr->end;
  if (sheet_pr->tail.find('/') == std::string_view::npos) {
    rest = closing_tag_end(xml, *sheet_pr);
    if (rest == std::string_view::npos) {
      return std::string(xml);
    }
  }
  // `<tabColor>` is the only child `<sheetPr>` holds here; without it the element closes empty, as Excel writes it.
  std::string out(xml.substr(0, sheet_pr->begin));
  out.append(sheet_pr->head);
  for (const TagAttribute& attr : sheet_pr->attributes) {
    out.append(attr.raw);
  }
  if (color.kind == ColorSpec::Kind::kNone) {
    out.append("/>");
  } else {
    out.append(">").append(tab_color_xml(color, tag_prefix(*sheet_pr))).append("</").append(name).append(">");
  }
  out.append(xml.substr(rest));
  return out;
}

namespace {

// CT_Chartsheet's children in schema order.
constexpr std::array<std::string_view, 14> kChartsheetChildren = {
    "sheetPr", "sheetViews",    "sheetProtection", "customSheetViews", "pageMargins", "pageSetup",       "headerFooter",
    "drawing", "legacyDrawing", "legacyDrawingHF", "drawingHF",        "picture",     "webPublishItems", "extLst"};

// `xml` with the chartsheet child `name` replaced by `text`, dropped when `text` is empty, or inserted at its schema
// position when absent. Every byte outside the element is kept.
std::string replace_chartsheet_element(std::string_view xml, std::string_view name, std::string_view text) {
  if (const std::optional<StartTag> tag = first_start_tag(xml, name)) {
    std::size_t end = tag->end;
    if (tag->tail.find('/') == std::string_view::npos) {
      end = closing_tag_end(xml, *tag);
      if (end == std::string_view::npos) {
        return std::string(xml);
      }
    }
    std::string out(xml.substr(0, tag->begin));
    out.append(text).append(xml.substr(end));
    return out;
  }
  const std::optional<StartTag> root = first_start_tag(xml, "chartsheet");
  if (text.empty() || !root || !tag_prefix(*root).empty() || root->tail.find('/') != std::string_view::npos) {
    return std::string(xml);
  }
  std::size_t at = std::string_view::npos;
  const auto self = std::find(kChartsheetChildren.begin(), kChartsheetChildren.end(), name);
  for (auto later = self + 1; later < kChartsheetChildren.end() && at == std::string_view::npos; ++later) {
    if (const std::optional<StartTag> next = first_start_tag(xml, *later)) {
      at = next->begin;
    }
  }
  if (at == std::string_view::npos) {
    at = xml.rfind("</");
    if (at == std::string_view::npos || xml.substr(at).rfind("</chartsheet", 0) != 0U) {
      return std::string(xml);
    }
  }
  std::string out(xml.substr(0, at));
  out.append(text).append(xml.substr(at));
  return out;
}

// `xml` with its `<sheetPr>` stating `attrs`, as `published` then `codeName`; a part already stating them is returned
// unchanged. Every other byte is kept.
std::string chartsheet_xml_with_sheet_pr_attrs(std::string_view xml, const SheetPrAttrs& attrs) {
  pugi::xml_document doc;
  if (!doc.load_buffer(xml.data(), xml.size()) || local_name(doc.document_element()) != "chartsheet" ||
      sheet_pr_attrs(child_local(doc.document_element(), "sheetPr")) == attrs) {
    return std::string(xml);
  }
  std::string stated;
  if (!attrs.published) {
    stated.append(" published=\"0\"");
  }
  if (!attrs.code_name.empty()) {
    append_xml_attr(stated, "codeName", attrs.code_name);
  }
  const std::optional<StartTag> tag = first_start_tag(xml, "sheetPr");
  if (!tag) {
    return replace_chartsheet_element(xml, "sheetPr", "<sheetPr" + stated + "/>");
  }
  std::string out(xml.substr(0, tag->begin));
  out.append(tag->head).append(stated);
  for (const TagAttribute& attr : tag->attributes) {
    if (attr.name != "published" && attr.name != "codeName") {
      out.append(attr.raw);
    }
  }
  out.append(tag->tail).append(xml.substr(tag->end));
  return out;
}

}  // namespace

std::string chartsheet_xml_with_settings(std::string_view xml, const Sheet& sheet,
                                         const std::optional<ChartsheetProtection>& stored_protection) {
  pugi::xml_document doc;
  if (!doc.load_buffer(xml.data(), xml.size()) || local_name(doc.document_element()) != "chartsheet") {
    return std::string(xml);
  }
  SheetPrintSettings stored;
  ooxml::read_print_settings(doc.document_element(), stored);
  const SheetPrintSettings& model = sheet.print_settings();
  std::string out = chartsheet_xml_with_sheet_pr_attrs(xml, sheet_pr_attrs_of(model.sheet_pr_xml));
  if (model.page_margins_xml != stored.page_margins_xml) {
    out = replace_chartsheet_element(out, "pageMargins", model.page_margins_xml);
  }
  if (model.page_setup_xml != stored.page_setup_xml) {
    out = replace_chartsheet_element(out, "pageSetup", page_setup_with_orientation(model.page_setup_xml));
  }
  if (model.header_footer_xml != stored.header_footer_xml) {
    out = replace_chartsheet_element(out, "headerFooter", model.header_footer_xml);
  }
  if (sheet.chartsheet_protection() != stored_protection) {
    const std::optional<ChartsheetProtection>& protection = sheet.chartsheet_protection();
    out = replace_chartsheet_element(out, "sheetProtection", protection ? protection_element(*protection) : "");
  }
  return out;
}

void apply_chartsheet_part(std::string_view xml, Sheet& sheet) {
  if (const std::optional<ChartsheetView> view = chartsheet_view_from_xml(xml)) {
    SheetView& model = sheet.mutable_view();
    model.zoom_scale = view->zoom_scale;
    model.zoom_to_fit = view->zoom_to_fit;
    model.tab_selected = view->tab_selected;
  }
  sheet.set_chartsheet_protection(chartsheet_protection_from_xml(xml));
  pugi::xml_document doc;
  if (doc.load_buffer(xml.data(), xml.size()) && local_name(doc.document_element()) == "chartsheet") {
    ooxml::read_print_settings(doc.document_element(), sheet.mutable_print_settings());
  }
}

}  // namespace xlsb
}  // namespace io
}  // namespace formulon
