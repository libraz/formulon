//
// Implementation of the pivot-table-definition reader. See
// pivot_table_reader.h for the public contract.

#include "io/pivot_table_reader.h"

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <cstring>
#include <iterator>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "io/cell_parser.h"
#include "io/ooxml_defs.h"
#include "io/package_diagnostics.h"
#include "io/pivot_attr_names.h"
#include "io/pivot_sort_scope.h"
#include "io/xml_utils.h"
#include "pivot/pivot_table.h"
#include "pivot/pivot_types.h"
#include "pugixml.hpp"
#include "sheet.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "utils/status_macros.h"
#include "utils/strings.h"
#include "utils/structured_log.h"
#include "utils/xsd_bool.h"
#include "workbook.h"

namespace formulon::io {
namespace {

/// Decodes one `<location ref="A3:D10"/>` (or single-cell `ref="A3"`)
/// into 0-based anchor + spans. Defers cell-coordinate decoding to the
/// shared `parse_a1` helper so the conventions match cell parsing
/// elsewhere.
Expected<void, Error> DecodeLocationRef(std::string_view ref, pivot::PivotTable* out) {
  if (ref.empty()) {
    return make_error(FormulonErrorCode::kIoSheetCorrupt,
                      "pivotTableDefinition: <location> missing required ref attribute", "context=pivot_table_reader");
  }
  // A single-cell ref is the anchor Excel writes for an empty pivot.
  MergeRange rect;
  if (!parse_a1_range(ref, &rect)) {
    std::string ctx("context=pivot_table_reader ref=");
    ctx.append(ref);
    return make_error(FormulonErrorCode::kIoSheetCorrupt, "pivotTableDefinition: <location> ref unparseable",
                      std::move(ctx));
  }
  out->set_anchor(rect.first_row, rect.first_col, rect.last_row - rect.first_row + 1U,
                  rect.last_col - rect.first_col + 1U);
  return Expected<void, Error>::Ok();
}

/// Walks the `<items>` child of a `<pivotField>` and populates
/// `field.items`. `<item t="default">` and `<item t="grand">` are
/// subtotal / grand-total markers in the OOXML schema, NOT real items;
/// they go to `field.marker_items` instead. For real items we capture visibility from
/// `h="1"` (hidden -> `visible = false`) and the `x` attribute, which
/// indexes the bound cache's `shared_items`. `name` is left empty here
/// and resolved against the cache after both parts are loaded (see
/// `resolve_pivot_names`). When `x` is absent the item's document-order
/// position among real items stands in, with `has_cache_index` false, and
/// the writer states that position as `x`.
Expected<void, Error> ParseItems(const pugi::xml_node& items_node, pivot::PivotField* field) {
  std::uint32_t ordinal = 0;
  for (pugi::xml_node it = items_node.child("item"); it; it = it.next_sibling("item")) {
    const std::string_view t = it.attribute("t").as_string();
    bool is_marker = t == "default" || t == "grand" || t == "blank";
    for (const PivotSubtotalName& e : kPivotSubtotalNames) {
      is_marker = is_marker || t == e.item;
    }
    if (is_marker) {
      // Subtotal / grand-total / blank marker; not a real item, but kept so
      // its attributes survive.
      field->marker_items.push_back(
          pivot::PivotMarkerItem{raw_xml(it), std::string(t), ordinal, read_xsd_bool(it, "sd", true)});
      continue;
    }
    pivot::PivotItem entry;
    entry.visible = !read_xsd_bool(it.attribute("h"), false);
    entry.caption = it.attribute("n").as_string();
    entry.blank_caption = !it.attribute("n").empty() && entry.caption.empty();
    entry.show_detail = read_xsd_bool(it, "sd", true);
    entry.calculated = read_xsd_bool(it, "f", false);
    capture_unknown_attrs(it, {"x", "h", "t", "n", "sd", "f"}, entry.passthrough_attrs);
    if (pugi::xml_attribute x = it.attribute("x"); x) {
      const std::optional<std::uint32_t> cache_index = parse_xml_u32_attr_strict(x);
      if (!cache_index.has_value()) {
        return make_error(FormulonErrorCode::kIoSheetCorrupt, "pivotTableDefinition: <item> has invalid x attribute",
                          "context=pivot_table_reader");
      }
      entry.has_cache_index = true;
      entry.cache_index = *cache_index;
    } else {
      entry.cache_index = ordinal;
    }
    field->items.push_back(std::move(entry));
    ++ordinal;
  }
  return Expected<void, Error>::Ok();
}

/// Reads one `<ext>` of a pivot field or data field. An extension of `uri` (matched case-insensitively) whose only
/// element is `<local>`, found under any prefix, is split into `x14_attrs` (without `known_attr`) and
/// `x14_children_xml`; any other extension is kept whole in `raw_ext_xml`. Returns nullopt for another URI, else the
/// `<local>` element (null when absent) so the caller can read `known_attr` from it.
std::optional<pugi::xml_node> CaptureX14Ext(const pugi::xml_node& ext, std::string_view uri, std::string_view local,
                                            std::string_view known_attr, std::string& raw_ext_xml,
                                            std::vector<std::pair<std::string, std::string>>& x14_attrs,
                                            std::string& x14_children_xml) {
  if (!strings::case_insensitive_eq(ext.attribute("uri").as_string(), uri)) {
    append_raw_xml(raw_ext_xml, ext);
    return std::nullopt;
  }
  const pugi::xml_node x14 = child_local(ext, local);
  std::size_t elements = 0;
  for (pugi::xml_node child = ext.first_child(); child; child = child.next_sibling()) {
    elements += child.type() == pugi::node_element ? 1U : 0U;
  }
  // The writer spells the element `x14:`; children under another prefix
  // would lose their binding.
  const bool foreign_children = x14.name() != std::string("x14:").append(local) && has_element_child(x14);
  if (!x14 || elements != 1U || foreign_children) {
    append_raw_xml(raw_ext_xml, ext);
    return x14;
  }
  capture_unknown_attrs(x14, {known_attr}, x14_attrs);
  for (pugi::xml_node child = x14.first_child(); child; child = child.next_sibling()) {
    if (child.type() == pugi::node_element) {
      append_raw_xml(x14_children_xml, child);
    }
  }
  return x14;
}

/// Walks `<pivotFields>` in document order, materialising each
/// `<pivotField>` into the table.
Expected<void, Error> ParsePivotFields(const pugi::xml_node& fields_node, pivot::PivotTable* out) {
  for (pugi::xml_node f = fields_node.child("pivotField"); f; f = f.next_sibling("pivotField")) {
    pivot::PivotField field;
    // Axis resolution: an explicit `axis` attribute wins; otherwise a
    // `dataField="1"` marks a Value field; a field with neither is an
    // unused ("available") field, which must round-trip as None rather
    // than being stamped `dataField="1"` on write.
    if (pugi::xml_attribute axis_attr = f.attribute("axis"); axis_attr) {
      field.axis = enum_from_name(kPivotAxisNames, axis_attr.as_string(), pivot::PivotAxis::Value);
    } else if (read_xsd_bool(f, "dataField", false)) {
      field.axis = pivot::PivotAxis::Value;
    } else {
      field.axis = pivot::PivotAxis::None;
    }
    if (pugi::xml_attribute name_attr = f.attribute("name"); name_attr) {
      field.custom_name = name_attr.value();
    }
    if (pugi::xml_attribute nf = f.attribute("numFmtId"); nf) {
      field.number_format = nf.value();
    }
    // `subtotalTop` defaults to true in OOXML (subtotals render above the
    // group). Only an explicit "0" moves them to the bottom.
    field.subtotal_top = read_xsd_bool(f, "subtotalTop", true);
    // `defaultSubtotal` defaults to true in OOXML; only an explicit "0"
    // turns the implicit default subtotal off. The `*Subtotal` boolean
    // family selects custom subtotal functions; capture each present /
    // true attribute so a custom selection survives the round trip
    // instead of silently reverting to the default after save.
    if (pugi::xml_attribute ds = f.attribute("defaultSubtotal"); ds) {
      field.default_subtotal = read_xsd_bool(ds, field.default_subtotal);
    }
    for (const PivotSubtotalName& e : kPivotSubtotalNames) {
      if (read_xsd_bool(f.attribute(e.attr.data()), false)) {
        field.subtotal_fns.push_back(e.fn);
      }
    }
    // Custom functions replace the default subtotal; Excel writes them
    // without `defaultSubtotal` or a `t="default"` item.
    if (!field.subtotal_fns.empty()) {
      field.default_subtotal = false;
    }
    // An absent `sortType` is the schema's "manual" default, so
    // the field follows its `<items>` document order.
    if (pugi::xml_attribute sort_attr = f.attribute("sortType"); sort_attr) {
      field.sort.stated = true;
      const std::string_view value = sort_attr.value();
      if (value == "descending") {
        field.sort.ascending = false;
      } else if (value == "manual") {
        field.sort.manual = true;
      }
    } else {
      field.sort.manual = true;
    }
    if (pugi::xml_node items_node = f.child("items"); items_node) {
      RETURN_IF_ERROR(ParseItems(items_node, &field));
    }
    // Preserve unmodelled `<pivotField>` attributes (`includeNewItemsInFilter`, ...) and children for verbatim
    // round-trip. `compact` / `outline` are the report form, which the writer derives from the table's layout;
    // `CaptureFormOverride` keeps them once the layout is known and they depart from it.
    field.insert_blank_row = read_xsd_bool(f, "insertBlankRow", false);
    field.show_all = read_xsd_bool(f, "showAll", true);
    capture_unknown_attrs(f, {"axis",          "dataField",      "name",
                              "numFmtId",      "subtotalTop",    "defaultSubtotal",
                              "sumSubtotal",   "countASubtotal", "avgSubtotal",
                              "maxSubtotal",   "minSubtotal",    "productSubtotal",
                              "countSubtotal", "stdDevSubtotal", "stdDevPSubtotal",
                              "varSubtotal",   "varPSubtotal",   "sortType",
                              "compact",       "outline",        "insertBlankRow",
                              "showAll"},
                          field.passthrough_attrs);
    capture_unknown_children(f, {"items", "extLst"}, field.raw_children_xml);
    // Excel spells the extension's URI with a lower-case `432a`, so it is
    // matched case-insensitively. An extension holding anything beside its one
    // `<pivotField>` (found under any prefix) is kept whole; `fillDownLabels`
    // is still read from it.
    for (pugi::xml_node ext : f.child("extLst").children("ext")) {
      const std::optional<pugi::xml_node> x14 =
          CaptureX14Ext(ext, kPivotFieldExtUri, "pivotField", "fillDownLabels", field.raw_ext_xml, field.x14_attrs,
                        field.x14_children_xml);
      if (x14) {
        field.fill_down_labels = read_xsd_bool(*x14, "fillDownLabels", false);
      }
    }
    out->mutable_fields().push_back(std::move(field));
  }
  return Expected<void, Error>::Ok();
}

/// Walks `<rowFields>` / `<colFields>` and pushes each real `<field
/// x="N">` onto `out`. Missing `x` defaults to 0 (matches OOXML schema).
///
/// `x="-2"` (`pivot::kValuesFieldPosition`) is the Values pseudo-field
/// marker Excel writes once the pivot has two or more data fields: it
/// names no field in `fields()`, so it is kept out of `out` and its
/// document position (counted over every `<field>` child including its
/// own slot) is recorded in `*out_values_position` instead. Every
/// consumer that walks `out` to build the row/column hierarchy
/// therefore never needs to recognise it; the writer re-inserts it at
/// that position on save.
void ParseFieldOrder(const pugi::xml_node& parent, std::vector<std::uint32_t>* out,
                     std::optional<std::size_t>* out_values_position) {
  std::size_t position = 0;
  for (pugi::xml_node f = parent.child("field"); f; f = f.next_sibling("field"), ++position) {
    const std::int32_t x = attr_i32(f, "x");
    if (x == pivot::kValuesFieldPosition) {
      if (!out_values_position->has_value()) {
        *out_values_position = position;
      }
      continue;
    }
    out->push_back(x >= 0 ? static_cast<std::uint32_t>(x) : 0U);
  }
}

/// Walks `<pageFields>` in document order, recording each page field's
/// position on the axis and its single-item selection (`item`).
///
/// A `<pageField>` with no `fld` is skipped rather than defaulted to field
/// 0: unlike `<field x>` on a row/column axis, where 0 is a real index the
/// element is simply spelling out, an absent `fld` here names no field at
/// all, and inventing one would place a page header over a field the user
/// never filtered by.
void ParsePageFields(const pugi::xml_node& parent, pivot::PivotTable* out) {
  for (pugi::xml_node node = parent.child("pageField"); node; node = node.next_sibling("pageField")) {
    const std::optional<std::uint32_t> field_index = parse_xml_u32_attr_strict(node.attribute("fld"));
    if (!field_index.has_value()) {
      continue;
    }
    pivot::PivotPageField entry;
    entry.field_index = *field_index;
    entry.item_index = parse_xml_u32_attr_strict(node.attribute("item"));
    entry.hierarchy = node.attribute("hier")
                          ? std::optional<std::int32_t>(parse_xml_i32_attr(node.attribute("hier"), -1))
                          : std::nullopt;
    entry.name = node.attribute("name").as_string();
    entry.caption = node.attribute("cap").as_string();
    for (pugi::xml_node ext : node.child("extLst").children("ext")) {
      append_raw_xml(entry.raw_ext_xml, ext);
    }
    out->mutable_page_fields().push_back(std::move(entry));
  }
}

/// Walks `<dataFields>` in document order. A missing or empty `name` is
/// kept as an empty name; no default is derived on load.
Expected<void, Error> ParseDataFields(const pugi::xml_node& parent, pivot::PivotTable* out) {
  for (pugi::xml_node df = parent.child("dataField"); df; df = df.next_sibling("dataField")) {
    pivot::PivotDataField entry;
    entry.name = df.attribute("name").as_string();
    entry.field_index = attr_u32(df, "fld");
    entry.aggregation =
        enum_from_name(kPivotAggregationNames, df.attribute("subtotal").as_string(), pivot::Aggregation::Sum);
    if (pugi::xml_attribute nf = df.attribute("numFmtId"); nf) {
      entry.number_format = nf.value();
    }
    if (pugi::xml_attribute sa = df.attribute("showDataAs"); sa) {
      entry.show_as = enum_from_name(kPivotShowDataAsNames, sa.as_string(), pivot::ShowValuesAs::Normal);
    }
    if (pugi::xml_attribute bf = df.attribute("baseField"); bf) {
      entry.show_as_base_field = parse_xml_u32_attr(bf, 0U);
    }
    if (pugi::xml_attribute bi = df.attribute("baseItem"); bi) {
      entry.show_as_base_item = parse_xml_u32_attr(bi, 0U);
    }
    // As on `<pivotField>`: the one `<dataField>` is found under any prefix, and an extension holding anything
    // else is kept whole, `pivotShowAs` still read from it.
    for (pugi::xml_node ext : df.child("extLst").children("ext")) {
      const std::optional<pugi::xml_node> x14 =
          CaptureX14Ext(ext, kPivotDataFieldExtUri, "dataField", "pivotShowAs", entry.raw_ext_xml, entry.x14_attrs,
                        entry.x14_children_xml);
      if (!x14) {
        continue;
      }
      if (pugi::xml_attribute sa = x14->attribute("pivotShowAs"); sa) {
        entry.show_as = enum_from_name(kPivotShowAsX14Names, sa.as_string(), entry.show_as);
      }
    }
    out->mutable_data_fields().push_back(std::move(entry));
  }
  return Expected<void, Error>::Ok();
}

/// Keeps `node`'s report-form attributes in `out` when they depart from what
/// the writer derives for `layout`, so they are re-emitted instead of it.
///
/// `root` selects the `<pivotTableDefinition>` set (`compact`, `compactData`,
/// `outline`, `outlineData`, the form new fields take) over the
/// `<pivotField>` pair (`compact`, `outline`). Each attribute is compared at
/// its schema default when absent.
void CaptureFormOverride(const pugi::xml_node& node, pivot::PivotLayout layout, bool root,
                         std::vector<std::pair<std::string, std::string>>& out) {
  const bool compact = layout == pivot::PivotLayout::Compact;
  const bool outline = layout != pivot::PivotLayout::Tabular;
  bool matches = read_xsd_bool(node, "compact", true) == compact && read_xsd_bool(node, "outline", !root) == outline;
  if (root) {
    matches = matches && read_xsd_bool(node, "compactData", true) == compact &&
              read_xsd_bool(node, "outlineData", false) == outline;
  }
  if (matches) {
    return;
  }
  // Every attribute of the set is spelled out, an absent one at its default,
  // since the writer emits these in place of the whole derived set.
  struct FormAttr {
    const char* name;
    bool fallback;
  };
  const FormAttr root_attrs[] = {{"compact", true}, {"compactData", true}, {"outline", false}, {"outlineData", false}};
  const FormAttr field_attrs[] = {{"compact", true}, {"outline", true}};
  const std::size_t count = root ? 4U : 2U;
  for (std::size_t i = 0; i < count; ++i) {
    const FormAttr& entry = root ? root_attrs[i] : field_attrs[i];
    const pugi::xml_attribute attr = node.attribute(entry.name);
    out.emplace_back(entry.name, attr ? std::string(attr.value()) : std::string(entry.fallback ? "1" : "0"));
  }
}

/// Moves `altText` / `altTextSummary` off the x14 `<pivotTableDefinition>`
/// extension into `table`, leaving the rest of `extlst` for the verbatim bin.
void ExtractAltText(pugi::xml_node extlst, pivot::PivotTable* table) {
  for (pugi::xml_node ext : extlst.children("ext")) {
    pugi::xml_node x14 = child_local(ext, "pivotTableDefinition");
    if (!x14) {
      continue;
    }
    if (pugi::xml_attribute attr = x14.attribute("altText"); attr) {
      table->set_alt_text(attr.value());
      x14.remove_attribute(attr);
    }
    if (pugi::xml_attribute attr = x14.attribute("altTextSummary"); attr) {
      table->set_alt_text_summary(attr.value());
      x14.remove_attribute(attr);
    }
  }
}

/// The x14 `hideValuesRow` of `extlst`; false when no x14 extension states it.
bool ReadHideValuesRow(const pugi::xml_node& extlst) {
  for (pugi::xml_node ext : extlst.children("ext")) {
    if (pugi::xml_node x14 = child_local(ext, "pivotTableDefinition"); x14) {
      return read_xsd_bool(x14, "hideValuesRow", false);
    }
  }
  return false;
}

/// A boolean attribute that departs from `fallback`; nullopt when malformed (read as `fallback`) or
/// spelled at its default, which the typed form could not reproduce.
std::optional<bool> NonDefaultBool(const pugi::xml_attribute& attr, bool fallback) {
  const std::optional<bool> v = parse_xsd_bool(attr.value());
  if (!v || *v == fallback) {
    return std::nullopt;
  }
  return v;
}

/// Element children of `node`, or nullopt when it holds text or a child not named `name`.
std::optional<std::vector<pugi::xml_node>> OnlyChildren(const pugi::xml_node& node, std::string_view name) {
  std::vector<pugi::xml_node> out;
  for (pugi::xml_node child = node.first_child(); child; child = child.next_sibling()) {
    if (child.type() != pugi::node_element || name != child.name()) {
      return std::nullopt;
    }
    out.push_back(child);
  }
  return out;
}

/// The `count` attribute equals `n`.
bool CountIs(const pugi::xml_node& node, std::size_t n) {
  const std::optional<std::uint32_t> count = parse_xml_u32_attr_strict(node.attribute("count"));
  return count && *count == n;
}

/// The `name` children of a counted list whose only attribute is its matching `count`; nullopt when it is empty or
/// holds anything else.
std::optional<std::vector<pugi::xml_node>> CountedChildren(const pugi::xml_node& node, std::string_view name) {
  auto list = OnlyChildren(node, name);
  if (!list || list->empty() || !CountIs(node, list->size()) || node.first_attribute().next_attribute()) {
    return std::nullopt;
  }
  return list;
}

std::optional<pivot::PivotTableAreaReference> ReadAreaReference(const pugi::xml_node& node) {
  const auto xs = OnlyChildren(node, "x");
  if (!xs || !CountIs(node, xs->size())) {
    return std::nullopt;
  }
  pivot::PivotTableAreaReference ref;
  for (pugi::xml_attribute attr : node.attributes()) {
    const std::string_view name = attr.name();
    if (name == "field") {
      ref.field = parse_xml_u32_attr_strict(attr);
      if (!ref.field) {
        return std::nullopt;
      }
    } else if (name == "selected") {
      const std::optional<bool> v = NonDefaultBool(attr, true);
      if (!v) {
        return std::nullopt;
      }
      ref.selected = *v;
    } else if (name != "count") {
      return std::nullopt;
    }
  }
  for (const pugi::xml_node& x : *xs) {
    const pugi::xml_attribute v = x.attribute("v");
    const std::optional<std::uint32_t> index = parse_xml_u32_attr_strict(v);
    if (!index || v.next_attribute() || v.previous_attribute()) {
      return std::nullopt;
    }
    ref.items.push_back(*index);
  }
  return ref;
}

/// `<pivotArea>` in the typed form, or nullopt when it carries an attribute,
/// value or child the form does not hold.
std::optional<pivot::PivotTableArea> ReadTableArea(const pugi::xml_node& node) {
  pivot::PivotTableArea area;
  for (pugi::xml_attribute attr : node.attributes()) {
    const std::string_view name = attr.name();
    const std::string_view value = attr.value();
    bool* flag = nullptr;
    bool fallback = false;
    if (name == "field" || name == "fieldPosition") {
      std::optional<std::uint32_t>& slot = name == "field" ? area.field : area.field_position;
      slot = parse_xml_u32_attr_strict(attr);
      if (!slot) {
        return std::nullopt;
      }
      continue;
    }
    if (name == "type") {
      // Unknown text falls back to Normal, which the form never spells ("normal" is rejected too).
      area.type = enum_from_name(kPivotAreaTypeNames, value, pivot::PivotAreaType::Normal);
      if (area.type == pivot::PivotAreaType::Normal) {
        return std::nullopt;
      }
      continue;
    }
    if (name == "axis") {
      // None has no spelling, so it marks unknown text.
      area.axis = enum_from_name(kPivotAreaAxisNames, value, pivot::PivotAxis::None);
      if (*area.axis == pivot::PivotAxis::None) {
        return std::nullopt;
      }
      continue;
    }
    if (name == "dataOnly") {
      flag = &area.data_only;
      fallback = true;
    } else if (name == "labelOnly") {
      flag = &area.label_only;
    } else if (name == "grandRow") {
      flag = &area.grand_row;
    } else if (name == "grandCol") {
      flag = &area.grand_col;
    } else if (name == "outline") {
      flag = &area.outline;
      fallback = true;
    } else if (name == "collapsedLevelsAreSubtotals") {
      flag = &area.collapsed_levels_are_subtotals;
    } else {
      return std::nullopt;
    }
    const std::optional<bool> v = NonDefaultBool(attr, fallback);
    if (!v) {
      return std::nullopt;
    }
    *flag = *v;
  }
  const auto children = OnlyChildren(node, "references");
  if (!children || children->size() > 1U) {
    return std::nullopt;
  }
  if (!children->empty()) {
    const pugi::xml_node refs = children->front();
    const auto list = CountedChildren(refs, "reference");
    if (!list) {
      return std::nullopt;
    }
    for (const pugi::xml_node& ref_node : *list) {
      std::optional<pivot::PivotTableAreaReference> ref = ReadAreaReference(ref_node);
      if (!ref) {
        return std::nullopt;
      }
      area.references.push_back(std::move(*ref));
    }
  }
  return area;
}

/// The single `<pivotArea>` child of a `<format>` / `<chartFormat>`.
std::optional<pivot::PivotTableArea> ReadOnlyArea(const pugi::xml_node& node) {
  const auto children = OnlyChildren(node, "pivotArea");
  if (!children || children->size() != 1U) {
    return std::nullopt;
  }
  return ReadTableArea(children->front());
}

/// `<formats>` in the typed form; empty when any part of it is not held.
std::vector<pivot::PivotFormat> ReadFormats(const pugi::xml_node& node) {
  const auto list = CountedChildren(node, "format");
  if (!list) {
    return {};
  }
  std::vector<pivot::PivotFormat> out;
  for (const pugi::xml_node& f : *list) {
    pivot::PivotFormat format;
    for (pugi::xml_attribute attr : f.attributes()) {
      const std::string_view name = attr.name();
      if (name == "dxfId") {
        format.dxf_id = parse_xml_u32_attr_strict(attr);
        if (!format.dxf_id) {
          return {};
        }
      } else if (name == "action") {
        // Unknown text falls back to Formatting, which the form never spells ("formatting" is rejected too).
        format.action = enum_from_name(kPivotFormatActionNames, attr.value(), pivot::PivotFormatAction::Formatting);
        if (format.action == pivot::PivotFormatAction::Formatting) {
          return {};
        }
      } else {
        return {};
      }
    }
    std::optional<pivot::PivotTableArea> area = ReadOnlyArea(f);
    if (!area) {
      return {};
    }
    format.area = std::move(*area);
    out.push_back(std::move(format));
  }
  return out;
}

/// `<chartFormats>` in the typed form; empty when any part of it is not held.
std::vector<pivot::PivotChartFormat> ReadChartFormats(const pugi::xml_node& node) {
  const auto list = CountedChildren(node, "chartFormat");
  if (!list) {
    return {};
  }
  std::vector<pivot::PivotChartFormat> out;
  for (const pugi::xml_node& f : *list) {
    pivot::PivotChartFormat format;
    const std::optional<std::uint32_t> chart = parse_xml_u32_attr_strict(f.attribute("chart"));
    const std::optional<std::uint32_t> index = parse_xml_u32_attr_strict(f.attribute("format"));
    if (!chart || !index) {
      return {};
    }
    format.chart = *chart;
    format.format = *index;
    for (pugi::xml_attribute attr : f.attributes()) {
      const std::string_view name = attr.name();
      if (name == "series") {
        const std::optional<bool> v = NonDefaultBool(attr, false);
        if (!v) {
          return {};
        }
        format.series = *v;
      } else if (name != "chart" && name != "format") {
        return {};
      }
    }
    std::optional<pivot::PivotTableArea> area = ReadOnlyArea(f);
    if (!area) {
      return {};
    }
    format.area = std::move(*area);
    out.push_back(std::move(format));
  }
  return out;
}

/// The post-dataFields elements that go to `raw_passthrough_before_style_info`.
bool IsBeforeStyleElement(std::string_view name) {
  return name == "formats" || name == "conditionalFormats" || name == "chartFormats" || name == "pivotHierarchies";
}

/// True when a later sibling of `node` would land in the before-style bin.
bool BeforeStyleElementFollows(pugi::xml_node node) {
  for (node = node.next_sibling(); node; node = node.next_sibling()) {
    if (node.type() == pugi::node_element && IsBeforeStyleElement(node.name())) {
      return true;
    }
  }
  return false;
}

/// The report layout a `compact` / `outline` pair states; `compact` wins.
pivot::PivotLayout LayoutOf(bool compact, bool outline) {
  return compact ? pivot::PivotLayout::Compact : (outline ? pivot::PivotLayout::Outline : pivot::PivotLayout::Tabular);
}

/// Table-level attributes of `<pivotTableDefinition>`, including the unmodelled ones kept for re-emission.
void ReadRootAttributes(const pugi::xml_node& root, pivot::PivotTable& table) {
  if (pugi::xml_attribute name_attr = root.attribute("name"); name_attr) {
    table.set_name(name_attr.value());
  }
  // `dataCaption` is a required attribute; capture the authored value so
  // the writer re-emits it verbatim (default stays "Values" when absent).
  if (pugi::xml_attribute cap = root.attribute("dataCaption"); cap) {
    table.set_data_caption(cap.value());
  }
  table.set_pivot_cache_id(attr_u32(root, "cacheId"));

  // Grand-total layout flags. OOXML defaults both to true when absent, so a
  // file that turned grand totals OFF carries `rowGrandTotals="0"` /
  // `colGrandTotals="0"` explicitly. The model also defaults to true; we
  // read whatever is present so an OFF state survives the round trip
  // instead of silently flipping back to ON. The attributes are named after
  // the axis they total: `rowGrandTotals` is the grand total row at the
  // bottom (the model's column totals), `colGrandTotals` the column at the
  // right (the model's row totals).
  {
    const bool bottom_row = read_xsd_bool(root, "rowGrandTotals", true);
    const bool right_col = read_xsd_bool(root, "colGrandTotals", true);
    table.set_grand_totals(/*rows=*/right_col, /*cols=*/bottom_row);
    table.set_subtotal_hidden_items(read_xsd_bool(root, "subtotalHiddenItems", false));
  }

  // Report layout mode, provisionally from the table-level defaults Excel
  // gives new fields: `compact` (default true) wins over `outline` (default
  // false). The row fields' own attributes override it below.
  {
    const bool compact = read_xsd_bool(root, "compact", true);
    const bool outline = read_xsd_bool(root, "outline", false);
    table.set_layout(LayoutOf(compact, outline));
  }

  // Capture every root attribute the model does not represent structurally
  // (`updatedVersion`, `createdVersion`, `itemPrintTitles`, `indent`, ...)
  // so the writer re-emits them verbatim.
  if (pugi::xml_attribute caption = root.attribute("grandTotalCaption"); caption) {
    table.set_grand_total_caption(std::string(caption.value()));
  }
  table.set_auto_formatting(read_xsd_bool(root, "useAutoFormatting", false));
  table.set_enable_drill(read_xsd_bool(root, "enableDrill", true));
  table.set_show_error(read_xsd_bool(root, "showError", false));
  if (pugi::xml_attribute attr = root.attribute("errorCaption"); attr) {
    table.set_error_caption(std::string(attr.value()));
  }
  table.set_show_missing(read_xsd_bool(root, "showMissing", true));
  if (pugi::xml_attribute attr = root.attribute("missingCaption"); attr) {
    table.set_missing_caption(std::string(attr.value()));
  }
  table.set_show_headers(read_xsd_bool(root, "showHeaders", true));
  table.set_show_drill(read_xsd_bool(root, "showDrill", true));
  table.set_print_drill(read_xsd_bool(root, "printDrill", false));
  table.set_show_data_tips(read_xsd_bool(root, "showDataTips", true));
  table.set_grid_drop_zones(read_xsd_bool(root, "gridDropZones", false));
  table.set_show_empty_row(read_xsd_bool(root, "showEmptyRow", false));
  table.set_show_empty_col(read_xsd_bool(root, "showEmptyCol", false));
  table.set_field_print_titles(read_xsd_bool(root, "fieldPrintTitles", false));
  table.set_item_print_titles(read_xsd_bool(root, "itemPrintTitles", false));
  table.set_show_data_drop_down(read_xsd_bool(root, "showDataDropDown", true));
  table.set_multiple_field_filters(read_xsd_bool(root, "multipleFieldFilters", true));
  table.set_preserve_formatting(read_xsd_bool(root, "preserveFormatting", true));
  table.set_merge_item(read_xsd_bool(root, "mergeItem", false));
  table.set_indent(attr_u32(root, "indent", 1U));
  table.set_page_over_then_down(read_xsd_bool(root, "pageOverThenDown", false));
  table.set_page_wrap(attr_u32(root, "pageWrap", 0U));
  table.set_custom_list_sort(read_xsd_bool(root, "customListSort", true));
  capture_unknown_attrs(root,
                        {"name",
                         "cacheId",
                         "dataCaption",
                         "rowGrandTotals",
                         "colGrandTotals",
                         "compact",
                         "outline",
                         "compactData",
                         "outlineData",
                         "subtotalHiddenItems",
                         "grandTotalCaption",
                         "useAutoFormatting",
                         "enableDrill",
                         "dataOnRows",
                         "dataPosition",
                         "showError",
                         "errorCaption",
                         "showMissing",
                         "missingCaption",
                         "showHeaders",
                         "showDrill",
                         "printDrill",
                         "showDataTips",
                         "gridDropZones",
                         "showEmptyRow",
                         "showEmptyCol",
                         "fieldPrintTitles",
                         "itemPrintTitles",
                         "showDataDropDown",
                         "multipleFieldFilters",
                         "preserveFormatting",
                         "mergeItem",
                         "indent",
                         "pageOverThenDown",
                         "pageWrap",
                         "customListSort"},
                        table.mutable_passthrough_attrs());
}

/// `<location>`: the anchor range and the authored offset attributes.
Expected<void, Error> ReadLocation(const pugi::xml_node& root, pivot::PivotTable& table) {
  pugi::xml_node loc = root.child("location");
  if (!loc) {
    return make_error(FormulonErrorCode::kIoSheetCorrupt, "pivotTable*.xml: missing <location> element",
                      "context=pivot_table_reader");
  }
  pugi::xml_attribute ref_attr = loc.attribute("ref");
  if (!ref_attr) {
    return make_error(FormulonErrorCode::kIoSheetCorrupt, "pivotTable*.xml: <location> missing required ref attribute",
                      "context=pivot_table_reader");
  }
  RETURN_IF_ERROR(DecodeLocationRef(ref_attr.value(), &table));
  // The span now describes a range Excel itself wrote. Recording that keeps
  // the writer from replacing it with our own layout projection, which would
  // make a read -> write cycle rewrite an authored `ref`.
  table.mark_span_authored();

  // Capture the `<location>` offset attributes. ECMA-376 requires
  // `firstHeaderRow`, `firstDataRow`, and `firstDataCol`; `rowPageCount`
  // and `colPageCount` are optional but commonly present. We preserve each
  // exactly as present (absent stays absent) so the writer re-emits a
  // schema-valid `<location>` on round trip. Dropping the required ones
  // makes Excel flag the file for repair and rebuild the pivot, losing
  // layout.
  auto opt_u32_attr = [](const pugi::xml_node& node, const char* name) -> std::optional<std::uint32_t> {
    const pugi::xml_attribute a = node.attribute(name);
    if (!a) {
      return std::nullopt;
    }
    return parse_xml_u32_attr(a, 0U);
  };
  table.set_location_attributes(opt_u32_attr(loc, "firstHeaderRow"), opt_u32_attr(loc, "firstDataRow"),
                                opt_u32_attr(loc, "firstDataCol"), opt_u32_attr(loc, "rowPageCount"),
                                opt_u32_attr(loc, "colPageCount"));
  return Expected<void, Error>::Ok();
}

/// `<pivotFields>`, the row / column / page / data field lists and the report form they decide.
Expected<void, Error> ReadAxes(const pugi::xml_node& root, pivot::PivotTable& table) {
  if (pugi::xml_node fields = root.child("pivotFields"); fields) {
    RETURN_IF_ERROR(ParsePivotFields(fields, &table));
  }
  if (pugi::xml_node rows = root.child("rowFields"); rows) {
    std::optional<std::size_t> values_position;
    ParseFieldOrder(rows, &table.mutable_row_field_order(), &values_position);
    table.set_row_values_position(values_position);
  }
  // Excel renders the report form per field (`compact` and `outline` both
  // default to true); the first row field's pair decides the table's form.
  if (!table.row_field_order().empty()) {
    std::uint32_t index = 0;
    for (pugi::xml_node f = root.child("pivotFields").child("pivotField"); f;
         f = f.next_sibling("pivotField"), ++index) {
      if (index == table.row_field_order().front()) {
        const bool compact = read_xsd_bool(f, "compact", true);
        const bool outline = read_xsd_bool(f, "outline", true);
        table.set_layout(LayoutOf(compact, outline));
        break;
      }
    }
  }
  CaptureFormOverride(root, table.layout(), /*root=*/true, table.mutable_passthrough_attrs());
  {
    std::size_t index = 0;
    for (pugi::xml_node f = root.child("pivotFields").child("pivotField"); f && index < table.fields().size();
         f = f.next_sibling("pivotField"), ++index) {
      CaptureFormOverride(f, table.layout(), /*root=*/false, table.mutable_fields()[index].passthrough_attrs);
    }
  }
  if (pugi::xml_node cols = root.child("colFields"); cols) {
    std::optional<std::size_t> values_position;
    ParseFieldOrder(cols, &table.mutable_col_field_order(), &values_position);
    table.set_col_values_position(values_position);
  }
  // `<pageFields>` is owned by the model: the page-axis report order and the
  // selected item, neither of which `<pivotFields>` records.
  if (pugi::xml_node pages = root.child("pageFields"); pages) {
    ParsePageFields(pages, &table);
  }
  if (pugi::xml_node data = root.child("dataFields"); data) {
    RETURN_IF_ERROR(ParseDataFields(data, &table));
  }
  return Expected<void, Error>::Ok();
}

/// `<pivotTableStyleInfo>` into the structured style state.
void ReadStyleInfo(const pugi::xml_node& child, pivot::PivotTable& table) {
  pivot::PivotStyleInfo info;
  info.name = child.attribute("name").as_string();
  info.show_row_headers = read_xsd_bool(child, "showRowHeaders", false);
  info.show_col_headers = read_xsd_bool(child, "showColHeaders", false);
  info.show_row_stripes = read_xsd_bool(child, "showRowStripes", false);
  info.show_col_stripes = read_xsd_bool(child, "showColStripes", false);
  info.show_last_column = read_xsd_bool(child, "showLastColumn", false);
  table.set_style_info(std::move(info));
}

/// Direct children not read structurally, binned into the raw-XML buffers and typed format lists.
void ReadUnmodelledChildren(const pugi::xml_node& root, pivot::PivotTable& table) {
  // Capture any remaining direct children of <pivotTableDefinition> that
  // we do not model structurally into position-keyed raw-XML buffers, so
  // the writer can re-emit them at schema-valid slots.
  //
  // `CT_pivotTableDefinition` mandates a strict child order. `<rowItems>`
  // and `<colItems>` are the only unmodelled elements the schema places
  // *before* `<dataFields>`; they are binned by name into the two
  // pre-dataFields slots (rowItems after `<rowFields>`, colItems after
  // `<colFields>`). Every
  // other unmodelled element (`<formats>`, `<conditionalFormats>`,
  // `<chartFormats>`, `<calculatedFields>`, `<calculatedItems>`,
  // `<pivotTableStyleInfo>`, `<extLst>`, ...) belongs after `<dataFields>`. `<pivotTableStyleInfo>`
  // and `<filters>` are decoded into the structured state; the
  // post-dataFields elements the schema places before the style go to their
  // own bin, the rest to the tail buffer. Relative order within each bin
  // follows document order.
  // A read table states `hideValuesRow`: absent from the extension is `false`.
  table.set_hide_values_row(false);
  static const std::string_view kRecognized[] = {"location",   "pivotFields", "rowFields", "colFields",
                                                 "pageFields", "dataFields",  "filters"};
  for (pugi::xml_node child = root.first_child(); child; child = child.next_sibling()) {
    if (child.type() != pugi::node_element) {
      continue;
    }
    const std::string_view name = child.name();
    bool recognised = false;
    for (std::string_view r : kRecognized) {
      if (r == name) {
        recognised = true;
        break;
      }
    }
    if (recognised) {
      continue;
    }
    if (name == "pivotTableStyleInfo") {
      ReadStyleInfo(child, table);
      continue;
    }
    std::string* bucket = nullptr;
    if (name == "rowItems") {
      bucket = &table.mutable_raw_passthrough_after_row_fields();
    } else if (name == "colItems") {
      bucket = &table.mutable_raw_col_items();
    } else if (IsBeforeStyleElement(name)) {
      // Typed formats are written before the bin and typed chart formats after it.
      if (name == "formats" && table.formats().empty() && table.raw_passthrough_before_style_info().empty()) {
        table.mutable_formats() = ReadFormats(child);
        if (!table.formats().empty()) {
          continue;
        }
      } else if (name == "chartFormats" && table.chart_formats().empty() && !BeforeStyleElementFollows(child)) {
        table.mutable_chart_formats() = ReadChartFormats(child);
        if (!table.chart_formats().empty()) {
          continue;
        }
      }
      bucket = &table.mutable_raw_passthrough_before_style_info();
    } else {
      bucket = &table.mutable_raw_passthrough_xml();
      if (name == "extLst") {
        ExtractAltText(child, &table);
        table.set_hide_values_row(ReadHideValuesRow(child));
      }
    }
    append_raw_xml(*bucket, child);
  }
}

}  // namespace

Expected<pivot::PivotTable, Error> read_pivot_table_definition(const std::vector<std::uint8_t>& definition_bytes) {
  pugi::xml_document doc;
  RETURN_IF_ERROR(load_xml_part(doc, definition_bytes, "pivot_table_reader", "pivotTable*.xml", kNsSpreadsheetMl));
  pugi::xml_node root = doc.child("pivotTableDefinition");
  if (!root) {
    return make_error(FormulonErrorCode::kIoContentTypeInvalid, "pivotTable*.xml: missing <pivotTableDefinition> root",
                      "context=pivot_table_reader");
  }

  pivot::PivotTable table;
  table.set_definition_source(pivot::PivotDefinitionSource::kXlsx);
  ReadRootAttributes(root, table);

  RETURN_IF_ERROR(ReadLocation(root, table));

  RETURN_IF_ERROR(ReadAxes(root, table));
  // With no Values level among the field orders, `dataOnRows` is the table's own state rather than a restatement.
  if (!table.row_values_position() && !table.col_values_position() && read_xsd_bool(root, "dataOnRows", false)) {
    table.mutable_passthrough_attrs().emplace_back("dataOnRows", "1");
  }
  // `<filters>` is owned by the model: the public entries and the retained
  // rest are written back from `active_filters()` / `retained_filters()`.
  // Decoded after the axis orders, which a value entry's axis follows.
  if (pugi::xml_node filters = root.child("filters"); filters) {
    parse_pivot_filters(filters, &table);
  }
  ReadUnmodelledChildren(root, table);

  lift_pivot_sort_scopes(table);
  return table;
}

void assign_read_creation_orders(Workbook& wb, std::size_t sheet_index, std::size_t first_new) {
  std::uint64_t highest = 0;
  for (std::size_t i = 0; i < wb.sheet_count(); ++i) {
    for (const auto& table : wb.sheet(i).pivot_tables()) {
      if (table != nullptr) {
        highest = std::max(highest, table->creation_order());
      }
    }
  }
  auto& tables = wb.sheet(sheet_index).mutable_pivot_tables();
  std::size_t pending = 0;
  for (std::size_t i = first_new; i < tables.size(); ++i) {
    pending += tables[i] != nullptr ? 1U : 0U;
  }
  // keys preserve the saved part order on round trip
  for (std::size_t i = first_new; i < tables.size(); ++i) {
    if (tables[i] != nullptr) {
      tables[i]->set_creation_order(highest + pending--);
    }
  }
}

void log_pivot_part_skipped(std::string_view format, std::string_view part, std::string_view reason,
                            ReadDiagnostics* diagnostics) {
  StructuredLog("pivot.skipped").field("format", format).field("part", part).field("reason", reason).warn();
  if (diagnostics != nullptr) {
    ++diagnostics->skipped_feature_count;
  }
}

}  // namespace formulon::io
