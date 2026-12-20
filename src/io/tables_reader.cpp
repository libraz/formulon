//
// Implementation of the tables-part reader. See tables_reader.h for the
// public contract.

#include "io/tables_reader.h"

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "io/auto_filter_xml.h"
#include "io/ooxml_defs.h"
#include "io/xml_escape.h"
#include "io/xml_utils.h"
#include "pugixml.hpp"
#include "utils/error.h"
#include "utils/expected.h"
#include "utils/status_macros.h"
#include "utils/structured_log.h"
#include "utils/xsd_bool.h"

namespace formulon {
namespace io {
namespace {

/// `data_dxf_read`: a column's `dataDxfId` went to TableColumn::data_dxf_id and is not captured.
std::string CaptureExtraAttrs(const pugi::xml_node& node, bool root, bool data_dxf_read = false) {
  std::string out;
  if (root) {
    for (pugi::xml_attribute attr : node.attributes()) {
      const std::string_view name(attr.name());
      const bool is_known_root = name == "id" || name == "name" || name == "displayName" || name == "ref" ||
                                 name == "headerRowCount" || name == "insertRow" || name == "insertRowShift" ||
                                 name == "totalsRowCount" || name == "totalsRowShown" || name == "xmlns";
      if (is_known_root) {
        continue;
      }
      append_xml_attr(out, name, attr.value());
    }
    return out;
  }

  std::vector<std::pair<std::string, std::string>> captured;
  // `headerRowDxfId` and `headerRowCellStyle` on a column make Excel refuse the whole file, so they are dropped.
  capture_unknown_attrs(
      node, {"id", "name", "totalsRowLabel", "totalsRowFunction", "headerRowDxfId", "headerRowCellStyle"}, captured);
  if (data_dxf_read) {
    captured.erase(
        std::remove_if(captured.begin(), captured.end(), [](const auto& attr) { return attr.first == "dataDxfId"; }),
        captured.end());
  }

  std::vector<std::pair<std::string, std::string>> namespace_attrs;
  std::vector<std::pair<std::string, std::string>> other_attrs;
  namespace_attrs.reserve(captured.size());
  other_attrs.reserve(captured.size());
  for (auto& attr : captured) {
    if (std::string_view(attr.first).rfind("xmlns:", 0U) == 0U) {
      namespace_attrs.push_back(std::move(attr));
    } else {
      other_attrs.push_back(std::move(attr));
    }
  }

  const auto append_namespace_if_missing = [&namespace_attrs](std::string name, std::string value) {
    for (const auto& existing : namespace_attrs) {
      if (existing.first == name) {
        return;
      }
    }
    namespace_attrs.emplace_back(std::move(name), std::move(value));
  };

  // Keep every local declaration, used by an attribute or not.
  for (pugi::xml_attribute attr : node.attributes()) {
    const std::string_view name(attr.name());
    if (name.rfind("xmlns:", 0U) == 0U) {
      append_namespace_if_missing(std::string(name), std::string(attr.value()));
    }
  }

  // Carry each `mc:Ignorable` prefix's in-scope binding; the writer drops the column's ancestors.
  for (pugi::xml_attribute ignorable : node.attributes()) {
    const std::string_view attr_name(ignorable.name());
    const std::size_t colon = attr_name.find(':');
    if (colon == std::string_view::npos || attr_name.substr(colon + 1U) != "Ignorable" ||
        find_namespace_binding(node, attr_name.substr(0U, colon)) != kNsMarkupCompat) {
      continue;
    }
    const std::string_view prefixes(ignorable.value());
    std::size_t position = 0U;
    while (position < prefixes.size()) {
      while (position < prefixes.size() && is_xml_space(prefixes[position])) {
        ++position;
      }
      const std::size_t begin = position;
      while (position < prefixes.size() && !is_xml_space(prefixes[position])) {
        ++position;
      }
      if (begin == position) {
        continue;
      }
      const std::string_view prefix = prefixes.substr(begin, position - begin);
      const std::string_view uri = find_namespace_binding(node, prefix);
      if (!uri.empty()) {
        std::string declaration("xmlns:");
        declaration.append(prefix);
        append_namespace_if_missing(std::move(declaration), std::string(uri));
      }
    }
  }

  append_raw_attrs(out, namespace_attrs);
  append_raw_attrs(out, other_attrs);
  return out;
}

}  // namespace

Expected<TableMetadata, Error> read_table(const std::vector<std::uint8_t>& table_bytes, std::size_t sheet_index,
                                          ReadDiagnostics* diagnostics) {
  pugi::xml_document doc;
  RETURN_IF_ERROR(load_xml_part(doc, table_bytes, "tables_reader", "table*.xml", kNsSpreadsheetMl));
  pugi::xml_node root = doc.child("table");
  if (!root) {
    return make_error(FormulonErrorCode::kIoContentTypeInvalid, "table*.xml: missing <table> root",
                      "context=tables_reader");
  }

  TableMetadata table;
  table.sheet_index = sheet_index;
  table.id = attr_u32(root, "id");
  table.name = attr_text(root, "name");
  table.display_name = attr_text(root, "displayName");
  table.root_extra_attrs = CaptureExtraAttrs(root, /*root=*/true);

  // `ref` is required; an absent / empty value rejects the part.
  const std::string_view ref_v = attr_str(root, "ref");
  if (ref_v.empty()) {
    return make_error(FormulonErrorCode::kIoSheetCorrupt, "table*.xml: missing required ref attribute",
                      "context=tables_reader");
  }
  table.ref = ref_v;

  // headerRowCount defaults to 1 in the OOXML spec — i.e. tables have a
  // header row by default. Only an explicit "0" disables it.
  if (pugi::xml_attribute hrc = root.attribute("headerRowCount"); hrc) {
    if (attr_u32(root, "headerRowCount", 1U) == 0U) {
      table.header_row = false;
    }
  }
  // totalsRowCount defaults to 0 (no totals row).
  if (attr_u32(root, "totalsRowCount") >= 1U) {
    table.totals_row = true;
  }
  table.totals_row_shown = parse_xsd_bool(root.attribute("totalsRowShown").value());
  if (pugi::xml_attribute insert_row = root.attribute("insertRow"); insert_row) {
    table.insert_row = read_xsd_bool(insert_row, false);
  }
  if (pugi::xml_attribute insert_row_shift = root.attribute("insertRowShift"); insert_row_shift) {
    table.insert_row_shift = read_xsd_bool(insert_row_shift, false);
  }

  if (pugi::xml_node cols_node = root.child("tableColumns"); cols_node) {
    for (pugi::xml_node col = cols_node.child("tableColumn"); col; col = col.next_sibling("tableColumn")) {
      TableColumn entry;
      entry.id = attr_u32(col, "id");
      entry.name = attr_text(col, "name");
      entry.totals_label = attr_str(col, "totalsRowLabel");
      entry.totals_function = attr_str(col, "totalsRowFunction");
      // A dataDxfId that is not an unsigned decimal is kept verbatim, as every unread attribute is.
      if (const pugi::xml_attribute data_dxf = col.attribute("dataDxfId"); data_dxf) {
        entry.data_dxf_id = parse_xml_u32_attr_strict(data_dxf);
      }
      entry.extra_attrs = CaptureExtraAttrs(col, /*root=*/false, entry.data_dxf_id.has_value());
      if (col.attribute("headerRowDxfId") || col.attribute("headerRowCellStyle")) {
        StructuredLog("io.table.column_header.skip").field("column", std::string_view(entry.name)).warn();
        if (diagnostics != nullptr) {
          ++diagnostics->skipped_feature_count;
        }
      }
      // Preserve <calculatedColumnFormula> verbatim. Children come
      // after attributes per the OOXML schema, so this lookup runs
      // last for the column. pugixml's `text().as_string()` already
      // decodes ordinary XML entities; `AppendOoxmlTextUnescaped`
      // additionally decodes the OOXML `_xHHHH_` control-character
      // escapes the writer emits for this slot (`AppendXmlEscaped` in
      // ooxml_writer.cpp).
      if (pugi::xml_node fn_node = col.child("calculatedColumnFormula"); fn_node) {
        AppendOoxmlTextUnescaped(entry.calculated_column_formula, fn_node.text().as_string());
        entry.calculated_column_formula_array = read_xsd_bool(fn_node, "array", false);
      }
      if (pugi::xml_node totals_node = col.child("totalsRowFormula"); totals_node) {
        AppendOoxmlTextUnescaped(entry.totals_row_formula, totals_node.text().as_string());
        entry.totals_row_formula_array = read_xsd_bool(totals_node, "array", false);
      }
      for (const char* tail : {"xmlColumnPr", "extLst"}) {
        if (pugi::xml_node node = col.child(tail); node) {
          append_raw_xml(entry.trailing_children_xml, node);
        }
      }
      table.columns.push_back(std::move(entry));
    }
  }

  if (pugi::xml_node style_info = root.child("tableStyleInfo"); style_info) {
    TableStyleInfo& info = table.style_info;
    info.present = true;
    info.name = attr_str(style_info, "name");
    info.show_first_column = read_xsd_bool(style_info, "showFirstColumn", false);
    info.show_last_column = read_xsd_bool(style_info, "showLastColumn", false);
    info.show_row_stripes = read_xsd_bool(style_info, "showRowStripes", false);
    info.show_column_stripes = read_xsd_bool(style_info, "showColumnStripes", false);
    std::vector<std::pair<std::string, std::string>> extra;
    capture_unknown_attrs(style_info,
                          {"name", "showFirstColumn", "showLastColumn", "showRowStripes", "showColumnStripes"}, extra);
    append_raw_attrs(info.extra_attrs, extra);
  }
  if (pugi::xml_node auto_filter = root.child("autoFilter"); auto_filter) {
    table.auto_filter_xml.set(auto_filter_from_node(auto_filter));
  }
  if (pugi::xml_node sort_state = root.child("sortState"); sort_state) {
    table.sort_state_xml = raw_xml(sort_state);
  }
  if (pugi::xml_node ext_lst = root.child("extLst"); ext_lst) {
    table.ext_lst_xml = raw_xml(ext_lst);
  }

  return table;
}

}  // namespace io
}  // namespace formulon
