//
// Implementation of the pivot-table-definition writer. See
// pivot_table_writer.h for the public contract; see
// pivot_table_reader.cpp for the symmetric grammar definition.

#include "io/pivot_table_writer.h"

#include <algorithm>
#include <cmath>
#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <string_view>
#include <variant>
#include <vector>

#include "io/ooxml_defs.h"
#include "io/pivot_attr_names.h"
#include "io/pivot_built_defaults.h"
#include "io/pivot_items_binding.h"
#include "io/pivot_sort_scope.h"
#include "io/pivot_table_writer_internal.h"
#include "io/xml_escape.h"
#include "io/xml_utils.h"
#include "pivot/filter_engine.h"
#include "pivot/pivot_table.h"
#include "pivot/pivot_types.h"
#include "pivot/show_values_as.h"
#include "utils/a1_ref.h"
#include "utils/xsd_bool.h"

namespace formulon::io {
namespace {

using detail::AppendAttrsInOrder;
using detail::AppendFilters;
using detail::AppendPivotField;
using detail::ApplyRenderedSpan;
using detail::AttrList;
using detail::BoundItems;
using detail::ComputeLocationDefaults;
using detail::FilterFieldIndex;
using detail::FindVerbatimExtElement;
using detail::HasFormOverride;
using detail::HasRawAttr;
using detail::IsFieldless;
using detail::LocationDefaults;
using detail::ReEmitsSource;
using detail::SavedColValuesPosition;
using detail::WithStartTagAttr;

/// Emits an A1 range string `"<topLeft>:<bottomRight>"` for the pivot's
/// rectangular anchor. The reader accepts both single-cell and range
/// forms; the writer always emits the range form for simplicity (and so
/// the bytes mirror what real Excel files contain).
std::string EncodeA1Range(std::uint32_t row, std::uint32_t col, std::uint32_t span_rows, std::uint32_t span_cols) {
  // Guard against zero spans on a default-constructed table: an empty
  // pivot anchor (0,0,0,0) becomes "A1:A1" rather than emitting an
  // invalid one-past-the-end address. The reader treats single-cell
  // refs as a 1x1 anchor, which matches the empty-table semantics on
  // the round trip.
  const std::uint32_t bot = span_rows == 0U ? row : row + span_rows - 1U;
  const std::uint32_t right = span_cols == 0U ? col : col + span_cols - 1U;
  std::string out = a1::encode_a1(row, col);
  out.push_back(':');
  out.append(a1::encode_a1(bot, right));
  return out;
}

/// Appends the `<ext>` holding the x14 `<pivotTableDefinition>`: the table's
/// alternative text and, when `hide_values_row`, the hidden caption row of the
/// Values field.
void AppendTableExt(std::string& out, const pivot::PivotTable& table, bool hide_values_row) {
  out.append("<ext uri=\"");
  out.append(kPivotTableExtUri);
  out.append("\"");
  append_xml_ns_decl(out, "x14", kNsX14);
  out.append("><x14:pivotTableDefinition");
  if (!table.alt_text().empty()) {
    append_xml_attr(out, "altText", table.alt_text());
  }
  if (!table.alt_text_summary().empty()) {
    append_xml_attr(out, "altTextSummary", table.alt_text_summary());
  }
  if (hide_values_row) {
    out.append(" hideValuesRow=\"1\"");
  }
  append_xml_ns_decl(out, "xm", kNsExcelMain);
  out.append("/></ext>");
}

/// Appends the tail bin with the table's alternative text put on its x14
/// `<pivotTableDefinition>` extension, adding the extension when the bin
/// carries an `<extLst>` without one.
void AppendTailWithAltText(std::string& out, const pivot::PivotTable& table) {
  const std::string& tail = table.raw_passthrough_xml();
  const bool has_alt = !table.alt_text().empty() || !table.alt_text_summary().empty();
  if (!has_alt) {
    out.append(tail);
    return;
  }
  if (const std::size_t at = FindVerbatimExtElement(tail, kPivotTableExtUri, "pivotTableDefinition");
      at != std::string::npos) {
    const std::string_view element(tail.data() + at, tail.size() - at);
    out.append(tail, 0, at);
    out.append(WithStartTagAttr(WithStartTagAttr(element, "altText", table.alt_text()), "altTextSummary",
                                table.alt_text_summary()));
    return;
  }
  if (const std::size_t close = tail.rfind("</extLst>"); close != std::string::npos) {
    out.append(tail, 0, close);
    AppendTableExt(out, table, /*hide_values_row=*/false);
    out.append(tail, close, std::string::npos);
    return;
  }
  out.append(tail);
}

/// `<pivotTableDefinition>` attribute names in CT_pivotTableDefinition order.
constexpr std::string_view kPivotTableAttrOrder[] = {
    "name",
    "cacheId",
    "dataOnRows",
    "dataPosition",
    "authKey",
    "applyNumberFormats",
    "applyBorderFormats",
    "applyFontFormats",
    "applyPatternFormats",
    "applyAlignmentFormats",
    "applyWidthHeightFormats",
    "dataCaption",
    "grandTotalCaption",
    "errorCaption",
    "showError",
    "missingCaption",
    "showMissing",
    "pageStyle",
    "pivotTableStyle",
    "vacatedStyle",
    "tag",
    "updatedVersion",
    "minRefreshableVersion",
    "asteriskTotals",
    "showItems",
    "editData",
    "disableFieldList",
    "showCalcMbrs",
    "visualTotals",
    "showMultipleLabel",
    "showDataDropDown",
    "showDrill",
    "printDrill",
    "showMemberPropertyTips",
    "showDataTips",
    "enableWizard",
    "enableDrill",
    "enableFieldProperties",
    "preserveFormatting",
    "useAutoFormatting",
    "pageWrap",
    "pageOverThenDown",
    "subtotalHiddenItems",
    "rowGrandTotals",
    "colGrandTotals",
    "fieldPrintTitles",
    "itemPrintTitles",
    "mergeItem",
    "showDropZones",
    "createdVersion",
    "indent",
    "showEmptyRow",
    "showEmptyCol",
    "showHeaders",
    "compact",
    "outline",
    "outlineData",
    "compactData",
    "published",
    "gridDropZones",
    "immersive",
    "multipleFieldFilters",
    "chartFormat",
    "rowHeaderCaption",
    "colHeaderCaption",
    "fieldListSortAscending",
    "mdxSubqueries",
    "customListSort",
};

/// Emits `<rowFields>` or `<colFields>` block. Only called when `order`
/// is non-empty or `values_position` is set.
///
/// `values_position`, when set, re-inserts `<field x="-2"/>` (the Values
/// pseudo-field marker `PivotTable::row_values_position()` /
/// `col_values_position()` records) at its original document position
/// among `order`'s real field indices.
void AppendFieldOrder(std::string& out, std::string_view tag, const std::vector<std::uint32_t>& order,
                      std::optional<std::size_t> values_position) {
  const std::size_t total = order.size() + (values_position.has_value() ? 1U : 0U);
  out.push_back('<');
  append_xml_open_counted(out, tag, total);
  std::size_t real_idx = 0;
  for (std::size_t i = 0; i < total; ++i) {
    out.append("<field x=\"");
    if (values_position.has_value() && *values_position == i) {
      out.append(std::to_string(pivot::kValuesFieldPosition));
    } else {
      out.append(std::to_string(order[real_idx]));
      ++real_idx;
    }
    out.append("\"/>");
  }
  out.append("</");
  out.append(tag);
  out.push_back('>');
}

/// Emits `<pivotTableStyleInfo>`; the name attribute is omitted when empty.
void AppendStyleInfo(std::string& out, const pivot::PivotStyleInfo& info) {
  out.append("<pivotTableStyleInfo");
  if (!info.name.empty()) {
    append_xml_attr(out, "name", info.name);
  }
  emit_xsd_bool_attr(out, "showRowHeaders", info.show_row_headers);
  emit_xsd_bool_attr(out, "showColHeaders", info.show_col_headers);
  emit_xsd_bool_attr(out, "showRowStripes", info.show_row_stripes);
  emit_xsd_bool_attr(out, "showColStripes", info.show_col_stripes);
  emit_xsd_bool_attr(out, "showLastColumn", info.show_last_column);
  out.append("/>");
}

/// Emits the `<dataFields>` block. Only called when
/// `table.data_fields()` is non-empty.
void AppendDataFields(std::string& out, const pivot::PivotTable& table, std::optional<pivot::PivotLeafCounts> leaves) {
  const std::vector<pivot::PivotDataField>& data_fields = table.data_fields();
  out.append("<dataFields count=\"");
  out.append(std::to_string(data_fields.size()));
  out.append("\">");
  for (const pivot::PivotDataField& df : data_fields) {
    out.append("<dataField name=\"");
    AppendXmlAttrEscaped(out, df.name);
    out.append("\" fld=\"");
    out.append(std::to_string(df.field_index));
    out.append("\"");
    // Excel omits `subtotal` at its `sum` default.
    if (df.aggregation != pivot::Aggregation::Sum) {
      append_xml_attr(out, "subtotal", enum_name(kPivotAggregationNames, df.aggregation, "sum"));
    }
    if (!df.number_format.empty()) {
      // Pass through verbatim; the reader stored whatever string was
      // in the source attribute (typically a numFmtId integer in
      // string form, but we do not enforce that here).
      append_xml_attr(out, "numFmtId", df.number_format);
    }
    const std::string_view x14_show_as = enum_name(kPivotShowAsX14Names, df.show_as);
    if (df.show_as != pivot::ShowValuesAs::Normal && x14_show_as.empty()) {
      out.append(" showDataAs=\"");
      // OOXML has only `runTotal`; the direction is carried by `baseField`.
      const pivot::ShowValuesAs show_as =
          df.show_as == pivot::ShowValuesAs::RunningTotalInCol ? pivot::ShowValuesAs::RunningTotalInRow : df.show_as;
      out.append(enum_name(kPivotShowDataAsNames, show_as));
      out.append("\"");
    }
    // Excel writes both on every data field, `0` when nothing set them. An unset base a mode reads is
    // saved as the one its evaluation falls back to, and left out when there is none.
    if (const std::optional<pivot::ShowAsBase> base = pivot::show_as_base(table, df, leaves)) {
      append_xml_attr_uint(out, "baseField", base->field);
      append_xml_attr_uint(out, "baseItem", base->item);
    }
    // The show-as extension carries the x14 mode plus whatever else the
    // source's `<x14:dataField>` held.
    // An extension the reader kept verbatim stays the one copy; its `pivotShowAs` follows the model.
    const std::size_t verbatim_x14 = FindVerbatimExtElement(df.raw_ext_xml, kPivotDataFieldExtUri, "dataField");
    const bool x14_ext = verbatim_x14 == std::string::npos &&
                         (!x14_show_as.empty() || !df.x14_attrs.empty() || !df.x14_children_xml.empty());
    if (!x14_ext && df.raw_ext_xml.empty()) {
      out.append("/>");
      continue;
    }
    out.append("><extLst>");
    if (x14_ext) {
      out.append("<ext uri=\"");
      out.append(kPivotDataFieldExtUri);
      out.append("\"");
      append_xml_ns_decl(out, "x14", kNsX14);
      out.append(">");
      out.append("<x14:dataField");
      if (!x14_show_as.empty()) {
        append_xml_attr(out, "pivotShowAs", x14_show_as);
      }
      append_raw_attrs(out, df.x14_attrs);
      if (df.x14_children_xml.empty()) {
        out.append("/></ext>");
      } else {
        out.push_back('>');
        out.append(df.x14_children_xml);
        out.append("</x14:dataField></ext>");
      }
    }
    if (verbatim_x14 == std::string::npos) {
      out.append(df.raw_ext_xml);
    } else {
      out.append(df.raw_ext_xml, 0, verbatim_x14);
      out.append(WithStartTagAttr(std::string_view(df.raw_ext_xml).substr(verbatim_x14), "pivotShowAs", x14_show_as));
    }
    out.append("</extLst></dataField>");
  }
  out.append("</dataFields>");
}

void AppendFlagAttr(std::string& out, std::string_view name, bool value, bool fallback) {
  if (value != fallback) {
    emit_xsd_bool_attr(out, name, value);
  }
}

/// `<pivotArea>` of a typed format, attributes in schema order and each only
/// when it departs from its default.
void AppendTableArea(std::string& out, const pivot::PivotTableArea& area) {
  out.append("<pivotArea");
  if (area.field) {
    append_xml_attr_uint(out, "field", *area.field);
  }
  if (area.type != pivot::PivotAreaType::Normal) {
    append_xml_attr(out, "type", enum_name(kPivotAreaTypeNames, area.type));
  }
  AppendFlagAttr(out, "dataOnly", area.data_only, true);
  AppendFlagAttr(out, "labelOnly", area.label_only, false);
  AppendFlagAttr(out, "grandRow", area.grand_row, false);
  AppendFlagAttr(out, "grandCol", area.grand_col, false);
  AppendFlagAttr(out, "outline", area.outline, true);
  AppendFlagAttr(out, "collapsedLevelsAreSubtotals", area.collapsed_levels_are_subtotals, false);
  if (area.axis && *area.axis != pivot::PivotAxis::None) {
    append_xml_attr(out, "axis", enum_name(kPivotAreaAxisNames, *area.axis));
  }
  if (area.field_position) {
    append_xml_attr_uint(out, "fieldPosition", *area.field_position);
  }
  if (area.references.empty()) {
    out.append("/>");
    return;
  }
  out.push_back('>');
  append_xml_open_counted(out, "<references", area.references.size());
  for (const pivot::PivotTableAreaReference& ref : area.references) {
    out.append("<reference");
    if (ref.field) {
      append_xml_attr_uint(out, "field", *ref.field);
    }
    append_xml_attr_uint(out, "count", static_cast<std::uint32_t>(ref.items.size()));
    AppendFlagAttr(out, "selected", ref.selected, true);
    out.push_back('>');
    for (const std::uint32_t item : ref.items) {
      out.append("<x");
      append_xml_attr_uint(out, "v", item);
      out.append("/>");
    }
    out.append("</reference>");
  }
  out.append("</references></pivotArea>");
}

void AppendFormats(std::string& out, const std::vector<pivot::PivotFormat>& formats) {
  append_xml_open_counted(out, "<formats", formats.size());
  for (const pivot::PivotFormat& format : formats) {
    out.append("<format");
    if (format.action != pivot::PivotFormatAction::Formatting) {
      append_xml_attr(out, "action", enum_name(kPivotFormatActionNames, format.action));
    }
    if (format.dxf_id) {
      append_xml_attr_uint(out, "dxfId", *format.dxf_id);
    }
    out.push_back('>');
    AppendTableArea(out, format.area);
    out.append("</format>");
  }
  out.append("</formats>");
}

void AppendChartFormats(std::string& out, const std::vector<pivot::PivotChartFormat>& formats) {
  append_xml_open_counted(out, "<chartFormats", formats.size());
  for (const pivot::PivotChartFormat& format : formats) {
    out.append("<chartFormat");
    append_xml_attr_uint(out, "chart", format.chart);
    append_xml_attr_uint(out, "format", format.format);
    AppendFlagAttr(out, "series", format.series, false);
    out.push_back('>');
    AppendTableArea(out, format.area);
    out.append("</chartFormat>");
  }
  out.append("</chartFormats>");
}

}  // namespace

namespace detail {

void AppendAttrsInOrder(std::string& out, const AttrList& attrs, const std::string_view* order, std::size_t count) {
  AttrList sorted;
  sorted.reserve(attrs.size());
  std::vector<bool> taken(attrs.size(), false);
  for (std::size_t k = 0; k < count; ++k) {
    for (std::size_t i = 0; i < attrs.size(); ++i) {
      if (!taken[i] && attrs[i].first == order[k]) {
        taken[i] = true;
        sorted.push_back(attrs[i]);
      }
    }
  }
  for (std::size_t i = 0; i < attrs.size(); ++i) {
    if (!taken[i]) {
      sorted.push_back(attrs[i]);
    }
  }
  append_raw_attrs(out, sorted);
}

bool IsFieldless(const pivot::PivotTable& table) {
  return table.row_field_order().empty() && table.col_field_order().empty() && table.page_field_order().empty() &&
         table.data_fields().empty();
}

std::optional<std::size_t> SavedColValuesPosition(const pivot::PivotTable& table) {
  std::optional<std::size_t> position = table.col_values_position();
  if (table.data_fields().size() >= 2U && !table.row_values_position().has_value() && !position.has_value()) {
    position = table.col_field_order().size();
  }
  return position;
}

LocationDefaults ComputeLocationDefaults(const pivot::PivotTable& table) {
  const std::optional<std::size_t> col_values_position = SavedColValuesPosition(table);
  const std::size_t row_entries = table.row_field_order().size() + (table.row_values_position().has_value() ? 1U : 0U);
  const std::size_t col_entries = table.col_field_order().size() + (col_values_position.has_value() ? 1U : 0U);
  const bool col_values_only = col_values_position.has_value() && table.col_field_order().empty();
  LocationDefaults d;
  if (IsFieldless(table)) {
    d.first_data_col = 0;
    return d;
  }
  if (col_values_only) {
    // Only the Values marker on columns: no "Column Labels" header row.
    d.first_header_row = 0;
    d.first_data_row = 1;
  } else {
    d.first_data_row = static_cast<std::uint32_t>(1U + col_entries);
  }
  const bool col_fields = !table.col_field_order().empty();
  // `gridDropZones` keeps a row-label column even with an empty row axis.
  const bool grid_without_rows = table.grid_drop_zones() && row_entries == 0 && !table.data_fields().empty();
  if (col_fields && !table.show_headers() && !(table.data_fields().size() == 1U && !table.row_field_order().empty())) {
    // Hidden field captions drop the "Column Labels" row, unless a lone data
    // field's caption holds its corner.
    d.first_header_row -= 1U;
    d.first_data_row -= 1U;
  } else if (!col_fields && table.grid_drop_zones() && !(grid_without_rows && table.data_fields().size() == 1U)) {
    // The classic layout's drop-zone row sits above the header, except over
    // a report holding a lone data field and nothing else.
    d.first_header_row += 1U;
    d.first_data_row += 1U;
  }
  if (row_entries > 0) {
    d.first_data_col = table.layout() == pivot::PivotLayout::Compact ? 1U : static_cast<std::uint32_t>(row_entries);
  } else if (grid_without_rows) {
    d.first_data_col = 1U;
  } else if (col_entries > 0) {
    d.first_data_col = 0;
  }
  if (row_entries == 0 && col_entries == 0 && table.data_fields().empty() && !table.grid_drop_zones()) {
    // Page fields alone: the one-cell body has no header.
    d.first_header_row = 0;
    d.first_data_row = 0;
    d.first_data_col = 0;
  }
  // Page fields fold into lines of `pageWrap` (0 is one line), down then over
  // unless `pageOverThenDown`.
  const std::size_t pages = table.page_field_order().size();
  if (pages > 0) {
    const std::size_t per_line = table.page_wrap() == 0U ? pages : std::min<std::size_t>(table.page_wrap(), pages);
    const auto lines = static_cast<std::uint32_t>((pages + per_line - 1U) / per_line);
    const auto across = static_cast<std::uint32_t>(per_line);
    d.row_page_count = table.page_over_then_down() ? lines : across;
    d.col_page_count = table.page_over_then_down() ? across : lines;
  }
  return d;
}

void ApplyRenderedSpan(const pivot::PivotTable& table, const PivotRenderedSpan& span, std::uint32_t& rows,
                       std::uint32_t& cols, std::uint32_t& top) {
  // A read span gone stale describes the report before the edit; the projection replaces it.
  const bool stale = table.span_read();
  rows = !stale && rows > span.rows ? rows : span.rows;
  cols = !stale && cols > span.cols ? cols : span.cols;
  // A page-field block taller than the anchor's headroom pushes the body down.
  top = top > span.top ? top : span.top;
}

}  // namespace detail

std::string write_pivot_table_definition(const pivot::PivotTable& table, std::optional<PivotRenderedSpan> rendered_span,
                                         const PivotCacheWritePlan* plan, const PivotItemsXml* items,
                                         std::optional<pivot::PivotLeafCounts> leaves) {
  std::string out;
  // Pre-reserve a rough lower bound. The XML declaration + root + location
  // run ~200B; per-field cost is ~80B with a few items each, per data-
  // field cost ~80B. This trims the first couple of growth-pass
  // reallocations without bloating tiny tables.
  std::size_t items_total = 0;
  for (const pivot::PivotField& f : table.fields()) {
    items_total += f.items.size();
  }
  out.reserve(256 + table.fields().size() * 80 + items_total * 16 + table.data_fields().size() * 80);

  out.append(kXmlDecl);
  out.append("<pivotTableDefinition xmlns=\"");
  out.append(kNsSpreadsheetMl);
  out.append("\"");
  // Modelled and captured attributes alike are written in
  // CT_pivotTableDefinition order, as Excel does; names the schema does not
  // list follow in captured order.
  AttrList attrs;
  const auto flag = [&attrs](bool on, const char* name, const char* value) {
    if (on) {
      attrs.emplace_back(name, value);
    }
  };
  attrs.emplace_back("name", table.name());
  attrs.emplace_back("cacheId", std::to_string(table.pivot_cache_id()));
  attrs.emplace_back("dataCaption", table.data_caption());
  if (table.grand_total_caption().has_value()) {
    attrs.emplace_back("grandTotalCaption", *table.grand_total_caption());
  }
  if (table.error_caption().has_value()) {
    attrs.emplace_back("errorCaption", *table.error_caption());
  }
  flag(table.show_error(), "showError", "1");
  if (table.missing_caption().has_value()) {
    attrs.emplace_back("missingCaption", *table.missing_caption());
  }
  flag(!table.show_missing(), "showMissing", "0");
  // Grand-total flags default to true in OOXML and in the model. Emit them
  // only when turned OFF so an explicit OFF state survives the round trip
  // (omitting them would let the reader's default flip the pivot back ON).
  // `rowGrandTotals` is the bottom grand total row, i.e. the model's column
  // totals; `colGrandTotals` the right-hand column, the model's row totals.
  flag(!table.grand_totals_cols(), "rowGrandTotals", "0");
  flag(!table.grand_totals_rows(), "colGrandTotals", "0");
  // The Values level sitting among the row fields is what `dataOnRows` states;
  // it is written from the field orders, never from a stored copy.
  flag(table.data_fields().size() >= 2U && table.row_values_position().has_value(), "dataOnRows", "1");
  flag(table.subtotal_hidden_items(), "subtotalHiddenItems", "1");
  flag(!table.show_data_drop_down(), "showDataDropDown", "0");
  flag(!table.show_drill(), "showDrill", "0");
  flag(table.print_drill(), "printDrill", "1");
  flag(!table.show_data_tips(), "showDataTips", "0");
  flag(!table.enable_drill(), "enableDrill", "0");
  flag(!table.preserve_formatting(), "preserveFormatting", "0");
  flag(table.auto_formatting(), "useAutoFormatting", "1");
  if (table.page_wrap() != 0U) {
    attrs.emplace_back("pageWrap", std::to_string(table.page_wrap()));
  }
  flag(table.page_over_then_down(), "pageOverThenDown", "1");
  flag(table.field_print_titles(), "fieldPrintTitles", "1");
  flag(table.item_print_titles(), "itemPrintTitles", "1");
  flag(table.merge_item(), "mergeItem", "1");
  // Excel saves the low seven bits of `indent`, in xlsx as in xlsb.
  if (const std::uint32_t indent = table.indent() & 0x7FU; indent != 1U) {
    attrs.emplace_back("indent", std::to_string(indent));
  }
  flag(table.show_empty_row(), "showEmptyRow", "1");
  flag(table.show_empty_col(), "showEmptyCol", "1");
  flag(!table.show_headers(), "showHeaders", "0");
  // Report layout as Excel writes it at table level, where it is the form
  // new fields take (`compact` defaults to true, `outline` to false). A form
  // read back that departs from it is re-emitted from `passthrough_attrs`.
  if (!HasFormOverride(table.passthrough_attrs())) {
    const bool outline = table.layout() != pivot::PivotLayout::Tabular;
    const bool compact = table.layout() == pivot::PivotLayout::Compact;
    flag(!compact, "compact", "0");
    flag(!compact, "compactData", "0");
    flag(outline, "outline", "1");
    flag(outline, "outlineData", "1");
  }
  flag(table.grid_drop_zones(), "gridDropZones", "1");
  flag(!table.multiple_field_filters(), "multipleFieldFilters", "0");
  flag(!table.custom_list_sort(), "customListSort", "0");
  // Without `updatedVersion` Excel adds a stray caption row above the
  // pivot on refresh; a captured value is re-emitted with the rest.
  if (!HasRawAttr(table.passthrough_attrs(), "updatedVersion")) {
    attrs.emplace_back("updatedVersion", std::to_string(kBuiltTableUpdatedVersion));
  }
  // A table with no Values level carries its own `dataOnRows`; with one, the field orders state it.
  const bool carries_data_axis = !table.row_values_position().has_value() && !SavedColValuesPosition(table).has_value();
  for (const auto& attr : table.passthrough_attrs()) {
    if ((attr.first != "dataOnRows" || carries_data_axis) && attr.first != "dataPosition") {
      attrs.push_back(attr);
    }
  }
  AppendAttrsInOrder(out, attrs, kPivotTableAttrOrder);
  out.append(">");

  const std::optional<std::size_t> col_values_position = SavedColValuesPosition(table);
  const LocationDefaults loc_defaults = ComputeLocationDefaults(table);

  out.append("<location ref=\"");
  // Anchor is unconditionally emitted as a range; an empty table
  // (span_rows == span_cols == 0) round-trips through the single-cell
  // form via EncodeA1Range's zero-span guard.
  //
  // A span the reader decoded is Excel's own and is re-emitted verbatim.
  //
  // A span read from a file that an edit made stale is replaced by the
  // projection. Otherwise the projection acts as a floor rather than a replacement.
  // Under-sizing is the failure that matters: a `ref` smaller than the grid
  // the pivot draws makes Excel terminate when the report is refreshed, and
  // that is what a model assembled in memory produces, because nothing
  // revises the span it was created with as fields are added. Over-sizing
  // is not a failure -- Excel reserves the range and recomputes it on
  // refresh -- so a caller that deliberately set a wider span through
  // `fm_sheet_set_pivot_anchor` keeps it.
  std::uint32_t span_rows = table.span_rows();
  std::uint32_t span_cols = table.span_cols();
  std::uint32_t ref_top = table.anchor_row();
  if (rendered_span.has_value() && !table.has_authored_span()) {
    ApplyRenderedSpan(table, *rendered_span, span_rows, span_cols, ref_top);
  }
  const bool blocked = table.blocked().has_value();
  // A withheld report is saved as its anchor cell alone.
  AppendXmlAttrEscaped(out, blocked ? a1::encode_a1(table.anchor_row(), table.anchor_col())
                                    : EncodeA1Range(ref_top, table.anchor_col(), span_rows, span_cols));
  out.append("\"");
  // ECMA-376 requires firstHeaderRow / firstDataRow / firstDataCol. Preserve
  // authored values, including explicit zero, while supplying the schema's
  // independent fallback for a model built without those attributes.
  const auto offset = [blocked](std::optional<std::uint32_t> authored, std::uint32_t derived) {
    return blocked ? 0U : authored.value_or(derived);
  };
  append_xml_attr_uint_if(out, "firstHeaderRow",
                          offset(table.location_first_header_row(), loc_defaults.first_header_row));
  append_xml_attr_uint_if(out, "firstDataRow", offset(table.location_first_data_row(), loc_defaults.first_data_row));
  append_xml_attr_uint_if(out, "firstDataCol", offset(table.location_first_data_col(), loc_defaults.first_data_col));
  // rowPageCount / colPageCount are optional: a table without page fields omits them, and so does a
  // withheld report, whose page cells are empty; the model keeps the counts.
  if (!blocked) {
    append_xml_attr_uint_if(
        out, "rowPageCount",
        table.location_row_page_count() ? table.location_row_page_count() : loc_defaults.row_page_count);
    append_xml_attr_uint_if(
        out, "colPageCount",
        table.location_col_page_count() ? table.location_col_page_count() : loc_defaults.col_page_count);
  }
  out.append("/>");

  // `<pivotFields>` is always emitted (even for an empty count) so the
  // structure stays self-describing and round-trips through the reader's
  // optional-block scan unambiguously.
  out.append("<pivotFields count=\"");
  out.append(std::to_string(table.fields().size()));
  out.append("\">");
  for (std::size_t i = 0; i < table.fields().size(); ++i) {
    bool used_as_data = false;
    for (const pivot::PivotDataField& df : table.data_fields()) {
      used_as_data = used_as_data || df.field_index == i;
    }
    const PivotCacheFieldWritePlan* field_plan = field_write_plan(plan, i);
    // A re-emitted filter leaves the field's `measureFilter` as it was read.
    const bool measure_filter =
        std::any_of(table.active_filters().begin(), table.active_filters().end(), [&](const pivot::PivotFilter& f) {
          return pivot::is_value_filter_type(f.type) && !ReEmitsSource(table, f) && FilterFieldIndex(table, f) == i;
        });
    AppendPivotField(out, table.fields()[i], BoundItems(table.fields()[i], field_plan), table.layout(), used_as_data,
                     measure_filter, pivot_field_trailing_children(table, table.fields()[i]));
  }
  out.append("</pivotFields>");

  if (!table.row_field_order().empty() || table.row_values_position().has_value()) {
    AppendFieldOrder(out, "rowFields", table.row_field_order(), table.row_values_position());
  }
  // `<rowItems>` and `<colItems>`: the lines generated for an edited table, else
  // the report as it was read. An edited table without generated lines leaves
  // them out only when its cache asks Excel to rebuild the report on open;
  // otherwise nothing would ever redraw it.
  const bool rebuilt_on_open = table.layout_dirty() && plan != nullptr && plan->refresh_on_load;
  // An empty frame carries no row or column lines.
  const bool fieldless = IsFieldless(table);
  if (!fieldless && items != nullptr) {
    out.append(items->row_items);
  } else if (!fieldless && !rebuilt_on_open) {
    out.append(table.raw_passthrough_after_row_fields());
  }

  if (!table.col_field_order().empty() || col_values_position.has_value()) {
    AppendFieldOrder(out, "colFields", table.col_field_order(), col_values_position);
  }
  if (!fieldless && items != nullptr) {
    out.append(items->col_items);
  } else if (!fieldless && !rebuilt_on_open) {
    out.append(table.raw_col_items());
  }
  // `<pageFields>`, which the schema places before `<dataFields>`, from the
  // model's page order; a field with no entry of its own gets the non-OLAP
  // `hier="-1"` Excel writes for a page field bound to a cache field.
  if (const std::vector<std::uint32_t> page_order = table.page_field_order(); !page_order.empty()) {
    out.append("<pageFields count=\"");
    out.append(std::to_string(page_order.size()));
    out.append("\">");
    for (const std::uint32_t idx : page_order) {
      const pivot::PivotPageField* page = table.find_page_field(idx);
      out.append("<pageField fld=\"");
      out.append(std::to_string(idx));
      out.push_back('"');
      if (page != nullptr && page->item_index.has_value()) {
        append_xml_attr_uint(out, "item", *page->item_index);
      }
      const std::optional<std::int32_t> hierarchy = page != nullptr ? page->hierarchy : std::optional<std::int32_t>(-1);
      if (hierarchy.has_value()) {
        append_xml_attr_int(out, "hier", *hierarchy);
      }
      if (page != nullptr && !page->name.empty()) {
        append_xml_attr(out, "name", page->name);
      }
      if (page != nullptr && !page->caption.empty()) {
        append_xml_attr(out, "cap", page->caption);
      }
      if (page == nullptr || page->raw_ext_xml.empty()) {
        out.append("/>");
        continue;
      }
      out.append("><extLst>");
      out.append(page->raw_ext_xml);
      out.append("</extLst></pageField>");
    }
    out.append("</pageFields>");
  }

  if (!table.data_fields().empty()) {
    AppendDataFields(out, table, leaves);
  }

  // Re-emit the post-dataFields bins around `<pivotTableStyleInfo>`: the
  // unmodelled elements the schema places before it (`<formats>`,
  // `<conditionalFormats>`, `<chartFormats>`, `<pivotHierarchies>`), then
  // the style, the modelled `<filters>`, then the rest (hierarchy usage,
  // `<extLst>`, ...). The bin bytes are owned by the table and re-appended
  // verbatim so a read -> write round trip preserves features this version
  // does not model structurally. Tables built from scratch leave every bin
  // empty. Typed `<formats>` precede the bin and typed `<chartFormats>` follow it.
  if (!table.formats().empty()) {
    AppendFormats(out, table.formats());
  }
  out.append(table.raw_passthrough_before_style_info());
  if (!table.chart_formats().empty()) {
    AppendChartFormats(out, table.chart_formats());
  }
  if (table.style_info().has_value()) {
    AppendStyleInfo(out, *table.style_info());
  }
  AppendFilters(out, table);
  AppendTailWithAltText(out, table);
  // A table read from a file keeps its own `<extLst>`. A built one takes the extensions Excel's save of it holds:
  // the x14 one for the hidden Values caption row (without it Excel adds a caption row above the pivot on refresh)
  // and alternative text, then the pivotTableDefinition16 one.
  if (table.raw_passthrough_xml().find("<extLst") == std::string::npos) {
    const bool hide_values_row = table_hides_values_row(table);
    out.append("<extLst>");
    if (hide_values_row || !table.alt_text().empty() || !table.alt_text_summary().empty()) {
      AppendTableExt(out, table, hide_values_row);
    }
    out.append(kBuiltTableDefinition16Ext);
    out.append("</extLst>");
  }

  out.append("</pivotTableDefinition>");
  return out;
}

}  // namespace formulon::io
