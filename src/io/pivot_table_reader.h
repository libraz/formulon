//
// Reader for one OOXML `xl/pivotTables/pivotTable*.xml` part. Parses the
// pivot-table definition into a `formulon::pivot::PivotTable`. Does NOT
// resolve the cache link (cacheId integer is captured verbatim; the
// caller looks it up against the workbook's pivot caches).
//
// Design references:
//   * src/io/pivot_cache_reader.h (sister reader)

#ifndef FORMULON_IO_PIVOT_TABLE_READER_H_
#define FORMULON_IO_PIVOT_TABLE_READER_H_

#include <cstddef>
#include <cstdint>
#include <string_view>
#include <vector>

#include "pivot/pivot_table.h"
#include "utils/error.h"
#include "utils/expected.h"

namespace pugi {
class xml_node;
}  // namespace pugi

namespace formulon {
class Workbook;
}  // namespace formulon

namespace formulon::io {

struct ReadDiagnostics;

/// Parses one `xl/pivotTables/pivotTable*.xml` part.
///
/// Behaviour:
///   * Root must be `<pivotTableDefinition>`. Otherwise
///     `kIoContentTypeInvalid`.
///   * `name` and `cacheId` come from the root attributes;
///     `cacheId` defaults to 0 if missing/non-numeric (Excel always
///     emits it).
///   * `<location>` `ref` attribute is required and must parse as
///     a valid A1:A1 range. Missing/empty/unparseable -> `kIoSheetCorrupt`.
///     The parsed range becomes `anchor_row` / `anchor_col` /
///     `span_rows` / `span_cols`.
///   * `<pivotFields>` walked in document order. Each `<pivotField>`:
///       - axis attribute mapped:
///           "axisRow"  -> PivotAxis::Row
///           "axisCol"  -> PivotAxis::Col
///           "axisPage" -> PivotAxis::Page
///           "axisValues" / unset -> PivotAxis::Value (Excel writes
///             `axisValues` for fields exclusively used as data, but
///             unset is also common — both fold to Value here).
///       - `name` attribute -> custom_name (Excel uses this when
///         the user has renamed the field; falls back to the cache
///         field name when absent — the caller resolves that).
///       - `numFmtId` -> number_format, kept as the decimal id string.
///       - `subtotalTop` "1" / "0" -> subtotal_top.
///       - `<items>` walked in document order. `<item t="default">` /
///         `<item t="grand">` are skipped (subtotal/grand-total
///         entries; not real items). `<item x="N">` references the
///         shared-item index in the cache; we capture the index but
///         leave the `name` field empty (resolved at evaluator time).
///         `<item h="1">` flips visibility off.
///   * `<rowFields>` -> row_field_order (each `<field x="N">` -> N).
///     `<colFields>` -> col_field_order similarly.
///   * `<dataFields>` walked in document order. Each `<dataField>`:
///       - `name` -> PivotDataField::name (required; missing/empty
///         is `kIoSheetCorrupt`).
///       - `fld` -> field_index (defaults to 0).
///       - `subtotal` mapped:
///           "sum"     -> Aggregation::Sum  (default)
///           "count"   -> Aggregation::Count
///           "average" -> Aggregation::Average
///           "max"     -> Aggregation::Max
///           "min"     -> Aggregation::Min
///           "product" -> Aggregation::Product
///           "countNums" -> Aggregation::CountNumbers
///           "stdDev"  -> Aggregation::StdDev
///           "stdDevp" -> Aggregation::StdDevP
///           "var"     -> Aggregation::Var
///           "varp"    -> Aggregation::VarP
///         Unrecognized -> Aggregation::Sum (with no error; future-
///         compat with Excel additions).
///       - `numFmtId` -> number_format (we capture it as a stringified
///         int; a follow-up converts it to a real format code via
///         the styles part).
///   * `<pageFields>` walked in document order. Each `<pageField>`
///     records `fld` -> the page-axis field index (an entry without
///     `fld` is skipped, not defaulted to 0) and `item` -> the single
///     selected item, absent when the field shows every item or several;
///     `hier`, `name` and `cap` are kept for the writer. The model owns the
///     block: nothing of it is passed through. See `PivotTable::page_fields`.
///   * `<formats>`, `<conditionalFormats>`, `<chartFormats>`, etc. are
///     silently skipped (preserved as bytes by a future writer).
///
/// Errors:
///   * `kIoXmlParse` — pugixml could not parse the bytes.
///   * `kIoContentTypeInvalid` — root is not `<pivotTableDefinition>`.
///   * `kIoSheetCorrupt` — `<location ref>` missing/unparseable, or a
///     `<dataField>` has no `name`, or an `<item x>` index is not an unsigned
///     32-bit integer.
Expected<pivot::PivotTable, Error> read_pivot_table_definition(const std::vector<std::uint8_t>& definition_bytes);

/// Decodes a `<filters>` element into `table`'s filter lists exactly as
/// `read_pivot_table_definition` does; `table`'s fields and axis orders must
/// already be in place. Used by the XLSB reader, which spells each binary
/// filter as its OOXML element. Returns false when the text does not parse.
bool read_pivot_filters_xml(std::string_view filters_xml, pivot::PivotTable* table);

/// Splits a `<filters>` block between `active_filters()` and the verbatim
/// `retained_filters()`, which keeps the entries the model cannot express.
void parse_pivot_filters(const pugi::xml_node& parent, pivot::PivotTable* out);

/// Gives the pivots of sheet `sheet_index` from position `first_new` on their creation keys: the first of them
/// gets the highest key, later ones lower, all unique workbook-wide and above every key already assigned.
void assign_read_creation_orders(Workbook& wb, std::size_t sheet_index, std::size_t first_new);

/// Logs `pivot.skipped` for a pivot table or cache part a package read of `format` (`xlsx` / `xlsb`) leaves
/// unmodelled, and counts it as a skipped feature in `diagnostics` when non-null.
void log_pivot_part_skipped(std::string_view format, std::string_view part, std::string_view reason,
                            ReadDiagnostics* diagnostics);

}  // namespace formulon::io

#endif  // FORMULON_IO_PIVOT_TABLE_READER_H_
