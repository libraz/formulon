//
// Worksheet-part XML builders for the OOXML writer: the `<worksheet>`
// body itself plus the per-sheet `<sheetViews>`, `<cols>`,
// `<mergeCells>`, `<dataValidations>`, `<hyperlinks>`, `<rowBreaks>` /
// `<colBreaks>`, and `<sheetProtection>` blocks, together with the
// per-sheet `_rels` file emission (table parts, pivot-table parts,
// hyperlink targets, printer-settings, comments / VML).
//
// Internal to `src/io/ooxml/`; not part of the public API. The only
// caller outside this header is `src/io/ooxml_writer.cpp`'s
// orchestrator, which threads the results into the in-memory zip
// archive.

#ifndef FORMULON_IO_OOXML_SHEET_XML_BUILDER_H_
#define FORMULON_IO_OOXML_SHEET_XML_BUILDER_H_

#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <string_view>
#include <unordered_set>
#include <vector>

#include "cell.h"
#include "io/ooxml/emission_plan.h"
#include "io/xlsb/ptg_writer.h"
#include "phonetic.h"
#include "row_cells.h"
#include "styles.h"

namespace formulon {
class CellStyleSavePlan;
class Sheet;
namespace parser {
struct ExternalBookIndexer;
}  // namespace parser
namespace io {
class SharedStrings;

/// Builds the worksheet part body (`xl/worksheets/sheetN.xml`) for a
/// single sheet. `sheet_tables` is the planner-assigned table list owned
/// by this sheet; `table_rids` carries the per-table rId strings minted
/// by the matching `BuildSheetRels` call, index-aligned with
/// `sheet_tables` so every `<tablePart r:id>` names the id that rels
/// file actually declared; `hyperlink_rids` carries the per-hyperlink
/// rId strings the same way; `printer_settings_rid` is the rId of the
/// printer-settings rel (empty when the sheet has no printer settings).
/// `dxfs` is the model's dxf table, which bounds the `dxfId` values the
/// conditional-format block may name and supplies the inline formatting of
/// rules written to the x14 extension. Every `dxfId` is written as a model
/// index; the caller rewrites the part through its dxf plan. `sheet_index` is the sheet's
/// zero-based position (see `write_conditional_formattings`). `dynamic_array_cm_index` is the
/// 1-based `<cellMetadata>/<bk>` index a spill anchor's `<c cm="N">`
/// names (0 when no retained `xl/metadata.xml` part carries an XLDAPR
/// entry, in which case no anchor emits `cm=` at all); see
/// `FindDynamicArrayCellMetadataIndex` in ooxml_writer.cpp. `rich_error_vm`
/// is the sheet's `vm=` per cell (null when the save writes no rich errors).
/// `book_directory` is `EmissionPlan::book_directory`, which the hyperlink
/// `display` attributes follow. `absent_phonetic` is the `<phoneticPr>` a sheet
/// without its own is written with (`FontSavePlan::absent_sheet_phonetic`).
/// `style_plan` renumbers the written cell, row and column xfs; null writes
/// model indices. `recalc_marks` is this sheet's `EmissionPlan::recalc_marks` (null for none).
/// `custom_sheet_views_xml` is a `<customSheetViews>` decoded from the
/// sheet's `.xlsb` records, written where the element goes (empty for none).
/// `unsized_column_width` is the width a `<col>` with none of its own is
/// written at (`default_column_width_chars`).
std::string BuildWorksheetXml(const Sheet& sheet, xlsb::HostFunctionRecalc host,
                              const std::vector<EmissionPlan::PerSheetTable>& sheet_tables,
                              const std::vector<std::string>& table_rids,
                              const std::vector<std::string>& hyperlink_rids, std::string_view printer_settings_rid,
                              std::string_view drawing_rid, std::string_view legacy_drawing_rid,
                              const SharedStrings* shared_strings, const std::vector<DifferentialFormat>& dxfs,
                              std::size_t sheet_index, std::uint32_t dynamic_array_cm_index,
                              const xlsb::NameShapes& name_shapes, const parser::ExternalBookIndexer* indexer,
                              double unsized_column_width, const std::vector<std::string>* sheet_names = nullptr,
                              const RichErrorVmMap* rich_error_vm = nullptr, std::string_view book_directory = {},
                              const std::optional<PhoneticProperties>& absent_phonetic = std::nullopt,
                              const CellStyleSavePlan* style_plan = nullptr,
                              const std::unordered_set<CellAddress, CellAddressHash>* recalc_marks = nullptr,
                              std::string_view custom_sheet_views_xml = {}, bool selected_by_save = false);

/// Builds the `_rels` document for a single sheet, covering tables,
/// pivot tables, hyperlinks, printer settings, comments / VML, and
/// surviving unknown relationships.
///
/// Every relationship with an internal target is emitted only when that
/// target is present in `plan.passthrough_kept`; external relationships
/// remain eligible without a local payload. A relationship dropped by
/// that rule is noted in `diagnostics`, which counts it in
/// `dropped_relationship_count` when its target part was counted as
/// dropped. `diagnostics` may be NULL, which discards the counts and
/// changes nothing else.
SheetRelsResult BuildSheetRels(const Sheet& sheet, const std::vector<EmissionPlan::PerSheetTable>& sheet_tables,
                               const std::vector<EmissionPlan::PivotTablePlan>& sheet_pivot_tables,
                               const EmissionPlan::CommentsPlan& comments_plan, const EmissionPlan& plan,
                               WriteDiagnostics* diagnostics);

}  // namespace io
}  // namespace formulon

#endif  // FORMULON_IO_OOXML_SHEET_XML_BUILDER_H_
