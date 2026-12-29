//
// MS-XLSB per-sheet record-stream emitter. Wraps the cells of a
// `Sheet` in the standard `BrtBeginSheet | BrtBeginSheetData |
// BrtRowHdr* | (BrtCell* | BrtFmla*)* | BrtEndSheetData | BrtEndSheet`
// sequence and returns the bytes ready to be packaged as
// `xl/worksheets/sheet<N>.bin` by the top-level writer.
//
// Cells are emitted in `(row, col)` ascending order, grouped by row
// so each `BrtRowHdr` is followed by its row's cells before the next
// `BrtRowHdr`. Column/row layout, frozen panes and merged-cell
// rectangles are emitted from the model.
//
// Sheet and range protection, conditional-format rules, data validation
// and hyperlinks are model-owned and emitted from the model. A sheet's
// own auto-filter, print setup and page breaks are not modelled per-record
// (table auto-filters are written with their table parts); those and the
// other unsupported records from a
// sheet that came from an `.xlsb` survive as `Sheet::xlsb_tail()`, whose
// framed bytes are appended around the merged-cell and hyperlink blocks; a
// sheet from any other source carries no retained tail and the writer reports
// unsupported features through
// `XlsbWriteResult::diagnostics.deferred_feature_count`.
//
// Design references:
//   * [MS-XLSB] §2.4.x (BrtBeginSheet / BrtRowHdr / cell records)

#ifndef FORMULON_IO_XLSB_SHEET_WRITER_H_
#define FORMULON_IO_XLSB_SHEET_WRITER_H_

#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <string_view>
#include <vector>

#include "cell.h"
#include "cell_style_save_plan.h"
#include "io/rich_value_errors.h"
#include "io/xlsb/ptg_writer.h"
#include "io/xlsb/sst_writer.h"
#include "phonetic.h"
#include "row_cells.h"
#include "sheet.h"
#include "sheet_passthrough.h"
#include "styles.h"
#include "theme.h"
#include "unknown_relationship.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "workbook.h"

namespace formulon {
namespace io {
namespace xlsb {

/// Returns one relationship id per model hyperlink. Empty entries represent
/// internal hyperlinks (which carry their target in `location`). Existing
/// external ids are reused when they do not collide with unrelated retained
/// relationships; fresh ids avoid every retained id.
std::vector<std::string> hyperlink_relationship_ids(const Sheet& sheet);

/// The row and column overrides `emit_sheet` writes clamped, which the save reports as deferred
/// `row_column_layout`: an outline level past 7, a row height past 65535 twips, a column width past 65535/256.
std::size_t unwritten_layout_count(const SheetLayout& layout);

/// The retained `<worksheet>` children `emit_sheet` has no record for, which
/// the save reports as deferred `worksheet_children` (`dataConsolidate`,
/// `webPublishItems`, `oleObjects`, ...). Children it converts are not
/// counted, nor are `sheetCalcPr` and form `controls`, bare or wrapped, which
/// Excel does not save in .xlsb either. A `controls` child with a member whose
/// `r:id` is one of `relationships` of the ActiveX `control` type counts once.
std::size_t unwritten_worksheet_children(const WorksheetRawExtensions& children,
                                         const std::vector<UnknownRelationship>& relationships);

/// The entries of a sheet's retained `<extLst>` (`Sheet::ext_lst_xml`) `emit_sheet` has no record for, which the
/// save reports as deferred `worksheet_extensions`: each `<x14:cfRule>` carrying its own priority (a rule the model
/// does not hold), and each extension other than sparkline groups, slicer lists and the conditional formats. A
/// legacy rule's payload is written from the model and does not count.
std::size_t unwritten_worksheet_extensions(std::string_view ext_lst_xml);

/// The data tables of `tables` stating `aca`, which BrtTable has no bit for; the save reports them as deferred
/// `data_tables`.
std::size_t unwritten_data_table_flags(const std::vector<DataTable>& tables);

/// Serialises `sheet` as the body of an `xl/worksheets/sheet<N>.bin`
/// part. `sst` is updated as text cells are interned (the same builder
/// is shared across every sheet of the workbook so all text cells
/// flow into one shared-string table). `sheet_names` is the ordered
/// workbook sheet-name list used to resolve a qualified reference's
/// `ixti` when encoding formula Ptg streams.
///
/// Formulas that cannot be lowered are emitted as cached literals and counted
/// through `downgraded_formula_count`.
///
/// `dynamic_array_ifmd` is the 1-based cell-metadata index a spill anchor's
/// `BrtCellMeta` record must carry to name the dynamic-array entry of the
/// `xl/metadata.bin` part the package ships. Zero means the shipping part has
/// no identifiable dynamic-array entry — or that no part ships at all — and
/// every anchor is then written as a plain `BrtArrFmla` with no `BrtCellMeta`
/// record, because a dangling index makes Excel repair the file.
/// `name_shapes` feeds a legacy formula's `legacy_intersections`.
/// `table_part_rel_ids` names the generated table parts, one BrtListPart each.
/// A sparkline group the records cannot hold fails the save with
/// `kIoFeatureNotWritable`.
/// `hyperlink_ids` is `hyperlink_relationship_ids(sheet)`, which the caller
/// also needs for the sheet's relationships part. `unsized_column_width` is
/// the width a column with none of its own is written at
/// (`default_column_width_chars`); `unsized_row_height` is the BrtWsFmtInfo
/// row height of a sheet without a declared one (`default_row_height_pt`).
/// `owns_drawing` drops every retained BrtDrawing record; a non-empty
/// `drawing_rel_id` then writes the one record naming the sheet's drawing.
/// `rich_error_vm` gives the value-metadata index of each error cell saved
/// with a rich error (null when the save writes none); its `BrtValueMeta`
/// follows a cell's `BrtCellMeta`. `book_directory` is the canonical folder of
/// the workbook's location (empty without one), which the hyperlink display
/// texts follow (`saved_hyperlink`). `absent_phonetic` is the phonetic setting
/// a sheet without its own is written with (`FontSavePlan::absent_sheet_phonetic`).
/// `style_plan` renumbers every row, column and cell xf (`saved_cell_xf`); it is
/// null when styles.bin passes through, which keeps every index as loaded.
/// A non-empty `legacy_drawing_rel_id` replaces any retained BrtLegacyDrawing
/// with one naming the sheet's generated notes drawing. A non-empty
/// `custom_views` is the sheet's custom-view block encoded from its `.xlsx`
/// form, written after the retained records ahead of the merged cells.
/// `theme` renders a theme tab colour. A non-null `dxfs` (the workbook's dxf
/// table) writes the sheet's conditional formats as `saved_conditional_formats`
/// leaves them; null writes them as the model holds them.
Expected<std::vector<std::uint8_t>, Error> emit_sheet(
    const Sheet& sheet, HostFunctionRecalc host, ExcelHost excel_host, SharedStrings& sst,
    const std::vector<std::string>& sheet_names, const SheetRangeTable& sheet_ranges, const NameTable& name_table,
    const std::vector<std::string>& hyperlink_ids, double unsized_column_width, double unsized_row_height,
    std::uint32_t* downgraded_formula_count = nullptr, std::uint32_t dynamic_array_ifmd = 0,
    const NameShapes& name_shapes = NameShapes(), const std::vector<std::string>& table_part_rel_ids = {},
    std::string_view drawing_rel_id = {}, bool owns_drawing = false, const RichErrorVmMap* rich_error_vm = nullptr,
    std::string_view book_directory = {}, const std::optional<PhoneticProperties>& absent_phonetic = std::nullopt,
    const CellStyleSavePlan* style_plan = nullptr, std::string_view legacy_drawing_rel_id = {},
    const Workbook::SavedRecalcMarks* recalc_marks = nullptr, const std::vector<std::uint8_t>* custom_views = nullptr,
    const Theme& theme = default_theme(), bool selected_by_save = false,
    const std::vector<DifferentialFormat>* dxfs = nullptr);

}  // namespace xlsb
}  // namespace io
}  // namespace formulon

#endif  // FORMULON_IO_XLSB_SHEET_WRITER_H_
