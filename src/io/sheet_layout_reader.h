//
// Worksheet view and layout reader: viewport state, sheet format
// defaults, `<cols>` spans and `<row>`-level overrides.

#ifndef FORMULON_IO_SHEET_LAYOUT_READER_H_
#define FORMULON_IO_SHEET_LAYOUT_READER_H_

#include <cstddef>
#include <cstdint>

#include "io/package_diagnostics.h"
#include "pugixml.hpp"
#include "utils/error.h"
#include "utils/expected.h"
#include "workbook.h"

namespace formulon {
namespace io {

/// Reads non-cell worksheet metadata from the parsed `sheet*.xml`
/// document and writes it onto `workbook.sheet(sheet_index)`. Currently
/// covers the viewport state mirrored by `Sheet::view()` (zoom scale,
/// frozen panes, tab visibility) and the layout overrides mirrored by
/// `Sheet::layout()` (`<cols>` spans, `<row>`-level height / hidden /
/// outline overrides).
///
/// Behaviour:
///   * `<sheetView zoomScale="...">` — clamped to `[10, 400]`, defaulting
///     to `SheetView::kDefaultZoomScale` when absent or out of range.
///   * `<sheetView><pane state="frozen" xSplit ySplit/></sheetView>` —
///     populates `freeze_rows` / `freeze_cols`; `state="frozenSplit"`
///     also sets `frozen_split`. A `split` pane (the default state)
///     populates `split_x` / `split_y` in twips.
///   * `<sheetPr><tabHidden val="1"/></sheetPr>` — sets
///     `view().tab_hidden`. The workbook-side `<sheet state="hidden">`
///     path (handled in `read_ooxml`) merges OR-style: either signal
///     marks the sheet as hidden.
///   * `<cols>/<col min max width style hidden outlineLevel/>` — appended to
///     `layout().columns`. Width/style attribute presence is preserved,
///     including explicit zero values; valid hidden/outline-only spans are
///     retained. A `customWidth=1` / `bestFit=1` marker without any stored
///     layout state remains a no-op for the model.
///   * `<row r ht hidden outlineLevel s customFormat ...>` — appended to
///     `layout().row_overrides` when a metric/visibility/outline override is
///     present or when `customFormat=1`; row `s` is ignored otherwise.
///
/// A `<col>` or `<row>` carrying layout state whose span or row number is
/// missing, malformed or outside the grid is dropped and counted through
/// `count_dropped_layout_entries`.
///
/// Returns `kIoSheetCorrupt` when the worksheet root is malformed.
/// Missing optional sub-elements are not errors.
Expected<void, Error> read_sheet_view_and_layout(const pugi::xml_document& sheet_doc, std::size_t sheet_index,
                                                 Workbook& workbook, ReadDiagnostics* diagnostics);

/// Whether a `<row r>` value names a row of the grid.
bool layout_row_in_grid(std::uint32_t row_1based);

/// Logs `io.sheet.layout.skip` and adds `count` to `skipped_feature_count`
/// (when `diagnostics` is non-null); a zero count does nothing.
void count_dropped_layout_entries(std::size_t sheet_index, std::size_t count, ReadDiagnostics* diagnostics);

/// The default row height Excel holds for an xlsx `defaultRowHeight` of `pt`:
/// whole twips, truncated, at most `kMaxDefaultRowHeightPt`.
double xlsx_default_row_height(double pt);

/// Whether `<sheetFormatPr>` hides rows by default: `zeroHeight`, or a custom
/// default height of zero, which Excel saves as `zeroHeight`.
bool sheet_format_hides_rows(const pugi::xml_node& sheet_format_pr);

}  // namespace io
}  // namespace formulon

#endif  // FORMULON_IO_SHEET_LAYOUT_READER_H_
