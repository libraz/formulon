// Worksheet-view codec: BrtBeginWsView (137) / BrtPane (151) / BrtSel (152) /
// BrtEndWsView (138) to and from `SheetView`, for the modelled view and the
// extra windows kept as `SheetView::extra_views_xml`.

#ifndef FORMULON_IO_XLSB_VIEW_RECORDS_H_
#define FORMULON_IO_XLSB_VIEW_RECORDS_H_

#include <cstddef>
#include <cstdint>
#include <vector>

#include "io/xlsb/record.h"
#include "utils/error.h"
#include "utils/expected.h"

namespace formulon {

struct SheetView;

namespace io {
namespace xlsb {

/// Decodes a BrtBeginWsView into `view`'s display fields, scroll origin,
/// zooms and view mode, and its iWbkView into `*workbook_view`. False when
/// the xlView is not one Excel writes; the view then reads as normal.
Expected<bool, Error> decode_ws_view(const XlsbRecord& rec, SheetView& view, std::uint32_t* workbook_view);

/// Emits BrtBeginWsView, BrtPane, the BrtSels and BrtEndWsView of `view`
/// shown in workbook window `workbook_view`. The view's `<extLst>` has no
/// record and is left out, as Excel does; a view mode xlView cannot name is
/// written as normal. Always succeeds; `sheet_index` is not used.
Expected<void, Error> emit_ws_view(std::vector<std::uint8_t>& dst, const SheetView& view, std::uint32_t workbook_view,
                                   std::size_t sheet_index);

/// Emits one view per `<sheetView>` of `view.extra_views_xml`, in document
/// order, as `emit_ws_view` does. A view of window 0 or a fragment that does
/// not parse is left out. Always succeeds.
Expected<void, Error> emit_extra_ws_views(std::vector<std::uint8_t>& dst, const SheetView& view,
                                          std::size_t sheet_index);

/// What the view records of `view` and its extra windows leave out or change:
/// each view mode written as normal, each extra view of window 0, and a
/// fragment that does not parse, one apiece.
std::size_t unwritten_sheet_view_count(const SheetView& view);

/// Adds the view of workbook window `workbook_view` decoded from XLSB after
/// the sheet's first, whose window is `main_workbook_view`. A later view of the
/// main window replaces it, as the later view does in Excel; a view of window 0
/// becomes the main view, moving a main view of another window to the front of
/// `main.extra_views_xml` and setting `main_workbook_view` to 0. Another view
/// replaces an extra view of the same window or joins `main.extra_views_xml`.
/// False when `main.extra_views_xml` does not parse.
bool append_extra_view(SheetView& main, std::uint32_t& main_workbook_view, const SheetView& extra,
                       std::uint32_t workbook_view);

/// Decodes one BrtPane into `view`'s freeze or split fields. False for an
/// unfrozen pane with no valid split; an error when a frozen pane's counts
/// are not in-grid whole numbers.
Expected<bool, Error> decode_pane(const XlsbRecord& rec, SheetView& view);

/// Decodes one BrtSel and appends it to `view.selections`, an A1 active cell
/// or sqref left empty and the top-left pane's A1 selection not appended,
/// as Excel's XLSX spells them. False, appending nothing, when the record is
/// truncated, inconsistent or leaves the grid.
bool decode_selection(const XlsbRecord& rec, SheetView& view);

/// Emits the BrtPane of a frozen or split view, then one BrtSel per pane
/// the view has, as `resolve_view_selections` orders and fills them.
void emit_pane_and_selections(std::vector<std::uint8_t>& dst, const SheetView& view);

/// Emits the BrtPane of a frozen or split view; nothing for one without panes.
void emit_view_pane(std::vector<std::uint8_t>& dst, const SheetView& view);

/// Emits a BrtSel only for each pane `view.selections` names, as
/// `resolve_view_selections` orders and fills them.
void emit_listed_selections(std::vector<std::uint8_t>& dst, const SheetView& view);

}  // namespace xlsb
}  // namespace io
}  // namespace formulon

#endif  // FORMULON_IO_XLSB_VIEW_RECORDS_H_
