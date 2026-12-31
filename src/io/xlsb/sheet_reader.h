//
// MS-XLSB worksheet-part decoding: `xl/worksheets/sheet*.bin` into the
// `Sheet` model. Every record is decoded, retained verbatim in the sheet's
// `XlsbSheetTail`, left to the writer to re-derive, or counted as dropped.

#ifndef FORMULON_IO_XLSB_SHEET_READER_H_
#define FORMULON_IO_XLSB_SHEET_READER_H_

#include <cstddef>
#include <cstdint>
#include <deque>
#include <optional>
#include <string>
#include <tuple>
#include <vector>

#include "cell.h"
#include "io/array_anchor_budget.h"
#include "io/rich_value_errors.h"
#include "io/rich_values.h"
#include "io/sst_reader.h"
#include "io/xlsb/ptg_reader.h"
#include "passthrough_part.h"
#include "protection.h"
#include "sheet.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "utils/resource_budget.h"

namespace formulon {

class Workbook;

namespace io {
namespace xlsb {

/// Per-sheet decode state. The reader walks records in order and
/// updates `current_row` whenever it sees a `BrtRowHdr`. Cell records
/// then resolve `(current_row, col)` to the absolute cell address.
struct SheetDecodeState {
  /// A complete BrtRowHdr carries a row visibility value even when no other
  /// row-layout flag is set. Keep those headers until BrtWsFmtInfo has been
  /// decoded: the worksheet stream can place the default row visibility
  /// record after sheet data.
  struct DecodedRowHeader {
    RowLayout layout;
    bool has_override = false;
    // The miyRw of a header without fUnsynced; 0 for a custom height, which `layout` already carries.
    std::uint16_t synced_height_twips = 0;
  };

  /// `max_cell_bytes` is the per-sheet load ceiling `load_budget` enforces.
  explicit SheetDecodeState(std::uint64_t max_cell_bytes = kMaxSheetLoadCellBytes)
      : load_budget(max_cell_bytes, "sheet_load_bytes") {}

  /// Per-sheet load ceiling, charged like the OOXML reader's
  /// (`io::sheet_load_write_bytes`, `io::text_run_load_bytes`): new cells, new
  /// row nodes, the style runs blank cells add, each cell's copy of its text's
  /// runs, each shared-formula follower's own text, and each buffered row header.
  ResourceBudget load_budget;
  std::uint32_t current_row = 0;
  bool row_seen = false;
  std::uint32_t cells_decoded = 0;
  Sheet::LoadRowReserve row_reserve;
  std::vector<DecodedRowHeader> row_headers;
  /// Dynamic-array anchors recorded while walking `BrtArrFmla` records.
  /// Registered as spill regions in a second pass after the whole sheet
  /// has been decoded (see `RegisterArraySpills`'s doc comment for why
  /// this cannot happen inline).
  std::vector<ArrayAnchor> array_anchors;
  /// A decoded `BrtShrFmla`: the group's range, its tokens and its master, the cell record right before it when
  /// that cell's `PtgExp` names itself, else the range's top-left cell.
  struct SharedFormula {
    MergeRange ref;
    std::vector<std::uint8_t> rgce;
    std::vector<std::uint8_t> rgcb;
    std::uint32_t master_row = 0;
    std::uint32_t master_col = 0;
  };
  std::vector<SharedFormula> shared_formulas;
  /// A formula cell whose tokens are a lone `PtgExp`, and the cell it names: the row, and the column when the
  /// formula's `rgcb` carries one.
  struct ExpCell {
    std::uint32_t row = 0;
    std::uint32_t col = 0;
    std::uint32_t exp_row = 0;
    std::optional<std::uint32_t> exp_col;
    /// `cells_decoded` before this cell's record.
    std::uint32_t seq = 0;
  };
  /// Resolved through `shared_formulas` once the sheet is read, since the
  /// master's `PtgExp` cell precedes its `BrtShrFmla`.
  std::vector<ExpCell> exp_cells;
  /// Worksheet-tail records retained verbatim (see `XlsbSheetTail`).
  XlsbSheetTail tail;
  /// True once `BrtEndSheetData` has been seen: everything from there to
  /// `BrtEndSheet` is tail.
  bool in_tail = false;
  /// True inside a BrtBeginUserShViews..BrtEndUserShViews block, whose
  /// records belong to the custom views and are kept together, undecoded.
  bool in_user_sheet_views = false;
  /// True between the first BrtBeginWsView and its BrtEndWsView, the view
  /// the model carries.
  bool in_main_ws_view = false;
  bool main_ws_view_seen = false;
  /// The main view's iWbkView.
  std::uint32_t main_workbook_view = 0;
  /// A later BrtBeginWsView's view (another workbook window) and its
  /// iWbkView, open until its BrtEndWsView appends it to `extra_views_xml`.
  bool in_extra_ws_view = false;
  SheetView extra_view;
  std::uint32_t extra_workbook_view = 0;

  /// The view a BrtPane / BrtSel belongs to, or null outside a view.
  SheetView* open_view(Sheet& sheet) {
    return in_main_ws_view ? &sheet.mutable_view() : in_extra_ws_view ? &extra_view : nullptr;
  }
  /// True once the merged-cell block, or any record of a later slot, has
  /// been passed. This is the fallback grammar phase for tail records not
  /// covered by an explicit slot id.
  bool merges_seen = false;
  /// True once the first raw BrtHLink, or any record of the post-hyperlink
  /// slot, has been encountered. Raw hyperlink records are model-owned and
  /// are never retained, but this marker keeps unrelated records after them
  /// in the correct post-hyperlink buffer.
  bool hyperlinks_seen = false;
  /// Decoded BrtRangeProtection records, stored as `<protectedRanges>` once
  /// the sheet is read.
  std::vector<ProtectedRange> protected_ranges;
  /// Decoded BrtBigName elements, stored as `<customProperties>` once the sheet is read.
  std::vector<std::string> custom_properties;
  /// Decoded BrtCellWatch references, stored as `<cellWatches>` once the sheet is read.
  std::vector<std::string> cell_watches;
  /// Decoded BrtCellIgnoreEC elements, stored as `<ignoredErrors>` once the sheet is read.
  std::vector<std::string> ignored_errors;
  /// The revision uid of the decoded AutoFilter, stored as its `xr:uid` once the sheet is read; empty without one.
  std::string auto_filter_uid;
  /// The `<sortState>` element of a decoded sheet-level sort block, stored once the sheet is read.
  std::string sort_state;
  /// The `<scenarios>` element a decoded scenario-manager block describes, stored once the sheet is read.
  std::optional<std::string> scenarios;
  /// The `<dataConsolidate>` element a decoded consolidation block describes, stored once the sheet is read.
  std::optional<std::string> data_consolidate;
  /// The `<webPublishItems>` element a decoded web-publish block describes, stored once the sheet is read.
  std::optional<std::string> web_publish_items;
  /// Source records this sheet could not carry whole (see
  /// `RecordDisposition::kAccounted`).
  std::uint32_t dropped_records = 0;
  /// Feature instances not loaded because they could not be decoded; summed
  /// into `XlsbReadResult::skipped_feature_count`.
  std::uint32_t skipped_features = 0;
  /// Cell-metadata index of the `BrtCellMeta` just read, which applies to
  /// the next cell record; 0 when none is pending.
  std::uint32_t pending_cell_meta = 0;
  /// `(row, col, ifmd)` of every formula cell a `BrtCellMeta` preceded. The
  /// caller keeps as dynamic-array formulas those whose `ifmd` is the
  /// workbook's dynamic-array entry (`apply_loaded_dynamic_array_marks`).
  std::vector<std::tuple<std::uint32_t, std::uint32_t, std::uint32_t>> cell_metadata;
  /// Value-metadata index of the `BrtValueMeta` just read, which applies to
  /// the next cell record of either kind; 0 when none is pending.
  std::uint32_t pending_value_meta = 0;
  /// Every cell a `BrtValueMeta` preceded, for the rich-error restore.
  std::vector<RichErrorCell> value_metadata;
  /// Every formula cell whose record sets fAlwaysCalc, the `ca="1"` of
  /// `.xlsx` (`Workbook::apply_loaded_recalc_marks`).
  std::vector<CellAddress> recalc_marked;
  /// Every `BrtArrFmla` anchor without the always-calculate flag, the `aca` of `.xlsx`: its fAlwaysCalc mark is a
  /// stale calculated cell, not one uncalculated since entry (`mark_loaded_uncalculated`).
  std::vector<CellAddress> arrays_without_aca;
};

/// The workbook's `BrtExternSheet` table as the entries a retained tail
/// keeps: this-workbook spans by sheet name, another workbook's by its link
/// and that book's sheet names. The global ordering hint omits add-in entries.
std::vector<XlsbExternSheetEntry> ToExternSheetEntries(const std::vector<XlsbSheetRange>& sheet_ranges,
                                                       const std::vector<std::string>& sheet_names,
                                                       const XlsbExternalBooks& external_books, bool retain_addins);

/// Decodes one sheet binary part. Cells (literal + formula) flow into
/// `wb.sheet(sheet_index)`. SST indices are resolved against
/// `sst.entries`; an out-of-range index reads as a blank that keeps its
/// style. A non-null `rich_values` restores the sheet's rich values
/// before its spill regions are registered; a constant saved with a spill
/// value is appended to `*deferred` for the pivot hook. Without `rich_values`,
/// a set `verbatim_value_entries` records each cell's `vm` against the
/// verbatim parts (`restore_verbatim_vms`). Returns
/// `kSecurityResourceLimit` once the sheet's load charges exceed
/// `max_cell_bytes` (tests inject a smaller value).
Expected<SheetDecodeState, Error> DecodeSheetBin(
    const std::vector<std::uint8_t>& body, std::size_t sheet_index, Workbook& wb, const SharedStringTable& sst,
    std::deque<std::string>& text_storage, const std::vector<std::string>& sheet_names,
    const std::vector<XlsbName>& name_table, const std::vector<XlsbSheetRange>& sheet_ranges,
    const XlsbExternalBooks& external_books, std::uint32_t* undecoded_formula_count,
    RichValueSet* rich_values = nullptr, std::vector<DeferredSpillAnchor>* deferred = nullptr,
    std::optional<std::size_t> verbatim_value_entries = std::nullopt,
    std::uint64_t max_cell_bytes = kMaxSheetLoadCellBytes);

/// The shared-string items a kept sheet part's `BrtCellIsst` records name, one per index in ascending order, each with
/// its reference count and the source table's text when the index is inside it. A stream that stops framing ends the
/// walk, and a record too short to hold an index is passed over.
std::vector<PassthroughSharedString> RecordSheetSharedStrings(const std::vector<std::uint8_t>& body,
                                                              const SharedStringTable& sst);

/// Decodes the stored values of a macro sheet's binary part into `wb.sheet(sheet_index)`, the form the .xlsx reader
/// loads for one: each cell's literal or cached formula value and its xf, no formula and no sheet feature. A record
/// that does not decode is skipped and counted in `dropped_records`, and a stream that stops framing ends the read,
/// so the part never fails the load.
SheetDecodeState DecodeMacroSheetValues(const std::vector<std::uint8_t>& body, std::size_t sheet_index, Workbook& wb,
                                        const SharedStringTable& sst, std::deque<std::string>& text_storage,
                                        std::uint64_t max_cell_bytes = kMaxSheetLoadCellBytes);

/// True for a worksheet-tail record the grammar places after the hyperlinks
/// (print setup through the LISTPARTS block).
bool is_after_hyperlinks(std::uint16_t type);

}  // namespace xlsb
}  // namespace io
}  // namespace formulon

#endif  // FORMULON_IO_XLSB_SHEET_READER_H_
