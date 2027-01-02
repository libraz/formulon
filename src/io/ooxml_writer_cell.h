//
// Internal header for the OOXML cell/row/sheetData builder; not part of the
// public API. ooxml_writer_cell.cpp writes <sheetData> and the emission
// predicates, shared_formula_roles.cpp collects shared-formula roles, and
// saved_sheet_extent.cpp derives the saved rows, columns and used range.
//
// Cells are emitted with first-class dynamic-array spill awareness: spill
// anchors carry t="array" on <f>; phantom cells (covered by another
// anchor's region) are suppressed entirely.

#ifndef FORMULON_IO_OOXML_WRITER_CELL_H_
#define FORMULON_IO_OOXML_WRITER_CELL_H_

#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <utility>
#include <vector>

#include "cell.h"
#include "io/rich_value_errors.h"
#include "io/xlsb/ptg_writer.h"
#include "row_cells.h"
#include "sheet_layout.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "workbook.h"

namespace formulon {
class CellStyleSavePlan;
class Sheet;
struct Cell;
namespace parser {
struct ExternalBookIndexer;
}  // namespace parser
namespace io {
class SharedStrings;

/// True when a save writes a `<c>` element for `cell`, the stored cell at
/// `(row, col)` of `sheet`.
///
/// A member of a merged range whose members are all written (`member`) always
/// ships, as Excel writes every member of such a merge. Elsewhere,
/// a cell with a formula, a value, a non-zero style or phonetic state ships.
/// A blank one holding only an explicit default style ships, as a bare
/// `<c r="..."/>`, only where that default overrides a row or column format
/// (`explicit_default_observable`); elsewhere it is indistinguishable from
/// an absent cell and Excel drops it too. Style runs follow the same rule
/// through `row_emit_plan`.
///
/// Shared so `<dimension>` is derived from the same test that decides
/// what `<sheetData>` contains, and so the .xlsb cell table and BrtWsDim
/// write the cells the .xlsx save does. The two answering differently is what
/// makes a package's declared used range contradict its own cells.
///
/// With `style_plan` (null when the save writes the stored styles unchanged),
/// a cell outside every merged range (`merged` false) whose xf the plan
/// collapses into xf 0 is judged as an explicit xf 0.
bool CellIsEmitted(const Sheet& sheet, std::uint32_t row, std::uint32_t col, const Cell& cell,
                   const CellStyleSavePlan* style_plan, bool merged, bool member);

/// Whether any column carries a style not written as xf 0. Every row crosses
/// every column, so a row style equal to xf 0 is then still observable.
bool StyledColumnCrossesEveryRow(const SheetLayout& layout, const CellStyleSavePlan* style_plan);

/// Whether a save writes `layout`'s row style (`customFormat`, BrtRowHdr
/// fGhostDirty and iStyleRef): any style the plan does not collapse into xf 0,
/// and a collapsed one only where `styled_column_crosses`
/// (`StyledColumnCrossesEveryRow`) or, under `zero_height`, on a visible row.
bool RowStyleIsWritten(const RowLayout& layout, const CellStyleSavePlan* style_plan, bool styled_column_crosses,
                       bool zero_height);

/// Whether a row with no written cell is still written for `layout`: a height,
/// a custom height, hidden, an outline level, collapsed or a written row style,
/// or, under `zero_height`, a visible row. The phonetic flag alone is not.
bool RowWrittenWithoutCells(const RowLayout& layout, const CellStyleSavePlan* style_plan, bool styled_column_crosses,
                            bool zero_height);

/// An inclusive cell rectangle.
struct SheetDimension {
  std::uint32_t first_row = 0;
  std::uint32_t first_col = 0;
  std::uint32_t last_row = 0;
  std::uint32_t last_col = 0;
};

/// The used range a save declares (`<dimension ref>`, BrtWsDim), the one
/// source both writers use: the span of the rows the save writes (rows with
/// a written cell, run or spill phantom, rows written as a row format, rows
/// with a layout override) by the span of the written cell columns together
/// with every column of non-zero style (`saved_columns`, the axis format of a
/// whole-column merge included), widened by every merged range whose members
/// are written (not one spanning a whole axis), the rows of a whole-row merge's
/// axis format (`merge_format_rows`), and by the anchor cell of every note and
/// threaded comment. Width-only columns do not count. An
/// axis with nothing on it is its first index; nullopt when neither has
/// anything. With `style_plan`, an xf the plan collapses into xf 0 counts as
/// xf 0, so a row or column carrying only such a style is not counted.
std::optional<SheetDimension> sheet_dimension(const Sheet& sheet, const CellStyleSavePlan* style_plan);

/// The `{first, last}` rows of each merged range whose members a save writes
/// (`merge_spans_whole_axis` false, on a sheet where `merges_write_members`), in merge-list order.
std::vector<std::pair<std::uint32_t, std::uint32_t>> written_merge_rows(const Sheet& sheet);

/// A column span a save writes (`<col>`, BrtColInfo). `merged_style` marks the
/// axis format of a whole-column merge: the span is written with the merged
/// entry of xf 0 in place of `layout`'s style.
struct SavedColumn {
  ColumnLayout layout;
  bool merged_style = false;
};

/// The sheet's column spans as a save writes them, the one source of both
/// writers and `sheet_dimension`. Over the columns of a merge spanning every
/// row (`merge_formats_columns`), a span without a style of its own is split
/// at the merge's edges and its inside pieces take the axis format, and the
/// columns no span covers are added as spans of it at the sheet default width.
/// A style the plan writes as xf 0 counts as none. Without `style_plan`, or a
/// plan writing no merged entry of xf 0, the spans are the model's. Adjacent
/// spans whose written attributes are all equal are joined into one.
std::vector<SavedColumn> saved_columns(const Sheet& sheet, const CellStyleSavePlan* style_plan);

/// The rows of every merge spanning every column but not every row
/// (`merge_formats_rows`) as ascending, disjoint `{first, last}` intervals,
/// under the gate of `saved_columns`. Each is written as a row format.
std::vector<std::pair<std::uint32_t, std::uint32_t>> merge_format_rows(const Sheet& sheet,
                                                                       const CellStyleSavePlan* style_plan);

/// Whether `row` (`layout` its override, null for none) is written with the
/// axis format of a whole-row merge: it lies in `format_rows`
/// (`merge_format_rows`) and has no row style of its own, one the plan writes
/// as xf 0 counting as none.
bool row_takes_merge_format(const std::vector<std::pair<std::uint32_t, std::uint32_t>>& format_rows,
                            const RowLayout* layout, std::uint32_t row, const CellStyleSavePlan* style_plan);

/// Yields, ascending and once each, the union of the `points` rows and the
/// inclusive `{first, last}` row `intervals`, without expanding an interval:
/// what it holds stays the input vectors, whatever the rows they cover.
class SavedRowSweep {
 public:
  explicit SavedRowSweep(std::vector<std::uint32_t> points,
                         std::vector<std::pair<std::uint32_t, std::uint32_t>> intervals);
  /// The next row, nullopt once every row has been yielded.
  std::optional<std::uint32_t> next();
  /// Elements of storage held, points and intervals together.
  std::size_t retained_capacity() const noexcept { return points_.capacity() + intervals_.capacity(); }

 private:
  std::vector<std::uint32_t> points_;
  std::vector<std::pair<std::uint32_t, std::uint32_t>> intervals_;
  std::size_t point_ = 0;
  std::size_t interval_ = 0;
  // Rows below `cursor_` are yielded; every row below `covered_end_` lies in an interval already reached.
  std::uint64_t cursor_ = 0;
  std::uint64_t covered_end_ = 0;
};

/// A cell's part in a shared-formula group a save writes: the master holds the
/// tokens and the group's `ref`, a member names the master. `members` counts
/// the group's shared cells, the master included, on the master's role.
struct SharedRole {
  std::uint32_t si = 0;
  bool master = false;
  MergeRange ref;
  std::uint32_t master_row = 0;
  std::uint32_t master_col = 0;
  std::uint32_t members = 0;
};

/// Each shared cell's role, held in ascending `dynamic_array_cell_key` order.
class SharedRoles {
 public:
  struct Entry {
    std::uint64_t key;  // dynamic_array_cell_key(row, col)
    SharedRole role;
  };

  /// The role of the cell at `(row, col)`, or null when the cell is written on its own.
  const SharedRole* find(std::uint32_t row, std::uint32_t col) const;
  /// Every shared cell, masters included, ascending by key.
  const std::vector<Entry>& entries() const noexcept { return entries_; }

 private:
  friend Expected<SharedRoles, Error> CollectSharedRoles(const Sheet& sheet, const xlsb::NameShapes& name_shapes,
                                                         xlsb::HostFunctionRecalc host);
  std::vector<Entry> entries_;
};

/// The role of each cell of the sheet's shared-formula groups, verified now:
/// a group with no sharable member, or whose master calls a registered host
/// function, is written individually; a member is shared only when its
/// formula is the master's moved to its cell, as text, and every cell that is
/// no member is written on its own. The group keeps its `ref`. `si` counts
/// from 0 over the groups written; a cell belongs to the first group whose `ref` covers it.
Expected<SharedRoles, Error> CollectSharedRoles(const Sheet& sheet, const xlsb::NameShapes& name_shapes,
                                                xlsb::HostFunctionRecalc host);

/// What a save holds per spilled cell outside the rows, at most.
inline constexpr std::uint64_t kSpilledCellBytes = 80U;

/// Appends the <sheetData>...</sheetData> markup for a single sheet to `out`.
/// The caller wraps it in <worksheet>. Pure function: no I/O. Fails with
/// `kOutOfMemory` when the heap cannot hold the markup.
///
/// `excel_host` is the host the save writes for: a call it binds to a built-in
/// is stored as one inside a LET / LAMBDA scope of the same name.
/// `dynamic_array_cm_index` is the 1-based `<cellMetadata>/<bk>` index a
/// spill anchor's `<c cm="N">` names; 0 (the default) omits `cm=`
/// entirely, which is correct whenever the saved package carries no
/// XLDAPR-typed `xl/metadata.xml` for it to reference. `name_shapes`
/// feeds a legacy formula's `xlsb::legacy_intersections`. `indexer` numbers
/// the external books formulas name; null spells them by name.
/// `rich_error_vm` gives the `vm=` of each cell saved with a rich error
/// (null when the save writes none); it follows `cm=`. `style_plan` renumbers
/// every written cell, row and phantom xf (`CellStyleSavePlan::cell_xf_index`);
/// whether a cell or row is written is still decided on the model xf. Null
/// writes model indices. `recalc_marks` (this sheet's
/// `Workbook::saved_recalc_marks`, null for none) marks each formula it holds
/// `ca="1"`, and a dynamic-array formula in its `cycle` set `aca="1"` too.
Expected<void, Error> AppendSheetDataXml(std::string& out, const Sheet& sheet, xlsb::HostFunctionRecalc host,
                                         ExcelHost excel_host, const SharedStrings* shared_strings = nullptr,
                                         std::uint32_t dynamic_array_cm_index = 0U,
                                         const xlsb::NameShapes& name_shapes = xlsb::NameShapes(),
                                         const parser::ExternalBookIndexer* indexer = nullptr,
                                         const RichErrorVmMap* rich_error_vm = nullptr,
                                         const CellStyleSavePlan* style_plan = nullptr,
                                         const Workbook::SavedRecalcMarks* recalc_marks = nullptr);

}  // namespace io
}  // namespace formulon

#endif  // FORMULON_IO_OOXML_WRITER_CELL_H_
