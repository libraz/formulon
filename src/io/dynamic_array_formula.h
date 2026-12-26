//
// Dynamic-array formulas in the file formats. `Cell::dynamic_array` is the
// single source: set at entry (`Workbook::set_cell_formula`) and at load
// from the file's own mark (`cm=` naming the XLDAPR cell metadata in .xlsx,
// a preceding `BrtCellMeta` in .xlsb). A writer stores a marked formula in
// the dynamic-array form (`cm=` + `<f t="array">`, `BrtCellMeta` +
// `BrtArrFmla`); an unmarked one keeps its legacy meaning, so a loaded
// implicit-intersection formula or fixed-size CSE block
// (`Cell::array_block_rows`) is not upgraded.

#ifndef FORMULON_IO_DYNAMIC_ARRAY_FORMULA_H_
#define FORMULON_IO_DYNAMIC_ARRAY_FORMULA_H_

#include <cstddef>
#include <cstdint>
#include <memory>
#include <string_view>
#include <unordered_set>
#include <vector>

#include "cell.h"
#include "defined_name.h"
#include "io/xlsb/ptg_writer.h"
#include "sheet.h"
#include "utils/arena.h"
#include "workbook.h"

namespace formulon {
namespace io {

/// True when `cell` is stored as a dynamic-array formula.
bool is_dynamic_array_formula(const Cell& cell);

/// True when any formula cell of `wb` is stored as a dynamic-array formula.
bool has_dynamic_array_formula(const Workbook& wb);

/// Key of `(row, col)` in the set `apply_loaded_dynamic_array_marks` takes.
inline std::uint64_t dynamic_array_cell_key(std::uint32_t row, std::uint32_t col) {
  return (static_cast<std::uint64_t>(row) << 32) | col;
}

/// Sets every formula cell of `sheet` to be dynamic exactly when the file
/// marked it (`marked` holds `dynamic_array_cell_key`s), replacing what
/// formula entry inferred: a loaded formula keeps the meaning the file gives.
/// An unmarked array formula, registered as a spill region beforehand, is a
/// legacy CSE block of that region's extent (`Sheet::set_cell_array_block`).
void apply_loaded_dynamic_array_marks(Sheet& sheet, const std::unordered_set<std::uint64_t>& marked);

/// `xlsb::NameShape` of every defined name of `wb`, in `wb.defined_names()` order.
std::vector<xlsb::NameShape> defined_name_shapes(const Workbook& wb);

/// What a formula on sheet `sheet_index` of `wb` knows of each defined name
/// it references (sheet-local before workbook-wide), from the name's own
/// formula: whether it is one cell or a constant, the rectangle it covers,
/// and the positive integer it is.
xlsb::NameShapes name_shapes(const Workbook& wb, std::size_t sheet_index);

/// `name_shapes` for every sheet of one pass over `wb`: a shape does not depend
/// on the sheet, so the sheets share the names resolved so far. `wb` and its
/// names must not change while the pass or a function it returned lives.
class NameShapePass {
 public:
  explicit NameShapePass(const Workbook& wb);
  /// `name_shapes(wb, sheet_index)`.
  xlsb::NameShapes for_sheet(std::size_t sheet_index) const;

 private:
  struct State;
  const Workbook& wb_;
  std::shared_ptr<State> state_;
};

/// As above over `shapes`, `defined_name_shapes(wb)` computed once per save;
/// `shapes` must outlive the returned function.
xlsb::NameShapes name_shapes(const Workbook& wb, std::size_t sheet_index, const std::vector<xlsb::NameShape>& shapes);

/// Borrows the registered host functions of a workbook, with its profile's Excel host, for save-time lookup.
xlsb::HostFunctionRecalc workbook_host_recalc(const Workbook& wb);

/// Why a save marks a formula cell as recalculated on open (`Workbook::saved_recalc_marks`).
enum class RecalcMark : std::uint8_t {
  kNone,
  /// A volatile formula or a formula reading one.
  kVolatile,
  /// A stale formula.
  kStale,
  /// A circular-reference member or a cell reading one's value.
  kCycle,
};

/// The mark the save gives the cell at (`row`, `col`); `marks` is null for none.
RecalcMark recalc_mark_at(const Workbook::SavedRecalcMarks* marks, std::uint32_t row, std::uint32_t col);

/// The tree of `cell`'s stored formula text, for a writer: the cell's kept
/// tree, else a strict parse of the text into `arena` (null when the text is
/// empty or does not parse). A parse lives only as long as `arena`. Assertion
/// builds check a kept tree against a fresh parse of the text.
const parser::AstNode* formula_root_for_save(const Cell& cell, Arena& arena);

struct CellRecalcFlags {
  bool always_calculates;
  bool calculate_on_open;
};

/// Determines the array and cell formula flags. A registered host call drops
/// a `kVolatile` or `kStale` mark; a `kCycle` mark always holds. A
/// dynamic-array formula with any mark always calculates; a legacy array
/// formula only for what its formula says.
CellRecalcFlags formula_cell_recalc_flags(const Sheet& sheet, std::uint32_t row, std::uint32_t col, const Cell& cell,
                                          const xlsb::NameShapes& names, xlsb::HostFunctionRecalc host,
                                          RecalcMark mark);

/// As above with the already-parsed formula. Null represents a failed parse.
CellRecalcFlags formula_cell_recalc_flags(const Sheet& sheet, std::uint32_t row, std::uint32_t col, const Cell& cell,
                                          const parser::AstNode* root, const xlsb::NameShapes& names,
                                          xlsb::HostFunctionRecalc host, RecalcMark mark);

/// True when Excel 365 marks `root`, a formula typed into sheet
/// `sheet_index` of `wb`, as a dynamic-array formula
/// (`xlsb::formula_is_dynamic_array` over `wb`'s defined names).
bool entered_as_dynamic_array(const Workbook& wb, std::size_t sheet_index, const parser::AstNode& root);

}  // namespace io
}  // namespace formulon

#endif  // FORMULON_IO_DYNAMIC_ARRAY_FORMULA_H_
