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

#include <cstdint>
#include <string_view>
#include <unordered_set>
#include <vector>

#include "cell.h"
#include "defined_name.h"
#include "io/xlsb/ptg_writer.h"
#include "sheet.h"
#include "workbook.h"

namespace formulon {
namespace io {

/// True when `cell` is stored as a dynamic-array formula.
bool is_dynamic_array_formula(const Cell& cell);

/// True when any formula cell of `wb` is stored as a dynamic-array formula.
bool has_dynamic_array_formula(const Workbook& wb);

/// The 1-based `<cellMetadata>/<bk>` index of `xl/metadata.xml`'s XLDAPR
/// (dynamic-array) entry, which a dynamic-array cell's `cm=` names; 0 when
/// the part is malformed or has none.
std::uint32_t xldapr_cell_metadata_index(const std::vector<std::uint8_t>& metadata_xml);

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

/// Index in `names` of `name` as a formula in `scope` (a sheet index, or -1
/// for workbook scope) resolves it: sheet-local before workbook-wide;
/// `names.size()` when undefined.
std::size_t FindDefinedName(const std::vector<DefinedName>& names, std::string_view name, std::int32_t scope);

/// `xlsb::NameShape` of every defined name of `wb`, in `wb.defined_names()` order.
std::vector<xlsb::NameShape> defined_name_shapes(const Workbook& wb);

/// What a formula on sheet `sheet_index` of `wb` knows of each defined name
/// it references (sheet-local before workbook-wide), from the name's own
/// formula: whether it is one cell or a constant, the rectangle it covers,
/// and the positive integer it is.
xlsb::NameShapes name_shapes(const Workbook& wb, std::size_t sheet_index);

/// As above over `shapes`, `defined_name_shapes(wb)` computed once per save;
/// `shapes` must outlive the returned function.
xlsb::NameShapes name_shapes(const Workbook& wb, std::size_t sheet_index, const std::vector<xlsb::NameShape>& shapes);

/// Borrows the registered host functions of a workbook for save-time lookup.
xlsb::HostFunctionRecalc workbook_host_recalc(const Workbook& wb);

/// Whether the save marks the cell at (`row`, `col`) as recalculated on open; `marks` is null for none.
bool is_recalc_marked(const std::unordered_set<CellAddress, CellAddressHash>* marks, std::uint32_t row,
                      std::uint32_t col);

struct CellRecalcFlags {
  bool always_calculates;
  bool calculate_on_open;
};

/// Determines the array and cell formula flags. Registered host calls take precedence over saved marks.
CellRecalcFlags formula_cell_recalc_flags(const Sheet& sheet, std::uint32_t row, std::uint32_t col, const Cell& cell,
                                          const xlsb::NameShapes& names, xlsb::HostFunctionRecalc host,
                                          bool recalc_marked);

/// As above with the already-parsed formula. Null represents a failed parse.
CellRecalcFlags formula_cell_recalc_flags(const Sheet& sheet, std::uint32_t row, std::uint32_t col, const Cell& cell,
                                          const parser::AstNode* root, const xlsb::NameShapes& names,
                                          xlsb::HostFunctionRecalc host, bool recalc_marked);

/// True when Excel 365 marks `root`, a formula typed into sheet
/// `sheet_index` of `wb`, as a dynamic-array formula
/// (`xlsb::formula_is_dynamic_array` over `wb`'s defined names).
bool entered_as_dynamic_array(const Workbook& wb, std::size_t sheet_index, const parser::AstNode& root);

}  // namespace io
}  // namespace formulon

#endif  // FORMULON_IO_DYNAMIC_ARRAY_FORMULA_H_
