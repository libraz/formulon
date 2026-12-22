//
// Shared-formula groups at load. Excel keeps every group a file declares and
// groups the remaining formula cells itself when it opens a book; the writers
// then share a group's members whose formula is the master's moved to their
// cell (`Sheet::shared_formula_groups`).

#ifndef FORMULON_IO_SHARED_FORMULA_GROUPS_H_
#define FORMULON_IO_SHARED_FORMULA_GROUPS_H_

#include <cstddef>
#include <cstdint>

#include "cell.h"
#include "parser/ast.h"
#include "sheet.h"

namespace formulon {
namespace io {

/// Formula cells a walk over the shared-formula groups may revisit across overlapping groups beyond twice the
/// distinct ones; the groups past it are left as stored (load) or written individually (save), so the walk stays
/// linear in the sheet's formula cells.
inline constexpr std::size_t kSharedRevisitSlack = 65536U;

/// Whether the cell at `(row, col)` may sit in a shared formula: a formula
/// that is no CSE block, dynamic-array formula, spill anchor or data table.
bool sharable_formula_cell(const Sheet& sheet, std::uint32_t row, std::uint32_t col, const Cell* cell);

/// Where a formula's references are judged against a shared group (measured):
/// - `kFormation`: Excel's open or a calculated-column fill forms a group;
/// - `kXlsbSave`: the xlsb save writes a declared group as one BrtShrFmla, which it does over an area whose ends
///   differ in `$` flags too;
/// - `kXlsxSave`: the xlsx save writes a declared group as `t="shared"`, which Excel refuses to open only when the
///   formula holds a sheet-qualified or structured reference.
enum class SharedGroupSite { kFormation, kXlsbSave, kXlsxSave };

/// Whether `node` holds a reference that keeps its formula out of a shared group at `site`: a sheet-qualified or
/// structured reference anywhere; outside `kXlsxSave`, also an external reference, a union, an intersection or a
/// chained range; at `kFormation`, also an area whose ends differ in `$` flags. Beyond the mixed areas, the
/// `kXlsbSave` list is the reference kinds not yet seen in a shared record.
bool unshared_reference(const parser::AstNode& node, SharedGroupSite site);

/// Whether Excel groups cells of the formula `root`, stored as `formula_text`, when it forms a group (measured):
/// every formula but one holding an `unshared_reference` at `kFormation`, or one lone ungrouped token.
bool excel_groups_formula(const parser::AstNode& root, std::string_view formula_text);

/// Groups a loaded sheet's formulas as Excel does on open, after its cells,
/// declared groups, spills and dynamic-array marks are read:
/// - every declared group is kept, its `ref` shrunk to its members' bounding
///   box (unless its members also sit in another group's `ref`), and a
///   group with no member left is dropped;
/// - the other sharable formula cells are cut greedily, row-major, extending
///   right and then down, into rectangles of one formula up to a relative
///   reference; a rectangle of at least six cells becomes a group. A
///   formula without a cell, column or row reference joins none.
/// A cell never joins a declared group and declared groups never merge, so a
/// second pass changes nothing.
void regroup_loaded_shared_formulas(Sheet& sheet);

}  // namespace io
}  // namespace formulon

#endif  // FORMULON_IO_SHARED_FORMULA_GROUPS_H_
