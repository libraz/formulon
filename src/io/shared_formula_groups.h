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

/// Whether a whole-row or whole-column pair whose ends differ in `$` flags counts as an unshared reference. Excel is
/// measured on cell areas only: the open pass keeps such pairs grouping as before, the xlsb save gate judges them.
enum class WholeAxisFlags { kExempt, kJudged };

/// Whether `node` holds a reference that keeps Excel from forming a shared group of its formula (measured): a
/// sheet-qualified or external reference, a structured reference, a union, an intersection, or a range other than one
/// two-corner area whose corners carry the same relative and absolute flags.
bool unshared_reference(const parser::AstNode& node, WholeAxisFlags whole_axis);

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
