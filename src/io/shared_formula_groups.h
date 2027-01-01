//
// Shared-formula groups at load. Excel keeps every group a file declares and
// groups the remaining formula cells itself when it opens a book; the writers
// then share a group's members whose formula is the master's moved to their
// cell (`Sheet::shared_formula_groups`).

#ifndef FORMULON_IO_SHARED_FORMULA_GROUPS_H_
#define FORMULON_IO_SHARED_FORMULA_GROUPS_H_

#include <cstddef>
#include <cstdint>
#include <string_view>

#include "cell.h"
#include "parser/ast.h"
#include "sheet.h"
#include "utils/error.h"
#include "utils/expected.h"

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
/// - `kFormation`: Excel's open forms a group;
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

/// Where the cells of one formula come from when Excel makes them a shared group (measured):
/// - `kOpen`: free cells its open groups;
/// - `kCalculatedColumnFill`: the data cells of a table column a calculated-column entry fills.
enum class SharedGroupSource { kOpen, kCalculatedColumnFill };

/// Whether Excel makes cells of `root`, stored as `formula_text`, one shared group when they come from `source`
/// (measured): no reference unshared at `kFormation`, and not one lone token: an integer PtgInt holds unless a leading
/// space precedes it, a boolean, an error, or a call of an argument-less fixed-arity built-in. A calculated-column
/// fill also groups a lone call of an argument-less volatile built-in (NOW, RAND, TODAY).
bool excel_groups_formula(const parser::AstNode& root, std::string_view formula_text, SharedGroupSource source);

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
/// Refuses with `kOutOfMemory` when the heap cannot hold its lists.
Expected<void, Error> regroup_loaded_shared_formulas(Sheet& sheet);

}  // namespace io
}  // namespace formulon

#endif  // FORMULON_IO_SHARED_FORMULA_GROUPS_H_
