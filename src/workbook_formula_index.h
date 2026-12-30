//
// Dependency-graph re-indexing shared by the `Workbook` mutators: every
// structural change (sheet add/rename/remove/move, defined-name and table
// edits, row/column edits) re-registers the formulas it can affect.
// Internal to the workbook implementation; not part of the public API.
//
// Precondition for every function taking a `LockedMutator`: the caller holds
// the engine mutex for the mutator's lifetime.

#ifndef FORMULON_WORKBOOK_FORMULA_INDEX_H_
#define FORMULON_WORKBOOK_FORMULA_INDEX_H_

#include <cstddef>
#include <cstdint>
#include <memory>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "defined_name.h"
#include "defined_name_table.h"
#include "eval/dep_graph.h"
#include "eval/recalc_engine.h"
#include "formula_tree.h"
#include "merge_range.h"
#include "parser/ast.h"
#include "sheet.h"
#include "sheet_metadata.h"
#include "table.h"
#include "utils/arena.h"
#include "value.h"
#include "workbook_ref_rewrite.h"

namespace formulon {

class Workbook;
struct PreparedFormula;

parser::AstNode* parse_indexable_formula(std::string_view body, Arena& arena);
parser::AstNode* parse_stored_formula(std::string_view text, Arena& arena);
eval::CellNodeId make_node(std::size_t sheet_index, std::uint32_t row, std::uint32_t col);

/// The parse of `cell`'s formula: its kept tree, else `parse_stored_formula` into `arena`.
const parser::AstNode* cell_formula_root(const Cell& cell, Arena& arena);
/// `formula`'s parse kept against `ledger` within `Workbook::kKeptTreeBudget`, or
/// null; the arena moves only when the tree is kept, so `formula.root` stays valid.
std::unique_ptr<FormulaTree> keep_formula_tree(PreparedFormula& formula, const FormulaTree::Ledger& ledger);
/// Replaces the formula text at `(row, col)` (`Sheet::set_cell_formula_text`)
/// together with its kept parse; past the budget the cell keeps the text alone.
/// It does not register the cell: a caller whose new text binds differently registers it again.
void rewrite_cell_formula_text(Sheet& sheet, std::uint32_t row, std::uint32_t col, std::string text,
                               const FormulaTree::Ledger& ledger);

/// The spill state of a cycle-state cell: its committed array, or the footprint of its refused spill.
struct FrozenBlock {
  eval::CellNodeId cell;
  Value value;
  std::optional<BlockedSpillFootprint> blocked;
};

/// Cycle registrations and their spill state across a workbook edit.
struct TakenCycleState {
  std::vector<eval::CycleCellState> cells;
  std::vector<FrozenBlock> blocks;
};

/// Takes the cycle registrations, mapped through `new_to_old_sheet` when given; with iteration off also the spill
/// state of their cells. `arena` must outlive the returned state.
TakenCycleState take_cycle_state(const std::vector<Sheet>& sheets, const eval::RecalcEngine::LockedMutator& mutator,
                                 const Workbook& workbook, Arena& arena,
                                 const std::vector<std::uint32_t>* new_to_old_sheet = nullptr);

/// The spill array committed at `cell` of `sheet`, copied into `arena`; nullopt when `cell` anchors no committed
/// spill.
std::optional<FrozenBlock> read_committed_spill(const Sheet& sheet, eval::CellNodeId cell, Arena& arena);

/// The spill state at `cell` of `sheet`: its blocked footprint, else its committed array copied into `arena`; nullopt
/// when `cell` anchors neither.
std::optional<FrozenBlock> freeze_spill(const Sheet& sheet, eval::CellNodeId cell, Arena& arena);

/// Recommits `block` on `sheet` at the block's cell: its blocked footprint, or its array through the spill committer.
void commit_frozen_block(Sheet& sheet, const FrozenBlock& block);

/// Commits every committed spill of the sheet at `from_sheet` at the same anchors on the sheet at `to_sheet`.
void mirror_committed_spills(std::vector<Sheet>& sheets, std::size_t from_sheet, std::size_t to_sheet);

/// Restores taken cycle state and its spill state at their mapped coordinates.
void restore_cycle_state(std::vector<Sheet>& sheets, const eval::RecalcEngine::LockedMutator& mutator,
                         TakenCycleState state);

/// Drops the dependency graph and every spill, then registers and dirties every formula at its current cell. Cycle
/// registrations and their spill state are carried to their cells: through `new_to_old_sheet` (each current sheet
/// index to its index before a sheet permutation; null when no sheet was renumbered), then through a non-null
/// `relocation`, which drops a cell it removes.
void reindex_all_formulas(std::vector<Sheet>& sheets, const eval::RecalcEngine::LockedMutator& mutator,
                          const Workbook& workbook, const std::vector<std::uint32_t>* new_to_old_sheet,
                          const eval::CellRelocation* relocation = nullptr);
bool references_any_name(const parser::AstNode& root, const std::vector<std::string>& candidates);
std::vector<std::string> close_affected_names(const DefinedNameTable& defined_names, std::vector<std::string> affected);
#ifndef NDEBUG
/// Assertion builds re-derive a mention-map answer by whole-table scan only up to this many entries.
inline constexpr std::size_t kScanCheckEntries = 256;
#endif
/// Positions, ascending, of the entries of `defined_names` whose body does not parse or may reference one of
/// `names` as `references_any_name` reads it; every entry it would accept is among them. The caller holds a
/// `DefinedNameTable::BodyReadScope`.
std::vector<std::size_t> defined_names_maybe_referencing(const DefinedNameTable& defined_names,
                                                         const std::vector<std::string>& names);
/// The formula cells of `sheet`, in (row, col) order, that may reference one of `names` as
/// `references_any_name` reads them, and with `with_unparsed` every one `cell_formula_root` cannot read; every
/// cell it would accept is among them (`Sheet::formula_cells_mentioning`).
std::vector<std::pair<std::uint32_t, std::uint32_t>> formula_cells_maybe_referencing(
    Sheet& sheet, const std::vector<std::string>& names, bool with_unparsed);

// The local names of the sheet at `removed_index` that survive its removal
// as `[0]!Name`: those a surviving owner (another sheet's cells, CF and DV
// formulas and table calculated columns, a name not local to that sheet, or
// one of `extra_formulas`) spells `Sheet!Name`, closed over the qualified
// references in the bodies of the ones promoted to workbook scope (no
// workbook-scoped namesake). Must run before the removal rewrites any formula.
std::vector<std::string> referenced_local_names_of_removed_sheet(const std::vector<Sheet>& sheets,
                                                                 const DefinedNameTable& name_table,
                                                                 const std::vector<TableMetadata>& tables,
                                                                 std::size_t removed_index,
                                                                 const std::vector<std::string>& extra_formulas);

// Re-registers and dirties the formula cell at `(row, col)` of the sheet at `sheet_idx`, parsed as `root`. Its spill
// stays until the next evaluation, which releases the producers the old rectangle blocked.
inline void reindex_formula_cell(std::size_t sheet_idx, std::uint32_t row, std::uint32_t col,
                                 const parser::AstNode& root, const eval::RecalcEngine::LockedMutator& mutator,
                                 const Workbook& workbook) {
  const eval::CellNodeId node{static_cast<std::uint16_t>(sheet_idx), row, col};
  mutator.register_formula(node, root, workbook);
  mutator.mark_dirty(node);
}

// Re-registers and dirties only the formula cells whose value can change
// when a sheet or table that `affected` tests the already-parsed AST for is
// added, renamed, or removed. Unlike `reindex_all_formulas`, this leaves
// every unaffected formula's dep-graph edges, cached value, and spill
// geometry untouched. Every formula cell is parsed and tested, so the cost is
// proportional to the workbook's formula count; a change to defined names
// goes through `reindex_formulas_referencing_any_name`, which visits only
// the cells that may mention one.
// Cycle registrations survive the re-registration; with iteration off the
// spill state of their cells is recommitted, which leaves a spill that was
// not cleared as it was.
template <typename Affected>
void reindex_formulas_if(std::vector<Sheet>& sheets, const eval::RecalcEngine::LockedMutator& mutator,
                         const Workbook& workbook, const Affected& affected) {
  Arena cycle_arena;
  TakenCycleState cycle_state = take_cycle_state(sheets, mutator, workbook, cycle_arena);
  Arena parser_arena;
  for (std::size_t sheet_idx = 0; sheet_idx < sheets.size(); ++sheet_idx) {
    Sheet& sheet = sheets[sheet_idx];
    for (const auto& [row, cells] : sheet.rows()) {
      for (const auto& [col, cell] : cells) {
        if (cell.formula_text.empty()) {
          continue;
        }
        const parser::AstNode* root = cell_formula_root(cell, parser_arena);
        if (root == nullptr || !affected(*root)) {
          continue;
        }
        reindex_formula_cell(sheet_idx, row, static_cast<std::uint32_t>(col), *root, mutator, workbook);
      }
    }
  }
  restore_cycle_state(sheets, mutator, std::move(cycle_state));
}

// `reindex_formulas_if` over the cells that reference one of `names` as `references_any_name` reads them, visited
// sheet by sheet in (row, col) order. Callers pass the names a change affects, closed over the bodies that use them.
void reindex_formulas_referencing_any_name(std::vector<Sheet>& sheets, const eval::RecalcEngine::LockedMutator& mutator,
                                           const Workbook& workbook, const std::vector<std::string>& names);

void reindex_formulas_referencing_name(std::vector<Sheet>& sheets, const eval::RecalcEngine::LockedMutator& mutator,
                                       const Workbook& workbook, std::string_view changed_name);
void reindex_formulas_referencing_sheet(std::vector<Sheet>& sheets, const eval::RecalcEngine::LockedMutator& mutator,
                                        const Workbook& workbook, std::string_view changed_sheet);
void reindex_formulas_referencing_table(std::vector<Sheet>& sheets, const eval::RecalcEngine::LockedMutator& mutator,
                                        const Workbook& workbook, const std::vector<std::string>& table_names,
                                        FormulaRebind rebind = FormulaRebind::kRebind,
                                        const std::vector<eval::CellNodeId>* newly_resolved = nullptr);
/// Returns formula cells with a structured reference, their own or one in the body of a name they read, that has no
/// current table match and matches a supplied table name.
std::vector<eval::CellNodeId> unresolved_table_reference_formula_cells(const std::vector<Sheet>& sheets,
                                                                       const Workbook& workbook,
                                                                       const std::vector<std::string>& table_names);
void mark_row_visibility_dependents_dirty_locked(const std::vector<Sheet>& sheets,
                                                 const eval::RecalcEngine::LockedMutator& mutator,
                                                 const DefinedNameTable& defined_names);
void mark_all_formulas_dirty_locked(const std::vector<Sheet>& sheets, const eval::RecalcEngine::LockedMutator& mutator);
/// Hands each sheet the rectangles of its tables for spill admission, and
/// marks dirty every spill anchor whose footprint meets a rectangle that came
/// or went.
void sync_table_spill_barriers_locked(std::vector<Sheet>& sheets, const eval::RecalcEngine::LockedMutator& mutator,
                                      const std::vector<TableMetadata>& tables);

}  // namespace formulon

#endif  // FORMULON_WORKBOOK_FORMULA_INDEX_H_
