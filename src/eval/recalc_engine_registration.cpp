//
// Formula registration for `RecalcEngine`: registering, unregistering and clearing a formula's dependencies, the
// cell-keyed registrations they keep, the dirty marks an edit sends to range watchers and observers, and the
// graph reset.

#include <algorithm>
#include <cassert>
#include <cstddef>
#include <cstdint>
#include <map>
#include <mutex>
#include <optional>
#include <string>
#include <unordered_set>
#include <vector>

#include "cell.h"
#include "eval/dep_extractor.h"
#include "eval/dep_graph.h"
#include "eval/host_tokens.h"
#include "eval/recalc_engine.h"
#include "eval/recalc_reentry.h"
#include "eval/spill_potential.h"
#include "parser/ast.h"
#include "sheet.h"
#include "workbook.h"

namespace formulon::eval {
namespace {

// Drops the virtual node of every compact rectangle that lost its last watcher.
void remove_range_nodes(DepGraph& graph, const std::vector<std::uint32_t>& released_range_ids) {
  for (const std::uint32_t range_id : released_range_ids) {
    graph.remove_node(range_node(range_id));
  }
}

}  // namespace

ExtractedDeps RecalcEngine::registered_static_dependencies_locked(CellNodeId cell) const {
  ExtractedDeps deps;
  for (const CellNodeId dependency : graph_.dependencies_of_source(cell, DepGraph::DependencySource::kAuthored)) {
    if (!is_range_node(dependency)) {
      deps.cell_deps.push_back(dependency);
    }
  }
  range_dependencies_.for_each_range_of_owner(
      cell, [&deps](const CellRangeDependency& range) { deps.range_deps.push_back(range); });
  for (const RegisteredThreeDSpan& entry : formula_tags_.three_d_span_dependencies) {
    if (entry.owner == cell) {
      deps.three_d_spans.push_back(entry.span);
    }
  }
  return deps;
}

std::vector<CellNodeId> RecalcEngine::LockedMutator::three_d_span_owners_covering_sheet(
    std::uint16_t edited_sheet) const {
  std::vector<CellNodeId> owners;
  owners.reserve(engine_.formula_tags_.three_d_span_dependencies.size());
  std::unordered_set<CellNodeId, CellNodeIdHash> seen;
  seen.reserve(engine_.formula_tags_.three_d_span_dependencies.size());
  for (const RegisteredThreeDSpan& entry : engine_.formula_tags_.three_d_span_dependencies) {
    if (edited_sheet < entry.span.sheet_first || edited_sheet > entry.span.sheet_last) {
      continue;
    }
    if (seen.insert(entry.owner).second) {
      owners.push_back(entry.owner);
    }
  }
  sort_cell_ids(owners);
  return owners;
}

void RecalcEngine::FormulaTags::add(CellNodeId cell, const ExtractedDeps& deps) {
  for (const ThreeDSheetSpanDependency span : deps.three_d_spans) {
    three_d_span_dependencies.push_back(RegisteredThreeDSpan{cell, span});
    three_d_span_owners.insert(cell);
  }
  if (deps.calls_external_name) {
    external_name_callers.insert(cell);
  }
  if (deps.calls_getpivotdata) {
    pivot_data_readers.insert(cell);
  }
  if (deps.host_thread_affine) {
    host_thread_affine_cells.insert(cell);
  }
  for (const NameRefKey& name : deps.names) {
    name_readers.add(cell, name.scope, name.name);
  }
  for (const std::string& table : deps.tables) {
    table_readers.add(cell, 0, table);
  }
  if (deps.reads_this_row) {
    this_row_readers.insert(cell);
  }
}

void RecalcEngine::FormulaTags::erase(CellNodeId cell) {
  if (three_d_span_owners.erase(cell) != 0U) {
    three_d_span_dependencies.erase(
        std::remove_if(three_d_span_dependencies.begin(), three_d_span_dependencies.end(),
                       [cell](const RegisteredThreeDSpan& entry) { return entry.owner == cell; }),
        three_d_span_dependencies.end());
  }
  external_name_callers.erase(cell);
  pivot_data_readers.erase(cell);
  host_thread_affine_cells.erase(cell);
  name_readers.erase_reader(cell);
  table_readers.erase_reader(cell);
  this_row_readers.erase(cell);
}

void RecalcEngine::FormulaTags::clear() {
  three_d_span_dependencies.clear();
  three_d_span_owners.clear();
  external_name_callers.clear();
  pivot_data_readers.clear();
  host_thread_affine_cells.clear();
  name_readers.clear();
  table_readers.clear();
  this_row_readers.clear();
}

void RecalcEngine::ReferencedCellIndex::add(CellNodeId cell) {
  if (cell.sheet_id >= by_sheet_.size()) {
    by_sheet_.resize(static_cast<std::size_t>(cell.sheet_id) + 1U);
  }
  ++by_sheet_[cell.sheet_id][key(cell.row, cell.col)];
}

void RecalcEngine::ReferencedCellIndex::remove(CellNodeId cell) {
  if (cell.sheet_id >= by_sheet_.size()) {
    return;
  }
  std::map<std::uint64_t, std::uint32_t>& cells = by_sheet_[cell.sheet_id];
  const auto found = cells.find(key(cell.row, cell.col));
  if (found != cells.end() && --found->second == 0U) {
    cells.erase(found);
  }
}

void RecalcEngine::ReferencedCellIndex::rekey(const CellRelocation& relocation) {
  if (relocation.sheet_id >= by_sheet_.size()) {
    return;
  }
  const auto map_cell = [&](std::uint64_t at) -> std::optional<std::uint64_t> {
    CellNodeId cell{relocation.sheet_id, static_cast<std::uint32_t>(at >> 32U),
                    static_cast<std::uint32_t>(at & 0xFFFFFFFFULL)};
    const bool kept = relocation.relocate(cell);
    assert(kept && "a removed cell keeps no authored reader");
    if (!kept) {
      return std::nullopt;
    }
    return key(cell.row, cell.col);
  };
  (void)map_keys(by_sheet_[relocation.sheet_id], map_cell);
}

bool RecalcEngine::ReferencedCellIndex::empty() const noexcept {
  return std::all_of(by_sheet_.begin(), by_sheet_.end(), [](const auto& cells) { return cells.empty(); });
}

void RecalcEngine::forget_referenced_cells_locked(CellNodeId cell) {
  constexpr auto kAuthored = static_cast<std::uint8_t>(DepGraph::DependencySource::kAuthored);
  for (const DepGraph::OutEdge& edge : graph_.dependencies(cell)) {
    if (!is_range_node(edge.node) && (edge.sources & kAuthored) != 0U) {
      referenced_cells_.remove(edge.node);
    }
  }
}

void RecalcEngine::forget_reader_counts_locked(CellNodeId cell) {
  for (const CellNodeId dependent : graph_.dependents(cell)) {
    if (!is_range_node(dependent) &&
        graph_.has_dependency_source(dependent, cell, DepGraph::DependencySource::kAuthored)) {
      referenced_cells_.remove(cell);
    }
  }
}

// ---------------------------------------------------------------------------
// Public mutating API: each entry acquires `mutex_` and delegates to the
// `_locked` body. Internal callers (notably the parallel scheduler) take
// `mutex_` themselves and call the `_locked` helpers directly to avoid
// re-locking.
// ---------------------------------------------------------------------------

void RecalcEngine::register_formula(CellNodeId cell, const parser::AstNode& ast, const Workbook& workbook) {
  assert(!detail::g_in_host_callback);
  std::lock_guard<std::mutex> guard(mutex_);
  register_formula_locked(cell, ast, workbook);
}

void RecalcEngine::register_formula_locked(CellNodeId cell, const parser::AstNode& ast, const Workbook& workbook) {
  // Keep this separate from graph node presence: a syntactically valid
  // formula that currently references a missing sheet can have no static
  // dependency edges at all, yet must be reconsidered when that sheet is
  // appended or renamed into existence.
  has_ever_registered_formula_ = true;
  graph_.begin_revision_batch();
  graph_.advance_revision();

  // Drop the cell's previous outgoing edges and registrations (including its
  // spill-candidate membership, since a rewrite can change the result shape)
  // so re-registration is a clean rewrite.
  forget_referenced_cells_locked(cell);
  graph_.clear_dependencies_of(cell);
  drop_cell_registrations_locked(cell);
  mark_observers_dirty_locked(cell, &workbook.sheet(cell.sheet_id));

  const ExtractedDeps deps = extract_deps(ast, cell, workbook);
  for (const CellRangeDependency& range : deps.observed) {
    observers_.add(cell, range);
  }
  graph_.add_authored_dependencies(cell, deps.cell_deps);
  for (CellNodeId dep : deps.cell_deps) {
    referenced_cells_.add(dep);
  }
  for (const CellRangeDependency& range : deps.range_deps) {
    // The watcher reads the rectangle's virtual node, which every watcher of
    // the same rectangle shares.
    const RangeDepIndex::AddResult added = range_dependencies_.add(cell, range);
    graph_.add_dependency(cell, range_node(added.range_id));
    // The range node reads the formula cells inside its rectangle through the sheet's formula membership, which
    // the first rectangle interned on a sheet starts. Literal writes reach the watchers through the range table.
    // A watcher inside its own rectangle reads itself, which is a cycle as in the flattened path.
    if (added.is_new && !graph_.tracks_formula_members(range.sheet_id)) {
      std::vector<CellNodeId> members;
      for (const CellAddress source : workbook.sheet(range.sheet_id).all_formula_cells()) {
        members.push_back(CellNodeId{range.sheet_id, source.row, source.col});
      }
      graph_.seed_formula_members(range.sheet_id, members);
    }
  }
  graph_.add_formula_member(cell);
  const RecalcClass classes = (deps.is_volatile ? RecalcClass::kVolatile : RecalcClass::kNone) |
                              (deps.has_dynamic_reference ? RecalcClass::kDynamicReads : RecalcClass::kNone);
  if (classes != RecalcClass::kNone) {
    volatiles_.register_cell(cell, classes);
  }
  if (deps.is_volatile) {
    volatile_reads_.insert(cell);
  }
  formula_tags_.add(cell, deps);
  // A legacy array block fills its cells whatever the shape of its formula.
  const Cell* const stored = workbook.sheet(cell.sheet_id).cell_at(cell.row, cell.col);
  const bool fills_block = stored != nullptr && stored->array_block_rows != 0U;
  potential_spill_producers_.update(cell, fills_block ? SpillPotential::kMaySpill : spill_potential(ast));
  note_closure_candidate_locked(cell);
  graph_.end_revision_batch();
}

void RecalcEngine::unregister_formula(CellNodeId cell) {
  assert(!detail::g_in_host_callback);
  std::lock_guard<std::mutex> guard(mutex_);
  unregister_formula_locked(cell);
}

void RecalcEngine::unregister_formula_locked(CellNodeId cell) {
  graph_.begin_revision_batch();
  graph_.advance_revision();
  if (host_tokens_ != nullptr) {
    host_tokens_->release_cell(cell);
  }
  // These marks bypass the counting facade, so they leave `dirty_mark_count_` unchanged; every edit path that
  // unregisters also issues a counted mark, which is what moves the counter for that edit.
  // Preserve the pre-unregistration reverse snapshot. Removing the node
  // would otherwise erase the only path that can wake compact range
  // watchers (including a watcher that was linked through a previous spill
  // footprint), leaving them with a stale cached aggregate.
  for (CellNodeId dependent : graph_.dependents(cell)) {
    dirty_.mark(dependent);
  }
  mark_range_dependents_dirty_locked(cell);
  mark_observers_dirty_locked(cell, nullptr);
  forget_referenced_cells_locked(cell);
  forget_reader_counts_locked(cell);
  graph_.remove_node(cell);
  // Only after the dirty walk above, as membership is what links the cell to its covering rectangles.
  graph_.remove_formula_member(cell);
  drop_cell_registrations_locked(cell);
  // Only a removed node leaves the cycle sets; an edited cell keeps the last recalc's state until the next one.
  unresolved_cycle_cells_.erase(cell);
  cycle_readers_.erase(cell);
  kept_cycle_cells_.erase(cell);
  volatile_reads_.erase(cell);
  graph_.end_revision_batch();
}

void RecalcEngine::clear_cell_dependencies(CellNodeId cell, bool registered_formula_removed, FormulaText text,
                                           const Sheet& sheet) {
  assert(!detail::g_in_host_callback);
  std::lock_guard<std::mutex> guard(mutex_);
  clear_cell_dependencies_locked(cell, registered_formula_removed, text, sheet);
}

void RecalcEngine::clear_cell_dependencies_locked(CellNodeId cell, bool registered_formula_removed, FormulaText text,
                                                  const Sheet& sheet) {
  graph_.begin_revision_batch();
  if (host_tokens_ != nullptr) {
    host_tokens_->release_cell(cell);
  }
  if (registered_formula_removed) {
    graph_.advance_revision();
    mark_observers_dirty_locked(cell, &sheet);
  }
  forget_referenced_cells_locked(cell);
  graph_.clear_dependencies_of(cell);
  drop_cell_registrations_locked(cell);
  if (text == FormulaText::kKept) {
    // The cell still evaluates (to #NAME?), so a rectangle covering it is ordered after it.
    graph_.add_formula_member(cell);
  } else {
    graph_.remove_formula_member(cell);
    // A literal is never evaluated, so no later read would clear its volatile mark.
    volatile_reads_.erase(cell);
  }
  graph_.end_revision_batch();
}

void RecalcEngine::drop_cell_registrations_locked(CellNodeId cell) {
  remove_range_nodes(graph_, range_dependencies_.erase_owner(cell));
  if (!observers_.empty()) {
    (void)observers_.erase_owner(cell);
  }
  if (!learned_ranges_.empty()) {
    (void)learned_ranges_.erase_owner(cell);
  }
  formula_tags_.erase(cell);
  volatiles_.unregister_cell(cell);
  potential_spill_producers_.update(cell, SpillPotential::kNever);
}

void RecalcEngine::mark_range_dependents_dirty_locked(CellNodeId cell) {
  const auto mark = [this](CellNodeId owner) { dirty_.mark(owner); };
  range_dependencies_.for_each_new_owner_covering(cell, dirty_.generation(), mark);
  if (!learned_ranges_.empty()) {
    learned_ranges_.for_each_new_owner_covering(cell, dirty_.generation(), mark);
  }
}

void RecalcEngine::mark_range_dependents_dirty_locked(const CellRangeDependency& range) {
  const auto mark = [this](CellNodeId owner) { dirty_.mark(owner); };
  range_dependencies_.for_each_owner_intersecting(range, mark);
  if (!learned_ranges_.empty()) {
    learned_ranges_.for_each_owner_intersecting(range, mark);
  }
}

void RecalcEngine::mark_observers_dirty_locked(CellNodeId cell, const Sheet* sheet) {
  if (observers_.empty()) {
    return;
  }
  ++observer_lookup_count_;
  const auto mark = [this](CellNodeId owner) { dirty_.mark(owner); };
  // Every member of a legacy array block reads as its anchor's formula.
  const Cell* anchor = sheet != nullptr ? sheet->cell_at(cell.row, cell.col) : nullptr;
  if (anchor != nullptr && anchor->array_block_rows != 0U && anchor->array_block_cols != 0U) {
    observers_.for_each_owner_intersecting(
        CellRangeDependency{cell.sheet_id, cell.row, cell.row + anchor->array_block_rows - 1U, cell.col,
                            cell.col + anchor->array_block_cols - 1U},
        mark);
  } else {
    observers_.for_each_owner_covering(cell, mark);
  }
}

void RecalcEngine::reset_graph_locked() {
  graph_.clear();
  range_dependencies_.clear();
  observers_.clear();
  learned_ranges_.clear();
  referenced_cells_.clear();
  formula_tags_.clear();
  potential_spill_producers_.clear();
  volatiles_.clear();
  volatile_reads_.clear();
  dirty_.clear();
  unresolved_cycle_cells_.clear();
  cycle_readers_.clear();
  kept_cycle_cells_.clear();
  clear_closure_candidates_locked();
}

}  // namespace formulon::eval
