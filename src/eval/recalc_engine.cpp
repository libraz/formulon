//
// Implementation of `RecalcEngine`. See `recalc_engine.h` for the public
// contract.

#include "eval/recalc_engine.h"

#include <algorithm>
#include <cassert>
#include <cstddef>
#include <cstdint>
#include <iterator>
#include <memory>
#include <optional>
#include <string>
#include <unordered_set>
#include <vector>

#include "cell.h"
#include "eval/cell_evaluator.h"
#include "eval/dep_extractor.h"
#include "eval/dep_graph.h"
#include "eval/dynamic_read_log.h"
#include "eval/function_registry.h"
#include "eval/host_tokens.h"
#include "eval/recalc_reentry.h"
#include "eval/spill_release.h"
#include "parser/ast.h"
#include "sheet.h"
#include "utils/arena.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "utils/index_sort.h"
#include "utils/resource_budget.h"
#include "utils/status_macros.h"
#include "utils/structured_log.h"
#include "value.h"
#include "workbook.h"

namespace formulon::eval {
namespace {

// Same-thread re-entry would deadlock on the non-recursive engine mutex. The
// shared re-entry flags (also checked by `recalc_parallel_impl`) turn that
// into a structured `kGraphRecalcReentrant` error, the friendlier surface for
// a host function or progress callback that calls back into the engine.
std::optional<Error> reentry_error(const char* what) {
  if (!detail::in_engine_reentry_scope()) {
    return std::nullopt;
  }
  return make_error(FormulonErrorCode::kGraphRecalcReentrant,
                    std::string("RecalcEngine::") + what + " called from inside a recalc or a host function callback",
                    "the engine does not support nested recalc; the inner call is rejected");
}

const char* const kArenaExhaustedRecalc = "evaluation arena exhausted during recalc";
const char* const kArenaExhaustedIterative = "evaluation arena exhausted during iterative recalc";
thread_local const RecalcEngine* g_uncounted_dirty_marks_engine = nullptr;

// The spill-release queue, the progress snapshot and the wave ceilings are
// shared with the parallel scheduler; see `spill_release.h`.
using detail::queue_spill_release;
using detail::SpillReleaseQueue;
using detail::SpillWaveBudget;

// Drops the virtual node of every compact rectangle that lost its last watcher.
void remove_range_nodes(DepGraph& graph, const std::vector<std::uint32_t>& released_range_ids) {
  for (const std::uint32_t range_id : released_range_ids) {
    graph.remove_node(range_node(range_id));
  }
}

}  // namespace

// ----------------------------------------------------------------------------
// RecalcEngine
// ----------------------------------------------------------------------------

RecalcEngine::RecalcEngine() : arena_(std::make_unique<Arena>(kDefaultArenaChunkBytes, kMaxEvalArenaBytes)) {
  graph_.attach_range_index(&range_dependencies_);
}
RecalcEngine::~RecalcEngine() = default;

RecalcEngine::UncountedDirtyMarks::UncountedDirtyMarks(const RecalcEngine& engine) noexcept
    : previous_(g_uncounted_dirty_marks_engine) {
  g_uncounted_dirty_marks_engine = &engine;
}

RecalcEngine::UncountedDirtyMarks::~UncountedDirtyMarks() {
  g_uncounted_dirty_marks_engine = previous_;
}

bool RecalcEngine::should_count_dirty_mark_locked() const noexcept {
  return g_uncounted_dirty_marks_engine != this && lent_priors_ == nullptr;
}

// ---------------------------------------------------------------------------
// LockedMutator — passkey facade routing `Workbook`'s compound mutators
// through the engine's `*_locked` API. The facade never acquires the
// mutex; the caller (a `Workbook` member) holds `mutex_` for the entire
// scope.
// ---------------------------------------------------------------------------

void RecalcEngine::LockedMutator::register_formula(CellNodeId cell, const parser::AstNode& ast,
                                                   const Workbook& workbook) const {
  engine_.register_formula_locked(cell, ast, workbook);
}

void RecalcEngine::LockedMutator::unregister_formula(CellNodeId cell) const {
  engine_.unregister_formula_locked(cell);
}

void RecalcEngine::LockedMutator::clear_cell_dependencies(CellNodeId cell, bool registered_formula_removed,
                                                          FormulaText text, const Sheet& sheet) const {
  engine_.clear_cell_dependencies_locked(cell, registered_formula_removed, text, sheet);
}

void RecalcEngine::LockedMutator::mark_observers_dirty(CellNodeId cell, const Sheet& sheet) const {
  engine_.mark_observers_dirty_locked(cell, &sheet);
}

void RecalcEngine::LockedMutator::mark_dirty(CellNodeId cell) const {
  if (engine_.should_count_dirty_mark_locked()) {
    ++engine_.dirty_mark_count_;
  }
  engine_.mark_dirty_locked(cell);
}

void RecalcEngine::LockedMutator::mark_range_dependents_dirty(CellNodeId cell) const {
  if (engine_.should_count_dirty_mark_locked()) {
    ++engine_.dirty_mark_count_;
  }
  engine_.mark_range_dependents_dirty_locked(cell);
}

void RecalcEngine::LockedMutator::mark_range_dependents_dirty(const CellRangeDependency& range) const {
  if (engine_.should_count_dirty_mark_locked()) {
    ++engine_.dirty_mark_count_;
  }
  engine_.mark_range_dependents_dirty_locked(range);
}

void RecalcEngine::LockedMutator::clear_dirty() const {
  engine_.dirty_.clear();
}

void RecalcEngine::LockedMutator::reset_graph() const {
  engine_.reset_graph_locked();
}

void RecalcEngine::LockedMutator::discard_closure_candidates() const {
  engine_.closure_candidates_.clear();
  engine_.closure_overflow_ = false;
}

bool RecalcEngine::LockedMutator::has_graph_cycle() const {
  return engine_.has_graph_cycle_locked();
}

std::vector<CycleCellState> RecalcEngine::LockedMutator::take_cycle_state() const {
  return engine_.take_cycle_state_locked();
}

void RecalcEngine::LockedMutator::install_cycle_state(std::vector<CycleCellState> state) const {
  engine_.install_cycle_state_locked(std::move(state));
}

void RecalcEngine::LockedMutator::seed_volatile_marks(
    const std::unordered_set<CellNodeId, CellNodeIdHash>& marked) const {
  for (const CellNodeId cell : engine_.dependent_closure_locked(false, true)) {
    if (marked.count(cell) != 0U) {
      engine_.volatile_reads_.insert(cell);
    }
  }
}

void RecalcEngine::LockedMutator::mark_seed_dirty(CellNodeId cell) const {
  engine_.dirty_.mark_seed(cell);
}

void RecalcEngine::LockedMutator::hold_kept_cycles() const {
  std::unordered_set<CellNodeId, CellNodeIdHash> nodes;
  engine_.graph_.collect_nodes(&nodes);
  for (const auto& component : engine_.graph_.tarjan_scc_subset(std::vector<CellNodeId>(nodes.begin(), nodes.end()))) {
    if (is_cyclic_component(component, engine_.graph_)) {
      const std::vector<CellNodeId> cells = cells_of_component(component);
      engine_.kept_cycle_cells_.insert(cells.begin(), cells.end());
    }
  }
}

void RecalcEngine::LockedMutator::install_loaded_cycle_state(
    const std::unordered_set<CellNodeId, CellNodeIdHash>& marked) const {
  engine_.install_loaded_cycle_state_locked(marked);
}

const DepGraph& RecalcEngine::LockedMutator::dep_graph() const noexcept {
  return engine_.graph_;
}

bool RecalcEngine::LockedMutator::has_ever_registered_formula() const noexcept {
  return engine_.has_ever_registered_formula_;
}

std::vector<CellNodeId> RecalcEngine::LockedMutator::external_name_callers() const {
  std::vector<CellNodeId> cells(engine_.external_name_callers_.begin(), engine_.external_name_callers_.end());
  sort_cell_ids(cells);
  return cells;
}

void RecalcEngine::LockedMutator::mark_pivot_data_readers_dirty() const {
  if (engine_.should_count_dirty_mark_locked()) {
    ++engine_.dirty_mark_count_;
  }
  for (const CellNodeId cell : engine_.pivot_data_readers_) {
    engine_.mark_dirty_locked(cell);
  }
}

ExtractedDeps RecalcEngine::LockedMutator::registered_static_dependencies(CellNodeId cell) const {
  return engine_.registered_static_dependencies_locked(cell);
}

bool RecalcEngine::has_cycle_state() const {
  std::lock_guard<std::mutex> guard(mutex_);
  return !unresolved_cycle_cells_.empty() || !cycle_readers_.empty();
}

bool RecalcEngine::write_closes_cycle(const Workbook& workbook, std::uint32_t sheet_id, std::uint32_t first_row,
                                      std::uint32_t first_col, std::uint32_t last_row, std::uint32_t last_col,
                                      const ExtractedDeps& deps) const {
  if (sheet_id >= kRangeNodeSheetId || sheet_id >= workbook.sheet_count() || first_row > last_row ||
      first_col > last_col) {
    return false;
  }
  std::lock_guard<std::mutex> guard(mutex_);
  const auto contains = [sheet_id, first_row, first_col, last_row, last_col](CellNodeId cell) {
    return cell.sheet_id == sheet_id && cell.row >= first_row && cell.row <= last_row && cell.col >= first_col &&
           cell.col <= last_col;
  };
  const auto intersects = [sheet_id, first_row, first_col, last_row, last_col](const CellRangeDependency& range) {
    return range.sheet_id == sheet_id && range.row_first <= last_row && range.row_last >= first_row &&
           range.col_first <= last_col && range.col_last >= first_col;
  };
  if (std::any_of(deps.cell_deps.begin(), deps.cell_deps.end(), contains) ||
      std::any_of(deps.range_deps.begin(), deps.range_deps.end(), intersects)) {
    return true;
  }

  std::vector<CellNodeId> dependencies = deps.cell_deps;
  for (const CellNodeId dependency : deps.cell_deps) {
    if (dependency.sheet_id >= workbook.sheet_count()) {
      continue;
    }
    const Sheet& sheet = workbook.sheet(dependency.sheet_id);
    const std::optional<SpillFootprint> footprint =
        sheet.committed_spill_footprint_covering(dependency.row, dependency.col);
    if (footprint.has_value()) {
      dependencies.push_back(CellNodeId{dependency.sheet_id, footprint->anchor_row, footprint->anchor_col});
    }
  }
  // An interned rectangle enters through its range node, whose edges reach its formula cells one step at a time.
  std::vector<bool> interned(deps.range_deps.size(), false);
  if (!deps.range_deps.empty()) {
    range_dependencies_.for_each_distinct_range(
        [&](std::uint32_t range_id, const CellRangeDependency& range, const std::vector<CellNodeId>& owners) {
          (void)owners;
          for (std::size_t i = 0; i < deps.range_deps.size(); ++i) {
            if (!interned[i] && deps.range_deps[i] == range) {
              interned[i] = true;
              dependencies.push_back(range_node(range_id));
            }
          }
        });
  }
  for (std::size_t i = 0; i < deps.range_deps.size(); ++i) {
    const CellRangeDependency& range = deps.range_deps[i];
    if (range.sheet_id >= workbook.sheet_count()) {
      continue;
    }
    const Sheet& sheet = workbook.sheet(range.sheet_id);
    if (!interned[i]) {
      for (const CellAddress cell :
           sheet.formula_cells_in(range.row_first, range.col_first, range.row_last, range.col_last)) {
        dependencies.push_back(CellNodeId{range.sheet_id, cell.row, cell.col});
      }
    }
    for (const SpillFootprint& footprint : sheet.committed_spill_footprints()) {
      if (footprint.rows == 0U || footprint.cols == 0U) {
        continue;
      }
      const std::uint32_t spill_last_row = footprint.anchor_row + footprint.rows - 1U;
      const std::uint32_t spill_last_col = footprint.anchor_col + footprint.cols - 1U;
      if (footprint.anchor_row <= range.row_last && spill_last_row >= range.row_first &&
          footprint.anchor_col <= range.col_last && spill_last_col >= range.col_first) {
        dependencies.push_back(CellNodeId{range.sheet_id, footprint.anchor_row, footprint.anchor_col});
      }
    }
  }
  sort_unique_cell_ids(dependencies);
  // A formula reading its own committed spill closes a cycle whether or not the target has readers.
  if (std::any_of(dependencies.begin(), dependencies.end(), contains)) {
    return true;
  }

  const auto target_sheet = static_cast<std::uint16_t>(sheet_id);
  std::vector<CellNodeId> targets;
  targets.push_back(CellNodeId{target_sheet, first_row, first_col});
  if (first_row == last_row && first_col == last_col) {
    range_dependencies_.for_each_range_covering(
        CellNodeId{target_sheet, first_row, first_col},
        [&targets](std::uint32_t range_id) { targets.push_back(range_node(range_id)); });
  } else {
    for (const CellAddress cell : workbook.sheet(sheet_id).formula_cells_in(first_row, first_col, last_row, last_col)) {
      targets.push_back(CellNodeId{target_sheet, cell.row, cell.col});
    }
    referenced_cells_.for_each_in(target_sheet, first_row, first_col, last_row, last_col,
                                  [&targets, target_sheet](std::uint32_t row, std::uint32_t col) {
                                    targets.push_back(CellNodeId{target_sheet, row, col});
                                  });
    range_dependencies_.for_each_distinct_range([&targets, &intersects](std::uint32_t range_id,
                                                                        const CellRangeDependency& range,
                                                                        const std::vector<CellNodeId>& owners) {
      (void)owners;
      if (intersects(range)) {
        targets.push_back(range_node(range_id));
      }
    });
  }
  sort_unique_cell_ids(targets);
  if (std::none_of(targets.begin(), targets.end(),
                   [this](CellNodeId target) { return !graph_.dependents(target).empty(); })) {
    return false;
  }
  return closure_search_locked(targets, dependencies);
}

bool RecalcEngine::resolve_closure_candidates(const Workbook& /*workbook*/) {
  std::lock_guard<std::mutex> guard(mutex_);
  return resolve_closure_candidates_locked();
}

void RecalcEngine::discard_closure_candidates() {
  std::lock_guard<std::mutex> guard(mutex_);
  closure_candidates_.clear();
  closure_overflow_ = false;
}

std::uint64_t RecalcEngine::closure_visits() const {
  std::lock_guard<std::mutex> guard(mutex_);
  return closure_visits_;
}

std::uint64_t RecalcEngine::dirty_mark_count() const {
  std::lock_guard<std::mutex> guard(mutex_);
  return dirty_mark_count_;
}

std::uint64_t RecalcEngine::observer_lookup_count() const {
  std::lock_guard<std::mutex> guard(mutex_);
  return observer_lookup_count_;
}

std::uint64_t RecalcEngine::explicit_cycle_tarjan_runs() const {
  std::lock_guard<std::mutex> guard(mutex_);
  return explicit_cycle_tarjan_runs_;
}

void RecalcEngine::inject_calc_failures_for_testing(std::uint32_t count) {
  std::lock_guard<std::mutex> guard(mutex_);
  injected_calc_failures_ = count;
}

bool RecalcEngine::consume_calc_failure_for_testing() {
  std::lock_guard<std::mutex> guard(mutex_);
  if (injected_calc_failures_ == 0U) {
    return false;
  }
  --injected_calc_failures_;
  return true;
}

bool RecalcEngine::resolve_closure_candidates_locked() {
  if (!unresolved_cycle_cells_.empty() || !cycle_readers_.empty()) {
    closure_candidates_.clear();
    closure_overflow_ = false;
    return false;
  }
  const bool overflow = closure_overflow_;
  std::vector<CellNodeId> candidates;
  if (!overflow) {
    candidates.assign(closure_candidates_.begin(), closure_candidates_.end());
    sort_cell_ids(candidates);
  }
  closure_candidates_.clear();
  closure_overflow_ = false;
  if (overflow) {
    return has_graph_cycle_locked(/*count_visits=*/true);
  }
  // A candidate whose search finds no cycle lies on none, so later searches skip it.
  std::unordered_set<CellNodeId, CellNodeIdHash> cleared;
  for (const CellNodeId candidate : candidates) {
    if (candidate_closes_cycle_locked(candidate, cleared)) {
      return true;
    }
    cleared.insert(candidate);
  }
  return false;
}

bool RecalcEngine::has_graph_cycle_locked(bool count_visits) const {
  std::uint64_t visited = 0U;
  const bool cyclic = graph_.has_cycle(&visited);
  if (count_visits) {
    closure_visits_ += visited;
  }
  return cyclic;
}

bool RecalcEngine::candidate_closes_cycle_locked(CellNodeId candidate,
                                                 const std::unordered_set<CellNodeId, CellNodeIdHash>& cleared) const {
  std::vector<CellNodeId> dependencies = graph_.dependencies_of(candidate);
  dependencies.erase(std::remove_if(dependencies.begin(), dependencies.end(),
                                    [&cleared](CellNodeId cell) { return cleared.count(cell) != 0U; }),
                     dependencies.end());
  return closure_search_locked(std::vector<CellNodeId>{candidate}, dependencies, &cleared);
}

bool RecalcEngine::closure_search_locked(const std::vector<CellNodeId>& targets,
                                         const std::vector<CellNodeId>& dependencies,
                                         const std::unordered_set<CellNodeId, CellNodeIdHash>* cleared) const {
  const auto walkable = [cleared](CellNodeId cell) { return cleared == nullptr || cleared->count(cell) == 0U; };
  std::unordered_set<CellNodeId, CellNodeIdHash> target_seen(targets.begin(), targets.end());
  std::unordered_set<CellNodeId, CellNodeIdHash> dependency_seen(dependencies.begin(), dependencies.end());
  if (std::any_of(target_seen.begin(), target_seen.end(),
                  [&dependency_seen](CellNodeId cell) { return dependency_seen.count(cell) != 0U; })) {
    closure_visits_ += static_cast<std::uint64_t>(target_seen.size() + dependency_seen.size());
    return true;
  }
  closure_visits_ += static_cast<std::uint64_t>(target_seen.size() + dependency_seen.size());
  std::vector<CellNodeId> target_queue(target_seen.begin(), target_seen.end());
  std::vector<CellNodeId> dependency_queue(dependency_seen.begin(), dependency_seen.end());
  sort_cell_ids(target_queue);
  sort_cell_ids(dependency_queue);
  std::size_t target_head = 0U;
  std::size_t dependency_head = 0U;
  // Each direction holds its head's list until the head advances, so a range node's members are read once.
  constexpr std::size_t kNotRead = static_cast<std::size_t>(-1);
  DependentList dependents;
  std::size_t dependents_head = kNotRead;
  std::size_t target_neighbor = 0U;
  DependencyList precedents;
  DependencyList::iterator precedent_cursor;
  std::size_t precedents_head = kNotRead;
  const auto next_target_neighbor = [&]() -> std::optional<CellNodeId> {
    while (target_head < target_queue.size()) {
      if (dependents_head != target_head) {
        dependents = graph_.dependents(target_queue[target_head]);
        dependents_head = target_head;
      }
      if (target_neighbor == dependents.size()) {
        ++target_head;
        target_neighbor = 0U;
        continue;
      }
      const CellNodeId dependent = dependents[target_neighbor++];
      if (walkable(dependent) && target_seen.insert(dependent).second) {
        return dependent;
      }
    }
    return std::nullopt;
  };
  const auto next_dependency_neighbor = [&]() -> std::optional<CellNodeId> {
    while (dependency_head < dependency_queue.size()) {
      if (precedents_head != dependency_head) {
        precedents = graph_.dependencies(dependency_queue[dependency_head]);
        precedent_cursor = precedents.begin();
        precedents_head = dependency_head;
      }
      if (precedent_cursor == precedents.end()) {
        ++dependency_head;
        continue;
      }
      const CellNodeId precedent = (*precedent_cursor).node;
      ++precedent_cursor;
      if (walkable(precedent) && dependency_seen.insert(precedent).second) {
        return precedent;
      }
    }
    return std::nullopt;
  };
  while (target_head < target_queue.size() && dependency_head < dependency_queue.size()) {
    const std::optional<CellNodeId> dependent = next_target_neighbor();
    if (!dependent.has_value()) {
      return false;
    }
    ++closure_visits_;
    if (dependency_seen.count(*dependent) != 0U) {
      return true;
    }
    target_queue.push_back(*dependent);

    const std::optional<CellNodeId> precedent = next_dependency_neighbor();
    if (!precedent.has_value()) {
      return false;
    }
    ++closure_visits_;
    if (target_seen.count(*precedent) != 0U) {
      return true;
    }
    dependency_queue.push_back(*precedent);
  }
  return false;
}

ExtractedDeps RecalcEngine::registered_static_dependencies_locked(CellNodeId cell) const {
  ExtractedDeps deps;
  for (const CellNodeId dependency : graph_.dependencies_of_source(cell, DepGraph::DependencySource::kAuthored)) {
    if (!is_range_node(dependency)) {
      deps.cell_deps.push_back(dependency);
    }
  }
  range_dependencies_.for_each_range_of_owner(
      cell, [&deps](const CellRangeDependency& range) { deps.range_deps.push_back(range); });
  for (const RegisteredThreeDSpan& entry : three_d_span_dependencies_) {
    if (entry.owner == cell) {
      deps.three_d_spans.push_back(entry.span);
    }
  }
  return deps;
}

std::vector<CellNodeId> RecalcEngine::LockedMutator::three_d_span_owners_covering_sheet(
    std::uint16_t edited_sheet) const {
  std::vector<CellNodeId> owners;
  owners.reserve(engine_.three_d_span_dependencies_.size());
  std::unordered_set<CellNodeId, CellNodeIdHash> seen;
  seen.reserve(engine_.three_d_span_dependencies_.size());
  for (const RegisteredThreeDSpan& entry : engine_.three_d_span_dependencies_) {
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

void RecalcEngine::mark_edges_dirty_locked(const std::vector<DepGraph::Edge>& edges) {
  for (const DepGraph::Edge& edge : edges) {
    dirty_.mark(edge.first);
  }
}

ComponentList RecalcEngine::condense_dirty_locked(DynamicReadPass& dynamic, const Workbook& workbook,
                                                  std::vector<CellNodeId>& nodes,
                                                  std::unordered_set<CellNodeId, CellNodeIdHash>* observed) {
  dynamic.prune_frozen_from_wave(nodes);
  if (lent_priors_ != nullptr && !iterative_.runs_passes()) {
    for (const CellNodeId cell : nodes) {
      capture_lent_prior_locked(workbook, cell);
    }
  }
  ComponentList sccs = graph_.tarjan_scc_subset(nodes);
  if (iterative_.holds_cycle_closure()) {
    hold_cycle_closure_locked(&sccs, nodes);
  }
  dynamic.settle_sccs(sccs, nodes);
  if (iterative_.runs_passes()) {
    fuse_cyclic_components(&sccs, graph_);
  }
  observed->clear();
  std::vector<CellNodeId> queue;
  std::unordered_set<CellNodeId, CellNodeIdHash> seen;
  const auto enqueue = [&](CellNodeId cell) {
    if (seen.insert(cell).second) {
      queue.push_back(cell);
    }
  };
  for (const CellNodeId cell : unresolved_cycle_cells_) {
    enqueue(cell);
  }
  for (const auto& reader : cycle_readers_) {
    enqueue(reader.first);
  }
  for (const ComponentCells component : sccs) {
    if (is_cyclic_component(component, graph_)) {
      for (const CellNodeId cell : component) {
        if (!is_range_node(cell)) {
          enqueue(cell);
        }
      }
    }
  }
  if (!queue.empty()) {
    for (std::size_t i = 0; i < queue.size(); ++i) {
      const CellNodeId cell = queue[i];
      if (!is_range_node(cell) && sorted_cells_contain(nodes, cell)) {
        observed->insert(cell);
      }
      for (const CellNodeId dependent : graph_.dependents(cell)) {
        enqueue(dependent);
      }
    }
    for (const CellNodeId cell : nodes) {
      if (dynamic.log().observes(cell)) {
        observed->insert(cell);
      }
    }
  }
  if (!iterative_.runs_passes()) {
    for (const CellNodeId cell : *observed) {
      if (cell.sheet_id < workbook.sheet_count()) {
        dynamic.log().capture_prior(cell, workbook.sheet(cell.sheet_id));
      }
    }
    dynamic.log().capture_fed_by_readers(nodes);
  }
  return sccs;
}

void RecalcEngine::hold_cycle_closure_locked(ComponentList* sccs, std::vector<CellNodeId>& nodes) {
  std::vector<CellNodeId> queue;
  std::unordered_set<CellNodeId, CellNodeIdHash> seen;
  const auto enqueue = [&](CellNodeId cell) {
    if (seen.insert(cell).second) {
      queue.push_back(cell);
    }
  };
  // A held cycle or reader outside the wave still holds its readers; one inside is judged by this wave's components.
  for (const CellNodeId cell : unresolved_cycle_cells_) {
    if (!sorted_cells_contain(nodes, cell)) {
      enqueue(cell);
    }
  }
  for (const auto& [cell, kind] : cycle_readers_) {
    if (kind == ReaderKind::kBlocked && !sorted_cells_contain(nodes, cell)) {
      enqueue(cell);
    }
  }
  for (const ComponentCells component : *sccs) {
    if (is_cyclic_component(component, graph_)) {
      for (const CellNodeId cell : component) {
        enqueue(cell);
      }
    }
  }
  std::vector<CellNodeId> held;
  for (std::size_t i = 0; i < queue.size(); ++i) {
    for (const CellNodeId dependent : graph_.dependents(queue[i])) {
      if (seen.insert(dependent).second) {
        queue.push_back(dependent);
        if (!is_range_node(dependent) && sorted_cells_contain(nodes, dependent)) {
          held.push_back(dependent);
        }
      }
    }
  }
  if (held.empty()) {
    return;
  }
  sort_cell_ids(held);
  nodes.erase(
      std::remove_if(nodes.begin(), nodes.end(), [&](CellNodeId cell) { return sorted_cells_contain(held, cell); }),
      nodes.end());
  for (const CellNodeId cell : held) {
    dirty_.unmark(cell);
    cycle_readers_.insert_or_assign(cell, ReaderKind::kBlocked);
  }
  *sccs = graph_.tarjan_scc_subset(nodes);
}

void RecalcEngine::hold_reader_downstream_locked(CellNodeId reader) {
  std::vector<CellNodeId> queue{reader};
  std::unordered_set<CellNodeId, CellNodeIdHash> seen{reader};
  for (std::size_t i = 0; i < queue.size(); ++i) {
    for (const CellNodeId dependent : graph_.dependents(queue[i])) {
      if (!seen.insert(dependent).second) {
        continue;
      }
      queue.push_back(dependent);
      if (!is_range_node(dependent) && held_in_wave_.insert(dependent).second) {
        cycle_readers_.insert_or_assign(dependent, ReaderKind::kBlocked);
      }
    }
  }
}

bool RecalcEngine::cycle_state_needs_caller_locked(const ComponentList& sccs) const {
  return !iterative_.runs_passes() && (!unresolved_cycle_cells_.empty() || !cycle_readers_.empty() ||
                                       std::any_of(sccs.begin(), sccs.end(), [&](ComponentCells component) {
                                         return is_cyclic_component(component, graph_);
                                       }));
}

void RecalcEngine::mark_seed_ranges_locked(const std::unordered_set<CellNodeId, CellNodeIdHash>* closure) {
  std::vector<CellNodeId> ranges;
  dirty_.for_each([&](CellNodeId c) {
    if (!dirty_.seed_only(c)) {
      return;
    }
    for (CellNodeId dependent : graph_.dependents(c)) {
      if (is_range_node(dependent) && (closure == nullptr || closure->count(dependent) != 0U)) {
        ranges.push_back(dependent);
      }
    }
  });
  for (CellNodeId range : ranges) {
    dirty_.mark_seed(range);
  }
}

std::vector<CellNodeId> RecalcEngine::dirty_cells_in_order_locked() const {
  std::vector<CellNodeId> cells;
  cells.reserve(dirty_.size());
  dirty_.for_each([&](CellNodeId c) { cells.push_back(c); });
  sort_cell_ids(cells);
  return cells;
}

void RecalcEngine::seed_dirty_locked(std::uint32_t* volatile_cells) {
  // Snapshot the changed cells because `dirty_.mark` mutations during BFS
  // would otherwise shift the iteration target.
  std::vector<CellNodeId> bfs_queue;
  bfs_queue.reserve(dirty_.size());
  dirty_.for_each([&](CellNodeId c) {
    if (!dirty_.seed_only(c)) {
      bfs_queue.push_back(c);
    }
  });
  std::size_t bfs_head = 0;
  while (bfs_head < bfs_queue.size()) {
    const CellNodeId current = bfs_queue[bfs_head++];
    for (CellNodeId dependent : graph_.dependents(current)) {
      if (dirty_.mark(dependent)) {
        bfs_queue.push_back(dependent);
      }
    }
  }
  // Volatile and marked cells evaluate every pass; a reader joins only through its own mark or a change.
  volatile_reads_.for_each([&](CellNodeId cell) { dirty_.mark_seed(cell); });
  mark_seed_ranges_locked(nullptr);
  if (volatile_cells != nullptr) {
    *volatile_cells += static_cast<std::uint32_t>(volatiles_.size());
  }
}

Expected<void, Error> RecalcEngine::evaluate_dirty_components_locked(
    const SerialEvalPass& pass, const ComponentList& sccs, const std::vector<CellNodeId>& condensed,
    const std::unordered_set<CellNodeId, CellNodeIdHash>* closure, const char* iterative_oom_message) {
  // Every dirty mark of a recalc lands at the wave boundary, after this walk.
  [[maybe_unused]] const std::size_t dirty_before = dirty_.size();
  // Members of skipped components: the walk evaluates every other cell of `condensed`.
  std::vector<CellNodeId> skipped;
  held_in_wave_.clear();
  const auto held = [&](CellNodeId c) { return held_in_wave_.count(c) != 0U; };
  for (const ComponentCells component : sccs) {
    // Downstream of a reader held earlier in this wave: left as it is, and counted as walked.
    if (std::any_of(component.begin(), component.end(), held)) {
      continue;
    }
    // Skip components with no dirty member (inside the closure, when restricted): their cells are up to date or are
    // left dirty for a later pass.
    const bool any_dirty = std::any_of(component.begin(), component.end(), [&](CellNodeId c) {
      return dirty_.contains(c) && (closure == nullptr || closure->count(c) != 0U);
    });
    if (!any_dirty) {
      skipped.insert(skipped.end(), component.begin(), component.end());
      continue;
    }
    note_component_cycle_state_locked(component, {}, {});

    // A cycle the walk reaches is always surfaced as a cycle.
    if (is_cyclic_component(component, graph_)) {
      RETURN_IF_ERROR(evaluate_cyclic_component_locked(pass, component, iterative_oom_message));
      continue;
    }
    RETURN_IF_ERROR(evaluate_formula_cell_locked(pass, component.front()));
  }
  assert(dirty_.size() == dirty_before);
  // Outside a closure, `condensed` is the whole dirty set: only frozen-cell pruning changes either, and it changes
  // both.
  assert(closure != nullptr || condensed.size() == dirty_.size());

  // `condensed` is drawn from the dirty set, so with nothing skipped and no closure, equal sizes mean equal sets.
  if (closure == nullptr && skipped.empty() && dirty_.size() == condensed.size()) {
    return Expected<void, Error>::Ok();
  }
  // Defensive pickup of dirty cells (inside the closure, when restricted) that no walked component covered.
  sort_cell_ids(skipped);
  const auto walked = [&](CellNodeId c) {
    return sorted_cells_contain(condensed, c) && !sorted_cells_contain(skipped, c);
  };
  std::vector<CellNodeId> standalone_dirty;
  dirty_.for_each([&](CellNodeId c) {
    if ((closure == nullptr || closure->count(c) != 0U) && !walked(c) && !held(c)) {
      standalone_dirty.push_back(c);
    }
  });
  sort_cell_ids(standalone_dirty);
  for (CellNodeId c : standalone_dirty) {
    unresolved_cycle_cells_.erase(c);
    capture_lent_prior_locked(pass.workbook, c);
    RETURN_IF_ERROR(evaluate_formula_cell_locked(pass, c));
  }
  return Expected<void, Error>::Ok();
}

Expected<void, Error> RecalcEngine::evaluate_formula_cell_locked(const SerialEvalPass& pass, CellNodeId cell,
                                                                 std::optional<std::uint64_t> component_ordinal) {
  if (cell.sheet_id >= pass.workbook.sheet_count()) {
    return Expected<void, Error>::Ok();
  }
  Sheet& sheet = pass.workbook.sheet(cell.sheet_id);
  Cell staged;
  const parser::AstNode* tree = nullptr;
  if (!stage_formula_cell(sheet, cell.row, cell.col, staged, &tree)) {
    // The dep graph may carry pure-input cells (read-only literals that
    // someone reads via `add_dependency`). They have nothing to evaluate.
    return Expected<void, Error>::Ok();
  }
  // Reset the per-pass arena before each evaluate so the bump allocator
  // does not grow without bound across cells. Both result shapes
  // already survive this reset:
  //   * Array results are deep-copied into sheet-owned storage by
  //     `Sheet::commit_spill` (driven by
  //     `EvalContext::dispatch_array_result`), keeping the spill table
  //     independent of the arena.
  //   * Scalar Text results are deep-copied into the destination cell's
  //     `Cell::cached_text_owned` by `Sheet::set_cell_cached_value` on
  //     the write below, so the cached `string_view` does not dangle
  //     when the next cell's evaluation resets the arena.
  pass.arena.reset();
  EvaluateCellOptions opts;
  opts.spill_release_callback = pass.release_callback;
  opts.spill_release_user_data = pass.release_queue;
  opts.tree = tree;
  if (pass.observed.count(cell) != 0U) {
    opts.cycle_hits = this;
  }
  opts.volatile_hits = volatile_hits_observer_locked();
  const std::uint64_t ordinal = component_ordinal.has_value() ? *component_ordinal : pass.dynamic.next_ordinal();
  pass.dynamic.log().observe(cell, ordinal, opts, &sheet);
  const CellResult result =
      evaluate_cell_for_recalc(pass.workbook, sheet, staged, cell.row, cell.col, pass.registry, pass.arena, opts);
  pass.dynamic.log().end();
  if (pass.arena.exhausted()) {
    return make_error(FormulonErrorCode::kOutOfMemory, pass.oom_message);
  }
  if (result.cycle_hit && !iterative_.runs_passes()) {
    // A frozen reader stays re-evaluable: a later wave re-judges it once its target leaves the cycle.
    pass.dynamic.log().restore_frozen(pass.workbook, cell, pass.release_callback, pass.release_queue,
                                      iterative_.holds_cycle_closure());
    if (iterative_.holds_cycle_closure()) {
      hold_reader_downstream_locked(cell);
    }
  } else {
    commit_cell_result(sheet, cell.row, cell.col, result);
    publish_host_touches(pass.workbook, cell, result.host_touches);
    if (opts.volatile_hits != nullptr) {
      note_volatile_read_locked(cell, result.volatile_hit);
    }
  }
  if (opts.cycle_hits != nullptr) {
    if (result.cycle_hit) {
      cycle_readers_.insert_or_assign(cell, iterative_.runs_passes() ? ReaderKind::kMarked : ReaderKind::kBlocked);
    } else {
      cycle_readers_.erase(cell);
    }
  }
  if (!component_ordinal.has_value()) {
    pass.dynamic.log().note_commit(cell, ordinal);
  }
  ++pass.stats.cells_evaluated;
  return Expected<void, Error>::Ok();
}

Expected<void, Error> RecalcEngine::evaluate_cyclic_component_locked(const SerialEvalPass& pass,
                                                                     ComponentCells component,
                                                                     const char* iterative_oom_message) {
  const std::uint64_t ordinal = pass.dynamic.next_ordinal();
  CyclicComponentEvaluator evaluator(pass.workbook, pass.registry, pass.arena, pass.release_callback,
                                     pass.release_queue, &pass.dynamic.log(), ordinal);

  std::vector<CellNodeId> cells = cells_of_component(component);
  if (!iterative_.runs_passes()) {
    Sheet::CellRead read;
    cells.erase(std::remove_if(cells.begin(), cells.end(),
                               [&](CellNodeId cell) {
                                 if (cell.sheet_id >= pass.workbook.sheet_count()) {
                                   return true;
                                 }
                                 pass.workbook.sheet(cell.sheet_id).read_formula_cell(cell.row, cell.col, read);
                                 return !read.is_formula();
                               }),
                cells.end());
    const bool dynamic_cycle = closes_through_dynamic_edge(component, graph_);
    const SettleOutcome outcome = dynamic_cycle ? SettleOutcome{} : settle_component_by_reads(cells, evaluator);
    if (evaluator.arena_exhausted()) {
      return make_error(FormulonErrorCode::kOutOfMemory, pass.oom_message);
    }
    if (outcome.settled) {
      const auto readers = outcome.trace.readers(*this, pass.workbook, cells, {});
      pass.dynamic.log().restore_frozen_cells(pass.workbook, readers, pass.release_callback, pass.release_queue);
      for (const CellNodeId cell : readers) {
        cycle_readers_.insert_or_assign(cell, ReaderKind::kBlocked);
      }
      pass.stats.cells_evaluated += static_cast<std::uint32_t>(cells.size());
    } else {
      std::vector<CellNodeId> members;
      if (dynamic_cycle) {
        members = cells;
      } else {
        members.reserve(outcome.members.size());
        for (const std::size_t member : outcome.members) {
          members.push_back(cells[member]);
        }
      }
      const std::size_t queued_before = pass.release_queue->anchors.size();
      pass.dynamic.log().restore_frozen_cells(pass.workbook, cells, pass.release_callback, pass.release_queue);
      pass.dynamic.discard_spill_retries(*pass.release_queue, queued_before, cells);
      for (const CellNodeId cell : members) {
        pass.dynamic.freeze_cell(cell);
      }
      note_component_cycle_state_locked(component, members, {});
      pass.stats.cycle_cells += static_cast<std::uint32_t>(members.size());
      for (const std::size_t index : order_non_members(outcome)) {
        RETURN_IF_ERROR(evaluate_formula_cell_locked(pass, cells[index], ordinal));
      }
    }
    for (const CellNodeId cell : cells) {
      pass.dynamic.log().note_commit(cell, ordinal);
    }
    return Expected<void, Error>::Ok();
  }
  // A reader first evaluated as a singleton in this recalc has already
  // stepped once; the solver starts from the value it showed before.
  pass.dynamic.log().restore_prior_values(pass.workbook, cells);
  pass.dynamic.log().restore_prior_touches(pass.workbook, cells);
  CyclicComponentEvaluator::SolveOutcome outcome = evaluator.solve(
      cells, iterative_, effective_iterative_progress(progress_cb_, progress_aborted_), progress_user_data_);
  progress_aborted_ = progress_aborted_ || outcome.iteration.aborted;
  if (evaluator.arena_exhausted()) {
    return make_error(FormulonErrorCode::kOutOfMemory, iterative_oom_message);
  }
  add_dynamic_cycle_members_locked(component, outcome.members);
  note_component_cycle_state_locked(component, outcome.members,
                                    outcome.trace.readers(*this, pass.workbook, cells, outcome.members));
  if (outcome.iteration.converged) {
    // Solver wrote the converged values into the cell store; count
    // each member as evaluated (singleton-style accounting) plus
    // tagged as iterative.
    pass.stats.cells_evaluated += static_cast<std::uint32_t>(cells.size());
    pass.stats.iterative_cells += static_cast<std::uint32_t>(cells.size());
  } else {
    // Iteration-limit exhaustion or callback-driven abort leaves the
    // last-iteration values in place. The user-visible failure mode is
    // still "the cycle did not resolve", so we
    // count the members in `cycle_cells` to mirror the
    // disabled-iterative-calc accounting.
    // A later pass can continue from the retained approximation.
    pass.stats.cycle_cells += static_cast<std::uint32_t>(cells.size());
  }
  return Expected<void, Error>::Ok();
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
  for (const ThreeDSheetSpanDependency span : deps.three_d_spans) {
    three_d_span_dependencies_.push_back(RegisteredThreeDSpan{cell, span});
    three_d_span_owners_.insert(cell);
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
  if (deps.calls_external_name) {
    external_name_callers_.insert(cell);
  }
  if (deps.calls_getpivotdata) {
    pivot_data_readers_.insert(cell);
  }
  if (deps.host_thread_affine) {
    host_thread_affine_cells_.insert(cell);
  }
  for (const NameRefKey& name : deps.names) {
    name_readers_.add(cell, name.scope, name.name);
  }
  for (const std::string& table : deps.tables) {
    table_readers_.add(cell, 0, table);
  }
  if (deps.reads_this_row) {
    this_row_readers_.insert(cell);
  }
  potential_spill_producers_.update(cell, spill_potential(ast));
  note_closure_candidate_locked(cell);
  graph_.end_revision_batch();
}

void RecalcEngine::note_closure_candidate_locked(CellNodeId cell) {
  if (closure_overflow_) {
    return;
  }
  closure_candidates_.insert(cell);
  if (closure_candidates_.size() > kMaxClosureCandidates) {
    closure_candidates_.clear();
    closure_overflow_ = true;
  }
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

void RecalcEngine::note_component_cycle_state_locked(ComponentCells component, const std::vector<CellNodeId>& members,
                                                     const std::vector<CellNodeId>& marked_readers) {
  for (const CellNodeId c : component) {
    unresolved_cycle_cells_.erase(c);
    cycle_readers_.erase(c);
    kept_cycle_cells_.erase(c);
  }
  unresolved_cycle_cells_.insert(members.begin(), members.end());
  for (const CellNodeId c : marked_readers) {
    cycle_readers_.emplace(c, ReaderKind::kMarked);
  }
}

void RecalcEngine::note_volatile_read_locked(CellNodeId cell, bool hit) {
  if (hit || volatiles_.contains(cell)) {
    volatile_reads_.insert(cell);
  } else {
    volatile_reads_.erase(cell);
  }
}

bool RecalcEngine::cycle_hit_locked(CellNodeId cell) const {
  return unresolved_cycle_cells_.count(cell) != 0U || cycle_readers_.count(cell) != 0U;
}

bool RecalcEngine::cycle_hit_in_range_locked(std::uint16_t sheet_id, const DeclaredRect& rect) const {
  if (rect.single_cell()) {
    return cycle_hit_locked(CellNodeId{sheet_id, rect.row_first, rect.col_first});
  }
  const auto inside = [&](CellNodeId cell) {
    return cell.sheet_id == sheet_id && cell.row >= rect.row_first && cell.row <= rect.row_last &&
           cell.col >= rect.col_first && cell.col <= rect.col_last;
  };
  return std::any_of(unresolved_cycle_cells_.begin(), unresolved_cycle_cells_.end(), inside) ||
         std::any_of(cycle_readers_.begin(), cycle_readers_.end(),
                     [&](const auto& reader) { return inside(reader.first); });
}

void RecalcEngine::add_dynamic_cycle_members_locked(ComponentCells component, std::vector<CellNodeId>& members) const {
  if (!closes_through_dynamic_edge(component, graph_)) {
    return;
  }
  // A fused iterative group can contain independent SCCs. Only the SCC
  // with the learned edge pins all of its formula cells as members.
  const std::vector<CellNodeId> nodes(component.begin(), component.end());
  for (const auto& scc : graph_.tarjan_scc_subset(nodes)) {
    if (is_cyclic_component(scc, graph_) && closes_through_dynamic_edge(scc, graph_)) {
      const auto cells = cells_of_component(scc);
      members.insert(members.end(), cells.begin(), cells.end());
    }
  }
  sort_unique_cell_ids(members);
}

void RecalcEngine::begin_explicit_cycle_pass_locked() {
  if (!iterative_.runs_passes()) {
    return;
  }
  const std::uint64_t revision = graph_.revision();
  if (!iterative_members_revision_ || *iterative_members_revision_ != revision) {
    std::unordered_set<CellNodeId, CellNodeIdHash> nodes;
    graph_.collect_nodes(&nodes);
    iterative_members_.clear();
    for (const auto& component : graph_.tarjan_scc_subset(std::vector<CellNodeId>(nodes.begin(), nodes.end()))) {
      if (is_cyclic_component(component, graph_)) {
        const std::vector<CellNodeId> members = cells_of_component(component);
        iterative_members_.insert(members.begin(), members.end());
      }
    }
    iterative_members_revision_ = revision;
    ++explicit_cycle_tarjan_runs_;
  }
  for (const CellNodeId cell : iterative_members_) {
    if (kept_cycle_cells_.count(cell) == 0U) {
      dirty_.mark(cell);
    }
  }
}

bool RecalcEngine::is_stale_seed_locked(CellNodeId cell) const {
  return dirty_.contains(cell) || (!dirty_.empty() && volatile_reads_.contains(cell));
}

bool RecalcEngine::awaits_recalc(CellNodeId cell) const {
  assert(!detail::g_in_host_callback);
  std::lock_guard<std::mutex> guard(mutex_);
  if (is_stale_seed_locked(cell)) {
    return true;
  }
  // Dirtiness reaches dependents only at recalc time, so walk the cells this one reads.
  std::unordered_set<CellNodeId, CellNodeIdHash> seen{cell};
  std::vector<CellNodeId> queue{cell};
  for (std::size_t head = 0; head < queue.size(); ++head) {
    for (const DepGraph::OutEdge& edge : graph_.dependencies(queue[head])) {
      const CellNodeId precedent = edge.node;
      if (!seen.insert(precedent).second) {
        continue;
      }
      // Only a changed cell dirties its readers; a volatile or marked one does not.
      if (dirty_.contains(precedent) && !dirty_.seed_only(precedent)) {
        return true;
      }
      queue.push_back(precedent);
    }
  }
  return false;
}

std::unordered_set<CellNodeId, CellNodeIdHash> RecalcEngine::stale_cells() const {
  assert(!detail::g_in_host_callback);
  std::lock_guard<std::mutex> guard(mutex_);
  return stale_cells_locked();
}

std::unordered_set<CellNodeId, CellNodeIdHash> RecalcEngine::stale_cells_locked() const {
  std::unordered_set<CellNodeId, CellNodeIdHash> cells = dependent_closure_locked(true, false);
  if (!dirty_.empty()) {
    volatile_reads_.for_each([&](CellNodeId cell) { cells.insert(cell); });
  }
  dirty_.for_each([&](CellNodeId cell) {
    if (dirty_.seed_only(cell)) {
      cells.insert(cell);
    }
  });
  return cells;
}

std::unordered_set<CellNodeId, CellNodeIdHash> RecalcEngine::volatile_closure() const {
  assert(!detail::g_in_host_callback);
  std::lock_guard<std::mutex> guard(mutex_);
  std::unordered_set<CellNodeId, CellNodeIdHash> cells;
  volatile_reads_.for_each([&](CellNodeId cell) { cells.insert(cell); });
  if (!dirty_.empty()) {
    const std::unordered_set<CellNodeId, CellNodeIdHash> stale = stale_cells_locked();
    for (const CellNodeId cell : dependent_closure_locked(false, true)) {
      if (stale.count(cell) != 0U) {
        cells.insert(cell);
      }
    }
  }
  return cells;
}

std::unordered_set<CellNodeId, CellNodeIdHash> RecalcEngine::dependent_closure_locked(bool from_dirty,
                                                                                      bool from_volatiles) const {
  std::unordered_set<CellNodeId, CellNodeIdHash> seen;
  std::vector<CellNodeId> queue;
  const auto visit = [&](CellNodeId c) {
    if (seen.insert(c).second) {
      queue.push_back(c);
    }
  };
  if (from_dirty) {
    // A seed-only mark is evaluated without dirtying its readers.
    dirty_.for_each([&](CellNodeId c) {
      if (!dirty_.seed_only(c)) {
        visit(c);
      }
    });
  }
  if (from_volatiles) {
    volatiles_.for_each(visit);
  }
  for (std::size_t head = 0; head < queue.size(); ++head) {
    for (const CellNodeId dependent : graph_.dependents(queue[head])) {
      visit(dependent);
    }
  }
  for (const CellNodeId c : queue) {
    if (is_range_node(c)) {
      seen.erase(c);
    }
  }
  return seen;
}

std::vector<CellNodeId> RecalcEngine::unresolved_cycle_cells(std::uint32_t sheet_id) const {
  assert(!detail::g_in_host_callback);
  std::lock_guard<std::mutex> guard(mutex_);
  std::vector<CellNodeId> out;
  if (iterative_.runs_passes()) {
    return out;
  }
  for (const CellNodeId c : unresolved_cycle_cells_) {
    if (c.sheet_id == sheet_id) {
      out.push_back(c);
    }
  }
  sort_cell_ids(out);
  return out;
}

void RecalcEngine::cycle_mark_cells(std::uint32_t sheet_id, std::vector<CellNodeId>* out) const {
  assert(!detail::g_in_host_callback);
  std::lock_guard<std::mutex> guard(mutex_);
  std::vector<CellNodeId> cells;
  for (const CellNodeId cell : unresolved_cycle_cells_) {
    if (cell.sheet_id == sheet_id) {
      cells.push_back(cell);
    }
  }
  for (const auto& reader : cycle_readers_) {
    if (reader.first.sheet_id == sheet_id && unresolved_cycle_cells_.count(reader.first) == 0U) {
      cells.push_back(reader.first);
    }
  }
  sort_cell_ids(cells);
  out->insert(out->end(), cells.begin(), cells.end());
}

RecalcEngine::FreezeCycleState::FreezeCycleState(RecalcEngine& engine) : engine_(engine) {
  std::lock_guard<std::mutex> guard(engine_.mutex_);
  members_ = engine_.unresolved_cycle_cells_;
  readers_ = engine_.cycle_readers_;
}

RecalcEngine::FreezeCycleState::~FreezeCycleState() {
  std::lock_guard<std::mutex> guard(engine_.mutex_);
  engine_.unresolved_cycle_cells_ = std::move(members_);
  engine_.cycle_readers_ = std::move(readers_);
}

RecalcEngine::LendCyclePriors::LendCyclePriors(RecalcEngine& engine, const Workbook& workbook)
    : engine_(engine), workbook_(workbook), priors_(workbook, engine.volatiles_, engine.graph_) {
  std::lock_guard<std::mutex> guard(engine_.mutex_);
  assert(engine_.lent_priors_ == nullptr);
  engine_.lent_priors_ = &priors_;
}

RecalcEngine::LendCyclePriors::~LendCyclePriors() {
  std::lock_guard<std::mutex> guard(engine_.mutex_);
  engine_.lent_priors_ = nullptr;
}

void RecalcEngine::LendCyclePriors::capture_input(CellNodeId cell) {
  std::lock_guard<std::mutex> guard(engine_.mutex_);
  engine_.capture_lent_prior_locked(workbook_, cell);
}

void RecalcEngine::capture_lent_prior_locked(const Workbook& workbook, CellNodeId cell) {
  if (lent_priors_ != nullptr && !iterative_.runs_passes() && !is_range_node(cell) &&
      cell.sheet_id < workbook.sheet_count()) {
    lent_priors_->capture_prior(cell, workbook.sheet(cell.sheet_id));
  }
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
  if (three_d_span_owners_.erase(cell) != 0U) {
    three_d_span_dependencies_.erase(
        std::remove_if(three_d_span_dependencies_.begin(), three_d_span_dependencies_.end(),
                       [cell](const RegisteredThreeDSpan& entry) { return entry.owner == cell; }),
        three_d_span_dependencies_.end());
  }
  volatiles_.unregister_cell(cell);
  external_name_callers_.erase(cell);
  pivot_data_readers_.erase(cell);
  host_thread_affine_cells_.erase(cell);
  name_readers_.erase_reader(cell);
  table_readers_.erase_reader(cell);
  this_row_readers_.erase(cell);
  potential_spill_producers_.update(cell, SpillPotential::kNever);
}

void RecalcEngine::mark_dirty(CellNodeId cell) {
  assert(!detail::g_in_host_callback);
  std::lock_guard<std::mutex> guard(mutex_);
  if (should_count_dirty_mark_locked()) {
    ++dirty_mark_count_;
  }
  mark_dirty_locked(cell);
}

void RecalcEngine::mark_dirty_locked(CellNodeId cell) {
  dirty_.mark(cell);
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

std::vector<CycleCellState> RecalcEngine::take_cycle_state_locked() {
  std::vector<CycleCellState> state;
  state.reserve(unresolved_cycle_cells_.size() + cycle_readers_.size() + kept_cycle_cells_.size());
  for (const CellNodeId cell : unresolved_cycle_cells_) {
    const auto reader = cycle_readers_.find(cell);
    state.push_back({cell, true, reader == cycle_readers_.end() ? std::nullopt : std::optional{reader->second},
                     kept_cycle_cells_.count(cell) != 0U});
  }
  for (const auto& [cell, kind] : cycle_readers_) {
    if (unresolved_cycle_cells_.count(cell) == 0U) {
      state.push_back({cell, false, kind, kept_cycle_cells_.count(cell) != 0U});
    }
  }
  for (const CellNodeId cell : kept_cycle_cells_) {
    if (unresolved_cycle_cells_.count(cell) == 0U && cycle_readers_.count(cell) == 0U) {
      state.push_back({cell, false, std::nullopt, true});
    }
  }
  unresolved_cycle_cells_.clear();
  cycle_readers_.clear();
  kept_cycle_cells_.clear();
  sort_by_index(state, [](const CycleCellState& lhs, const CycleCellState& rhs) {
    return CellNodeIdOrder{}(lhs.cell, rhs.cell);
  });
  return state;
}

void RecalcEngine::install_cycle_state_locked(std::vector<CycleCellState> state) {
  unresolved_cycle_cells_.clear();
  cycle_readers_.clear();
  kept_cycle_cells_.clear();
  for (const CycleCellState& entry : state) {
    if (entry.member) {
      unresolved_cycle_cells_.insert(entry.cell);
    }
    if (entry.reader.has_value()) {
      cycle_readers_.emplace(entry.cell, *entry.reader);
    }
    if (entry.kept) {
      kept_cycle_cells_.insert(entry.cell);
    }
  }
}

void RecalcEngine::install_loaded_cycle_state_locked(const std::unordered_set<CellNodeId, CellNodeIdHash>& marked) {
  // Compact ranges connect formulas through virtual nodes without adding unmarked cells.
  auto nodes = marked;
  for (const CellNodeId cell : marked) {
    for (const DepGraph::OutEdge& edge : graph_.dependencies(cell)) {
      const CellNodeId precedent = edge.node;
      if (is_range_node(precedent)) {
        nodes.insert(precedent);
      }
    }
  }

  std::vector<CellNodeId> downstream;
  std::unordered_set<CellNodeId, CellNodeIdHash> seen;
  std::vector<CycleCellState> state;
  for (const auto& component : graph_.tarjan_scc_subset(std::vector<CellNodeId>(nodes.begin(), nodes.end()))) {
    if (is_cyclic_component(component, graph_)) {
      for (const CellNodeId member : cells_of_component(component)) {
        state.push_back({member, true, std::nullopt});
        downstream.push_back(member);
        seen.insert(member);
      }
    }
  }
  const ReaderKind reader_kind = iterative_.runs_passes() ? ReaderKind::kMarked : ReaderKind::kBlocked;
  for (std::size_t i = 0; i < downstream.size(); ++i) {
    for (const CellNodeId dependent : graph_.dependents(downstream[i])) {
      if (seen.insert(dependent).second) {
        downstream.push_back(dependent);
        if (marked.count(dependent) != 0U) {
          state.push_back({dependent, false, reader_kind});
        }
      }
    }
  }
  install_cycle_state_locked(std::move(state));
}

void RecalcEngine::reset_graph_locked() {
  graph_.clear();
  range_dependencies_.clear();
  observers_.clear();
  learned_ranges_.clear();
  referenced_cells_.clear();
  three_d_span_dependencies_.clear();
  three_d_span_owners_.clear();
  potential_spill_producers_.clear();
  volatiles_.clear();
  volatile_reads_.clear();
  external_name_callers_.clear();
  pivot_data_readers_.clear();
  host_thread_affine_cells_.clear();
  name_readers_.clear();
  table_readers_.clear();
  this_row_readers_.clear();
  dirty_.clear();
  unresolved_cycle_cells_.clear();
  cycle_readers_.clear();
  kept_cycle_cells_.clear();
  closure_candidates_.clear();
  closure_overflow_ = false;
}

Expected<RecalcStats, Error> RecalcEngine::recalc(Workbook& workbook, const FunctionRegistry& registry,
                                                  CyclePass pass) {
  if (std::optional<Error> reentry = reentry_error("recalc")) {
    return *reentry;
  }
  detail::RecalcReentryGuard reentry_guard;
  assert(!detail::g_in_host_callback);
  std::lock_guard<std::mutex> guard(mutex_);
  const HostFailureLog::Scope host_failures(host_failures_);
  return recalc_locked(workbook, registry, pass);
}

Expected<bool, Error> RecalcEngine::finish_wave_locked(Workbook& workbook, DynamicReadPass& dynamic,
                                                       SpillWaveBudget& wave_budget, SpillReleaseQueue& release_queue,
                                                       const char* budget_detail) {
  // Reconcile compact-range -> spill-producer edges only after every cell in
  // this wave has committed its result. Newly acquired source edges schedule
  // their watcher for one targeted follow-up wave; old edges remain active
  // throughout the current wave, so a producer shrink still dirties and
  // orders its watcher correctly.
  const DepGraph::DependencyDelta dependency_delta = reconcile_spill_dependencies_locked(workbook);
  // A reader that saw a target before its final value (or itself) runs
  // again behind the edge it just taught the graph.
  const bool dynamic_retry = !dynamic.end_wave(nullptr).empty();
  const bool dependency_retry = !dependency_delta.added.empty() || dynamic_retry;
  if (dependency_retry) {
    wave_budget.count_dependency_wave();
    mark_edges_dirty_locked(dependency_delta.added);
  }

  // A spill shape change can release cells that blocked a different pending
  // producer. Keep those anchors for a dependency-ordered next wave instead
  // of losing them when this pass clears its dirty set.
  const std::vector<CellNodeId> released = dynamic.take_spill_retries(release_queue);
  if (!released.empty() || dependency_retry) {
    wave_budget.count_release_wave();
    wave_budget.observe_release(workbook, released);
    if (wave_budget.exceeded(!released.empty())) {
      // Do not recurse through an unbounded chain of release waves. Preserve
      // the existing dirty set (including unrelated work) and keep the
      // release targets dirty for a caller retry after an external mutation.
      mark_spill_release_wave_locked(released);
      return make_error(FormulonErrorCode::kGraphScheduleFailed, detail::kWavesNoProgressMessage, budget_detail);
    }
    dirty_.clear();
    mark_spill_release_wave_locked(released);
    mark_edges_dirty_locked(dependency_delta.added);
    dynamic.mark_stale_dirty();
    return true;
  }
  return false;
}

Expected<RecalcStats, Error> RecalcEngine::recalc_locked(Workbook& workbook, const FunctionRegistry& registry,
                                                         CyclePass pass) {
  RecalcStats stats;
  SpillReleaseQueue release_queue{&workbook};
  const SpillReleaseCallback release_callback = &queue_spill_release;
  SpillWaveBudget wave_budget;
  DynamicReadPass dynamic(*this, workbook);
  std::unordered_set<CellNodeId, CellNodeIdHash> observed;
  const SerialEvalPass eval_pass{
      workbook, registry, dynamic, release_callback, &release_queue, stats, kArenaExhaustedRecalc, *arena_, observed};
  progress_aborted_ = false;

  if (pass == CyclePass::kRun) {
    begin_explicit_cycle_pass_locked();
  }

  // Per-wave locals begin after this label and are destroyed on the backward
  // jump, while the counters, queue, and accumulated stats above persist.
recalc_next_wave:
  // Reconcile before dirtiness propagation and SCC construction. A formula
  // rewrite can clear a committed spill before this wave; removing the old
  // derived edge here prevents a stale phantom-only cycle, while additions
  // wake the watcher before topology is built.
  const DepGraph::DependencyDelta pre_dependency_delta = reconcile_spill_dependencies_locked(workbook);
  mark_edges_dirty_locked(pre_dependency_delta.added);
  mark_edges_dirty_locked(pre_dependency_delta.removed);

  // ---- Phases 1-2: seed volatile cells, then BFS through reverse edges. ----
  // Volatile formulas re-execute every pass even if their inputs are
  // unchanged. Counting them here also reports how many of the eventually-
  // evaluated cells were forced by volatility.
  seed_dirty_locked(&stats.volatile_cells);

  // ---- Phase 3: Tarjan SCC over the dirty induced subgraph. ----
  // Tarjan emits SCCs in reverse-topological order (leaves first), so the
  // evaluation walk below sees a cell's dependencies before the cell
  // itself. Reverse-edge propagation above includes every member of a
  // reachable cycle, so excluding clean nodes preserves SCC boundaries.
  std::vector<CellNodeId> dirty_nodes = dirty_cells_in_order_locked();
  ComponentList sccs = condense_dirty_locked(dynamic, workbook, dirty_nodes, &observed);
  stats.observed_cells += observed.size();

  // ---- Phase 4: evaluate every dirty SCC. ----
  RETURN_IF_ERROR(evaluate_dirty_components_locked(eval_pass, sccs, dirty_nodes, nullptr, kArenaExhaustedIterative));

  ASSIGN_OR_RETURN(const bool another_wave,
                   finish_wave_locked(workbook, dynamic, wave_budget, release_queue,
                                      "spill recovery or dynamic-reference retries exceeded the bounded wave budget"));
  if (another_wave) {
    goto recalc_next_wave;
  }

  // ---- Phase 5: clear the dirty set. ----
  dirty_.clear();
  return stats;
}

Expected<RecalcStats, Error> RecalcEngine::partial_recalc(Workbook& workbook, const FunctionRegistry& registry,
                                                          const SheetCellRange& viewport) {
  if (std::optional<Error> reentry = reentry_error("partial_recalc")) {
    return *reentry;
  }
  detail::RecalcReentryGuard reentry_guard;
  assert(!detail::g_in_host_callback);
  std::lock_guard<std::mutex> guard(mutex_);
  const HostFailureLog::Scope host_failures(host_failures_);
  return partial_recalc_locked(workbook, registry, viewport);
}

RecalcEngine::HostFailureLog::Scope::Scope(const Workbook* workbook)
    : log_(workbook != nullptr ? &workbook->recalc_engine().host_failure_log() : nullptr) {
  if (log_ != nullptr) {
    log_->begin();
  }
}

void RecalcEngine::HostFailureLog::begin() {
  const std::lock_guard<std::mutex> guard(lock_);
  ++depth_;
}

void RecalcEngine::HostFailureLog::note(std::string_view function, std::string_view sheet, std::string_view cell,
                                        std::uint32_t failures, std::string_view message) {
  {
    const std::lock_guard<std::mutex> guard(lock_);
    if (depth_ == 0U) {
      return;
    }
    const auto seen =
        std::find_if(entries_.begin(), entries_.end(), [&](const Entry& e) { return e.function == function; });
    if (seen != entries_.end()) {
      seen->further += failures;
      return;
    }
    entries_.push_back(Entry{std::string(function), failures - 1U});
  }
  StructuredLog("eval.host_function.failed")
      .field("function", function)
      .field("sheet", sheet)
      .field("cell", cell)
      .field("message", message)
      .warn();
}

void RecalcEngine::HostFailureLog::end() {
  std::vector<Entry> ended;
  {
    const std::lock_guard<std::mutex> guard(lock_);
    assert(depth_ != 0U);
    if (--depth_ != 0U) {
      return;
    }
    ended.swap(entries_);
  }
  for (const Entry& e : ended) {
    if (e.further != 0U) {
      StructuredLog("eval.host_function.more_failures")
          .field("function", std::string_view(e.function))
          .field("count", static_cast<std::int64_t>(e.further))
          .warn();
    }
  }
}

}  // namespace formulon::eval
