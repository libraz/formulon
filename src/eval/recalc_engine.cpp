//
// Implementation of `RecalcEngine`. See `recalc_engine.h` for the public
// contract.

#include "eval/recalc_engine.h"

#include <algorithm>
#include <cassert>
#include <cstddef>
#include <cstdint>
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
  return detail::make_recalc_reentry_error(std::string("RecalcEngine::") + what, "engine");
}

const char* const kArenaExhaustedRecalc = "evaluation arena exhausted during recalc";
const char* const kArenaExhaustedIterative = "evaluation arena exhausted during iterative recalc";
thread_local const RecalcEngine* g_uncounted_dirty_marks_engine = nullptr;

// The spill-release queue, the progress snapshot and the wave ceilings are
// shared with the parallel scheduler; see `spill_release.h`.
using detail::queue_spill_release;
using detail::SpillReleaseQueue;
using detail::SpillWaveBudget;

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

void RecalcEngine::count_dirty_mark_locked() noexcept {
  if (should_count_dirty_mark_locked()) {
    ++dirty_mark_count_;
  }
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

void RecalcEngine::LockedMutator::note_array_block(CellNodeId anchor) const {
  engine_.potential_spill_producers_.update(anchor, SpillPotential::kMaySpill);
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
  engine_.count_dirty_mark_locked();
  engine_.mark_dirty_locked(cell);
}

void RecalcEngine::LockedMutator::mark_range_dependents_dirty(CellNodeId cell) const {
  engine_.count_dirty_mark_locked();
  engine_.mark_range_dependents_dirty_locked(cell);
}

void RecalcEngine::LockedMutator::mark_range_dependents_dirty(const CellRangeDependency& range) const {
  engine_.count_dirty_mark_locked();
  engine_.mark_range_dependents_dirty_locked(range);
}

void RecalcEngine::LockedMutator::clear_dirty() const {
  engine_.dirty_.clear();
}

void RecalcEngine::LockedMutator::link_loaded_spills(const Workbook& workbook) const {
  (void)engine_.reconcile_spill_dependencies_locked(workbook);
}

void RecalcEngine::LockedMutator::reset_graph() const {
  engine_.reset_graph_locked();
}

void RecalcEngine::LockedMutator::discard_closure_candidates() const {
  engine_.clear_closure_candidates_locked();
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
  engine_.for_each_cyclic_component(std::vector<CellNodeId>(nodes.begin(), nodes.end()), [&](ComponentCells component) {
    const std::vector<CellNodeId> cells = cells_of_component(component);
    engine_.kept_cycle_cells_.insert(cells.begin(), cells.end());
  });
}

void RecalcEngine::LockedMutator::install_loaded_cycle_state(
    const std::unordered_set<CellNodeId, CellNodeIdHash>& marked) const {
  engine_.install_loaded_cycle_state_locked(marked);
}

const DepGraph& RecalcEngine::LockedMutator::dep_graph() const noexcept {
  return engine_.graph_;
}

Expected<void, Error> RecalcEngine::LockedMutator::check_room_for_pass(std::size_t formulas, bool whole,
                                                                       bool parallel) const {
  return engine_.check_room_for_pass_locked(formulas, whole, parallel);
}

bool RecalcEngine::LockedMutator::has_ever_registered_formula() const noexcept {
  return engine_.has_ever_registered_formula_;
}

std::vector<CellNodeId> RecalcEngine::LockedMutator::external_name_callers() const {
  std::vector<CellNodeId> cells(engine_.formula_tags_.external_name_callers.begin(),
                                engine_.formula_tags_.external_name_callers.end());
  sort_cell_ids(cells);
  return cells;
}

void RecalcEngine::LockedMutator::mark_pivot_data_readers_dirty() const {
  engine_.count_dirty_mark_locked();
  for (const CellNodeId cell : engine_.formula_tags_.pivot_data_readers) {
    engine_.mark_dirty_locked(cell);
  }
}

ExtractedDeps RecalcEngine::LockedMutator::registered_static_dependencies(CellNodeId cell) const {
  return engine_.registered_static_dependencies_locked(cell);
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

void RecalcEngine::mark_edges_dirty_locked(const std::vector<DepGraph::Edge>& edges) {
  for (const DepGraph::Edge& edge : edges) {
    dirty_.mark(edge.first);
  }
}

void RecalcEngine::follow_dependents_locked(CellWorklist& walk) const {
  for (std::size_t i = 0; i < walk.queue.size(); ++i) {
    for (const CellNodeId dependent : graph_.dependents(walk.queue[i])) {
      walk.push(dependent);
    }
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
  CellWorklist walk;
  for (const CellNodeId cell : unresolved_cycle_cells_) {
    walk.push(cell);
  }
  for (const auto& reader : cycle_readers_) {
    walk.push(reader.first);
  }
  for (const ComponentCells component : sccs) {
    if (is_cyclic_component(component, graph_)) {
      for (const CellNodeId cell : component) {
        if (!is_range_node(cell)) {
          walk.push(cell);
        }
      }
    }
  }
  if (!walk.queue.empty()) {
    follow_dependents_locked(walk);
    for (const CellNodeId cell : walk.queue) {
      if (!is_range_node(cell) && sorted_cells_contain(nodes, cell)) {
        observed->insert(cell);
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
  CellWorklist walk;
  // A held cycle or reader outside the wave still holds its readers; one inside is judged by this wave's components.
  for (const CellNodeId cell : unresolved_cycle_cells_) {
    if (!sorted_cells_contain(nodes, cell)) {
      walk.push(cell);
    }
  }
  for (const auto& [cell, kind] : cycle_readers_) {
    if (kind == ReaderKind::kBlocked && !sorted_cells_contain(nodes, cell)) {
      walk.push(cell);
    }
  }
  for (const ComponentCells component : *sccs) {
    if (is_cyclic_component(component, graph_)) {
      for (const CellNodeId cell : component) {
        walk.push(cell);
      }
    }
  }
  const std::size_t starts = walk.queue.size();
  follow_dependents_locked(walk);
  std::vector<CellNodeId> held;
  for (std::size_t i = starts; i < walk.queue.size(); ++i) {
    if (!is_range_node(walk.queue[i]) && sorted_cells_contain(nodes, walk.queue[i])) {
      held.push_back(walk.queue[i]);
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
  CellWorklist walk(reader);
  follow_dependents_locked(walk);
  for (std::size_t i = 1; i < walk.queue.size(); ++i) {
    if (!is_range_node(walk.queue[i]) && held_in_wave_.insert(walk.queue[i]).second) {
      cycle_readers_.insert_or_assign(walk.queue[i], ReaderKind::kBlocked);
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

std::vector<CellNodeId> RecalcEngine::dirty_cells_in_order_locked(
    const std::unordered_set<CellNodeId, CellNodeIdHash>* closure) const {
  std::vector<CellNodeId> cells;
  cells.reserve(closure == nullptr ? dirty_.size() : std::min(dirty_.size(), closure->size()));
  dirty_.for_each([&](CellNodeId c) {
    if (closure == nullptr || closure->count(c) != 0U) {
      cells.push_back(c);
    }
  });
  sort_cell_ids(cells);
  return cells;
}

void RecalcEngine::seed_dirty_locked(const std::unordered_set<CellNodeId, CellNodeIdHash>* closure,
                                     std::uint32_t* volatile_cells) {
  const auto inside = [closure](CellNodeId c) { return closure == nullptr || closure->count(c) != 0U; };
  // Snapshot the changed cells because `dirty_.mark` mutations during BFS
  // would otherwise shift the iteration target.
  std::vector<CellNodeId> bfs_queue;
  bfs_queue.reserve(dirty_.size());
  dirty_.for_each([&](CellNodeId c) {
    if (!dirty_.seed_only(c) && inside(c)) {
      bfs_queue.push_back(c);
    }
  });
  for (std::size_t head = 0; head < bfs_queue.size(); ++head) {
    for (const CellNodeId dependent : graph_.dependents(bfs_queue[head])) {
      if (inside(dependent) && dirty_.mark(dependent)) {
        bfs_queue.push_back(dependent);
      }
    }
  }
  // Volatile and marked cells evaluate every pass; a reader joins only through its own mark or a change.
  volatile_reads_.for_each([&](CellNodeId cell) {
    if (inside(cell)) {
      dirty_.mark_seed(cell);
    }
  });
  mark_seed_ranges_locked(closure);
  if (volatile_cells != nullptr) {
    volatiles_.for_each([&](CellNodeId cell) { *volatile_cells += inside(cell) ? 1U : 0U; });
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
    note_cycle_read_locked(cell, result.cycle_hit,
                           iterative_.runs_passes() ? ReaderKind::kMarked : ReaderKind::kBlocked);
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
      // The members hold trial values.
      pass.dynamic.log().restore_frozen_cells(pass.workbook, cells, pass.release_callback, pass.release_queue);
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

void RecalcEngine::note_component_cycle_state_locked(ComponentCells component, const std::vector<CellNodeId>& members,
                                                     const std::vector<CellNodeId>& marked_readers) {
  for (const CellNodeId c : component) {
    erase_cycle_state_locked(c);
  }
  unresolved_cycle_cells_.insert(members.begin(), members.end());
  for (const CellNodeId c : marked_readers) {
    cycle_readers_.emplace(c, ReaderKind::kMarked);
  }
}

void RecalcEngine::erase_cycle_state_locked(CellNodeId cell) {
  unresolved_cycle_cells_.erase(cell);
  cycle_readers_.erase(cell);
  kept_cycle_cells_.erase(cell);
}

void RecalcEngine::clear_cycle_state_locked() {
  unresolved_cycle_cells_.clear();
  cycle_readers_.clear();
  kept_cycle_cells_.clear();
}

void RecalcEngine::note_cycle_read_locked(CellNodeId cell, bool hit, ReaderKind kind) {
  if (hit) {
    cycle_readers_.insert_or_assign(cell, kind);
  } else {
    cycle_readers_.erase(cell);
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
  for_each_cyclic_component(nodes, [&](ComponentCells scc) {
    if (closes_through_dynamic_edge(scc, graph_)) {
      const auto cells = cells_of_component(scc);
      members.insert(members.end(), cells.begin(), cells.end());
    }
  });
  sort_unique_cell_ids(members);
}

void RecalcEngine::begin_explicit_cycle_pass_locked() {
  explicit_pass_ran_cycles_ = false;
  if (!iterative_.runs_passes()) {
    return;
  }
  const std::uint64_t revision = graph_.revision();
  if (!iterative_members_revision_ || *iterative_members_revision_ != revision) {
    std::unordered_set<CellNodeId, CellNodeIdHash> nodes;
    graph_.collect_nodes(&nodes);
    iterative_members_.clear();
    for_each_cyclic_component(std::vector<CellNodeId>(nodes.begin(), nodes.end()), [&](ComponentCells component) {
      const std::vector<CellNodeId> members = cells_of_component(component);
      iterative_members_.insert(members.begin(), members.end());
    });
    iterative_members_revision_ = revision;
    ++explicit_cycle_tarjan_runs_;
  }
  for (const CellNodeId cell : iterative_members_) {
    if (kept_cycle_cells_.count(cell) == 0U) {
      dirty_.mark(cell);
      explicit_pass_ran_cycles_ = true;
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
  CellWorklist walk(cell);
  for (std::size_t head = 0; head < walk.queue.size(); ++head) {
    for (const DepGraph::OutEdge& edge : graph_.dependencies(walk.queue[head])) {
      const CellNodeId precedent = edge.node;
      if (!walk.push(precedent)) {
        continue;
      }
      // Only a changed cell dirties its readers; a volatile or marked one does not.
      if (dirty_.contains(precedent) && !dirty_.seed_only(precedent)) {
        return true;
      }
    }
  }
  return false;
}

std::unordered_set<CellNodeId, CellNodeIdHash> RecalcEngine::stale_cells() const {
  assert(!detail::g_in_host_callback);
  std::lock_guard<std::mutex> guard(mutex_);
  return stale_cells_locked();
}

std::unordered_set<CellNodeId, CellNodeIdHash> RecalcEngine::changed_closure() const {
  assert(!detail::g_in_host_callback);
  std::lock_guard<std::mutex> guard(mutex_);
  return dependent_closure_locked(true, false);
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
  CellWorklist walk;
  const auto visit = [&](CellNodeId c) { walk.push(c); };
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
  follow_dependents_locked(walk);
  for (const CellNodeId c : walk.queue) {
    if (is_range_node(c)) {
      walk.seen.erase(c);
    }
  }
  return std::move(walk.seen);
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

void RecalcEngine::mark_dirty(CellNodeId cell) {
  assert(!detail::g_in_host_callback);
  std::lock_guard<std::mutex> guard(mutex_);
  count_dirty_mark_locked();
  mark_dirty_locked(cell);
}

void RecalcEngine::mark_dirty_locked(CellNodeId cell) {
  dirty_.mark(cell);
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
  clear_cycle_state_locked();
  sort_by_index(state, [](const CycleCellState& lhs, const CycleCellState& rhs) {
    return CellNodeIdOrder{}(lhs.cell, rhs.cell);
  });
  return state;
}

void RecalcEngine::install_cycle_state_locked(std::vector<CycleCellState> state) {
  clear_cycle_state_locked();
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

  CellWorklist downstream;
  std::vector<CycleCellState> state;
  for_each_cyclic_component(std::vector<CellNodeId>(nodes.begin(), nodes.end()), [&](ComponentCells component) {
    for (const CellNodeId member : cells_of_component(component)) {
      state.push_back({member, true, std::nullopt});
      downstream.push(member);
    }
  });
  const ReaderKind reader_kind = iterative_.runs_passes() ? ReaderKind::kMarked : ReaderKind::kBlocked;
  const std::size_t members = downstream.queue.size();
  follow_dependents_locked(downstream);
  for (std::size_t i = members; i < downstream.queue.size(); ++i) {
    if (marked.count(downstream.queue[i]) != 0U) {
      state.push_back({downstream.queue[i], false, reader_kind});
    }
  }
  install_cycle_state_locked(std::move(state));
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
  DepGraph::DependencyDelta dependency_delta = reconcile_spill_dependencies_locked(workbook);
  // A reader that saw a target before its final value (or itself) runs
  // again behind the edge it just taught the graph.
  const bool dynamic_retry = !dynamic.end_wave(nullptr).empty();
  const std::vector<DepGraph::Edge> grown = learn_grown_spills_locked(workbook);
  dependency_delta.added.insert(dependency_delta.added.end(), grown.begin(), grown.end());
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
  const KeepSpillReleases keep_releases(*this, dynamic, release_queue);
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
  seed_dirty_locked(nullptr, &stats.volatile_cells);

  // ---- Phase 3: Tarjan SCC over the dirty induced subgraph. ----
  // Tarjan emits SCCs in reverse-topological order (leaves first), so the
  // evaluation walk below sees a cell's dependencies before the cell
  // itself. Reverse-edge propagation above includes every member of a
  // reachable cycle, so excluding clean nodes preserves SCC boundaries.
  std::vector<CellNodeId> dirty_nodes = dirty_cells_in_order_locked(nullptr);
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
