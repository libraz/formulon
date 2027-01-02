//
// Viewport-scoped recalculation for `RecalcEngine`: `partial_recalc_locked`.

#include <algorithm>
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
#include "eval/recalc_engine.h"
#include "eval/recalc_reentry.h"
#include "eval/spill_release.h"
#include "parser/ast.h"
#include "sheet.h"
#include "utils/arena.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "utils/rect_iterator.h"
#include "utils/resource_budget.h"
#include "utils/status_macros.h"
#include "value.h"
#include "workbook.h"

namespace formulon::eval {
namespace {

const char* const kArenaExhaustedPartial = "evaluation arena exhausted during partial recalc";

// The spill-release queue, the progress snapshot and the wave ceilings are
// shared with the parallel scheduler; see `spill_release.h`.
using detail::queue_spill_release;
using detail::SpillReleaseQueue;
using detail::SpillWaveBudget;

}  // namespace

Expected<RecalcStats, Error> RecalcEngine::partial_recalc_locked(Workbook& workbook, const FunctionRegistry& registry,
                                                                 const SheetCellRange& viewport) {
  RecalcStats stats;
  SpillReleaseQueue release_queue{&workbook};
  const SpillReleaseCallback release_callback = &queue_spill_release;
  SpillWaveBudget wave_budget;
  DynamicReadPass dynamic(*this, workbook);
  const KeepSpillReleases keep_releases(*this, dynamic, release_queue);
  std::unordered_set<CellNodeId, CellNodeIdHash> observed;
  const SerialEvalPass pass{
      workbook, registry, dynamic, release_callback, &release_queue, stats, kArenaExhaustedPartial, *arena_, observed};
  progress_aborted_ = false;

  // ---- Phase 0: validate the viewport. ----
  // Empty viewport — collapsed row / column range, or unknown sheet —
  // is a no-op. The dirty set stays untouched so a subsequent full
  // recalc still picks up everything.
  const std::size_t sheet_count = workbook.sheet_count();
  if (viewport.sheet_id >= sheet_count) {
    return stats;
  }
  if (viewport.first_row > viewport.last_row || viewport.first_col > viewport.last_col) {
    return stats;
  }

  // Oversized viewport: the seed loop below visits every coordinate in the
  // rectangle, so a full-grid viewport would enumerate
  // `Sheet::kMaxRows * Sheet::kMaxCols` (~17e9) coordinates before any
  // dependency work starts. A viewport is a UI redraw region and never
  // approaches `kMaxRecalcViewportCells`; treat a larger rectangle like the
  // other invalid-viewport shapes above (no-op, dirty set preserved) so
  // callers fall back to a full `recalc()`.
  const utils::RectRange viewport_rect(viewport.first_row, viewport.first_col, viewport.last_row, viewport.last_col);
  ResourceBudget seed_budget(kMaxRecalcViewportCells, "recalc_viewport_cells");
  if (seed_budget.would_exceed(viewport_rect.size())) {
    return stats;
  }
  RETURN_IF_ERROR(check_room_for_viewport_locked(viewport));

  // As in the full pass, this label keeps the release-wave loop iterative;
  // locals in each wave's body leave scope before the backward jump.
partial_recalc_next_wave:
  // Keep the graph's spill-derived topology current before forming the
  // viewport closure. Both source additions and removals dirty their range
  // watcher; this is essential when a producer rewrite has just invalidated
  // its committed footprint.
  const DepGraph::DependencyDelta pre_dependency_delta = reconcile_spill_dependencies_locked(workbook);
  mark_edges_dirty_locked(pre_dependency_delta.added);
  mark_edges_dirty_locked(pre_dependency_delta.removed);

  // ---- Phase 1: enumerate the viewport's seed cells. ----
  // Walk the requested rectangle and pull every populated cell into the
  // seed set. Cells outside the sheet's stored extent are silently
  // dropped (the dep graph will not have entries for them anyway).
  // Phantoms of dynamic-array spills are intentionally NOT seeded
  // separately — the spill anchor is the formula cell, and resolving the
  // anchor forces the spill to refresh.
  CellWorklist closure;
  closure.queue.reserve(static_cast<std::size_t>(viewport_rect.size()));
  closure.seen.reserve(static_cast<std::size_t>(viewport_rect.size()));
  for (auto [row, col] : viewport_rect) {
    // We seed every coordinate inside the viewport regardless of
    // whether it currently holds a stored cell: a viewport coordinate
    // that is presently blank may still have inbound dep-graph
    // edges (e.g. a formula on it that has been cleared but whose
    // dependents have not been re-registered yet). The closure walk
    // below tolerates absent nodes.
    closure.push(CellNodeId{viewport.sheet_id, row, col});
  }

  // ---- Phase 2: compute the dependency closure backward from seeds. ----
  // The closure is "every cell whose value the viewport (transitively)
  // reads". We walk forward edges (`dependencies_of`) from each seed:
  // if A reads B, B's value contributes to A. The closure includes the
  // seed cells themselves so any dirty viewport cell still gets
  // evaluated.
  std::size_t bfs_head = 0;
  // Walks the precedents of every queued cell not yet walked; returns whether the closure grew.
  const auto expand_precedents = [&]() {
    bool grew = false;
    while (bfs_head < closure.queue.size()) {
      const CellNodeId current = closure.queue[bfs_head++];
      for (const DepGraph::OutEdge& edge : graph_.dependencies(current)) {
        if (closure.push(edge.node)) {
          grew = true;
        }
      }
    }
    return grew;
  };
  (void)expand_precedents();

  // Pull indexed potential spill producers into the closure: no derived edge exists before the first commit.
  bool expanded_potential_producers = true;
  std::unordered_set<std::uint32_t> processed_range_entries;
  processed_range_entries.reserve(range_dependencies_.distinct_range_count());
  Arena potential_arena;

  // The potential-producer index ignores the registry, so re-classify each candidate against it.
  const auto is_admissible_potential_producer = [&](CellNodeId producer, SpillPotential static_potential) {
    return SpillProducerIndex::admissible(workbook, registry, producer, static_potential, potential_arena);
  };

  // Classifying parses the formula, so each producer is classified once.
  std::unordered_set<CellNodeId, CellNodeIdHash> refused_producers;
  const auto enqueue_potential_producer = [&](CellNodeId producer, SpillPotential static_potential) {
    if (closure.seen.count(producer) != 0U || refused_producers.count(producer) != 0U) {
      return;
    }
    if (!is_admissible_potential_producer(producer, static_potential)) {
      refused_producers.insert(producer);
      return;
    }
    if (closure.push(producer)) {
      expanded_potential_producers = true;
    }
  };

  // A phantom spill coordinate has no edge to its uncommitted anchor; scan for producers above-left.
  std::size_t potential_coordinate_head = 0;
  while (expanded_potential_producers) {
    expanded_potential_producers = false;
    if (dynamic.seed_pending_candidates(registry, closure)) {
      expanded_potential_producers = true;
    }
    while (potential_coordinate_head < closure.queue.size()) {
      const CellNodeId current = closure.queue[potential_coordinate_head++];
      if (current.sheet_id >= sheet_count || !potential_spill_producers_.has_sheet(current.sheet_id)) {
        continue;
      }
      const Cell* current_cell = workbook.sheet(current.sheet_id).cell_at(current.row, current.col);
      if (blocks_spill(current_cell)) {
        continue;
      }
      const SpillTarget target(workbook.sheet(current.sheet_id), current.row, current.col);
      for (const auto& [producer, static_potential] : potential_spill_producers_.on_sheet(current.sheet_id)) {
        if (producer.sheet_id != current.sheet_id || !target.reachable_from(producer)) {
          continue;
        }
        enqueue_potential_producer(producer, static_potential);
      }
    }
    range_dependencies_.for_each_distinct_range(
        [&](std::uint32_t range_id, const CellRangeDependency& range, const std::vector<CellNodeId>& owners) {
          if (range.sheet_id >= sheet_count || !potential_spill_producers_.has_sheet(range.sheet_id)) {
            return;
          }
          if (processed_range_entries.count(range_id) != 0U) {
            return;
          }
          const bool watched_from_closure = std::any_of(
              owners.begin(), owners.end(), [&closure](CellNodeId owner) { return closure.seen.count(owner) != 0U; });
          if (!watched_from_closure) {
            return;
          }
          processed_range_entries.insert(range_id);
          for (const auto& [producer, static_potential] : potential_spill_producers_.on_sheet(range.sheet_id)) {
            // A spill extends only down and right, so an anchor past either last bound cannot reach the range.
            if (producer.row > range.row_last || producer.col > range.col_last) {
              continue;
            }
            enqueue_potential_producer(producer, static_potential);
          }
        });
    if (expand_precedents()) {
      expanded_potential_producers = true;
    }
  }

  // ---- Phase 3: BFS-propagate dirtiness inside the closure only. ----
  // Snapshot the changed cells inside the closure and BFS through reverse
  // edges, adding any newly-discovered dependents that themselves live
  // inside the closure (a dependent outside the closure is by definition
  // unreachable from the viewport, so we do not need to visit it).
  const auto for_each_dirty_in_closure = [&](auto&& visit) {
    dirty_.for_each([&](CellNodeId c) {
      if (closure.seen.count(c) != 0U) {
        visit(c);
      }
    });
  };
  std::vector<CellNodeId> propagation_queue;
  propagation_queue.reserve(dirty_.size());
  for_each_dirty_in_closure([&](CellNodeId c) {
    if (!dirty_.seed_only(c)) {
      propagation_queue.push_back(c);
    }
  });
  std::size_t prop_head = 0;
  while (prop_head < propagation_queue.size()) {
    const CellNodeId current = propagation_queue[prop_head++];
    for (CellNodeId dependent : graph_.dependents(current)) {
      if (closure.seen.count(dependent) == 0U) {
        continue;
      }
      if (dirty_.mark(dependent)) {
        propagation_queue.push_back(dependent);
      }
    }
  }
  // Volatile cells and formulas on the volatile chain inside the closure
  // evaluate as in a full pass, without dirtying their readers. Those
  // OUTSIDE the closure wait for the next full pass.
  volatile_reads_.for_each([&](CellNodeId cell) {
    if (closure.seen.count(cell) != 0U) {
      dirty_.mark_seed(cell);
    }
  });
  mark_seed_ranges_locked(&closure.seen);
  volatiles_.for_each([&](CellNodeId cell) {
    if (closure.seen.count(cell) != 0U) {
      ++stats.volatile_cells;
    }
  });

  // ---- Phase 4: Tarjan SCC + selective evaluation. ----
  // Restrict Tarjan to the dirty cells in the viewport closure. Cells
  // outside it are never visited and retain their dirty flag for a later
  // full / overlapping partial recalc.
  std::vector<CellNodeId> dirty_closure;
  dirty_closure.reserve(propagation_queue.size());
  for_each_dirty_in_closure([&](CellNodeId c) { dirty_closure.push_back(c); });
  sort_cell_ids(dirty_closure);
  ComponentList sccs = condense_dirty_locked(dynamic, workbook, dirty_closure, &observed);
  stats.observed_cells += observed.size();
  RETURN_IF_ERROR(evaluate_dirty_components_locked(pass, sccs, dirty_closure, &closure.seen, kArenaExhaustedPartial));

  // Reconcile globally after this partial wave. A newly discovered
  // watcher-to-producer edge is retried here only when that watcher belongs
  // to this viewport closure; a remote watcher remains dirty for a later
  // full or overlapping partial pass.
  DepGraph::DependencyDelta dependency_delta = reconcile_spill_dependencies_locked(workbook);
  bool dependency_retry_in_closure = false;
  const auto wake_watchers = [&](const std::vector<DepGraph::Edge>& edges) {
    for (const DepGraph::Edge& edge : edges) {
      dirty_.mark(edge.first);
      if (closure.seen.count(edge.first) != 0U) {
        dependency_retry_in_closure = true;
      }
    }
  };
  wake_watchers(dependency_delta.added);
  // Judged before the closure is unmarked, so a target this viewport left
  // dirty still reads as unevaluated.
  const std::vector<CellNodeId>& stale_readers = dynamic.end_wave(&closure.seen, &registry);
  for (const CellNodeId reader : stale_readers) {
    if (closure.seen.count(reader) != 0U) {
      dependency_retry_in_closure = true;
    }
  }
  const std::vector<DepGraph::Edge> grown = learn_grown_spills_locked(workbook);
  wake_watchers(grown);
  dependency_delta.added.insert(dependency_delta.added.end(), grown.begin(), grown.end());

  // ---- Phase 5: clear only the closure's dirty entries. ----
  // Cells outside the closure must remain dirty so a subsequent
  // `recalc()` (or an overlapping `partial_recalc`) revisits them.
  // Snapshot the in-closure dirty entries first to avoid mutating the
  // underlying container during iteration.
  std::vector<CellNodeId> to_unmark;
  to_unmark.reserve(closure.seen.size());
  for_each_dirty_in_closure([&](CellNodeId c) { to_unmark.push_back(c); });
  std::vector<CellNodeId> changed;
  changed.reserve(to_unmark.size());
  for (CellNodeId c : to_unmark) {
    if (!dirty_.seed_only(c)) {
      changed.push_back(c);
    }
  }
  // Hand dirtiness on to dependents outside the closure so a later pass still reaches them.
  const auto mark_outside_closure = [&](CellNodeId dependent) {
    if (closure.seen.count(dependent) == 0U) {
      dirty_.mark(dependent);
    }
  };
  for (CellNodeId c : changed) {
    for (CellNodeId dependent : graph_.dependents(c)) {
      mark_outside_closure(dependent);
    }
    range_dependencies_.for_each_owner_covering(c, mark_outside_closure);
  }
  // A footprint edge the wave removed no longer leads from the shrunk spill to its reader.
  for (const DepGraph::Edge& edge : dependency_delta.removed) {
    mark_outside_closure(edge.first);
  }
  for (CellNodeId c : to_unmark) {
    dirty_.unmark(c);
  }
  for (const DepGraph::Edge& edge : dependency_delta.added) {
    if (closure.seen.count(edge.first) != 0U) {
      dirty_.mark(edge.first);
    }
  }
  dynamic.mark_stale_dirty();

  // A committed spill can release a pending producer while this viewport is
  // being evaluated. Preserve releases outside the closure for a later full
  // or overlapping partial pass; releases inside the closure get a true
  // dependency-ordered next wave before this partial call returns.
  const std::vector<CellNodeId> released = dynamic.take_spill_retries(release_queue);
  if (!released.empty() || dependency_retry_in_closure) {
    mark_spill_release_wave_locked(released);
    bool release_in_closure = false;
    for (const CellNodeId anchor : released) {
      if (closure.seen.count(anchor) != 0U) {
        release_in_closure = true;
        break;
      }
    }
    if (release_in_closure || dependency_retry_in_closure) {
      if (!released.empty()) {
        wave_budget.count_release_wave();
        wave_budget.observe_release(workbook, released);
      }
      if (dependency_retry_in_closure) {
        wave_budget.count_dependency_wave();
      }
      if (wave_budget.exceeded(!released.empty())) {
        return make_error(FormulonErrorCode::kGraphScheduleFailed, detail::kWavesNoProgressMessage,
                          "partial spill recovery or dynamic-reference retries exceeded the bounded wave budget");
      }
      goto partial_recalc_next_wave;
    }
  }
  return stats;
}

}  // namespace formulon::eval
