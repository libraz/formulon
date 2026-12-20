//
// Implementation of the parallel SCC-layered recalc scheduler. See
// `scheduler.h` for the public contract; this TU owns the layering
// algorithm, the worker-pool dispatch, and the workbook-level write
// mutex.

#include "eval/scheduler.h"

#include <algorithm>
#include <atomic>
#include <cassert>
#include <cstddef>
#include <cstdint>
#include <functional>
#include <memory>
#include <mutex>
#include <optional>
#include <string>
#include <thread>
#include <unordered_map>
#include <unordered_set>
#include <utility>
#include <vector>

#include "cell.h"
#include "eval/cell_evaluator.h"
#include "eval/dep_graph.h"
#include "eval/dirty_set.h"
#include "eval/dynamic_read_log.h"
#include "eval/eval_state.h"
#include "eval/function_registry.h"
#include "eval/iterative_solver.h"
#include "eval/layer_worker_pool.h"
#include "eval/recalc_engine.h"
#include "eval/recalc_reentry.h"
#include "eval/spill_release.h"
#include "eval/volatile_tracker.h"
#include "sheet.h"
#include "utils/arena.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "utils/index_sort.h"
#include "utils/resource_budget.h"
#include "utils/status_macros.h"
#include "value.h"
#include "workbook.h"

namespace formulon::eval {
namespace {

const char* const kArenaExhaustedParallel = "evaluation arena exhausted during parallel recalc";

// Per-thread re-entrancy flag and guard live in `recalc_reentry.h` so the
// serial `RecalcEngine::recalc` and the parallel scheduler share the same
// flags. A nested invocation on the same thread (a host function or a
// progress callback that calls back into the engine) trips a flag and
// surfaces `kGraphRecalcReentrant` instead of deadlocking on the engine
// mutex. The scheduler intentionally does NOT extend the check across
// worker threads: separate threads are still expected to obey the
// documented "no two concurrent recalc on the same workbook" contract;
// this guard exists to fail fast on a recursive same-thread call rather
// than to police cross-thread misuse.
using detail::in_engine_reentry_scope;
using detail::LayerWork;
using detail::LayerWorkerPool;
using detail::process_scc;
using detail::ReadObservation;
using detail::RecalcReentryGuard;
using detail::SccOutcome;
using detail::ThreadArenas;

// The spill-release queue, the progress snapshot and the wave ceilings are
// shared with the serial `RecalcEngine::recalc`; see `spill_release.h`.
using detail::queue_spill_release;
using detail::SpillReleaseQueue;
using detail::SpillWaveBudget;

// Maps each cell in the dirty SCC list to its 0-based super-node id. SCC
// indices are assigned in iteration order of `sccs_dirty`.
struct SccIndex {
  ComponentList components;  // dense list of dirty SCCs
  std::unordered_map<CellNodeId, std::size_t, CellNodeIdHash> cell_to_scc;
};

// Builds the inter-SCC condensed graph adjacency restricted to the dirty
// component set. `successors[i]` holds the SCCs that read a member of SCC
// `i`; `in_degree` counts the dirty dependencies that must finish first.
// Self-loops (a cell inside SCC `i` reading another member of the same SCC)
// are NOT recorded — those are interior to the cycle and handled by the
// iterative solver.
struct CondensedGraph {
  std::vector<std::vector<std::size_t>> successors;
  std::vector<std::size_t> in_degree;
};

CondensedGraph build_condensed_graph(const SccIndex& idx, const DepGraph& graph) {
  CondensedGraph out;
  const std::size_t n = idx.components.size();
  out.successors.resize(n);
  out.in_degree.assign(n, 0U);

  // Per-SCC dedup buffer; reused across iterations.
  std::unordered_set<std::size_t> seen_preds;

  for (std::size_t i = 0; i < n; ++i) {
    seen_preds.clear();
    for (CellNodeId member : idx.components[i]) {
      for (const DepGraph::OutEdge& edge : graph.dependencies(member)) {
        const CellNodeId dep = edge.node;
        auto it = idx.cell_to_scc.find(dep);
        if (it == idx.cell_to_scc.end()) {
          continue;  // Dependency outside the dirty set: irrelevant for layering.
        }
        const std::size_t j = it->second;
        if (j == i) {
          continue;  // Internal SCC edge — solver concern, not scheduler concern.
        }
        if (seen_preds.insert(j).second) {
          out.successors[j].push_back(i);
          ++out.in_degree[i];
        }
      }
    }
  }

  return out;
}

bool footprints_overlap(const SpillFootprint& a, const SpillFootprint& b) noexcept {
  return static_cast<std::uint64_t>(a.anchor_row) < static_cast<std::uint64_t>(b.anchor_row) + b.rows &&
         static_cast<std::uint64_t>(b.anchor_row) < static_cast<std::uint64_t>(a.anchor_row) + a.rows &&
         static_cast<std::uint64_t>(a.anchor_col) < static_cast<std::uint64_t>(b.anchor_col) + b.cols &&
         static_cast<std::uint64_t>(b.anchor_col) < static_cast<std::uint64_t>(a.anchor_col) + a.cols;
}

// One potential spill producer of a pooled layer: its component id and anchor.
struct LayerProducer {
  std::size_t scc_id;
  CellNodeId anchor;
};

// The producers of `layer` on one sheet that have to run again, in ascending
// component id, because the pool committed them in an order the serial walk
// would not have: a producer ended blocked by the region of a later one. The
// serial walk takes a layer in ascending id, so the earlier anchor wins.
// Empty when every blocked producer lost to an earlier one or to a cell.
std::vector<LayerProducer> misordered_spill_producers(const Workbook& wb, const std::vector<LayerProducer>& on_sheet) {
  if (on_sheet.size() < 2U) {
    return {};
  }
  const Sheet& sheet = wb.sheet(on_sheet.front().anchor.sheet_id);
  const std::vector<BlockedSpillFootprint> blocked = sheet.blocked_spill_footprints();
  if (blocked.empty()) {
    return {};
  }
  const std::vector<SpillFootprint> committed = sheet.committed_spill_footprints();
  // Blocked and committed snapshots carry different record types over the same rectangle fields.
  const auto footprint_at = [](const auto& footprints, CellNodeId anchor) {
    decltype(footprints.data()) found = nullptr;
    for (const auto& footprint : footprints) {
      if (footprint.anchor_row == anchor.row && footprint.anchor_col == anchor.col) {
        found = &footprint;
        break;
      }
    }
    return found;
  };
  for (const LayerProducer& loser : on_sheet) {
    const BlockedSpillFootprint* refused = footprint_at(blocked, loser.anchor);
    if (refused == nullptr) {
      continue;
    }
    const SpillFootprint refused_rect{refused->anchor_row, refused->anchor_col, refused->rows, refused->cols};
    for (const LayerProducer& winner : on_sheet) {
      if (winner.scc_id <= loser.scc_id) {
        continue;
      }
      const SpillFootprint* region = footprint_at(committed, winner.anchor);
      if (region != nullptr && footprints_overlap(refused_rect, *region)) {
        return on_sheet;
      }
    }
  }
  return {};
}

// Computes layers via Kahn's algorithm. `layers[k]` holds the SCC indices
// whose dependencies all live in layers `< k`. Because the input graph is
// the dirty-SCC condensation (which is a DAG by construction), this
// always succeeds: every node ends up in some layer.
std::vector<std::vector<std::size_t>> kahn_layers(const CondensedGraph& cg) {
  std::vector<std::vector<std::size_t>> layers;
  std::vector<std::size_t> in_deg = cg.in_degree;
  std::vector<std::size_t> frontier;
  frontier.reserve(in_deg.size());
  for (std::size_t i = 0; i < in_deg.size(); ++i) {
    if (in_deg[i] == 0U) {
      frontier.push_back(i);
    }
  }

  std::vector<std::size_t> next_frontier;
  while (!frontier.empty()) {
    // Ascending ids are the order the serial engine walks one layer in.
    sort_by_index(frontier, std::less<std::size_t>{});
    layers.push_back(frontier);
    next_frontier.clear();
    for (std::size_t i : frontier) {
      for (std::size_t j : cg.successors[i]) {
        if (in_deg[j] > 0U) {
          --in_deg[j];
          if (in_deg[j] == 0U) {
            next_frontier.push_back(j);
          }
        }
      }
    }
    frontier.swap(next_frontier);
  }

  return layers;
}

ThreadArenas make_thread_arenas(std::size_t count, std::size_t max_arena_bytes) {
  ThreadArenas arenas;
  arenas.reserve(count);
  for (std::size_t i = 0; i < count; ++i) {
    arenas.emplace_back(std::make_unique<Arena>(kDefaultArenaChunkBytes, max_arena_bytes));
  }
  return arenas;
}

enum class CellEvalStatus { kSkipped, kArenaExhausted, kCommitted };

// Stages, evaluates and commits one formula cell. The commit takes
// `commit_mutex` when given; a pure-input cell is `kSkipped` and nothing is written.
CellEvalStatus evaluate_formula_cell(Workbook& wb, Sheet& sheet, CellNodeId cell, const FunctionRegistry& registry,
                                     Arena& arena, SpillReleaseCallback release_callback, void* release_user_data,
                                     const ReadObservation& obs, std::mutex* commit_mutex,
                                     std::optional<bool>* reader_hit, std::optional<bool>* volatile_hit) {
  // `staged` must outlive the commit below: a formula whose result is a
  // string literal returns a view into its own source text, and
  // `set_cell_cached_value` is what deep-copies those bytes into the cell.
  Cell staged;
  const parser::AstNode* tree = nullptr;
  if (!stage_formula_cell(sheet, cell.row, cell.col, staged, &tree)) {
    return CellEvalStatus::kSkipped;
  }
  arena.reset();
  EvaluateCellOptions opts;
  opts.spill_release_callback = release_callback;
  opts.spill_release_user_data = release_user_data;
  opts.cycle_hits = obs.cycle_hits;
  opts.volatile_hits = obs.volatile_hits;
  opts.tree = tree;
  obs.observe(cell, opts, &sheet);
  const CellResult result = evaluate_cell_for_recalc(wb, sheet, staged, cell.row, cell.col, registry, arena, opts);
  if (obs.log != nullptr) {
    obs.log->end();
  }
  if (arena.exhausted()) {
    return CellEvalStatus::kArenaExhausted;
  }
  if (commit_mutex != nullptr) {
    const std::lock_guard<std::mutex> guard(*commit_mutex);
    commit_cell_result(sheet, cell.row, cell.col, result);
  } else {
    commit_cell_result(sheet, cell.row, cell.col, result);
  }
  publish_host_touches(wb, cell, result.host_touches);
  if (reader_hit != nullptr && obs.cycle_hits != nullptr) {
    *reader_hit = result.cycle_hit;
  }
  if (obs.volatile_hits != nullptr) {
    *volatile_hit = result.volatile_hit;
  }
  obs.note_commit(cell);
  return CellEvalStatus::kCommitted;
}

}  // namespace

namespace detail {

SccOutcome process_scc(ComponentCells component, Workbook& wb, const DepGraph& graph, const FunctionRegistry& registry,
                       const IterativeOptions& iter_opts, Arena& arena, IterativeProgressCb progress_cb,
                       void* progress_user_data, std::mutex& write_mutex, SpillReleaseCallback release_callback,
                       void* release_user_data, const ReadObservation& obs) {
  SccOutcome out;
  const std::size_t sheet_count = wb.sheet_count();

  if (is_cyclic_component(component, graph)) {
    assert(iter_opts.runs_passes());
    CyclicComponentEvaluator evaluator(wb, registry, arena, release_callback, release_user_data, obs.log, obs.ordinal,
                                       &write_mutex);
    const std::vector<CellNodeId> cells = cells_of_component(component);
    if (obs.log != nullptr) {
      // A reader already evaluated as a singleton starts from the value it showed before.
      {
        std::lock_guard<std::mutex> guard(write_mutex);
        obs.log->restore_prior_values(wb, cells);
      }
      obs.log->restore_prior_touches(wb, cells);
    }
    CyclicComponentEvaluator::SolveOutcome outcome = evaluator.solve(cells, iter_opts, progress_cb, progress_user_data);
    out.progress_aborted = outcome.iteration.aborted;
    if (evaluator.arena_exhausted()) {
      out.arena_exhausted = true;
      return out;
    }
    out.cycle_members = std::move(outcome.members);
    out.cycle_reads = std::move(outcome.trace);
    if (outcome.iteration.converged) {
      ++out.cycle_recoveries;
      out.cells_evaluated += cells.size();
    }
    return out;
  }

  // Plain singleton.
  const CellNodeId only = component.front();
  if (only.sheet_id >= sheet_count) {
    return out;
  }
  Sheet& sheet = wb.sheet(only.sheet_id);
  const CellEvalStatus status =
      evaluate_formula_cell(wb, sheet, only, registry, arena, release_callback, release_user_data, obs, &write_mutex,
                            &out.singleton_reader_hit, &out.singleton_volatile_hit);
  if (status == CellEvalStatus::kArenaExhausted) {
    out.arena_exhausted = true;
  } else if (status == CellEvalStatus::kCommitted) {
    ++out.cells_evaluated;
  }
  return out;
}

}  // namespace detail

namespace {

std::uint32_t resolve_thread_count(std::uint32_t requested) {
  if (requested == 0U) {
    const unsigned hw = std::thread::hardware_concurrency();
    if (hw == 0U) {
      return 2U;  // Fallback when the runtime cannot probe the CPU.
    }
    // Auto mode picks at most the ceiling; a caller request past it is refused earlier.
    return hw > kMaxSchedulerThreads ? kMaxSchedulerThreads : static_cast<std::uint32_t>(hw);
  }
  // A request past `kMaxSchedulerThreads` was refused before this point.
  return requested;
}

}  // namespace

// ---------------------------------------------------------------------------
// recalc_parallel_impl — friend of RecalcEngine, declared in recalc_engine.h.
// ---------------------------------------------------------------------------
Expected<void, Error> recalc_parallel_impl(Workbook& wb, const FunctionRegistry& registry, const SchedulerConfig& cfg,
                                           SchedulerStats* stats, RecalcEngine& engine, CyclePass pass) {
  // Keep the public scheduler contract bounded as well as the C ABI wrapper:
  // values above the eight-worker ceiling are refused, not silently rounded
  // down. The output is already reset before any validation or re-entry
  // check, so every failure path leaves a caller-provided stats object clean.
  if (stats != nullptr) {
    *stats = SchedulerStats{};
  }
  if (cfg.num_threads > kMaxSchedulerThreads) {
    return make_error(FormulonErrorCode::kSecurityResourceLimit,
                      "Parallel recalc thread count exceeds the scheduler limit",
                      limit_context("threads", cfg.num_threads, kMaxSchedulerThreads));
  }

  // Re-entrancy check. If this thread is already inside a recalc or a host
  // function callback, surface `kGraphRecalcReentrant` instead of corrupting
  // the dirty / dep-graph bookkeeping or deadlocking on the engine mutex.
  if (in_engine_reentry_scope()) {
    return make_error(FormulonErrorCode::kGraphRecalcReentrant,
                      "Parallel recalc called from inside a recalc or a host function callback",
                      "the scheduler does not support nested recalc; the inner call is rejected");
  }
  RecalcReentryGuard guard;

  // Acquire the engine mutex for the entire pass. Workers spawned below
  // operate on `Sheet` storage (guarded by `write_mutex` for the cell
  // store) and read-only views of the engine's internal state, so a
  // single critical section over the whole recalc keeps the dep graph /
  // dirty set / volatile tracker consistent against any concurrent
  // `register_formula` / `mark_dirty` issued by another thread. Same-
  // thread re-entry is already short-circuited by the re-entry check above,
  // so a non-recursive `std::mutex` is sufficient — UDFs invoked during
  // evaluation must not call back into mutating `RecalcEngine` APIs.
  assert(!detail::g_in_host_callback);
  std::lock_guard<std::mutex> engine_guard(engine.mutex_);
  const RecalcEngine::HostFailureLog::Scope host_failures(engine.host_failures_);
  engine.progress_aborted_ = false;

  SpillReleaseQueue release_queue{&wb};
  const SpillReleaseCallback release_callback = &queue_spill_release;
  std::uint64_t cells_evaluated = 0;
  std::uint64_t sccs_processed = 0;
  std::uint64_t scc_nodes_considered = 0;
  std::uint64_t parallel_steps = 0;
  std::uint64_t serial_fallback_steps = 0;
  std::uint64_t cycle_recoveries = 0;
  SpillWaveBudget wave_budget;
  const std::uint32_t configured_worker_count = resolve_thread_count(cfg.num_threads);
  // Keep one pool for the complete pass. A spill/dependency retry is another
  // wave of the same recalc, not a new recalc invocation; workers therefore
  // remain parked at the layer barrier until the final wave is complete.
  std::unique_ptr<LayerWorkerPool> worker_pool;
  ThreadArenas arenas = make_thread_arenas(1U, cfg.max_arena_bytes);
  std::mutex write_mutex;
  // OFFSET / INDIRECT reads observed on the calling thread, as in the serial
  // pass. Ordinals are `layer << 32 | position`: a layer's pooled
  // components share position 0 because every one of them has committed
  // before the calling thread evaluates the layer's observed readers.
  RecalcEngine::DynamicReadPass dynamic(engine, wb);
  const RecalcEngine* const volatile_hits = engine.volatile_hits_observer_locked();
  const auto observation = [&](std::size_t layer, std::size_t position) {
    return ReadObservation{&dynamic.log(), (static_cast<std::uint64_t>(layer) << 32U) | position, nullptr,
                           volatile_hits};
  };
  const auto finish_wave = [&]() {
    return engine.finish_wave_locked(
        wb, dynamic, wave_budget, release_queue,
        "parallel spill recovery or dynamic-reference retries exceeded the bounded wave budget");
  };
  bool caller_cycle_mode = false;

  if (pass == CyclePass::kRun) {
    engine.begin_explicit_cycle_pass_locked();
  }

  for (;;) {
    // Reconcile committed spill geometry before closure/SCC scheduling. A
    // producer rewrite may have removed a previously valid phantom edge;
    // dirtying its watcher before Tarjan avoids a stale cycle. Added and
    // removed source ownership both wake the watcher at this boundary.
    const DepGraph::DependencyDelta pre_dependency_delta = engine.reconcile_spill_dependencies_locked(wb);
    engine.mark_edges_dirty_locked(pre_dependency_delta.added);
    engine.mark_edges_dirty_locked(pre_dependency_delta.removed);

    // Phase 1 + 2: seed the dirty set with volatile cells, BFS-propagate
    // dirtiness through reverse edges. Mirrors `RecalcEngine::recalc`.
    engine.seed_dirty_locked(nullptr);

    // Phase 3: Tarjan SCC over the dirty induced subgraph, exactly the node
    // set the serial engine passes to `tarjan_scc_subset`. Running it over
    // the whole registered graph instead would make every wave of the retry
    // loop below cost the workbook rather than the edit.
    std::vector<CellNodeId> dirty_nodes = engine.dirty_cells_in_order_locked();
    std::unordered_set<CellNodeId, CellNodeIdHash> observed;
    ComponentList dirty_sccs = engine.condense_dirty_locked(dynamic, wb, dirty_nodes, &observed);
    scc_nodes_considered += dirty_nodes.size();
    caller_cycle_mode = caller_cycle_mode || engine.cycle_state_needs_caller_locked(dirty_sccs);
    if (caller_cycle_mode) {
      RecalcStats wave_stats;
      const RecalcEngine::SerialEvalPass eval_pass{
          wb,          registry, dynamic, release_callback, &release_queue, wave_stats, kArenaExhaustedParallel,
          *arenas[0U], observed};
      RETURN_IF_ERROR(engine.evaluate_dirty_components_locked(eval_pass, dirty_sccs, dirty_nodes, nullptr,
                                                              kArenaExhaustedParallel));
      cells_evaluated += wave_stats.cells_evaluated;
      sccs_processed += dirty_sccs.size();
      ++serial_fallback_steps;
      ASSIGN_OR_RETURN(const bool another_wave, finish_wave());
      if (another_wave) {
        continue;
      }
      break;
    }

    // Assign condensed-graph indices. Every emitted component is dirty by
    // construction, so no filtering pass is needed.
    SccIndex idx;
    idx.components = std::move(dirty_sccs);
    idx.cell_to_scc.reserve(dirty_nodes.size());
    for (std::size_t scc_id = 0U; scc_id < idx.components.size(); ++scc_id) {
      for (CellNodeId c : idx.components[scc_id]) {
        idx.cell_to_scc.emplace(c, scc_id);
      }
    }

    const CondensedGraph cg = build_condensed_graph(idx, engine.graph_);
    const std::vector<std::vector<std::size_t>> layers = kahn_layers(cg);

    const IterativeOptions iter_opts = engine.iterative_options();
    const IterativeProgressCb progress_cb = engine.progress_cb_;
    void* const progress_user_data = engine.progress_user_data_;
    const auto merge_cycle_state = [&](ComponentCells component, const SccOutcome& outcome) {
      if (is_cyclic_component(component, engine.graph_)) {
        auto members = outcome.cycle_members;
        engine.add_dynamic_cycle_members_locked(component, members);
        engine.note_component_cycle_state_locked(
            component, members, outcome.cycle_reads.readers(engine, wb, cells_of_component(component), members));
      } else {
        engine.note_component_cycle_state_locked(component, {}, {});
        if (outcome.singleton_reader_hit.value_or(false)) {
          engine.cycle_readers_.insert_or_assign(component.front(), ReaderKind::kMarked);
        }
        if (outcome.singleton_volatile_hit.has_value()) {
          engine.note_volatile_read_locked(component.front(), *outcome.singleton_volatile_hit);
        }
      }
    };

    std::vector<std::vector<LayerProducer>> producers_by_sheet(wb.sheet_count());
    for (std::size_t layer_index = 0U; layer_index < layers.size(); ++layer_index) {
      const std::vector<std::size_t>& layer = layers[layer_index];
      sccs_processed += layer.size();

      // A progress callback is user code and must stay on the caller. It is
      // enough for one cyclic SCC to occur in the layer to force the whole
      // barrier through the caller, preserving serial callback affinity and
      // avoiding callback races between otherwise independent SCCs.
      bool callback_cycle = false;
      if (progress_cb != nullptr) {
        for (const std::size_t scc_id : layer) {
          if (is_cyclic_component(idx.components[scc_id], engine.graph_)) {
            callback_cycle = true;
            break;
          }
        }
      }

      // Split the layer into the super-nodes the pool may drain concurrently
      // and the ones that have to run with every worker parked.
      //
      // "Same layer => no shared dependency edge => safe to run together" is
      // a statement about the edges the graph records, and a dynamic
      // reference is precisely the case where those edges do not describe
      // the reads. `INDIRECT` / `OFFSET` compute their target at evaluation
      // time, so `dep_extractor` registers nothing for it and nothing stops
      // that target from sitting in the same layer as its reader — where a
      // peer worker would be committing it as it is read. Super-nodes
      // holding such a cell therefore run on the calling thread once the
      // layer's edge-scheduled work has drained, against a quiescent cell
      // store.
      //
      // Value volatility (`RAND` / `NOW` / `TODAY` / ...) is a different
      // property: the result changes every pass, but every cell read is
      // still described by an edge. Observed cycle readers outside a cyclic
      // component run on the caller so they can consult the confirmed state.
      std::vector<std::size_t> pooled;
      std::vector<std::size_t> isolated;
      pooled.reserve(layer.size());
      for (const std::size_t scc_id : layer) {
        const auto& component = idx.components[scc_id];
        const bool cyclic = is_cyclic_component(component, engine.graph_);
        bool run_on_caller = false;
        for (const CellNodeId member : component) {
          // A host function that is not thread-safe runs on the calling thread only.
          if (dynamic.log().observes(member) || engine.host_thread_affine_cells_.count(member) != 0U ||
              (!cyclic && observed.count(member) != 0U)) {
            run_on_caller = true;
            break;
          }
        }
        (run_on_caller ? isolated : pooled).push_back(scc_id);
      }

      // Runs `sccs` in order on the calling thread; false once the arena is exhausted.
      const auto run_on_caller = [&](const std::vector<std::size_t>& sccs) {
        Arena& arena = *arenas[0U];
        for (std::size_t position = 0U; position < sccs.size(); ++position) {
          const auto& component = idx.components[sccs[position]];
          engine.note_component_cycle_state_locked(component, {}, {});
          ReadObservation obs = observation(layer_index, position + 1U);
          if (observed.count(component.front()) != 0U) {
            obs.cycle_hits = &engine;
          }
          const SccOutcome o = process_scc(component, wb, engine.graph_, registry, iter_opts, arena,
                                           effective_iterative_progress(progress_cb, engine.progress_aborted_),
                                           progress_user_data, write_mutex, release_callback, &release_queue, obs);
          if (o.arena_exhausted) {
            return false;
          }
          engine.progress_aborted_ = engine.progress_aborted_ || o.progress_aborted;
          merge_cycle_state(component, o);
          cells_evaluated += o.cells_evaluated;
          cycle_recoveries += o.cycle_recoveries;
        }
        return true;
      };

      bool run_serial = pooled.size() <= 1U || configured_worker_count <= 1U || callback_cycle;
      if (!run_serial && worker_pool == nullptr) {
        // The pool is lazy so a no-op / serial-only recalc starts no OS
        // workers merely because the caller selected a parallel cap. Once
        // created, this object is retained across all subsequent waves.
        worker_pool = std::make_unique<LayerWorkerPool>(configured_worker_count);
        arenas = make_thread_arenas(std::max<std::uint32_t>(worker_pool->size(), 1U), cfg.max_arena_bytes);
      }
      if (!run_serial && worker_pool->size() <= 1U) {
        // A launch refusal is a successful degradation, not a scheduler
        // failure. A single surviving worker cannot make a layer parallel,
        // so keep the caller-only path. Keep the pool (even when empty) so a
        // later spill wave does not retry the OS launch and accidentally
        // create a second pool in this pass.
        run_serial = true;
      }

      if (run_serial) {
        // Tiny layer or single-worker mode: process serially on this thread.
        ++serial_fallback_steps;
        if (!run_on_caller(layer)) {
          return make_error(FormulonErrorCode::kOutOfMemory, kArenaExhaustedParallel);
        }
        continue;
      }

      // Parallel layer: the workers are already alive and return to the
      // barrier for the next layer after draining this queue.
      std::vector<SccOutcome> outcomes;
      LayerWork work;
      work.tasks = &pooled;
      work.components = &idx.components;
      work.wb = &wb;
      work.graph = &engine.graph_;
      work.registry = &registry;
      work.iter_opts = &iter_opts;
      // Read on the caller before the workers start; they never touch the flag.
      work.progress_cb = effective_iterative_progress(progress_cb, engine.progress_aborted_);
      work.progress_user_data = progress_user_data;
      work.arenas = &arenas;
      work.write_mutex = &write_mutex;
      work.release_callback = release_callback;
      work.release_user_data = &release_queue;
      work.outcomes = &outcomes;
      work.worker_used = worker_pool->used_flags();
      work.volatile_hits = volatile_hits;
      worker_pool->run(work);

      for (std::size_t i = 0U; i < outcomes.size(); ++i) {
        const SccOutcome& o = outcomes[i];
        if (o.arena_exhausted) {
          return make_error(FormulonErrorCode::kOutOfMemory, kArenaExhaustedParallel);
        }
        engine.progress_aborted_ = engine.progress_aborted_ || o.progress_aborted;
        merge_cycle_state(idx.components[pooled[i]], o);
        cells_evaluated += o.cells_evaluated;
        cycle_recoveries += o.cycle_recoveries;
      }
      for (const std::size_t scc_id : pooled) {
        for (const CellNodeId member : idx.components[scc_id]) {
          observation(layer_index, 0U).note_commit(member);
        }
      }
      ++parallel_steps;

      // `run()` returned, so every worker is back at the barrier and the
      // cell store is quiescent. This is where the layer's
      // dynamic-reference super-nodes run.
      if (!isolated.empty()) {
        ++serial_fallback_steps;
        if (!run_on_caller(isolated)) {
          return make_error(FormulonErrorCode::kOutOfMemory, kArenaExhaustedParallel);
        }
      }

      // Overlapping producers with no edge between them race for the cells
      // they share. Where the race went against the serial walk's ascending
      // order, release the sheet's producers of this layer and run them again
      // in that order on the caller, so the winner never depends on timing.
      for (std::vector<LayerProducer>& producers : producers_by_sheet) {
        producers.clear();
      }
      for (const std::size_t scc_id : layer) {
        for (const CellNodeId member : idx.components[scc_id]) {
          if (member.sheet_id < wb.sheet_count() && engine.potential_spill_producers_.find(member) != nullptr) {
            producers_by_sheet[member.sheet_id].push_back(LayerProducer{scc_id, member});
          }
        }
      }
      for (std::size_t sheet_id = 0U; sheet_id < producers_by_sheet.size(); ++sheet_id) {
        const std::vector<LayerProducer> rerun = misordered_spill_producers(wb, producers_by_sheet[sheet_id]);
        if (rerun.empty()) {
          continue;
        }
        Sheet& sheet = wb.sheet(sheet_id);
        std::vector<std::size_t> rerun_sccs;
        for (const LayerProducer& producer : rerun) {
          if (const auto region = sheet.committed_spill_footprint_covering(producer.anchor.row, producer.anchor.col);
              region.has_value() && region->anchor_row == producer.anchor.row &&
              region->anchor_col == producer.anchor.col) {
            release_callback(&release_queue, sheet, region->anchor_row, region->anchor_col, region->rows, region->cols);
            sheet.clear_spill(producer.anchor.row, producer.anchor.col);
          }
          if (rerun_sccs.empty() || rerun_sccs.back() != producer.scc_id) {
            rerun_sccs.push_back(producer.scc_id);
          }
        }
        ++serial_fallback_steps;
        if (!run_on_caller(rerun_sccs)) {
          return make_error(FormulonErrorCode::kOutOfMemory, kArenaExhaustedParallel);
        }
      }
    }

    // Phase 4b: standalone-dirty cells (no graph edges, e.g. `=NOW()`).
    // These are not in any SCC; sweep them serially. The fast `cell_to_scc`
    // map already covers every cell that landed in a dirty SCC.
    std::vector<CellNodeId> standalone_dirty;
    engine.dirty_.for_each([&](CellNodeId c) {
      if (idx.cell_to_scc.find(c) == idx.cell_to_scc.end()) {
        standalone_dirty.push_back(c);
      }
    });
    sort_cell_ids(standalone_dirty);
    if (!standalone_dirty.empty()) {
      Arena& arena = *arenas[0U];
      const std::size_t sheet_count = wb.sheet_count();
      for (std::size_t position = 0U; position < standalone_dirty.size(); ++position) {
        const CellNodeId c = standalone_dirty[position];
        if (c.sheet_id >= sheet_count) {
          continue;
        }
        Sheet& sheet = wb.sheet(c.sheet_id);
        engine.capture_lent_prior_locked(wb, c);
        ReadObservation obs = observation(layers.size(), position + 1U);
        if (observed.count(c) != 0U) {
          engine.unresolved_cycle_cells_.erase(c);
          obs.cycle_hits = &engine;
        }
        std::optional<bool> reader_hit;
        std::optional<bool> volatile_hit;
        const CellEvalStatus status =
            evaluate_formula_cell(wb, sheet, c, registry, arena, release_callback, &release_queue, obs,
                                  /*commit_mutex=*/nullptr, &reader_hit, &volatile_hit);
        if (status == CellEvalStatus::kSkipped) {
          continue;
        }
        if (status == CellEvalStatus::kArenaExhausted) {
          return make_error(FormulonErrorCode::kOutOfMemory, kArenaExhaustedParallel);
        }
        if (reader_hit.has_value()) {
          if (*reader_hit) {
            engine.cycle_readers_.insert_or_assign(c, ReaderKind::kMarked);
          } else {
            engine.cycle_readers_.erase(c);
          }
        }
        if (volatile_hit.has_value()) {
          engine.note_volatile_read_locked(c, *volatile_hit);
        }
        ++cells_evaluated;
        ++sccs_processed;  // Treat a standalone formula as its own component.
      }
      ++serial_fallback_steps;
    }

    ASSIGN_OR_RETURN(const bool another_wave, finish_wave());
    if (!another_wave) {
      break;
    }
  }

  // Phase 5: clear the dirty set.
  engine.dirty_.clear();
  engine.volatile_seeded_clear_.clear();

  if (stats != nullptr) {
    stats->cells_evaluated = cells_evaluated;
    stats->sccs_processed = sccs_processed;
    stats->scc_nodes_considered = scc_nodes_considered;
    stats->parallel_steps = parallel_steps;
    stats->serial_fallback_steps = serial_fallback_steps;
    stats->cycle_recoveries = cycle_recoveries;
    if (worker_pool != nullptr) {
      stats->worker_threads_started = worker_pool->size();
      stats->worker_threads_used = worker_pool->used_count();
    }
  }
  return Expected<void, Error>::Ok();
}

/// Engine-internal scheduler entry. Workbook owns host drains, sweeps and flushes.
Expected<void, Error> recalc_parallel(Workbook& wb, const SchedulerConfig& cfg, SchedulerStats* stats) {
  return recalc_parallel(wb, default_registry(), cfg, stats);
}

/// Engine-internal scheduler entry. Workbook owns host drains, sweeps and flushes.
Expected<void, Error> recalc_parallel(Workbook& wb, const FunctionRegistry& registry, const SchedulerConfig& cfg,
                                      SchedulerStats* stats) {
  // The engine is owned by the workbook; the scheduler is a friend of
  // RecalcEngine so it may reach the private dep-graph / dirty / volatile
  // state through `recalc_parallel_impl`.
  return recalc_parallel_impl(wb, registry, cfg, stats, wb.recalc_engine(), CyclePass::kSkip);
}

}  // namespace formulon::eval
