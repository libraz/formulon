//
// Iterative-calculation solver for circular reference SCCs.
//
// With iterative calculation enabled, `run_iterative_solve()` sweeps the
// component up to `IterativeOptions::max_iterations` times and stops after the
// first sweep whose largest change is below `IterativeOptions::max_change`
// (strict). The first sweep's changes are measured against the values the
// members held before the solve.
//
// A change is the absolute difference of two numbers, element by element for
// two arrays of one shape; a text change counts nothing, as does an unchanged
// scalar of any kind. A kind or shape change, differing non-number scalars,
// NaN, and Ref or Lambda results count +infinity.
//
// The solver is single-threaded and synchronous. It keeps an owned copy of
// what the test reads between sweeps and never retains a callback's Value.
// Once `run_iterative_solve` returns, the cell store holds the last sweep's
// values.

#ifndef FORMULON_EVAL_ITERATIVE_SOLVER_H_
#define FORMULON_EVAL_ITERATIVE_SOLVER_H_

#include <cstddef>
#include <cstdint>
#include <functional>
#include <utility>
#include <vector>

#include "calc_settings.h"
#include "eval/dep_graph.h"
#include "eval/eval_state.h"
#include "value.h"

namespace formulon {
class Workbook;
}

namespace formulon::eval {

class RecalcEngine;

/// Outcome of a single `run_iterative_solve` invocation.
struct IterativeOutcome {
  /// True when every member's last-pass delta dropped below
  /// `max_change`.
  bool converged = false;
  /// True when the user-supplied progress callback returned `false` and
  /// the solver returned early. The cell store is left in its current
  /// partially-converged state; the caller should treat the result as
  /// "not converged".
  bool aborted = false;
  /// Number of iterations actually executed, in `[0, max_iterations]`.
  /// 0 only for an empty component or `max_iterations == 0`, which runs no pass.
  std::uint32_t iterations_run = 0U;
};

/// Read data captured for the final pass of a component evaluation.
struct CycleReadTrace {
  std::vector<std::vector<std::size_t>> local_reads;
  std::vector<std::vector<ObservedReadRegion>> regions;
  // The reads Excel's saved recalculation mark counts; `readers` uses them under iterative passes.
  std::vector<std::vector<std::size_t>> marking_reads;
  std::vector<std::vector<ObservedReadRegion>> marking_regions;

  /// Returns non-members that depend locally on a member or on a marked cell. Under iterative passes a non-member
  /// counts by its marking reads, so a read Excel's mark leaves out (INDEX by an array index) makes no reader.
  std::vector<CellNodeId> readers(const RecalcEngine& engine, const Workbook& workbook,
                                  const std::vector<CellNodeId>& cells, const std::vector<CellNodeId>& members) const;
};

/// Result of settling a statically cyclic component from observed reads.
struct SettleOutcome {
  bool settled = false;
  std::vector<std::size_t> members;
  std::vector<std::size_t> last_order;
  std::vector<std::vector<std::size_t>> last_reads;
  CycleReadTrace trace;
};

/// Finds cells that read themselves or belong to a nontrivial read cycle.
std::vector<std::size_t> read_cycle_members(const std::vector<std::vector<std::size_t>>& reads);

/// Orders non-members by their last-pass reads, using last_order to break ties.
std::vector<std::size_t> order_non_members(const SettleOutcome& outcome);

/// Iteration progress callback. Invoked after each Gauss-Seidel sweep.
///
/// Arguments:
///   iteration         — 1-based iteration counter.
///   max_residual      — the maximum |new - old| across all formula cells
///                       updated during the sweep that just completed.
///                       `+infinity` for any iteration in which a cell's
///                       value kind changed (Number -> Text etc.), in which
///                       any cell produced NaN, or in which a cell produced
///                       a non-scalar Array/Lambda/Ref value.
///   max_iterations    — the iteration count configured for this solve.
///   user_data         — the opaque pointer the caller passed alongside
///                       the callback; the solver does not interpret it.
///
/// Return `true` to continue iterating, `false` to abort early. An aborted
/// solve leaves the workbook in its current partially-converged state; the
/// solver returns with `IterativeOutcome::aborted == true`.
using IterativeProgressCb = bool (*)(std::uint32_t iteration, double max_residual, std::uint32_t max_iterations,
                                     void* user_data);

/// Stands in for the host callback once it has asked to abort: every later
/// solve of the same calculation stops where an aborted one does, without the host.
inline bool decline_iterative_progress(std::uint32_t, double, std::uint32_t, void*) noexcept {
  return false;
}

/// The callback a solve uses: the host's, or the decline once the host aborted.
inline IterativeProgressCb effective_iterative_progress(IterativeProgressCb host, bool aborted) noexcept {
  return aborted ? &decline_iterative_progress : host;
}

/// Type-erased core of the iterative solver. The template-friendly
/// wrapper below forwards into this function so the heavy logic lives in
/// the translation unit, not in every caller.
///
/// `held(cell)` returns the value `cell` holds before the solve; the first
/// sweep's changes are measured against it. It is read once per member.
///
/// `evaluate_one(cell)` MUST evaluate `cell`'s formula against the
/// caller's current cell store and return the resulting `Value`. It is
/// invoked once per member per iteration. `commit(cell, value)` MUST
/// update the cell store so the *next* `evaluate_one` call observes the
/// new value (typically `Sheet::set_cell_cached_value`). Both callbacks
/// are invoked synchronously and serially; no thread safety is required.
/// A value from `held` or `evaluate_one` need live only until the solver's
/// next callback: the solver copies what the stop test reads first.
///
/// `progress` is an optional callback invoked once per Gauss-Seidel
/// sweep. Pass `nullptr` to opt out — behaviour is then identical to
/// the legacy callback-less contract. The callback returns `true` to
/// continue iterating; returning `false` makes the solver stop early
/// with `IterativeOutcome::aborted == true`. `progress_user_data` is
/// forwarded verbatim to every callback invocation.
///
/// The solver never commits a value of its own. On convergence,
/// iteration-limit exhaustion, and callback-driven abort alike, the cell
/// store retains whatever the last executed iteration produced; the three
/// outcomes differ only in the flags `IterativeOutcome` reports.
IterativeOutcome run_iterative_solve_impl(const std::vector<CellNodeId>& scc, const IterativeOptions& opts,
                                          const std::function<Value(CellNodeId)>& held,
                                          const std::function<Value(CellNodeId)>& evaluate_one,
                                          const std::function<void(CellNodeId, Value)>& commit,
                                          IterativeProgressCb progress, void* progress_user_data);

/// Fuses every cyclic component and every component downstream of one into a
/// single component, so one solve sweeps them all under one max-change test,
/// as Excel's iterative calculation does. `components` is in dependency order
/// (precedents first) and leaves in the layer order the parallel scheduler
/// walks, so both routes commit spills alike; inside the fused component the
/// fused components keep that order and each one's cells go by sheet, row and
/// column.
void fuse_cyclic_components(ComponentList* components, const DepGraph& graph);

/// Settles a statically cyclic component by what its formulas read. Evaluates
/// and commits members `0 .. count-1` in an order where each follows every
/// member it read, re-ordering from observed reads until a pass has no
/// read-ahead. `evaluate_one(i, reads, regions)` evaluates member `i` against
/// the current cell store, lists the members it read in `reads` and the
/// rectangles it read in `regions`. The returned
/// outcome includes the last pass's order and reads. A self-read or read cycle
/// leaves its observed cycle members in `members`; exhausting the pass limit
/// marks every member as unresolved.
SettleOutcome settle_cycle_by_reads(
    std::size_t count,
    const std::function<Value(std::size_t, std::vector<std::size_t>*, std::vector<ObservedReadRegion>*)>& evaluate_one,
    const std::function<void(std::size_t, Value)>& commit);

/// Runs the iterative solver on a single SCC. See
/// `run_iterative_solve_impl` for the contract. The template wrapper
/// exists purely so callers can pass any callable (lambdas, function
/// pointers, etc.) without manually constructing `std::function`.
template <typename Held, typename Eval, typename Commit>
IterativeOutcome run_iterative_solve(const std::vector<CellNodeId>& scc, const IterativeOptions& opts, Held&& held,
                                     Eval&& evaluate_one, Commit&& commit) {
  return run_iterative_solve_impl(scc, opts, std::function<Value(CellNodeId)>(std::forward<Held>(held)),
                                  std::function<Value(CellNodeId)>(std::forward<Eval>(evaluate_one)),
                                  std::function<void(CellNodeId, Value)>(std::forward<Commit>(commit)),
                                  /*progress=*/nullptr, /*progress_user_data=*/nullptr);
}

/// Overload that threads an optional progress callback into the solver.
/// The callback is invoked after each Gauss-Seidel sweep with the
/// 1-based iteration index, the max delta observed during the sweep,
/// and the configured iteration cap. Returning `false` from the
/// callback aborts the solve and surfaces `IterativeOutcome::aborted`.
template <typename Held, typename Eval, typename Commit>
IterativeOutcome run_iterative_solve(const std::vector<CellNodeId>& scc, const IterativeOptions& opts, Held&& held,
                                     Eval&& evaluate_one, Commit&& commit, IterativeProgressCb progress,
                                     void* progress_user_data) {
  return run_iterative_solve_impl(scc, opts, std::function<Value(CellNodeId)>(std::forward<Held>(held)),
                                  std::function<Value(CellNodeId)>(std::forward<Eval>(evaluate_one)),
                                  std::function<void(CellNodeId, Value)>(std::forward<Commit>(commit)), progress,
                                  progress_user_data);
}

}  // namespace formulon::eval

#endif  // FORMULON_EVAL_ITERATIVE_SOLVER_H_
