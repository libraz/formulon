//
// Iterative-calculation solver for circular reference SCCs.
//
// With iterative calculation enabled, `run_iterative_solve()` evaluates the
// cyclic component up to `IterativeOptions::max_iterations` times, looking
// for convergence. If the cap is exhausted, it retains the final iteration
// rather than attempting to infer a divergent sequence:
//
//   * **convergence** — the largest absolute change across the SCC drops
//     below `IterativeOptions::max_change`. The solver stops and the cells
//     keep their last computed values.
//
// The convergence test is on the *absolute* delta of numeric values, per
// Excel's specification (no relative tolerance, no per-cell weighting). Any
// change in `ValueKind` (Number -> Text, Number -> Error, etc.) bumps the
// delta to +infinity so a "value flip" never reads as converged.
//
// The solver is single-threaded and synchronous. It does not own the values
// returned by either callback, but it does keep an owned convergence snapshot
// between sweeps: scalar payloads are copied by value and Text payloads are
// copied into a solver-owned, kMaxEvalArenaBytes-capped Arena. Array, Lambda,
// and Ref payloads are deliberately never retained or dereferenced by the
// convergence checker; they produce an infinite residual. If a Text snapshot
// cannot be copied within that cap, it is incomparable and also produces an
// infinite residual. Callers supply the SCC list, the per-cell evaluation
// lambda, and the per-cell commit lambda. The caller is also responsible for
// snapshotting and restoring any state that should not be visible to the
// solver — once `run_iterative_solve` returns, the cell store has been mutated
// to the converged values or the last finite-budget approximation.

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
  /// Number of iterations actually executed, in `[1, max_iterations]`.
  /// Always at least 1: the solver always evaluates the SCC once before
  /// inspecting the convergence condition.
  std::uint32_t iterations_run = 0U;
};

/// Read data captured for the final pass of a component evaluation.
struct CycleReadTrace {
  std::vector<std::vector<std::size_t>> local_reads;
  std::vector<std::vector<ObservedReadRegion>> regions;

  /// Returns non-members that depend locally on a member or on a marked cell.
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
///   max_iterations    — the iteration cap configured for this solve.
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
/// `evaluate_one(cell)` MUST evaluate `cell`'s formula against the
/// caller's current cell store and return the resulting `Value`. It is
/// invoked once per member per iteration. `commit(cell, value)` MUST
/// update the cell store so the *next* `evaluate_one` call observes the
/// new value (typically `Sheet::set_cell_cached_value`). Both callbacks
/// are invoked synchronously and serially; no thread safety is required.
/// Values returned from `evaluate_one` may borrow a per-pass arena: the
/// solver copies the scalar or Text bytes into its owned convergence snapshot
/// before invoking `commit`, and never uses a borrowed Text/Array/Lambda/Ref
/// payload after that snapshot point. Text allocation failure is treated as
/// an incomparable snapshot, never as equal to an empty string.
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
                                          const std::function<Value(CellNodeId)>& evaluate_one,
                                          const std::function<void(CellNodeId, Value)>& commit,
                                          IterativeProgressCb progress, void* progress_user_data);

/// Fuses independent cyclic components into one, so the solver sweeps every
/// circular cell of the workbook together and applies a single max-change
/// test, as Excel's iterative calculation does. `components` is in dependency
/// order (precedents first) and keeps that order; the fused component's cells
/// are sorted by sheet, row and column. A cyclic component is fused only when
/// no non-fused cell lies on a path from an already fused component to it;
/// the rest stay separate.
void fuse_cyclic_components(std::vector<std::vector<CellNodeId>>* components, const DepGraph& graph);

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
template <typename Eval, typename Commit>
IterativeOutcome run_iterative_solve(const std::vector<CellNodeId>& scc, const IterativeOptions& opts,
                                     Eval&& evaluate_one, Commit&& commit) {
  return run_iterative_solve_impl(scc, opts, std::function<Value(CellNodeId)>(std::forward<Eval>(evaluate_one)),
                                  std::function<void(CellNodeId, Value)>(std::forward<Commit>(commit)),
                                  /*progress=*/nullptr, /*progress_user_data=*/nullptr);
}

/// Overload that threads an optional progress callback into the solver.
/// The callback is invoked after each Gauss-Seidel sweep with the
/// 1-based iteration index, the max delta observed during the sweep,
/// and the configured iteration cap. Returning `false` from the
/// callback aborts the solve and surfaces `IterativeOutcome::aborted`.
template <typename Eval, typename Commit>
IterativeOutcome run_iterative_solve(const std::vector<CellNodeId>& scc, const IterativeOptions& opts,
                                     Eval&& evaluate_one, Commit&& commit, IterativeProgressCb progress,
                                     void* progress_user_data) {
  return run_iterative_solve_impl(scc, opts, std::function<Value(CellNodeId)>(std::forward<Eval>(evaluate_one)),
                                  std::function<void(CellNodeId, Value)>(std::forward<Commit>(commit)), progress,
                                  progress_user_data);
}

}  // namespace formulon::eval

#endif  // FORMULON_EVAL_ITERATIVE_SOLVER_H_
