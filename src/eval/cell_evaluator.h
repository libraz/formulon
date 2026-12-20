//
// Shared "parse + evaluate one formula cell" helper used by the recalc
// engine and the parallel scheduler.
//
// The cell-evaluation logic — strip leading '=', parse the formula text
// into an AST under `arena`, build a workbook-bound, state-less
// `EvalContext`, drive `evaluate()`, then commit any top-level Array spill
// back through `EvalContext::dispatch_array_result` — was previously
// duplicated bit-for-bit between `recalc_engine.cpp` and `scheduler.cpp`.
// Both TUs now route through `evaluate_cell_for_recalc` so the two recalc
// entry points cannot drift.
//
// This helper does NOT acquire `RecalcEngine::mutex_` and does NOT touch
// the cell store: callers are responsible for synchronising writes back
// to the sheet (the scheduler holds a per-workbook write mutex; the
// serial engine holds the engine mutex for the whole pass).

#ifndef FORMULON_EVAL_CELL_EVALUATOR_H_
#define FORMULON_EVAL_CELL_EVALUATOR_H_

#include <cstdint>
#include <functional>
#include <memory>
#include <mutex>
#include <optional>
#include <utility>
#include <vector>

#include "cell.h"
#include "eval/dep_graph.h"
#include "eval/error_origin.h"
#include "eval/eval_context.h"
#include "eval/iterative_solver.h"
#include "eval/spill_committer.h"
#include "sheet_metadata.h"
#include "value.h"

namespace formulon {

class Arena;
class Sheet;
class Workbook;

namespace parser {
class AstNode;
}  // namespace parser

namespace eval {

class DynamicReadLog;
class FunctionRegistry;
class RecalcEngine;
struct StagedPlacement;

/// Knobs for `evaluate_cell_for_recalc`. The defaults reproduce the plain
/// singleton evaluation path used by `RecalcEngine::recalc()`.
struct EvaluateCellOptions {
  SpillReleaseCallback spill_release_callback = nullptr;
  void* spill_release_user_data = nullptr;
  /// Observer of the rectangles OFFSET / INDIRECT resolve to.
  DynamicReadCallback dynamic_read_callback = nullptr;
  void* dynamic_read_user_data = nullptr;
  /// When set, a state observing reads (`EvalState::observe_reads_of`)
  /// records which of its cells the formula reads.
  EvalState* read_observer = nullptr;
  /// Cycle state checked against this evaluation's value reads.
  const RecalcEngine* cycle_hits = nullptr;
  /// Volatile chain checked against this evaluation's value reads (`CellResult::volatile_hit`).
  const RecalcEngine* volatile_hits = nullptr;
  /// The cell's kept parse of `formula_text` (`Cell::tree`), evaluated in
  /// place of a fresh parse; null parses the text.
  const parser::AstNode* tree = nullptr;
  /// When set, a result whose placement depends on the order peers place
  /// theirs is recorded here instead of committed (`StagedPlacement`).
  StagedPlacement* staged = nullptr;
};

/// Copies the formula cell at `(row, col)` out of `sheet` into `staged`,
/// ready to hand to `evaluate_cell_for_recalc`. Returns false when the
/// coordinate holds no formula, in which case `staged` is left untouched.
/// `*tree` receives the cell's kept parse, or null; it stays valid until the
/// cell's formula is next written, which a recalc pass never does.
///
/// Every recalc entry point stages rather than passing `Sheet::cell_at`'s
/// raw `Cell*` straight through, for two independent reasons:
///
///   * Concurrently, a worker holding a `Cell*` across an evaluation would
///     read `formula_text` while a peer's `set_cell_cached_value` rewrites
///     the same slot.
///   * Single-threaded, `cell_at`'s contract forbids retaining the pointer
///     across a mutation that reallocates the row's run, and an evaluation
///     can be one: a refused spill footprint is recorded on the sheet from
///     inside the tree walker. `formula_text` is a bare `std::string`, so a
///     short formula's small-string bytes relocate with the `Cell` itself.
///
/// The staged copy owns the only field the evaluator reads, so neither
/// reaches it.
///
/// `staged` must outlive the `evaluate_cell_for_recalc` call it feeds, and
/// the caller's use of that call's result: the evaluator parses the AST
/// directly out of `staged.formula_text` without interning it, so a string
/// literal in the formula surfaces in the returned `Value` as a view into
/// this buffer. A caller looping over cells therefore declares `staged`
/// outside the loop rather than per iteration.
bool stage_formula_cell(const Sheet& sheet, std::uint32_t row, std::uint32_t col, Cell& staged,
                        const parser::AstNode** tree);

/// One formula cell's evaluation as the recalc driver commits it: the value,
/// and the cell's rich error detail, or `clear` to drop an earlier one.
struct CellResult {
  Value value = Value::blank();
  std::optional<CellErrorDetail> detail;
  bool clear = true;
  bool cycle_hit = false;
  /// A value read covered a volatile-chain cell; meaningful only with `EvaluateCellOptions::volatile_hits`.
  bool volatile_hit = false;
  std::vector<std::uint64_t> host_touches;
};

/// A top-level result a pooled worker leaves for the caller: an array, a
/// `#SPILL!` refused at the anchor, or any result at an anchor holding a spill.
/// Its placement depends on the regions peers of the layer place, which only
/// the caller's ascending walk after the layer barrier reproduces.
struct StagedPlacement {
  bool deferred = false;
  bool is_array = false;
  std::uint32_t rows = 0;
  std::uint32_t cols = 0;
  /// The result's cells, one for a scalar: error handles stripped, text viewing `text`.
  std::vector<Value> cells;
  /// The detail each stripped handle carried, by cell index.
  std::vector<std::pair<std::uint32_t, CellErrorDetail>> handle_details;
  /// The evaluation's origin slot as it stood at the commit.
  ErrorOriginSnapshot origin;
  /// The footprint the evaluation refused at its anchor, written only when the refusal holds at placement.
  std::optional<BlockedSpillFootprint> refusal;
  std::unique_ptr<char[]> text;
  /// Host touches and read verdicts of the evaluation; value and detail unset.
  CellResult result;
};

/// Whether a staged refusal at `(row, col)` still holds against the sheet as it
/// stands; when it does, the refusal is recorded with the cause it has now. False
/// when the footprint is now free and the cell must be evaluated again. Any other
/// staged result holds.
bool staged_refusal_holds(Sheet& sheet, std::uint32_t row, std::uint32_t col, const StagedPlacement& staged);

/// Places `staged` at `(row, col)` through the same commit and classification
/// as an unstaged result, and returns what `commit_cell_result` writes.
CellResult place_staged_result(Sheet& sheet, std::uint32_t row, std::uint32_t col, StagedPlacement& staged,
                               SpillReleaseCallback release_callback, void* release_user_data);

/// `value`, the result of the formula at (row, col) on `sheet`, with the error detail it is saved with, classified from
/// the origin slot of its evaluation; call inside the `ErrorOriginScope` that evaluation opened. A `#SPILL!` refused at
/// this anchor carries its footprint instead; a committed spill's elements took theirs at the commit.
CellResult classify_cell_result(const Sheet& sheet, std::uint32_t row, std::uint32_t col, Value value);

/// Writes `result` to `(row, col)`: the cached value and, with it, the
/// error detail. Every recalc commit of an evaluated formula goes through here.
void commit_cell_result(Sheet& sheet, std::uint32_t row, std::uint32_t col, const CellResult& result);

/// Publishes the async-call touch set after a cached value is written.
/// A data-table substitution keeps the cell's existing touch set.
void publish_host_touches(Workbook& workbook, CellNodeId cell, const std::vector<std::uint64_t>& touches);

/// Re-parses and evaluates the formula at `(row, col)` on `sheet`. Returns
/// the result (an Excel error sentinel on parse failure) with its error
/// detail, classified by where the error came from (`eval/error_origin.h`).
/// The caller is responsible for writing the result back to the cell.
///
/// `arena` MUST be safe to mutate from the calling thread — the scheduler
/// uses one arena per worker so concurrent invocations do not race on the
/// bump pointer. `cell_data` is the formula cell as known to the caller;
/// its `formula_text` is expected non-empty (callers check first to avoid
/// the parse round-trip on pure literals).
///
/// If the top-level evaluator produces a `Value::Array` (e.g. a spill
/// anchor returned a `SEQUENCE(...)` result), the spill is committed via
/// `EvalContext::dispatch_array_result` and the anchor scalar is
/// returned, mirroring the behaviour of recursive Array results inside
/// `EvalContext::resolve_ref`.
CellResult evaluate_cell_for_recalc(Workbook& workbook, Sheet& sheet, const Cell& cell_data, std::uint32_t row,
                                    std::uint32_t col, const FunctionRegistry& registry, Arena& arena,
                                    const EvaluateCellOptions& opts = {});

/// CalcOrigin a formula cell's picture result is saved with.
inline constexpr std::uint8_t kFormulaResultPictureOrigin = 4;

/// `v`, the result of a formula in a cell, with each picture in it
/// given the origin it is saved with. Every measured formula shape saves
/// `kFormulaResultPictureOrigin`. An array holding a picture is copied into
/// `arena`; any other value is returned unchanged.
Value stamp_picture_origins(Value v, Arena& arena);

/// Evaluation and commit glue for the members of a cyclic component, shared
/// by the serial engine and the parallel scheduler. `evaluate` stages the
/// member's formula, resets `arena` and runs `evaluate_cell_for_recalc`;
/// `commit` writes a result back to the cell store under `commit_mutex` when
/// one is supplied. A non-null `log` attributes OFFSET / INDIRECT reads to the
/// component at `ordinal`.
class CyclicComponentEvaluator {
 public:
  CyclicComponentEvaluator(Workbook& workbook, const FunctionRegistry& registry, Arena& arena,
                           SpillReleaseCallback release_callback, void* release_user_data, DynamicReadLog* log,
                           std::uint64_t ordinal, std::mutex* commit_mutex)
      : workbook_(workbook),
        registry_(registry),
        arena_(arena),
        release_callback_(release_callback),
        release_user_data_(release_user_data),
        log_(log),
        ordinal_(ordinal),
        commit_mutex_(commit_mutex) {}

  const Workbook& workbook() const noexcept { return workbook_; }
  bool arena_exhausted() const noexcept { return arena_exhausted_; }

  /// Evaluates `cell` as the recalc driver does, passing `observer` as
  /// `EvaluateCellOptions::read_observer`.
  Value evaluate(CellNodeId cell, EvalState* observer);

  /// Writes `value` to `cell`'s cached value, with the error detail of the
  /// evaluation that produced it when that was the last one, else none.
  /// `note_wave_commit` is false for tentative OFF-cycle settle passes.
  void commit(CellNodeId cell, Value value, bool note_wave_commit = true);

  /// Runs iterative calculation and observes the reads from its final pass.
  struct SolveOutcome {
    IterativeOutcome iteration;
    std::vector<CellNodeId> members;
    CycleReadTrace trace;
  };
  SolveOutcome solve(const std::vector<CellNodeId>& cells, const IterativeOptions& options,
                     IterativeProgressCb progress, void* progress_user_data);

 private:
  Workbook& workbook_;
  const FunctionRegistry& registry_;
  Arena& arena_;
  SpillReleaseCallback release_callback_;
  void* release_user_data_;
  DynamicReadLog* log_;
  std::uint64_t ordinal_;
  std::mutex* commit_mutex_;
  // Outlives each evaluation: a string literal in the formula surfaces in the
  // returned Value as a view into this buffer, and the caller consumes each
  // result before asking for the next one (which resets the arena).
  Cell staged_;
  // The last evaluation's cell and detail; drivers commit right after evaluating.
  std::optional<CellNodeId> last_cell_;
  std::optional<CellErrorDetail> last_detail_;
  std::vector<std::uint64_t> last_touches_;
  bool arena_exhausted_ = false;
};

/// Settles the cells of a statically cyclic component by what they read (see
/// `settle_cycle_by_reads`). Tentative commits do not advance the wave's read
/// ordering.
SettleOutcome settle_component_by_reads(const std::vector<CellNodeId>& cells, CyclicComponentEvaluator& evaluator);

}  // namespace eval
}  // namespace formulon

#endif  // FORMULON_EVAL_CELL_EVALUATOR_H_
