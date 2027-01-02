//
// Workbook-wide incremental recalculation engine.
//
// `RecalcEngine` is the per-`Workbook` orchestrator that owns:
//
//   * a `DepGraph` recording every `formula -> cell` edge in the workbook;
//   * a `VolatileTracker` listing formulas whose AST contains an Excel
//     volatile function (NOW, RAND, OFFSET, ...);
//   * a `DirtySet` accumulating cells that need to be re-evaluated on the
//     next pass.
//
// The engine evaluates on the calling thread; the parallel scheduler in
// `scheduler.cpp` drives the same state through friend access. The contract:
//
//   * `register_formula(cell, ast, workbook)` analyses `ast` (via
//     `extract_deps`) and updates the dep graph + volatile tracker for
//     `cell`. It is idempotent: re-registering a cell drops its previous
//     edges before adding the new ones.
//   * `unregister_formula(cell)` drops every edge owned by the cell and
//     deregisters it from the volatile set. Used when a cell becomes a
//     literal or is cleared.
//   * `mark_dirty(cell)` adds the cell to the `DirtySet`. Callers (the
//     `Workbook` mutation API) invoke it whenever a cell's value or
//     formula text changes.
//   * `recalc(workbook, registry, pass)` performs an end-to-end incremental
//     recalc: it seeds the dirty set with volatile cells, BFS-propagates
//     dirtiness through reverse edges, runs Tarjan SCC over the dirty
//     induced subgraph (`tarjan_scc_subset`), and evaluates every dirty SCC
//     in reverse-topological order. Singleton SCCs without a self-loop are
//     evaluated via the tree walker; a cyclic SCC is settled by what its
//     members read. When iterative calculation is disabled, confirmed
//     members and their value readers keep their prior values. The dirty
//     set is cleared at the end of the pass.

#ifndef FORMULON_EVAL_RECALC_ENGINE_H_
#define FORMULON_EVAL_RECALC_ENGINE_H_

#include <algorithm>
#include <cassert>
#include <cstddef>
#include <cstdint>
#include <map>
#include <memory>
#include <mutex>
#include <optional>
#include <string>
#include <string_view>
#include <unordered_map>
#include <unordered_set>
#include <vector>

#include "calc_settings.h"
#include "eval/dep_extractor.h"
#include "eval/dep_graph.h"
#include "eval/dirty_set.h"
#include "eval/dynamic_read_log.h"
#include "eval/iterative_solver.h"
#include "eval/range_dep_index.h"
#include "eval/reader_key_index.h"
#include "eval/recalc_reentry.h"
#include "eval/spill_committer.h"
#include "eval/spill_potential.h"
#include "eval/spill_producer_index.h"
#include "eval/volatile_read_index.h"
#include "eval/volatile_tracker.h"
#include "parser/ast.h"
#include "sheet_metadata.h"
#include "utils/error.h"
#include "utils/expected.h"

namespace formulon {

class Arena;
class Sheet;
class Workbook;

namespace eval {

class FunctionRegistry;
class HostTokenStore;
namespace detail {
class SpillWaveBudget;
struct SpillReleaseQueue;
}  // namespace detail

class RecalcEngine;
struct SchedulerConfig;
struct SchedulerStats;

// Free-function entry point of the parallel scheduler. Declared here so
// the implementation in `scheduler.cpp` can be made a friend of
// `RecalcEngine` and reach its private graph / dirty / volatile state
// without further widening the engine's public surface.
Expected<void, Error> recalc_parallel_impl(Workbook& wb, const FunctionRegistry& registry, const SchedulerConfig& cfg,
                                           SchedulerStats* stats, RecalcEngine& engine, CyclePass pass);

/// Workbook-relative half-open viewport rectangle, expressed in 0-based
/// inclusive coordinates. Used by `RecalcEngine::partial_recalc` to bound
/// the work performed during a latency-sensitive UI redraw.
///
/// `last_row` / `last_col` are inclusive — a single-cell viewport sets
/// `first_*` and `last_*` to the same value. An empty viewport (the row
/// range or the column range collapsed) is allowed and produces a
/// no-op recalc; the engine treats it as "the UI does not need any
/// fresh values right now".
struct SheetCellRange {
  /// 0-based sheet index. Out-of-range values are silently ignored by
  /// `partial_recalc`.
  std::uint16_t sheet_id = 0;
  /// First row, 0-based, inclusive.
  std::uint32_t first_row = 0;
  /// Last row, 0-based, inclusive.
  std::uint32_t last_row = 0;
  /// First column, 0-based, inclusive.
  std::uint32_t first_col = 0;
  /// Last column, 0-based, inclusive.
  std::uint32_t last_col = 0;
};

/// Statistics describing a single `recalc()` pass. Useful for tests and
/// observability; the recalc engine itself does not interpret these counts.
struct RecalcStats {
  /// Total cells whose formula was executed (including volatile-driven
  /// re-evaluations). Tentative passes discarded for circularity do not count.
  std::uint32_t cells_evaluated = 0;
  /// Cells that were forced into the dirty set by their volatility status.
  /// A volatile cell whose value did not change is still counted because
  /// the formula was re-executed.
  std::uint32_t volatile_cells = 0;
  /// Cycle members frozen with iteration disabled, or cells in components
  /// whose iterative solve did not converge.
  std::uint32_t cycle_cells = 0;
  /// Cells whose value was computed by the iterative solver (i.e. they
  /// participated in a cyclic SCC that converged with iterative calc
  /// enabled). Each such cell is also counted in `cells_evaluated` —
  /// `iterative_cells <= cells_evaluated` — so callers that want a
  /// "cells touched by iterative-calc machinery" total can read the
  /// dedicated counter without double-counting plain singleton evals.
  std::uint32_t iterative_cells = 0;
  /// Number of cells observed for value reads across all waves.
  std::uint64_t observed_cells = 0;
};

/// Whether a cell that reads a cycle keeps its prior value or records the read only.
enum class ReaderKind : std::uint8_t { kBlocked, kMarked };

/// Whether a cell whose dependencies are cleared keeps formula text (a formula that failed to parse) or loses it
/// (a literal overwrite or a clear).
enum class FormulaText : std::uint8_t { kKept, kRemoved };

/// The cycle state associated with one formula address.
struct CycleCellState {
  CellNodeId cell;
  bool member;
  std::optional<ReaderKind> reader;
  // A cycle cell whose cached value was kept at open and that has not been calculated since.
  bool kept = false;
};

/// First-visit FIFO of cells: `seen` holds every cell pushed, `queue` the same cells in push order, walked by index.
struct CellWorklist {
  std::unordered_set<CellNodeId, CellNodeIdHash> seen;
  std::vector<CellNodeId> queue;

  CellWorklist() = default;
  /// Starts the walk at `start`.
  explicit CellWorklist(CellNodeId start) { push(start); }

  /// Queues `cell` on its first visit; returns whether it was new.
  bool push(CellNodeId cell) {
    if (!seen.insert(cell).second) {
      return false;
    }
    queue.push_back(cell);
    return true;
  }
};

/// The committed spills sharing a cell with `range`, whose sheet must be in `workbook`; in no particular order.
std::vector<SpillFootprint> spills_in_range(const Workbook& workbook, const CellRangeDependency& range);

/// Single-threaded incremental recalc orchestrator. Owned 1:1 by a
/// `Workbook`; not copyable, not movable across workbooks.
///
/// Threading model
/// ---------------
/// Mutating public APIs (`register_formula`, `unregister_formula`,
/// `clear_cell_dependencies`, `mark_dirty`, every `recalc*` entry) acquire
/// the internal `mutex_` for the full duration of the call. Internal
/// `*_locked` helpers assume the lock is already held by the caller; the
/// parallel scheduler reaches them through `friend` access after taking
/// `mutex_` itself, so workers within a single recalc pass run while the
/// engine state is held under one continuous critical section.
///
/// During a recalc pass user-supplied callbacks (UDFs, the iterative-solver
/// progress callback) MUST NOT invoke any mutating `RecalcEngine` API or
/// any `Workbook` method that would route into one — doing so would deadlock
/// (`mutex_` is a non-recursive `std::mutex`). Same-thread re-entry into
/// `recalc_parallel` is additionally rejected up-front by the scheduler's
/// `thread_local` re-entrancy guard.
///
/// Workbook-wide lock order: RecalcEngine mutex (the workbook's compound
/// mutation lock) -> Sheet spill mutexes, several only in ascending sheet
/// order (a parallel layer's caller holds them all while its workers run).
/// Spill snapshots release the Sheet lock before graph replacement; the graph
/// is immutable while workers run.
class RecalcEngine {
 public:
  /// Suppresses edit-mark accounting for calculation bookkeeping on this thread.
  class UncountedDirtyMarks {
   public:
    explicit UncountedDirtyMarks(const RecalcEngine& engine) noexcept;
    ~UncountedDirtyMarks();

    UncountedDirtyMarks(const UncountedDirtyMarks&) = delete;
    UncountedDirtyMarks& operator=(const UncountedDirtyMarks&) = delete;
    UncountedDirtyMarks(UncountedDirtyMarks&&) = delete;
    UncountedDirtyMarks& operator=(UncountedDirtyMarks&&) = delete;

   private:
    const RecalcEngine* previous_;
  };

  RecalcEngine();
  ~RecalcEngine();

  RecalcEngine(const RecalcEngine&) = delete;
  RecalcEngine& operator=(const RecalcEngine&) = delete;
  RecalcEngine(RecalcEngine&&) = delete;
  RecalcEngine& operator=(RecalcEngine&&) = delete;

  /// Passkey-style facade that exposes the engine's `*_locked` mutators
  /// to `Workbook`'s compound-mutation entry points. The constructor is
  /// friend-restricted to `RecalcEngine` / `Workbook`, so a caller can
  /// only obtain a `LockedMutator` from inside a `Workbook` member
  /// function that has already taken `engine.mutex_`. The facade itself
  /// does NOT acquire or release the lock — callers MUST hold a
  /// `std::lock_guard<std::mutex>` on `RecalcEngine::mutex_for_compound_mutation()`
  /// for the full duration of every call routed through this object.
  ///
  /// The type is publicly named so anonymous-namespace helpers inside
  /// `workbook.cpp` can take it by reference; only `Workbook` can mint
  /// one, so the surface area stays controlled.
  class LockedMutator {
   public:
    LockedMutator(const LockedMutator&) = delete;
    LockedMutator& operator=(const LockedMutator&) = delete;
    LockedMutator(LockedMutator&&) = delete;
    LockedMutator& operator=(LockedMutator&&) = delete;
    ~LockedMutator() = default;

    void register_formula(CellNodeId cell, const parser::AstNode& ast, const Workbook& workbook) const;
    void unregister_formula(CellNodeId cell) const;
    /// Tells the engine that the registered formula at `anchor` became the anchor of a legacy array block.
    void note_array_block(CellNodeId anchor) const;
    /// Drops the outgoing edges of `cell`; `registered_formula_removed` advances the graph revision.
    /// `text` says whether the cell keeps formula text. `sheet` is the cell's sheet before the write that replaces
    /// the formula.
    void clear_cell_dependencies(CellNodeId cell, bool registered_formula_removed, FormulaText text,
                                 const Sheet& sheet) const;
    void mark_dirty(CellNodeId cell) const;
    /// Marks `cell` for evaluation at the next pass without dirtying the cells that read it.
    void mark_seed_dirty(CellNodeId cell) const;
    /// Marks dirty every ISFORMULA / FORMULATEXT reader observing `cell` (on `sheet`), whose formula text changed.
    void mark_observers_dirty(CellNodeId cell, const Sheet& sheet) const;
    /// Marks formulas that own a compact whole-row / whole-column
    /// dependency covering `cell` dirty. Called alongside the ordinary
    /// reverse-edge walk for every workbook cell mutation.
    void mark_range_dependents_dirty(CellNodeId cell) const;
    /// Marks the owner of every compact range dependency intersecting `range`
    /// dirty.
    void mark_range_dependents_dirty(const CellRangeDependency& range) const;
    /// Empties the dirty set, leaving the graph and the volatile set as they
    /// are. A reader that loaded cached values calls it before marking the
    /// cells its file left uncomputed.
    void clear_dirty() const;
    /// Records which formulas read cells of the committed spills, for a book opened on its cached values: an edit
    /// before the first pass reaches them. Marks nothing dirty.
    void link_loaded_spills(const Workbook& workbook) const;
    /// Drops the entire dependency graph, volatile set, and dirty set.
    /// Used by `Workbook`'s sheet-permutation entry points, which
    /// invalidate every `CellNodeId.sheet_id` at once and must re-register
    /// every formula from scratch rather than patch individual edges.
    void reset_graph() const;
    /// Drops formula candidates accumulated since the last calculation.
    void discard_closure_candidates() const;
    /// Whether the registered graph has a cyclic component.
    bool has_graph_cycle() const;
    /// Takes the cycle state and empties the cycle-state sets.
    std::vector<CycleCellState> take_cycle_state() const;
    /// Replaces the cycle-state sets with the supplied state.
    void install_cycle_state(std::vector<CycleCellState> state) const;
    /// Installs cycle state from the file's marked formula cells without evaluating them.
    void install_loaded_cycle_state(const std::unordered_set<CellNodeId, CellNodeIdHash>& marked) const;
    /// Takes the file's marks as the volatile chain of a book opened on its cached values: a marked formula
    /// joins the chain, and every other reader of a volatile stays off it until a pass that evaluates it.
    void seed_volatile_marks(const std::unordered_set<CellNodeId, CellNodeIdHash>& marked) const;
    /// Records every cell of a registered cycle as kept at open: an explicit calculation leaves it until
    /// something calculates it.
    void hold_kept_cycles() const;
    /// Returns the formula owners whose extracted Ref3D span includes
    /// `edited_sheet`. The caller receives a stable snapshot while the
    /// workbook mutation lock is held; callers may then remap owners after
    /// the physical row/column move.
    std::vector<CellNodeId> three_d_span_owners_covering_sheet(std::uint16_t edited_sheet) const;
    const DepGraph& dep_graph() const noexcept;
    /// Refuses with `kOutOfMemory` when the heap cannot hold the lists of a recalc pass. `formulas` is the workbook's
    /// formula count. `whole` says that the pass may visit all of them; otherwise, where there is no room for that
    /// many, the cells the pending changes reach are counted and decide. `parallel` adds what the scheduler keeps per
    /// cell. Changes nothing.
    Expected<void, Error> check_room_for_pass(std::size_t formulas, bool whole, bool parallel) const;
    /// True after any formula has been registered, including a formula whose
    /// current AST has no static dependency edges. This sticky bit lets
    /// workbook topology edits skip scans on genuinely formula-free sheets
    /// without mistaking an empty graph for an empty formula registry.
    bool has_ever_registered_formula() const noexcept;
    /// The formula cells that call a name the evaluator does not resolve
    /// itself (`ExtractedDeps::calls_external_name`), in row-major order per
    /// sheet. Host function registration re-registers and dirties them.
    std::vector<CellNodeId> external_name_callers() const;
    /// Records that a pivot's result changed: counts as one dirty mark and dirties every formula that calls
    /// GETPIVOTDATA (`ExtractedDeps::calls_getpivotdata`), since those read the result rather than its cells.
    void mark_pivot_data_readers_dirty() const;
    /// Applies a row/column edit on `sheet_id` to the engine's cell-keyed state in place, before the physical
    /// move. The caller has already unregistered every formula the edit removes. `reregister` (old keys) are
    /// the formulas whose dependencies do not move by the cell rule; their registrations are dropped here.
    /// `rewritten` (old keys) are the formulas whose text the edit rewrote; their learned edges are dropped.
    /// Returns, in `CellNodeIdOrder`, the new keys of `reregister` and of every moved formula that reads a
    /// `[#This Row]` structured reference, for the caller to register after the move.
    std::vector<CellNodeId> rekey_for_structural_edit(std::uint16_t sheet_id, const StructuralEdit& edit,
                                                      const std::vector<CellNodeId>& reregister,
                                                      const std::vector<CellNodeId>& rewritten) const;
    /// The formulas whose registration looked up any of `names`, in `CellNodeIdOrder`. A `[0]!Name` lookup
    /// matches every scope of its name.
    std::vector<CellNodeId> dependents_of_names(const std::vector<NameRefKey>& names) const;
    /// The formulas whose registration named any of `tables` (`name_record_key` spellings), in
    /// `CellNodeIdOrder`.
    std::vector<CellNodeId> dependents_of_tables(const std::vector<std::string>& tables) const;

    /// Files the formulas registered under table `from` under `to` (`name_record_key` spellings), for a rename that
    /// only respells them.
    void rename_table_readers(const std::string& from, const std::string& to) const;
    /// After the physical move and the caller's registrations: queues the owners of every kept rectangle the edit
    /// moved cells inside for a cycle check.
    void finish_structural_edit() const;
    /// Drops every learned (dynamic-reference) edge.
    void drop_learned_dependencies() const;
    /// Returns the registered authored dependencies of `cell`.
    ExtractedDeps registered_static_dependencies(CellNodeId cell) const;

   private:
    friend class RecalcEngine;
    friend class ::formulon::Workbook;
    explicit LockedMutator(RecalcEngine& engine) noexcept : engine_(engine) {}

    RecalcEngine& engine_;
  };

  /// Re-analyses the formula at `cell` and updates the dep graph / volatile
  /// tracker. Drops every previous outgoing edge of `cell` first, so
  /// repeated calls are idempotent. `workbook` is read-only here — it is
  /// only consulted to resolve sheet qualifiers via
  /// `Workbook::sheet_index_by_name`.
  void register_formula(CellNodeId cell, const parser::AstNode& ast, const Workbook& workbook);

  /// Drops every edge owned by `cell` and removes it from the volatile
  /// tracker. Safe to call on a cell that was never registered (no-op).
  void unregister_formula(CellNodeId cell);

  /// Locking forms of `LockedMutator::rekey_for_structural_edit` / `finish_structural_edit`.
  std::vector<CellNodeId> rekey_for_structural_edit(std::uint16_t sheet_id, const StructuralEdit& edit,
                                                    const std::vector<CellNodeId>& reregister,
                                                    const std::vector<CellNodeId>& rewritten);
  void finish_structural_edit();
  /// Locking forms of `LockedMutator::dependents_of_names` / `dependents_of_tables`.
  std::vector<CellNodeId> dependents_of_names(const std::vector<NameRefKey>& names) const;
  std::vector<CellNodeId> dependents_of_tables(const std::vector<std::string>& tables) const;

  /// One sorted line per registered fact: authored and footprint edges (a range node named by its rectangle),
  /// rectangles with their owners, referenced cells, volatiles, spill producers, external-name and
  /// thread-affine callers, 3-D span owners, name and table records and this-row readers. Two engines that registered
  /// the same formulas at the same cells agree on it, whatever order or history built them.
  std::string structural_digest_for_testing() const;

  /// Drops only the outgoing dep-graph edges of `cell` (the cells it
  /// reads) and removes it from the volatile tracker. Incoming edges —
  /// the cells that read `cell` — are preserved so existing dependents
  /// keep their wiring. Used by `Workbook::set_cell_value` when a formula
  /// cell is overwritten with a literal: dependents must continue to
  /// re-evaluate against the new literal value.
  /// `registered_formula_removed` is true when `cell` held a registered formula; it advances the graph revision.
  /// `text` says whether the cell keeps formula text, which decides its formula membership.
  /// `sheet` is the cell's sheet before the write that replaces the formula.
  void clear_cell_dependencies(CellNodeId cell, bool registered_formula_removed, FormulaText text, const Sheet& sheet);

  /// Marks `cell` as dirty for the next `recalc()` pass. Idempotent.
  void mark_dirty(CellNodeId cell);

  /// Recalculates the dirty cells of `workbook`.
  ///
  /// With `CyclePass::kRun` and iteration enabled, iterative cycles are marked dirty before the pass.
  /// The pass proceeds in five phases:
  ///   1. Seed the dirty set with every volatile cell so they re-execute
  ///      regardless of upstream changes.
  ///   2. BFS-propagate dirtiness via `DepGraph::dependents_of` until no new
  ///      cells are added.
  ///   3. Compute Tarjan SCCs of the dirty subgraph. Tarjan emits leaves
  ///      first, which is exactly the order the evaluator wants (a cell's
  ///      dependencies are evaluated before the cell itself).
  ///   4. Walk the SCC list and evaluate every component whose intersection
  ///      with the dirty set is non-empty. Singleton SCCs without a
  ///      self-loop run through the tree walker. Cyclic SCCs run the
  ///      iterative solver when enabled. Otherwise, confirmed cycle
  ///      members and their value readers retain prior values.
  ///   5. Clear the dirty set.
  ///
  /// Returns `RecalcStats` describing the pass. The engine never propagates
  /// errors out of `recalc()`; bad formulas surface as Excel error sentinels
  /// in the cell store. The `Expected` return slot is reserved for future
  /// cancellation / resource-limit failures.
  Expected<RecalcStats, Error> recalc(Workbook& workbook, const FunctionRegistry& registry, CyclePass pass);

  /// Recalculates only those dirty cells whose final result is required to
  /// produce correct values within the supplied viewport rectangle.
  ///
  /// Computes the dependency closure backward from the viewport: every cell
  /// transitively reachable from a viewport cell via the dependency graph is
  /// included; cells outside that closure are skipped even if they are
  /// otherwise dirty. Volatile cells inside the closure are still
  /// recomputed every call. Cells outside the closure remain dirty; a
  /// subsequent full `recalc()` (or a `partial_recalc` whose closure
  /// overlaps them) will visit them.
  ///
  /// Edge cases:
  ///   * Empty viewport (`first_row > last_row` or `first_col >
  ///     last_col`): no-op, returns `RecalcStats{}` with all zero counts.
  ///   * Viewport extending beyond a sheet's bounds: silently clamped to
  ///     the populated cells inside the rectangle.
  ///   * Out-of-range `sheet_id`: no-op, returns `RecalcStats{}`.
  ///   * Cycles inside the closure follow the same calculation rules as
  ///     `recalc()`.
  ///
  /// Threading: this method runs on the calling thread, holding the same
  /// invariants as `recalc()`. Future revisions may dispatch the closure
  /// through the parallel scheduler; today the contract is single-threaded.
  Expected<RecalcStats, Error> partial_recalc(Workbook& workbook, const FunctionRegistry& registry,
                                              const SheetCellRange& viewport);

  /// Evaluates the formula at `cell` once from the values its precedents
  /// hold, pending ones included, as manual calculation does at entry. A
  /// cell that reads itself reads its own prior value. Nothing settles: the
  /// cell and its dependents stay dirty for the next recalc, and spill
  /// anchors the commit released are marked dirty too. The caller refuses
  /// re-entry from a recalc or a host function callback first.
  Expected<void, Error> evaluate_entered_cell(Workbook& workbook, const FunctionRegistry& registry, CellNodeId cell);

  // ------------------------------------------------------------------------
  // Test / debug accessors. Const-only so external code cannot mutate the
  // engine's internal state without going through the public API.
  // ------------------------------------------------------------------------

  /// Returns the current dependency graph. Lifetime is tied to the engine.
  /// The evaluator also reads it, without the engine mutex, to tell whether
  /// a self-referencing rectangle closes a cycle through other cells; the
  /// graph is not mutated while cells are being evaluated.
  const DepGraph& dep_graph() const noexcept { return graph_; }

  /// Returns the cells `cell` reads through a compact rectangle dependency.
  ///
  /// Rectangles above `kMaxMaterializedDependencyCells` never become graph
  /// edges, so a formula-audit consumer that walks `dep_graph()` alone would
  /// not see them at all. The expansion is clipped by
  /// `Sheet::populated_extent` and reports only coordinates that hold content
  /// (stored value / formula, or a committed spill), so a whole-column
  /// reference on a sparse sheet costs the sheet's real content rather than
  /// its 1,048,576 potential cells. Returns an empty vector when `cell` owns
  /// no compact rectangle.
  std::vector<CellNodeId> compact_range_precedents_of(CellNodeId cell, const Workbook& workbook) const;

  /// Returns the formulas that read `cell` through a compact rectangle
  /// dependency — the reverse direction of `compact_range_precedents_of`,
  /// and equally invisible in `dep_graph()`. Order is unspecified;
  /// duplicates are removed.
  std::vector<CellNodeId> compact_range_dependents_of(CellNodeId cell) const;

  /// Whether the last calculation recorded a cycle member or reader.
  bool has_cycle_state() const;

  /// Checks whether assigning `deps` to the target rectangle can close a cycle.
  bool write_closes_cycle(const Workbook& workbook, std::uint32_t sheet_id, std::uint32_t first_row,
                          std::uint32_t first_col, std::uint32_t last_row, std::uint32_t last_col,
                          const ExtractedDeps& deps) const;

  /// Consumes registered formula candidates and reports whether any lies on a cycle.
  bool resolve_closure_candidates();

  /// Drops registered formula candidates without examining them.
  void discard_closure_candidates();

  /// Number of graph-search and overflow-Tarjan visits used for cycle closure.
  std::uint64_t closure_visits() const;

  /// Number of edit-path dirty-mark calls.
  std::uint64_t dirty_mark_count() const;

  /// Number of observer-index probes an edited formula cell made; none while
  /// no formula reads ISFORMULA / FORMULATEXT.
  std::uint64_t observer_lookup_count() const;

  /// Number of full Tarjan passes used to seed iterative members.
  std::uint64_t explicit_cycle_tarjan_runs() const;

  /// Schedules failures for the next `count` calculation attempts.
  void inject_calc_failures_for_testing(std::uint32_t count);

  /// Consumes one injected calculation failure, if any.
  bool consume_calc_failure_for_testing();
  /// Returns the current volatile tracker.
  const VolatileTracker& volatiles() const noexcept { return volatiles_; }
  /// Returns the current dirty set (post-recalc this is empty).
  const DirtySet& dirty() const noexcept { return dirty_; }

  /// Replaces the iterative-calc options. Default state matches Excel's
  /// out-of-the-box settings (iterative calc disabled, 100 iterations,
  /// 0.001 max change). Callers flip `enabled = true` to opt circular
  /// SCCs into fixed-point resolution; the next `recalc()` pass picks up
  /// the new options.
  ///
  /// `max_iterations` runs verbatim, `0` meaning no pass. A host that needs
  /// to bound the work installs `set_iterative_progress`, which is consulted
  /// after every pass and can abort.
  void set_iterative_options(IterativeOptions opts) noexcept {
    if (!opts.runs_passes()) {
      iterative_members_.clear();
      iterative_members_revision_.reset();
    }
    iterative_ = opts;
  }

  /// Returns the active iterative-calc options.
  const IterativeOptions& iterative_options() const noexcept { return iterative_; }

  /// The cells of sheet `sheet_id` in a cycle the last evaluation of their
  /// component left unresolved, row-major. Empty while iterative calculation
  /// is enabled, as Excel then reports no circular reference.
  std::vector<CellNodeId> unresolved_cycle_cells(std::uint32_t sheet_id) const;

  /// Appends a sheet's cycle members and value readers in address order.
  void cycle_mark_cells(std::uint32_t sheet_id, std::vector<CellNodeId>* out) const;

  /// Preserves circular-reference state across a substituted data-table calculation.
  class FreezeCycleState {
   public:
    explicit FreezeCycleState(RecalcEngine& engine);
    ~FreezeCycleState();

    FreezeCycleState(const FreezeCycleState&) = delete;
    FreezeCycleState& operator=(const FreezeCycleState&) = delete;

   private:
    RecalcEngine& engine_;
    std::unordered_set<CellNodeId, CellNodeIdHash> members_;
    std::unordered_map<CellNodeId, ReaderKind, CellNodeIdHash> readers_;
  };

  /// Keeps the pre-computation state of a data-table computation: with
  /// iteration off, each formula cell is captured before the scope first
  /// changes it, and every recalc inside the scope freezes and restores a
  /// cycle cell from that capture.
  class LendCyclePriors {
   public:
    LendCyclePriors(RecalcEngine& engine, const Workbook& workbook);
    ~LendCyclePriors();

    LendCyclePriors(const LendCyclePriors&) = delete;
    LendCyclePriors& operator=(const LendCyclePriors&) = delete;

    /// Captures `cell` before the table writes it, unless already captured.
    void capture_input(CellNodeId cell);

   private:
    RecalcEngine& engine_;
    const Workbook& workbook_;
    DynamicReadLog priors_;
  };

  /// True when the next plain pass evaluates `cell`: it is a stale seed
  /// (`is_stale_seed_locked`), or a cell it reads, directly or through other
  /// cells, changed. A volatile or marked cell does not make its readers
  /// stale; a reader joins only through its own mark. Reads state only;
  /// nothing is recalculated.
  bool awaits_recalc(CellNodeId cell) const;

  /// Every cell for which `awaits_recalc` holds, computed in one forward
  /// walk from the changed cells over the cells that read them. Virtual range
  /// nodes are walked through but not reported. Reads state only.
  std::unordered_set<CellNodeId, CellNodeIdHash> stale_cells() const;

  /// The changed cells and every cell that reads one, directly or through
  /// other cells. Reads state only.
  std::unordered_set<CellNodeId, CellNodeIdHash> changed_closure() const;

  /// The cells Excel stores as recalculated on open even in a fully
  /// calculated workbook: every volatile cell, every formula whose last
  /// evaluation read one or such a formula, and every stale cell that reads
  /// one through its static references. Reads state only.
  std::unordered_set<CellNodeId, CellNodeIdHash> volatile_closure() const;

  /// Logs host function callback failures. A recalc reports the first
  /// failure of each function as it happens (cell, function, diagnostic) and
  /// one count of that function's further failures when it ends; a failure
  /// noted outside a recalc is not logged. `note` may be called from worker
  /// threads.
  class HostFailureLog {
   public:
    /// Opens a report; a nested open joins the outermost one.
    void begin();
    /// Records `failures` (> 0) failed invocations of `function` while
    /// evaluating `sheet`!`cell`; `message` is the first one's diagnostic.
    /// Ignored while no report is open.
    void note(std::string_view function, std::string_view sheet, std::string_view cell, std::uint32_t failures,
              std::string_view message);
    /// Closes a report; the outermost close logs each function's count of
    /// further failures.
    void end();

    /// Opens a report for its lifetime: around a recalc, one data-table
    /// settle, one ad-hoc or CF evaluation, or one validation check.
    class Scope {
     public:
      explicit Scope(HostFailureLog& log) : log_(&log) { log_->begin(); }
      /// The report of `workbook`'s engine; nothing when `workbook` is null.
      explicit Scope(const Workbook* workbook);
      ~Scope() {
        if (log_ != nullptr) {
          log_->end();
        }
      }
      Scope(const Scope&) = delete;
      Scope& operator=(const Scope&) = delete;
      Scope(Scope&&) = delete;
      Scope& operator=(Scope&&) = delete;

     private:
      HostFailureLog* log_;
    };

   private:
    struct Entry {
      std::string function;
      std::uint64_t further = 0;
    };
    std::mutex lock_;
    std::uint32_t depth_ = 0;
    std::vector<Entry> entries_;
  };

  /// The host function failure log of the evaluation in progress.
  HostFailureLog& host_failure_log() const noexcept { return host_failures_; }

  /// Installs a progress callback for the iterative solver.
  ///
  /// The callback is invoked once per Gauss-Seidel sweep with the
  /// 1-based iteration index, the maximum residual observed during the
  /// sweep, and the configured iteration cap. Returning `false` aborts
  /// the in-flight solve; the recalc accounting then treats the SCC the
  /// same way it treats an iteration-limit exhaustion (members tallied
  /// in `cycle_cells`). Pass `nullptr` to clear the callback.
  ///
  /// `user_data` is forwarded verbatim to every invocation. The engine
  /// does not take ownership; the caller must keep it alive across
  /// every recalc that may consult the callback.
  ///
  /// **Re-entrancy**: the callback MUST NOT call back into any
  /// `RecalcEngine` (`recalc`, `partial_recalc`) or `Workbook` recalc
  /// API on the same thread. The engine guards against accidental
  /// re-entry by surfacing `kGraphRecalcReentrant` from the inner call
  /// (no deadlock, no cell-store corruption), but the caller's own state
  /// is the safe place to mutate from a callback. Cell mutation
  /// (`set_cell_formula`, etc.) issued from the callback is also
  /// unsupported and races with the engine's in-flight bookkeeping.
  void set_iterative_progress(IterativeProgressCb cb, void* user_data) noexcept {
    progress_cb_ = cb;
    progress_user_data_ = user_data;
  }

  /// Whether the progress callback asked to abort during the last
  /// `recalc`, `partial_recalc` or parallel pass.
  bool progress_aborted() const noexcept { return progress_aborted_; }

  /// Whether the last pass run with `CyclePass::kRun` iterated a cycle.
  bool explicit_pass_ran_cycles() const noexcept { return explicit_pass_ran_cycles_; }

 private:
  // The parallel scheduler reads `graph_` / `volatiles_` and mutates
  // `dirty_` / `arena_` via the same algorithm as `recalc()`. Granting
  // friendship rather than widening the public surface keeps the
  // single-threaded contract intact for every other caller.
  friend Expected<void, Error> recalc_parallel_impl(Workbook&, const FunctionRegistry&, const SchedulerConfig&,
                                                    SchedulerStats*, RecalcEngine&, CyclePass);

  // `Workbook` mutators (`set_cell_value`, `set_cell_formula`, the
  // row/col edit helpers, `remove_sheet`) issue several engine operations
  // back-to-back and must hold `mutex_` for the entire compound sequence
  // so a concurrent `recalc_parallel` does not observe a half-applied
  // mutation. The friendship lets those mutators take `mutex_` once and
  // call the `*_locked` helpers directly through `LockedMutator`,
  // instead of round-tripping through the public API and re-acquiring
  // the lock between every call.
  friend class ::formulon::Workbook;
  friend class HostTokenStore;
  friend class EvalState;
  friend struct CycleReadTrace;

  // `Workbook` reaches the locked-mutator facade and the engine mutex
  // through these accessors; they are intentionally private so the rest
  // of the codebase keeps going through the public `recalc()` /
  // `register_*` surface. The friend grant above lets `Workbook`
  // mutators call them when they need a single critical section across
  // multiple engine operations plus a `Sheet` write.
  LockedMutator locked_mutator() noexcept { return LockedMutator(*this); }
  std::mutex& mutex_for_compound_mutation() noexcept {
    // A host function callback must not reach a mutating engine entry.
    assert(!detail::g_in_host_callback);
    return mutex_;
  }

  // Internal helpers that assume `mutex_` is already held. Public
  // counterparts above lock and delegate; the scheduler reaches them
  // through friend access after taking `mutex_` itself.
  void register_formula_locked(CellNodeId cell, const parser::AstNode& ast, const Workbook& workbook);
  void unregister_formula_locked(CellNodeId cell);
  std::vector<CellNodeId> rekey_for_structural_edit_locked(std::uint16_t sheet_id, const StructuralEdit& edit,
                                                           const std::vector<CellNodeId>& reregister,
                                                           const std::vector<CellNodeId>& rewritten);
  void finish_structural_edit_locked();
  /// Records `cell` for the next closure search, or gives up on candidates past the cap.
  void note_closure_candidate_locked(CellNodeId cell);
  void clear_cell_dependencies_locked(CellNodeId cell, bool registered_formula_removed, FormulaText text,
                                      const Sheet& sheet);
  void mark_dirty_locked(CellNodeId cell);
  void mark_range_dependents_dirty_locked(CellNodeId cell);
  void mark_range_dependents_dirty_locked(const CellRangeDependency& range);
  /// Wakes the readers observing `cell`, or its whole legacy array block when
  /// `sheet` (the cell's sheet, before any write to it) holds one anchored there.
  void mark_observers_dirty_locked(CellNodeId cell, const Sheet* sheet);
  bool should_count_dirty_mark_locked() const noexcept;
  /// Counts one edit-driven dirty mark unless marks are uncounted on this thread.
  void count_dirty_mark_locked() noexcept;
  void reset_graph_locked();
  std::vector<CellNodeId> dependents_of_names_locked(const std::vector<NameRefKey>& names) const;
  std::vector<CellNodeId> dependents_of_tables_locked(const std::vector<std::string>& tables) const;
  /// Takes the cycle state while the engine lock is held.
  std::vector<CycleCellState> take_cycle_state_locked();
  /// Replaces cycle state while the engine lock is held.
  void install_cycle_state_locked(std::vector<CycleCellState> state);
  /// Reconstructs cycle state from marked formulas and their static dependencies.
  void install_loaded_cycle_state_locked(const std::unordered_set<CellNodeId, CellNodeIdHash>& marked);
  Expected<RecalcStats, Error> recalc_locked(Workbook& workbook, const FunctionRegistry& registry, CyclePass pass);
  Expected<RecalcStats, Error> partial_recalc_locked(Workbook& workbook, const FunctionRegistry& registry,
                                                     const SheetCellRange& viewport);

  /// `LockedMutator::check_room_for_pass` while the engine lock is held.
  Expected<void, Error> check_room_for_pass_locked(std::size_t formulas, bool whole, bool parallel) const;
  /// The same question for `partial_recalc` over `viewport`, a valid rectangle.
  Expected<void, Error> check_room_for_viewport_locked(const SheetCellRange& viewport) const;

  /// Rebuilds the spill-footprint-derived portion of the graph from one
  /// snapshot of every sheet's committed spill rectangles. The caller holds
  /// `mutex_`; each sheet lock is acquired only while copying geometry, and
  /// graph mutation happens after those snapshots have been released.
  DepGraph::DependencyDelta reconcile_spill_dependencies_locked(const Workbook& workbook);

  /// Learns a dynamic-reference edge to each spill that has come to cover
  /// part of a rectangle a reader last read (`learned_ranges_`) and returns
  /// the new edges: the reader has not read those cells yet. Runs after
  /// `DynamicReadPass::end_wave` and before the wave's cells leave the dirty
  /// set, with `mutex_` held.
  std::vector<DepGraph::Edge> learn_grown_spills_locked(const Workbook& workbook);

  /// Marks the dependent end of each edge dirty. The caller holds `mutex_`.
  void mark_edges_dirty_locked(const std::vector<DepGraph::Edge>& edges);

  /// Consumes candidates while `mutex_` is held.
  bool resolve_closure_candidates_locked();

  /// Drops the registered formula candidates and the overflow mark while `mutex_` is held.
  void clear_closure_candidates_locked();

  /// Checks the graph for a cycle while `mutex_` is held.
  bool has_graph_cycle_locked(bool count_visits = false) const;

  /// Checks one formula's registered graph path for a cycle while locked; `cleared` holds nodes already shown to lie
  /// on no cycle, which the search does not walk through.
  bool candidate_closes_cycle_locked(CellNodeId candidate,
                                     const std::unordered_set<CellNodeId, CellNodeIdHash>& cleared) const;

  /// Alternates dependent and precedent walks until they meet or one is exhausted, never entering `cleared` nodes.
  bool closure_search_locked(const std::vector<CellNodeId>& targets, const std::vector<CellNodeId>& dependencies,
                             const std::unordered_set<CellNodeId, CellNodeIdHash>* cleared = nullptr) const;

  /// Returns the static dependency vectors currently registered for `cell`.
  ExtractedDeps registered_static_dependencies_locked(CellNodeId cell) const;

  /// Marks the members of every iterative cycle dirty. The caller holds `mutex_`.
  void begin_explicit_cycle_pass_locked();

  /// Propagates dirtiness from the changed cells through reverse edges, then
  /// marks every volatile cell and every formula on the volatile chain for
  /// evaluation without its readers (counting the volatiles into
  /// `*volatile_cells` when non-null). Visits only cells inside `closure` when
  /// non-null. The caller holds `mutex_`.
  void seed_dirty_locked(const std::unordered_set<CellNodeId, CellNodeIdHash>* closure, std::uint32_t* volatile_cells);
  /// Marks every range node a seed-only cell feeds (inside `closure` when non-null) as a seed too, so a cycle
  /// through the range stays whole in the dirty subgraph. The caller holds `mutex_`.
  void mark_seed_ranges_locked(const std::unordered_set<CellNodeId, CellNodeIdHash>* closure);

  /// The dirty cells (inside `closure` when non-null), sorted by `sort_cell_ids` so a wave can test membership
  /// without a second hash set. The caller holds `mutex_`.
  std::vector<CellNodeId> dirty_cells_in_order_locked(
      const std::unordered_set<CellNodeId, CellNodeIdHash>* closure) const;

  /// Pushes every dependent, at any depth, of the cells in `walk`. The caller holds `mutex_`.
  void follow_dependents_locked(CellWorklist& walk) const;

  /// The cells the next pass evaluates whatever they read: a dirty cell,
  /// and, while any cell is dirty, a volatile one or a formula on the
  /// volatile chain. The caller holds `mutex_`.
  bool is_stale_seed_locked(CellNodeId cell) const;
  /// `stale_cells` with `mutex_` held by the caller.
  std::unordered_set<CellNodeId, CellNodeIdHash> stale_cells_locked() const;

  /// The cells reachable over dependent edges from the changed cells
  /// (`from_dirty`, seed-only marks left out) and the volatile ones
  /// (`from_volatiles`), seeds included and virtual range nodes left out.
  /// The caller holds `mutex_`.
  std::unordered_set<CellNodeId, CellNodeIdHash> dependent_closure_locked(bool from_dirty, bool from_volatiles) const;

  /// Replaces the learned dynamic-reference edges of every reader `log`
  /// saw (once per recalc call, tracked in `refreshed`) with edges to the
  /// formula cells and spill anchors its reads covered, and returns the
  /// readers whose read was stale: a target committed at or after the
  /// reader in this wave (itself included), or, for a partial recalc with
  /// `closure`, a target left dirty. Reads between members of one
  /// iteratively solved component are exempt.
  std::vector<CellNodeId> reconcile_dynamic_reads_locked(const Workbook& workbook, const DynamicReadLog& log,
                                                         const std::unordered_set<CellNodeId, CellNodeIdHash>* closure,
                                                         std::unordered_set<CellNodeId, CellNodeIdHash>& refreshed);

  /// Forgets the learned dynamic-reference edges of every cyclic component
  /// in `sccs` that closes through a dynamic-only edge, so a cycle learned
  /// in an earlier recalc is re-derived from what the formulas read now.
  /// Returns whether anything was forgotten.
  bool drop_dynamic_only_cycles_locked(const ComponentList& sccs);

  /// Per-call state of OFFSET / INDIRECT read learning, shared by every
  /// recalc driver: the wave's read log, the readers whose learned edges
  /// this call already replaced, evaluation ordinals, and the stale readers
  /// the last wave found.
  class DynamicReadPass {
   public:
    DynamicReadPass(RecalcEngine& engine, const Workbook& workbook);

    DynamicReadLog& log() noexcept { return log_; }
    std::uint64_t next_ordinal() noexcept { return next_ordinal_++; }

    /// Keeps a cell with a final frozen value out of subsequent waves.
    void freeze_cell(CellNodeId cell) { frozen_.insert(cell); }
    /// Drops the retries a discard's restore queued, from index `queued_before` on, for `cells`.
    void discard_spill_retries(detail::SpillReleaseQueue& queue, std::size_t queued_before,
                               const std::vector<CellNodeId>& cells);
    /// Removes frozen cells that became dirty during wave setup.
    void prune_frozen_from_wave(std::vector<CellNodeId>& nodes);
    /// Drains the queue, retaining retries of cells that are not frozen.
    std::vector<CellNodeId> take_spill_retries(detail::SpillReleaseQueue& queue);

    /// On the call's first wave, keeps the pre-recalc values a cycle through
    /// a dynamic read restores, forgets learned cycles made of dynamic-only
    /// edges and re-derives `sccs` over `nodes` when it did. Every recalc
    /// driver calls it before evaluating.
    void settle_sccs(ComponentList& sccs, const std::vector<CellNodeId>& nodes);

    /// Ends a wave: learns its reads and returns the stale readers (see
    /// `reconcile_dynamic_reads_locked`, which takes `closure`).
    const std::vector<CellNodeId>& end_wave(const std::unordered_set<CellNodeId, CellNodeIdHash>* closure,
                                            const FunctionRegistry* registry = nullptr);

    /// Seeds a partial-recalc closure with candidate spill producers learned
    /// from a previous dynamic-read wave. The candidate relationship is
    /// intentionally ephemeral: only the exact spill footprint discovered
    /// after evaluation is installed in the persistent graph.
    bool seed_pending_candidates(const FunctionRegistry& registry, CellWorklist& closure);

    /// Marks the readers the last `end_wave` found stale dirty.
    void mark_stale_dirty();

   private:
    using CandidateSet = std::unordered_set<CellNodeId, CellNodeIdHash>;
    using CandidatePairs = std::unordered_map<CellNodeId, CandidateSet, CellNodeIdHash>;

    /// Finds indexed potential producers that could cover the runtime reads
    /// observed in this partial wave. This deliberately does not add graph
    /// edges: each pair is attempted once, retained as a temporary closure
    /// seed for later waves of this partial call, and learned by the normal
    /// exact-footprint pass only when a real spill commits.
    void discover_pending_candidates(const FunctionRegistry& registry,
                                     const std::unordered_set<CellNodeId, CellNodeIdHash>& closure);

    RecalcEngine& engine_;
    const Workbook& workbook_;
    DynamicReadLog log_;
    std::unordered_set<CellNodeId, CellNodeIdHash> refreshed_;
    std::vector<CellNodeId> stale_;
    std::unordered_set<CellNodeId, CellNodeIdHash> frozen_;
    CandidatePairs pending_candidates_;
    CandidatePairs attempted_candidates_;
    std::uint64_t next_ordinal_ = 0U;
    bool first_wave_ = true;
  };

  /// What every evaluation site of one serial recalc call shares.
  /// `oom_message` is that driver's arena-exhaustion error text.
  struct SerialEvalPass {
    Workbook& workbook;
    const FunctionRegistry& registry;
    DynamicReadPass& dynamic;
    SpillReleaseCallback release_callback;
    detail::SpillReleaseQueue* release_queue;
    RecalcStats& stats;
    const char* oom_message;
    Arena& arena;
    const std::unordered_set<CellNodeId, CellNodeIdHash>& observed;
  };

  /// Evaluates the formula at `cell` outside any cycle and commits its
  /// result; a cell with no formula is left alone.
  Expected<void, Error> evaluate_formula_cell_locked(const SerialEvalPass& pass, CellNodeId cell,
                                                     std::optional<std::uint64_t> component_ordinal = std::nullopt);

  /// Settles a cyclic component by its reads (iterative calc off) or runs
  /// the iterative solver (on). A solve that exhausts the arena fails with
  /// `iterative_oom_message`.
  Expected<void, Error> evaluate_cyclic_component_locked(const SerialEvalPass& pass, ComponentCells component,
                                                         const char* iterative_oom_message);

  /// Condenses the dirty `nodes`, sorted by `sort_cell_ids`, into strongly
  /// connected components in reverse-topological order, settling dynamic-read
  /// cycles and fusing iterative components when iteration is enabled. The
  /// caller holds `mutex_`.
  ComponentList condense_dirty_locked(DynamicReadPass& dynamic, const Workbook& workbook,
                                      std::vector<CellNodeId>& nodes,
                                      std::unordered_set<CellNodeId, CellNodeIdHash>* observed);

  /// With `IterativeOptions::holds_cycle_closure`, removes from `nodes` the
  /// non-member cells downstream of a cycle, at any depth, unmarks them dirty
  /// and records them as blocked readers, so they keep their values. Recomputes
  /// `sccs` when anything was removed.
  void hold_cycle_closure_locked(ComponentList* sccs, std::vector<CellNodeId>& nodes);

  /// With `IterativeOptions::holds_cycle_closure`, holds every cell downstream of `reader`, a reader whose dynamic
  /// read met a held cycle cell during this wave: the rest of the wave leaves them unevaluated, and they are recorded
  /// as blocked readers so later waves hold them too.
  void hold_reader_downstream_locked(CellNodeId reader);

  /// Whether an iteration-disabled wave needs the calling-thread evaluator.
  bool cycle_state_needs_caller_locked(const ComponentList& sccs) const;

  /// Captures `cell` into the lent store before a recalc first evaluates it;
  /// a no-op outside a `LendCyclePriors` scope or with iteration on. Calling
  /// thread only.
  void capture_lent_prior_locked(const Workbook& workbook, CellNodeId cell);

  /// Evaluates every component of `sccs` (reverse-topological order) that has
  /// a dirty member, restricted to `closure` when non-null. `condensed` is the
  /// sorted dirty cells `sccs` was condensed from. Singletons go through
  /// `evaluate_formula_cell_locked`, cycles through
  /// `evaluate_cyclic_component_locked` with `iterative_oom_message`. Dirty
  /// cells (inside `closure`, when non-null) no walked component covered are
  /// then evaluated individually.
  Expected<void, Error> evaluate_dirty_components_locked(const SerialEvalPass& pass, const ComponentList& sccs,
                                                         const std::vector<CellNodeId>& condensed,
                                                         const std::unordered_set<CellNodeId, CellNodeIdHash>* closure,
                                                         const char* iterative_oom_message);

  /// Ends one wave of a full recalc: reconciles spill dependencies, queues the
  /// dependency and release retries, and enforces the wave budget. Returns true
  /// when the dirty set was rebuilt for another wave, false when the pass is
  /// complete; `budget_detail` is the context of the budget-exceeded error.
  Expected<bool, Error> finish_wave_locked(Workbook& workbook, DynamicReadPass& dynamic,
                                           detail::SpillWaveBudget& wave_budget,
                                           detail::SpillReleaseQueue& release_queue, const char* budget_detail);

  /// Dirties each release anchor, its direct dependents and the owners of
  /// compact ranges covering it, so the next wave re-runs them in order.
  void mark_spill_release_wave_locked(const std::vector<CellNodeId>& anchors);

  /// Keeps the release anchors a pass still holds when it ends early dirty for the next one. Destroyed under `mutex_`,
  /// before `dynamic` and `queue`.
  class KeepSpillReleases {
   public:
    KeepSpillReleases(RecalcEngine& engine, DynamicReadPass& dynamic, detail::SpillReleaseQueue& queue)
        : engine_(engine), dynamic_(dynamic), queue_(queue) {}
    ~KeepSpillReleases() { engine_.mark_spill_release_wave_locked(dynamic_.take_spill_retries(queue_)); }
    KeepSpillReleases(const KeepSpillReleases&) = delete;
    KeepSpillReleases& operator=(const KeepSpillReleases&) = delete;

   private:
    RecalcEngine& engine_;
    DynamicReadPass& dynamic_;
    detail::SpillReleaseQueue& queue_;
  };

  /// Tests confirmed members and readers while the caller holds the engine lock.
  bool cycle_hit_locked(CellNodeId cell) const;
  bool cycle_hit_in_range_locked(std::uint16_t sheet_id, const DeclaredRect& rect) const;
  /// The chain a recalc evaluation tests its reads against, or null while no cell is volatile or marked: a reader
  /// marked before the last volatile cell went still drops its mark when it is next evaluated.
  const RecalcEngine* volatile_hits_observer_locked() const noexcept {
    return volatiles_.empty() && volatile_reads_.empty() ? nullptr : this;
  }
  /// Records whether `cell`'s evaluation read a cycle: a hit keeps it as a reader of `kind`, a miss drops it.
  void note_cycle_read_locked(CellNodeId cell, bool hit, ReaderKind kind);
  /// Records whether `cell`'s committed evaluation read the volatile chain; a volatile cell stays on it.
  void note_volatile_read_locked(CellNodeId cell, bool hit);
  /// Tests the volatile chain while the caller holds the engine lock.
  bool volatile_hit_locked(CellNodeId cell) const { return volatile_reads_.contains(cell); }
  bool volatile_hit_in_range_locked(std::uint16_t sheet_id, const DeclaredRect& rect) const {
    return volatile_reads_.any_in(sheet_id, rect);
  }

  /// Calls `fn` with each cyclic component of the condensation of `nodes`.
  template <typename Fn>
  void for_each_cyclic_component(const std::vector<CellNodeId>& nodes, Fn&& fn) const {
    for (const ComponentCells component : graph_.tarjan_scc_subset(nodes)) {
      if (is_cyclic_component(component, graph_)) {
        fn(component);
      }
    }
  }

  /// Includes the members of SCCs that close through a learned dynamic edge.
  void add_dynamic_cycle_members_locked(ComponentCells component, std::vector<CellNodeId>& members) const;
  /// Drops `cell` from the cycle members, readers and kept cells.
  void erase_cycle_state_locked(CellNodeId cell);
  /// Empties the cycle members, readers and kept cells.
  void clear_cycle_state_locked();
  /// Replaces cycle state for `component` with its confirmed members and marked readers.
  void note_component_cycle_state_locked(ComponentCells component, const std::vector<CellNodeId>& members,
                                         const std::vector<CellNodeId>& marked_readers);

  // Serialises every mutating access to `graph_`, `volatiles_`, `dirty_`,
  // and `arena_`. Held for the full duration of each public entry; the
  // parallel scheduler also acquires it once at recalc entry.
  mutable std::mutex mutex_;
  /// Borrowed from Workbook. Engine destruction never accesses the store.
  HostTokenStore* host_tokens_ = nullptr;
  // Registration history is intentionally sticky: graph resets and formula
  // unregistration do not make a later sheet/name mutation safe to skip.
  bool has_ever_registered_formula_ = false;

  DepGraph graph_;
  // Compact rectangle dependencies (whole-row / whole-column references and
  // every bounded rectangle above `kMaxMaterializedDependencyCells`). Unlike
  // `graph_`, this stores one interned rectangle per authored range rather
  // than one edge per cell.
  RangeDepIndex range_dependencies_;
  // Rectangles ISFORMULA / FORMULATEXT read for their formulas, owned by the
  // reader. No graph edge: a formula edit inside one marks its owners dirty.
  RangeDepIndex observers_;
  // Rectangles a non-volatile reader's run-time reads resolved to at its last evaluation, owned by the reader and
  // replaced each time it runs. No graph edge (dynamic-reference edges order it); a write inside one marks it dirty.
  RangeDepIndex learned_ranges_;
  /// The single cells formulas read, per sheet, each with the number of
  /// formula edges naming it. Spill reconciliation looks up the ones inside
  /// a committed spill to link each spilled cell to its anchor. Maintained
  /// only where a formula's authored edges are added or dropped.
  class ReferencedCellIndex {
   public:
    void add(CellNodeId cell);
    void remove(CellNodeId cell);
    void clear() noexcept { by_sheet_.clear(); }
    /// Moves the counts of the cells `relocation` relocates; it must remove none that is still referenced.
    void rekey(const CellRelocation& relocation);
    bool empty() const noexcept;
    bool references_sheet(std::uint16_t sheet_id) const noexcept {
      return sheet_id < by_sheet_.size() && !by_sheet_[sheet_id].empty();
    }
    /// Invokes `visit(row, col)` for every referenced cell of `sheet_id`
    /// inside the inclusive rectangle; cost follows the referenced cells in
    /// its rows, not its area.
    template <typename Visit>
    void for_each_in(std::uint16_t sheet_id, std::uint32_t first_row, std::uint32_t first_col, std::uint32_t last_row,
                     std::uint32_t last_col, Visit&& visit) const {
      if (sheet_id >= by_sheet_.size()) {
        return;
      }
      const std::map<std::uint64_t, std::uint32_t>& cells = by_sheet_[sheet_id];
      const auto end = cells.upper_bound(key(last_row, last_col));
      for (auto it = cells.lower_bound(key(first_row, first_col)); it != end; ++it) {
        const auto col = static_cast<std::uint32_t>(it->first & 0xFFFFFFFFULL);
        if (col >= first_col && col <= last_col) {
          visit(static_cast<std::uint32_t>(it->first >> 32U), col);
        }
      }
    }

   private:
    static constexpr std::uint64_t key(std::uint32_t row, std::uint32_t col) noexcept {
      return (static_cast<std::uint64_t>(row) << 32U) | col;
    }
    std::vector<std::map<std::uint64_t, std::uint32_t>> by_sheet_;
  };
  ReferencedCellIndex referenced_cells_;
  /// Drops `cell`'s authored single-cell edges from `referenced_cells_`;
  /// called before those edges are removed from the graph.
  void forget_referenced_cells_locked(CellNodeId cell);
  /// Drops the counts `cell`'s authored readers hold in `referenced_cells_`;
  /// called before `cell`'s node, and those readers' edges into it, leave the graph.
  void forget_reader_counts_locked(CellNodeId cell);
  /// Drops `cell`'s range, 3-D span, volatile and spill-producer registrations
  /// once its graph edges have been handled.
  void drop_cell_registrations_locked(CellNodeId cell);
  /// The per-formula tags a registration records from `ExtractedDeps`, keyed by the formula cell.
  struct FormulaTags {
    // Ref3D metadata is kept separately from cell/range edges so structural
    // edits can wake every owner whose shared coordinates read the edited
    // sheet, including spans reached through defined-name expansion.
    std::unordered_map<CellNodeId, std::vector<ThreeDSheetSpanDependency>, CellNodeIdHash> three_d_spans;
    // Formula cells with `ExtractedDeps::calls_external_name`.
    std::unordered_set<CellNodeId, CellNodeIdHash> external_name_callers;
    // Formula cells with `ExtractedDeps::calls_getpivotdata`.
    std::unordered_set<CellNodeId, CellNodeIdHash> pivot_data_readers;
    // Formula cells with `ExtractedDeps::host_thread_affine`; the parallel
    // scheduler runs their components on the calling thread.
    std::unordered_set<CellNodeId, CellNodeIdHash> host_thread_affine_cells;
    // `ExtractedDeps::names`, `tables` and `reads_this_row`, which a structural edit consults.
    ReaderKeyIndex name_readers;
    ReaderKeyIndex table_readers;
    std::unordered_set<CellNodeId, CellNodeIdHash> this_row_readers;

    /// Records the tags `deps` gives the formula at `cell`.
    void add(CellNodeId cell, const ExtractedDeps& deps);
    /// Drops every tag of `cell`.
    void erase(CellNodeId cell);
    void clear();
    /// Moves every tag as `relocation` moves its cell. Returns the new keys of the this-row readers that moved.
    std::vector<CellNodeId> rekey(const CellRelocation& relocation);
    /// Appends the `structural_digest_for_testing` lines of every tag.
    void append_digest(std::vector<std::string>& lines) const;
  };
  FormulaTags formula_tags_;
  SpillProducerIndex potential_spill_producers_;
  VolatileTracker volatiles_;
  // Volatile cells and the formulas whose last committed evaluation read the chain; parallel workers only read it.
  VolatileReadIndex volatile_reads_;
  // See `host_failure_log`; written from evaluation threads under its own lock.
  mutable HostFailureLog host_failures_;
  DirtySet dirty_;
  // Reused across `recalc()` calls so the bump-allocator's largest chunk
  // sticks around. `reset()` is invoked at the end of every pass.
  std::unique_ptr<Arena> arena_;
  // Iterative-calc knobs. Disabled by default.
  IterativeOptions iterative_;
  // Cells whose last component evaluation confirmed a cycle.
  std::unordered_set<CellNodeId, CellNodeIdHash> unresolved_cycle_cells_;
  std::unordered_map<CellNodeId, ReaderKind, CellNodeIdHash> cycle_readers_;
  // Cells `hold_reader_downstream_locked` holds for the rest of the current wave.
  std::unordered_set<CellNodeId, CellNodeIdHash> held_in_wave_;
  // Cycle cells kept at open and not calculated since; the explicit cycle pass skips them.
  std::unordered_set<CellNodeId, CellNodeIdHash> kept_cycle_cells_;
  // @limit: internal
  static constexpr std::size_t kMaxClosureCandidates = 1024U;
  std::unordered_set<CellNodeId, CellNodeIdHash> closure_candidates_;
  bool closure_overflow_ = false;
  // Kept rectangles a structural edit moved cells inside, whose owners `finish_structural_edit` checks for cycles.
  std::vector<std::uint32_t> rekeyed_ranges_;
  mutable std::uint64_t closure_visits_ = 0U;
  std::uint64_t dirty_mark_count_ = 0U;
  std::uint64_t observer_lookup_count_ = 0U;
  std::uint32_t injected_calc_failures_ = 0U;
  std::unordered_set<CellNodeId, CellNodeIdHash> iterative_members_;
  std::optional<std::uint64_t> iterative_members_revision_;
  std::uint64_t explicit_cycle_tarjan_runs_ = 0U;
  // Set while a `LendCyclePriors` scope is open.
  DynamicReadLog* lent_priors_ = nullptr;
  // Optional progress callback for the iterative solver. `nullptr`
  // disables it (the legacy contract). `progress_user_data_` is
  // forwarded verbatim to every invocation; the engine does not own it.
  IterativeProgressCb progress_cb_ = nullptr;
  void* progress_user_data_ = nullptr;
  // Set when a solve of the current pass was aborted by the callback.
  bool progress_aborted_ = false;
  bool explicit_pass_ran_cycles_ = false;
};

}  // namespace eval
}  // namespace formulon

#endif  // FORMULON_EVAL_RECALC_ENGINE_H_
