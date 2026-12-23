//
// Per-recalc record of the rectangles OFFSET / INDIRECT resolved to.
//
// A formula text cannot say which cells an OFFSET or INDIRECT reads, so the
// recalc engine observes the reads as the formulas run and learns graph
// edges from them after each wave. Every evaluated cell receives an
// ordinal in evaluation order; a reader whose target was committed at or
// after the reader's own ordinal read a value that was not final yet (or
// read itself) and has to be scheduled again behind the learned edge.
//
// The log also keeps the value a dynamic reader held before this recalc
// first overwrote it, which is what a cell that turns out to be circular
// shows again: Excel leaves a circular cell at its last value.
//
// Not thread-safe; the parallel scheduler evaluates every observed reader
// on its calling thread, so one log serves a whole pass. The workbook's
// sheet list cannot change during a recalc (every mutation takes the engine
// lock the pass holds), so a read's sheet is resolved when it is recorded.

#ifndef FORMULON_EVAL_DYNAMIC_READ_LOG_H_
#define FORMULON_EVAL_DYNAMIC_READ_LOG_H_

#include <cstddef>
#include <cstdint>
#include <limits>
#include <optional>
#include <string>
#include <string_view>
#include <unordered_map>
#include <unordered_set>
#include <utility>
#include <vector>

#include "eval/declared_rect.h"
#include "eval/dep_graph.h"
#include "eval/spill_committer.h"
#include "sheet_metadata.h"
#include "utils/arena.h"
#include "value.h"

namespace formulon {

class Sheet;
class Workbook;

namespace eval {

class VolatileTracker;
struct EvaluateCellOptions;

/// One rectangle an OFFSET / INDIRECT in `reader` resolved to, on sheet
/// `sheet_id` (at or past the sheet count when the qualifier names no sheet).
struct DynamicRead {
  CellNodeId reader;
  std::uint64_t ordinal = 0;
  std::size_t sheet_id = 0;
  DeclaredRect rect;
};

class DynamicReadLog {
 public:
  /// `volatiles` and `graph` decide which cells are observed; all three
  /// must outlive the log.
  DynamicReadLog(const Workbook& workbook, const VolatileTracker& volatiles, const DepGraph& graph,
                 std::size_t prior_arena_max_bytes = std::numeric_limits<std::size_t>::max()) noexcept
      : workbook_(workbook),
        volatiles_(volatiles),
        graph_(graph),
        prior_arena_(kDefaultArenaChunkBytes, prior_arena_max_bytes) {}

  /// Selects the full prior-value snapshot used when iteration is disabled.
  void set_full_capture(bool full_capture) noexcept { full_capture_ = full_capture; }

  /// Takes the priors `lent` holds in place of this log's own captures of
  /// the same cells; `lent` must outlive this log.
  void lend_priors(const DynamicReadLog* lent) noexcept { lent_ = lent; }

  /// Whether `cell` resolves references at evaluation time: it holds an
  /// OFFSET / INDIRECT, or it learned a dynamic-reference edge before.
  bool observes(CellNodeId cell) const;

  /// When `observes(cell)`, attributes the reads of `cell`'s next
  /// evaluation to this log at `ordinal` by installing the observer in
  /// `opts`; with `sheet`, also keeps the value `cell` shows before that
  /// evaluation.
  void observe(CellNodeId cell, std::uint64_t ordinal, EvaluateCellOptions& opts, const Sheet* sheet);

  /// Stops attributing reads to the cell `observe` named.
  void end() noexcept { active_ = false; }

  /// Records a read by the current reader; ignored outside `observe`/`end`.
  void record(std::string_view sheet, const DeclaredRect& rect);

  /// `DynamicReadCallback` adapter; `user_data` is the log.
  static void record_trampoline(void* user_data, std::string_view sheet, const DeclaredRect& rect);

  /// Notes that `cell` was committed at `ordinal`; the latest one wins.
  /// Every commit of a wave precedes its first `commit_ordinal` call.
  /// Called from the recalc thread only: pooled workers carry no log.
  void note_commit(CellNodeId cell, std::uint64_t ordinal);

  /// Tags `cell` as a member of cyclic component `component` that the
  /// iterative solver evaluated; reads between members of one such
  /// component are the solver's contract, not stale reads.
  void note_iterative_member(CellNodeId cell, std::uint64_t component);

  /// Keeps, before a recalc evaluates anything, the value of every formula
  /// cell in `nodes` that an observed reader in `nodes` feeds through the
  /// graph: the cells a cycle closing through a dynamic read can hold. `nodes` is sorted by `sort_cell_ids`.
  void keep_prior_values_fed_by_readers(const std::vector<CellNodeId>& nodes);

  /// Captures the complete pre-recalc state of `cell`, unless already captured.
  void capture_prior(CellNodeId cell, const Sheet& sheet);

  /// Captures formula cells fed by dynamic readers in the current dirty set.
  void capture_fed_by_readers(const std::vector<CellNodeId>& nodes);

  /// Writes back the value each of `cells` showed before this recalc first
  /// evaluated it, where one was kept. A formula cell that had no computed
  /// value shows 0, as Excel shows an uncomputed cell.
  void restore_prior_values(Workbook& workbook, const std::vector<CellNodeId>& cells) const;

  /// Publishes the touches paired with restored values, after the cache-write lock is released.
  void restore_prior_touches(Workbook& workbook, const std::vector<CellNodeId>& cells) const;

  /// Restores the complete prior state of a cell after an iteration-off cycle. A cell with no computed value shows
  /// 0, or stays blank with `keep_blank`, as a reader held at a zero iteration count does.
  void restore_frozen(Workbook& workbook, CellNodeId cell, SpillReleaseCallback release_callback,
                      void* release_user_data, bool keep_blank = false) const;

  /// Clears a discarded set before restoring its prior values in cell order.
  void restore_frozen_cells(Workbook& workbook, const std::vector<CellNodeId>& cells,
                            SpillReleaseCallback release_callback, void* release_user_data) const;

  /// Drops the wave records and keeps the prior values.
  void clear_wave();

  const std::unordered_map<CellNodeId, std::size_t, CellNodeIdHash>& readers() const noexcept { return readers_; }
  const std::vector<DynamicRead>& reads() const noexcept { return reads_; }
  std::optional<std::uint64_t> commit_ordinal(CellNodeId cell) const;
  std::optional<std::uint64_t> iterative_component(CellNodeId cell) const;

 private:
  // A text `value` views `text`, which the map node keeps at a stable
  // address.
  struct PriorValue {
    Value value = Value::blank();
    std::string text;
    std::vector<std::uint64_t> host_touches;
    bool absent = false;
    std::optional<CellErrorDetail> error_detail = std::nullopt;
    std::optional<BlockedSpillFootprint> blocked = std::nullopt;
  };
  // Evaluation ordinals and component ids; `size_t` shares the instantiation
  // the graph code already uses.
  using CellIndex = std::unordered_map<CellNodeId, std::size_t, CellNodeIdHash>;

  /// Keeps `prior` as the value `cell` showed before this recalc changed
  /// it, unless one is already kept. Only scalars are kept.
  void keep_prior_value(CellNodeId cell, const Value& prior);

  /// The prior kept for `cell`, the lent one first; null when none.
  const PriorValue* find_prior(CellNodeId cell) const;

  /// Visits formula cells reached by the dynamic-reader dependency walk.
  void walk_fed_by_readers(const std::vector<CellNodeId>& nodes);

  /// Whether `cell` was committed earlier in this recalc; indexes the commits logged since the last call.
  bool committed_in_recalc(CellNodeId cell);

  const Workbook& workbook_;
  const VolatileTracker& volatiles_;
  const DepGraph& graph_;
  CellIndex readers_;
  std::vector<DynamicRead> reads_;
  // The wave's commits in order; `commits_` indexes them on the first
  // `commit_ordinal` call, which only a wave with dynamic reads makes.
  std::vector<std::pair<CellNodeId, std::uint64_t>> commit_log_;
  mutable CellIndex commits_;
  mutable bool commits_indexed_ = false;
  CellIndex iterative_members_;
  // Every commit of the recalc under full capture, indexed only when a capture follows a commit.
  std::vector<CellNodeId> committed_in_recalc_;
  std::unordered_set<CellNodeId, CellNodeIdHash> committed_index_;
  std::size_t committed_indexed_ = 0;
  Arena prior_arena_;
  std::unordered_map<CellNodeId, PriorValue, CellNodeIdHash> prior_values_;
  const DynamicReadLog* lent_ = nullptr;
  CellNodeId current_{};
  std::uint64_t current_ordinal_ = 0;
  bool active_ = false;
  bool full_capture_ = false;
};

}  // namespace eval
}  // namespace formulon

#endif  // FORMULON_EVAL_DYNAMIC_READ_LOG_H_
