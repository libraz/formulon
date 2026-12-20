//
// `EvalState` is the mutable per-`evaluate()` state threaded through
// `EvalContext` to support recursive evaluation of formula cells. It carries
// two pieces of transient information:
//
//   * An in-progress stack of `(sheet, row, col)` cell addresses currently
//     being evaluated. A push that would duplicate a key on the stack is a
//     cycle; the caller surfaces that as `#REF!`. The sheet dimension is
//     required so that a cross-sheet cycle (`Sheet1!A1 -> Sheet2!A1 ->
//     Sheet1!A1`) is caught without false-positives on same-coordinate
//     cells living in different sheets.
//   * A memoisation map from `(sheet, row, col)` to the computed `Value`
//     for a formula cell. Memoised results are reused within a single
//     top-level `evaluate()` invocation so that diamond dependencies (two
//     paths into the same cell) do not re-parse and re-evaluate the same
//     formula twice.
//
// `EvalState` is intentionally not persisted across calls: iterative calc,
// SCC pre-detection, and a persistent dependency graph live in a later
// phase. The Sheet is NOT mutated by the evaluator — formula results only
// live inside this struct for the duration of the surrounding `evaluate()`
// call.
//
// Memoised Text values store a `std::string_view` whose storage is the
// caller's evaluation arena; the caller must keep that arena alive as long
// as the `EvalState` itself is accessed.

#ifndef FORMULON_EVAL_EVAL_STATE_H_
#define FORMULON_EVAL_EVAL_STATE_H_

#include <cstddef>
#include <cstdint>
#include <unordered_map>
#include <vector>

#include "eval/declared_rect.h"
#include "value.h"

namespace formulon {

class Sheet;
class Workbook;

namespace eval {

class RecalcEngine;

/// A region whose value was read while evaluating one formula.
struct ObservedReadRegion {
  std::uint16_t sheet_id = 0U;
  DeclaredRect rect;
};

/// Per-`evaluate()` recursive-evaluation state.
///
/// Single-threaded: all mutations happen on the thread that owns the
/// top-level `evaluate()` call. Lifetime spans a single `evaluate()`
/// invocation; callers are expected to construct a fresh `EvalState` per
/// call rather than persist one across calls.
class EvalState {
 public:
  EvalState() = default;
  ~EvalState() = default;

  EvalState(const EvalState&) = delete;
  EvalState& operator=(const EvalState&) = delete;
  EvalState(EvalState&&) = delete;
  EvalState& operator=(EvalState&&) = delete;

  /// Tries to push `(sheet, row, col)` onto the in-progress stack. Returns
  /// `false` when the address is already present anywhere on the stack (a
  /// direct or indirect cycle) and does not modify the stack. Returns
  /// `true` and pushes the frame otherwise; the caller MUST match each
  /// successful push with exactly one `pop_cell(sheet, row, col)` to keep
  /// the stack balanced. `sheet` is compared by pointer identity, so
  /// callers must thread the same `Sheet*` through the push / pop pair.
  bool push_cell(const Sheet* sheet, std::uint32_t row, std::uint32_t col);

  /// True when `(sheet, row, col)` is the top frame: the cell whose formula
  /// is being evaluated innermost, so a failed push of it is the cell reading
  /// itself rather than a cycle through other cells.
  bool is_top_cell(const Sheet* sheet, std::uint32_t row, std::uint32_t col) const noexcept {
    return !stack_.empty() && stack_.back().key == CellKey{sheet, row, col};
  }

  /// Pops the top frame. In debug builds, asserts that the top matches
  /// `(sheet, row, col)`; in release builds the mismatch is silent but
  /// still unbalanced — callers must pair pushes with pops along every
  /// path.
  void pop_cell(const Sheet* sheet, std::uint32_t row, std::uint32_t col);

  /// Makes a cell of an iterative cycle resolve to its stored value instead of
  /// its re-evaluated formula, so a read-only evaluation never advances the cycle.
  void hold_cycle_members() noexcept { holds_cycle_members_ = true; }
  bool holds_cycle_members() const noexcept { return holds_cycle_members_; }
  /// Marks the frame of `(sheet, row, col)` and every frame above it as one
  /// cycle; a failed push of that address is the back edge closing it.
  void mark_cycle_through(const Sheet* sheet, std::uint32_t row, std::uint32_t col) noexcept;
  /// True when the top frame was marked by `mark_cycle_through`.
  bool top_in_cycle() const noexcept { return !stack_.empty() && stack_.back().in_cycle; }

  /// Returns a pointer to the memoised result for `(sheet, row, col)` or
  /// `nullptr` when no result has been recorded for that address yet. The
  /// pointer is valid until the next `memoize()` call (which may rehash
  /// the map).
  const Value* lookup_memo(const Sheet* sheet, std::uint32_t row, std::uint32_t col) const noexcept;

  /// Records `value` as the memoised result for `(sheet, row, col)`.
  /// Overwrites any prior entry for the same key; formula cells are
  /// idempotent within a single `evaluate()` invocation so overwriting is
  /// harmless.
  void memoize(const Sheet* sheet, std::uint32_t row, std::uint32_t col, Value value);

  /// Current nesting depth of the in-progress stack. Useful for tests and
  /// as a coarse guard against runaway recursion.
  std::size_t depth() const noexcept { return stack_.size(); }

  /// Records a storage allocation failure observed while evaluating this
  /// request. It is sticky for the lifetime of the state so C ABI callers can
  /// surface an engine error rather than a misleading worksheet error value.
  void mark_out_of_memory() noexcept { out_of_memory_ = true; }
  bool out_of_memory() const noexcept { return out_of_memory_; }

  /// Switches this state to observing reads instead of recursing: every
  /// formula cell resolves to its cached value, and a read of a cell added
  /// here records `tag` in `observed_reads()`. Recalc uses it to judge a
  /// statically cyclic component by what its formulas actually read.
  void observe_reads_of(const Sheet* sheet, std::uint32_t row, std::uint32_t col, std::size_t tag);
  /// Observes current cycle marks, or records read regions when `hits` is null.
  void observe_hits(const RecalcEngine* hits, const Workbook* workbook);
  /// Observes the volatile chain: `volatile_hit()` turns true once a marked read covers a chain cell.
  void observe_volatile_hits(const RecalcEngine* hits, const Workbook* workbook);
  bool observing_reads() const noexcept {
    return observing_reads_ || cycle_hits_ != nullptr || volatile_hits_ != nullptr;
  }
  /// True while an observation decides a value (a cycle judgement or cycle hits); it must see whole argument reads.
  bool judging_reads() const noexcept { return observing_reads_ || cycle_hits_ != nullptr; }
  /// True while a statically cyclic component is judged by the reads of its cells.
  bool judging_component_reads() const noexcept { return observing_reads_; }
  bool cycle_hit() const noexcept { return cycle_hit_; }
  bool volatile_hit() const noexcept { return volatile_hit_; }
  /// Records a read of the rectangle `[first_row..last_row] x
  /// [first_col..last_col]` of `sheet`: every observed cell inside it, and
  /// every observed spill anchor whose committed region it overlaps (a
  /// phantom cell's value is its anchor's). `marks` false keeps the read out of the volatile chain test, and out of
  /// the cycle test while cycle hits follow resolved reads.
  void note_reads(const Sheet* sheet, std::uint32_t first_row, std::uint32_t first_col, std::uint32_t last_row,
                  std::uint32_t last_col, bool marks);
  const std::vector<std::size_t>& observed_reads() const noexcept { return observed_reads_; }
  void clear_observed_reads() noexcept {
    observed_reads_.clear();
    marking_reads_.clear();
  }
  const std::vector<ObservedReadRegion>& observed_ranges() const noexcept { return observed_ranges_; }
  /// The subsets of `observed_reads()` / `observed_ranges()` noted with `marks`: the reads Excel's saved
  /// recalculation mark counts.
  const std::vector<std::size_t>& marking_reads() const noexcept { return marking_reads_; }
  const std::vector<ObservedReadRegion>& marking_ranges() const noexcept { return marking_ranges_; }

 private:
  // Composite key identifying a single cell across all sheets in the
  // current workbook. `sheet` is compared by pointer identity; the
  // evaluator only ever holds non-owning pointers to sheets owned by the
  // bound workbook, so pointer identity is stable for the lifetime of a
  // single `evaluate()` call.
  struct CellKey {
    const Sheet* sheet;
    std::uint32_t row;
    std::uint32_t col;
    friend bool operator==(const CellKey& a, const CellKey& b) noexcept {
      return a.sheet == b.sheet && a.row == b.row && a.col == b.col;
    }
  };

  // Hash combiner patterned after boost::hash_combine. Cells within a
  // single sheet frequently collide on one coordinate (e.g. a column of
  // formulas sharing `col`), so the combiner must redistribute bits.
  struct CellKeyHash {
    std::size_t operator()(const CellKey& k) const noexcept {
      std::size_t h = reinterpret_cast<std::uintptr_t>(k.sheet);
      h ^= (static_cast<std::uint64_t>(k.row) << 1) + 0x9e3779b9ULL + (h << 6) + (h >> 2);
      h ^= (static_cast<std::uint64_t>(k.col) << 1) + 0x9e3779b9ULL + (h << 6) + (h >> 2);
      return h;
    }
  };

  // Callstack of addresses currently being evaluated. Depth is expected
  // to stay shallow (single-digit in practice), so linear search on
  // push_cell is cheaper than a parallel hash set.
  struct Frame {
    CellKey key;
    bool in_cycle;
  };
  std::vector<Frame> stack_;
  // Memoised results, keyed by the composite address.
  std::unordered_map<CellKey, Value, CellKeyHash> memo_;
  bool out_of_memory_ = false;
  bool holds_cycle_members_ = false;
  bool observing_reads_ = false;
  std::unordered_map<CellKey, std::size_t, CellKeyHash> observed_;
  std::vector<std::size_t> observed_reads_;
  std::vector<std::size_t> marking_reads_;
  const RecalcEngine* cycle_hits_ = nullptr;
  // True while `cycle_hits_` runs iterative passes: a hit then counts resolved reads only.
  bool cycle_hits_resolved_ = false;
  const Workbook* workbook_ = nullptr;
  bool cycle_hit_ = false;
  const RecalcEngine* volatile_hits_ = nullptr;
  bool volatile_hit_ = false;
  const Sheet* cached_sheet_ = nullptr;
  std::uint16_t cached_sheet_id_ = 0U;
  std::vector<ObservedReadRegion> observed_ranges_;
  std::vector<ObservedReadRegion> marking_ranges_;
};

}  // namespace eval
}  // namespace formulon

#endif  // FORMULON_EVAL_EVAL_STATE_H_
