//
// Tracks the two recalc classes a formula cell can carry, which are
// independent of each other:
//
//   * volatile (NOW / TODAY / RAND / RANDBETWEEN / RANDARRAY / OFFSET /
//     INDIRECT / INFO / CELL) — on every recalc pass the engine seeds its
//     `DirtySet` with these cells, so they are re-evaluated even when
//     nothing they reference has changed.
//   * dynamic reads — the formula resolves some of the cells it reads at
//     evaluation time, so no edge describes the read and the target may sit
//     in the same layer as the reader. The `DynamicReadLog` observes such a
//     cell and it is evaluated against a quiescent cell store. OFFSET /
//     INDIRECT are both volatile and dynamic readers; a SUMIF / AVERAGEIF
//     whose value range is resized from a whole-axis criteria range reads
//     dynamically without being volatile.
//
// Cells are registered after parsing from the classes the dependency
// extractor reports. Re-parsing a cell first `unregister_cell`s the old
// entry then re-registers with the new AST's classes. Both classifiers
// match names case-insensitively over ASCII letters, so a hand-typed
// `=now()` is recognised without the caller having to canonicalize the
// lexeme first.

#ifndef FORMULON_EVAL_VOLATILE_TRACKER_H_
#define FORMULON_EVAL_VOLATILE_TRACKER_H_

#include <cstddef>
#include <cstdint>
#include <string_view>
#include <unordered_set>
#include <utility>

#include "eval/dep_graph.h"

namespace formulon::eval {

/// The recalc classes of a formula cell, combined with `|`.
enum class RecalcClass : std::uint8_t {
  kNone = 0U,
  /// The result changes every pass, so the cell is seeded dirty on each one.
  kVolatile = 1U,
  /// The formula resolves cells it reads at evaluation time, so the
  /// dependency graph does not describe the read.
  kDynamicReads = 2U,
};

constexpr RecalcClass operator|(RecalcClass a, RecalcClass b) noexcept {
  return static_cast<RecalcClass>(static_cast<std::uint8_t>(a) | static_cast<std::uint8_t>(b));
}

constexpr bool has_class(RecalcClass set, RecalcClass bit) noexcept {
  return (static_cast<std::uint8_t>(set) & static_cast<std::uint8_t>(bit)) != 0U;
}

/// The volatile cells and the dynamic readers, each class kept on its own.
class VolatileTracker {
 public:
  VolatileTracker() = default;

  // Move-only.
  VolatileTracker(const VolatileTracker&) = delete;
  VolatileTracker& operator=(const VolatileTracker&) = delete;
  VolatileTracker(VolatileTracker&&) noexcept = default;
  VolatileTracker& operator=(VolatileTracker&&) noexcept = default;
  ~VolatileTracker() = default;

  /// Records `cell` with exactly the classes in `classes`, replacing what
  /// it held before, as a re-parse rewrites the cell's entry.
  void register_cell(CellNodeId cell, RecalcClass classes) {
    unregister_cell(cell);
    if (has_class(classes, RecalcClass::kVolatile)) {
      cells_.insert(cell);
    }
    if (has_class(classes, RecalcClass::kDynamicReads)) {
      dynamic_readers_.insert(cell);
    }
  }

  /// Removes `cell` from both classes. No-op when absent.
  void unregister_cell(CellNodeId cell) {
    cells_.erase(cell);
    dynamic_readers_.erase(cell);
  }

  /// Moves the cells `relocation` relocates and drops those it removes.
  void rekey(const CellRelocation& relocation) {
    (void)relocate_keys(cells_, relocation);
    (void)relocate_keys(dynamic_readers_, relocation);
  }

  /// Whether `cell` is registered as volatile.
  bool contains(CellNodeId cell) const { return cells_.find(cell) != cells_.end(); }

  /// Whether `cell` is registered as resolving reads at evaluation time,
  /// volatile or not.
  bool contains_dynamic_reference(CellNodeId cell) const {
    return dynamic_readers_.find(cell) != dynamic_readers_.end();
  }

  /// Number of registered volatile cells.
  std::size_t size() const noexcept { return cells_.size(); }

  /// Whether no cell is registered as volatile.
  bool empty() const noexcept { return cells_.empty(); }

  /// Empties both classes.
  void clear() noexcept {
    cells_.clear();
    dynamic_readers_.clear();
  }

  /// Invokes `fn(CellNodeId)` for every volatile cell.
  /// Iteration order is unspecified. `fn` must not mutate the tracker
  /// during iteration.
  template <typename Fn>
  void for_each(Fn&& visitor) const {
    for (const CellNodeId cell : cells_) {
      std::forward<Fn>(visitor)(cell);
    }
  }

  /// Returns true iff `name` is one of Excel's volatile functions
  /// (`parser::is_volatile_function_name`, shared with the file writers).
  static bool is_volatile_function(std::string_view name);

  /// Returns true iff `name` is a volatile function that resolves the cells
  /// it reads at evaluation time (`parser::is_dynamic_reference_function_name`).
  static bool is_dynamic_reference_function(std::string_view name);

 private:
  std::unordered_set<CellNodeId, CellNodeIdHash> cells_;
  std::unordered_set<CellNodeId, CellNodeIdHash> dynamic_readers_;
};

}  // namespace formulon::eval

#endif  // FORMULON_EVAL_VOLATILE_TRACKER_H_
