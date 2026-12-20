//
// Tiny set-of-cells helper used by the recalc engine to hold the dirty
// closure of a recalculation pass. The recalc loop expands the cells whose
// inputs changed by following `DepGraph::dependents_of` edges in BFS order,
// then adds the volatile and marked cells as seed-only marks, which are
// evaluated without dirtying their readers.
//
// The design is deliberately minimal: the dirty set is rebuilt from
// scratch each recalc pass (via `clear()`) and never persists across
// passes, so a plain `unordered_set` is sufficient. Adding atomic-friendly
// or sharded variants is reserved for the multi-threaded scheduler that
// lands later.

#ifndef FORMULON_EVAL_DIRTY_SET_H_
#define FORMULON_EVAL_DIRTY_SET_H_

#include <cstddef>
#include <cstdint>
#include <unordered_set>

#include "eval/dep_graph.h"

namespace formulon::eval {

/// Unordered set of `CellNodeId`s, used as a recalc-pass-scoped buffer of
/// cells that need to be re-evaluated. Not thread-safe.
class DirtySet {
 public:
  DirtySet() = default;

  // Move-only.
  DirtySet(const DirtySet&) = delete;
  DirtySet& operator=(const DirtySet&) = delete;
  DirtySet(DirtySet&&) noexcept = default;
  DirtySet& operator=(DirtySet&&) noexcept = default;
  ~DirtySet() = default;

  /// Marks `cell` as changed. Returns whether it was newly added or was a seed-only mark until now.
  bool mark(CellNodeId cell) {
    if (!seed_only_.empty() && seed_only_.erase(cell) != 0U) {
      return true;
    }
    return cells_.insert(cell).second;
  }

  /// Marks `cell` for evaluation without its readers, unless it is already marked.
  void mark_seed(CellNodeId cell) {
    if (cells_.insert(cell).second) {
      seed_only_.insert(cell);
    }
  }

  /// Whether `cell` is marked only as a seed: evaluated, but its readers are not dirtied by it.
  bool seed_only(CellNodeId cell) const { return !seed_only_.empty() && seed_only_.count(cell) != 0U; }

  /// Whether `cell` has been marked dirty.
  bool contains(CellNodeId cell) const { return cells_.find(cell) != cells_.end(); }

  /// Removes `cell` from the set; no-op when absent.
  void unmark(CellNodeId cell) {
    seed_only_.erase(cell);
    if (cells_.erase(cell) != 0U) {
      ++generation_;
    }
  }

  /// Moves the marks `relocation` relocates and drops those it removes. A mark leaving its old key counts as
  /// leaving the set, so the generation advances.
  void rekey(const CellRelocation& relocation) {
    relocate_keys(seed_only_, relocation);
    if (relocate_keys(cells_, relocation)) {
      ++generation_;
    }
  }

  /// Empties the set.
  void clear() noexcept {
    cells_.clear();
    seed_only_.clear();
    ++generation_;
  }

  /// Changes whenever a cell leaves the set and never otherwise, so a caller
  /// can trust "already marked" memos taken under an unchanged generation.
  std::uint64_t generation() const noexcept { return generation_; }

  /// Number of cells currently marked dirty.
  std::size_t size() const noexcept { return cells_.size(); }

  /// Whether the set is empty.
  bool empty() const noexcept { return cells_.empty(); }

  /// Invokes `fn(CellNodeId)` for every marked cell. Iteration order is
  /// unspecified. `fn` must not mutate the set during iteration.
  template <typename Fn>
  void for_each(Fn&& visitor) const {
    for (CellNodeId cell : cells_) {
      visitor(cell);
    }
  }

 private:
  std::unordered_set<CellNodeId, CellNodeIdHash> cells_;
  // Subset of `cells_` marked by `mark_seed` and not marked as changed since.
  std::unordered_set<CellNodeId, CellNodeIdHash> seed_only_;
  // Starts above the zero that marks a never-visited range entry.
  std::uint64_t generation_ = 1U;
};

}  // namespace formulon::eval

#endif  // FORMULON_EVAL_DIRTY_SET_H_
