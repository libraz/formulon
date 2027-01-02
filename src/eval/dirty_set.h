//
// Set-of-cells helper used by the recalc engine to hold the dirty closure of
// a recalculation pass. The recalc loop expands the cells whose inputs
// changed by following `DepGraph::dependents_of` edges in BFS order, then
// adds the volatile and marked cells as seed-only marks, which are evaluated
// without dirtying their readers.
//
// Cells are numbered by a `DenseKeyIndex` over `cell_node_key` with one
// state byte per number, so a mark allocates no node. A cell that leaves the
// set keeps its number, marked absent, until `clear()` or `rekey()`.

#ifndef FORMULON_EVAL_DIRTY_SET_H_
#define FORMULON_EVAL_DIRTY_SET_H_

#include <cassert>
#include <cstddef>
#include <cstdint>
#include <utility>
#include <vector>

#include "eval/dep_graph.h"
#include "utils/dense_key_index.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "utils/heap_budget.h"

namespace formulon::eval {

/// Set of `CellNodeId`s, used as a recalc-pass-scoped buffer of cells that
/// need to be re-evaluated. Not thread-safe.
class DirtySet {
 public:
  DirtySet() = default;

  // Move-only.
  DirtySet(const DirtySet&) = delete;
  DirtySet& operator=(const DirtySet&) = delete;
  DirtySet(DirtySet&&) noexcept = default;
  DirtySet& operator=(DirtySet&&) noexcept = default;
  ~DirtySet() = default;

  /// Refuses with `kOutOfMemory` when the heap cannot hold what marking one more cell requests.
  Expected<void, Error> check_room_for_mark() const {
    HeapBlocks blocks = index_.next_key_blocks();
    blocks.add(next_list_bytes(state_));
    return blocks.empty() ? Expected<void, Error>::Ok() : check_heap(blocks);
  }

  /// What the set requests until it holds `cells` marks: nothing when its table has room for them.
  HeapBlocks blocks_for_marks(std::size_t cells) const {
    if (2U * cells <= index_.slot_count() && cells <= state_.capacity()) {
      return {};
    }
    HeapBlocks blocks = DenseKeyIndex::blocks_for(cells);
    blocks.add(std::uint64_t{cells} * (sizeof(std::uint64_t) + 2U * sizeof(State)));  // both lists double as they fill
    return blocks;
  }

  /// Marks `cell` as changed. Returns whether it was newly added or was a seed-only mark until now.
  bool mark(CellNodeId cell) {
    State& state = state_of(intern(cell));
    if (state == State::kChanged) {
      return false;
    }
    if (state == State::kSeedOnly) {
      --seeds_;
    } else {
      ++live_;
    }
    state = State::kChanged;
    return true;
  }

  /// Marks `cell` for evaluation without its readers, unless it is already marked.
  void mark_seed(CellNodeId cell) {
    State& state = state_of(intern(cell));
    if (state == State::kAbsent) {
      state = State::kSeedOnly;
      ++live_;
      ++seeds_;
    }
  }

  /// Whether `cell` is marked only as a seed: evaluated, but its readers are not dirtied by it.
  bool seed_only(CellNodeId cell) const { return seeds_ != 0U && state(cell) == State::kSeedOnly; }

  /// Whether `cell` has been marked dirty.
  bool contains(CellNodeId cell) const { return state(cell) != State::kAbsent; }

  /// Removes `cell` from the set; no-op when absent.
  void unmark(CellNodeId cell) {
    const std::uint32_t id = index_.find(cell_node_key(cell));
    if (id == DenseKeyIndex::kAbsent || state_[id] == State::kAbsent) {
      return;
    }
    if (state_[id] == State::kSeedOnly) {
      --seeds_;
    }
    state_[id] = State::kAbsent;
    --live_;
    ++generation_;
  }

  /// Moves the marks `relocation` relocates and drops those it removes. A mark leaving its old key counts as
  /// leaving the set, so the generation advances.
  void rekey(const CellRelocation& relocation) {
    std::vector<std::pair<CellNodeId, State>> kept;
    kept.reserve(live_);
    bool left = false;
    for (std::uint32_t id = 0; id < state_.size(); ++id) {
      if (state_[id] == State::kAbsent) {
        continue;
      }
      const CellNodeId cell = cell_node_from_key(index_.key(id));
      CellNodeId to = cell;
      if (!relocation.relocate(to)) {
        left = true;
        continue;
      }
      left = left || to != cell;
      kept.emplace_back(to, state_[id]);
    }
    if (!left) {
      return;
    }
    index_.clear();
    state_.clear();
    live_ = kept.size();
    seeds_ = 0U;
    for (const auto& [cell, state] : kept) {
      state_of(intern(cell)) = state;
      seeds_ += state == State::kSeedOnly ? 1U : 0U;
    }
    assert(index_.size() == kept.size() && "a relocation must be injective on the keys it keeps");
    ++generation_;
  }

  /// Empties the set.
  void clear() {
    index_.clear();
    state_.clear();
    live_ = 0U;
    seeds_ = 0U;
    ++generation_;
  }

  /// Changes whenever a cell leaves the set and never otherwise, so a caller
  /// can trust "already marked" memos taken under an unchanged generation.
  std::uint64_t generation() const noexcept { return generation_; }

  /// Number of cells currently marked dirty.
  std::size_t size() const noexcept { return live_; }

  /// Whether the set is empty.
  bool empty() const noexcept { return live_ == 0U; }

  /// Invokes `fn(CellNodeId)` for every marked cell, in the order the cells were
  /// first marked since the last `clear()` or `rekey()`. `fn` must not mutate
  /// the set during iteration.
  template <typename Fn>
  void for_each(Fn&& visitor) const {
    for (std::uint32_t id = 0; id < state_.size(); ++id) {
      if (state_[id] != State::kAbsent) {
        visitor(cell_node_from_key(index_.key(id)));
      }
    }
  }

 private:
  enum class State : std::uint8_t { kAbsent, kChanged, kSeedOnly };

  std::uint32_t intern(CellNodeId cell) {
    const std::uint32_t id = index_.intern(cell_node_key(cell));
    if (id == state_.size()) {
      state_.push_back(State::kAbsent);
    }
    return id;
  }
  State& state_of(std::uint32_t id) { return state_[id]; }
  State state(CellNodeId cell) const {
    const std::uint32_t id = index_.find(cell_node_key(cell));
    return id == DenseKeyIndex::kAbsent ? State::kAbsent : state_[id];
  }

  DenseKeyIndex index_;
  std::vector<State> state_;  // per index id
  std::size_t live_ = 0U;     // ids not kAbsent
  std::size_t seeds_ = 0U;    // ids kSeedOnly
  // Starts above the zero that marks a never-visited range entry.
  std::uint64_t generation_ = 1U;
};

}  // namespace formulon::eval

#endif  // FORMULON_EVAL_DIRTY_SET_H_
