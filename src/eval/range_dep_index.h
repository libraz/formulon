//
// Owner table for the compact rectangle dependencies the dep extractor
// emits (whole-column / whole-row references and every bounded rectangle
// above `kMaxMaterializedDependencyCells`).
//
// The recalc engine issues three queries against it:
//
//   * "which formulas watch a rectangle covering this cell?"
//     (`for_each_owner_covering`) — once per workbook cell write, so it must
//     not scan every registered rectangle — and "which rectangles cover this
//     formula cell?" (`for_each_range_covering`) when a formula registers;
//   * "which rectangles are watched, and by whom?"
//     (`for_each_distinct_range`) — once per spill reconcile and once per
//     partial-recalc closure expansion;
//   * "which rectangles does this formula watch?" (`for_each_range_of_owner`)
//     — trace expansion, and re-registration bookkeeping.
//
// Two structures keep those cheap. Rectangles are *interned*: a lookup
// dragged down a column authors one rectangle and N owner slots rather than
// N rectangles. Coverage lookups consult a coarse row-band bucket keyed on
// `(sheet_id, row / kBandRows)`, so a write inspects only the rectangles
// sharing its band. A bounded rectangle occupies `span / kBandRows + 1`
// buckets and a whole-column rectangle a fixed `kMaxRows / kBandRows`, which
// keeps insertion bounded regardless of the referenced area. A coverage
// lookup still visits every owner of each covering rectangle, so bulk
// writers that need no dirty marking (workbook load) bypass it, and dirty
// marking revisits only owners added since its previous visit.
//
// Not thread-safe: the recalc engine owns the instance and mutates it under
// its own mutex.

#ifndef FORMULON_EVAL_RANGE_DEP_INDEX_H_
#define FORMULON_EVAL_RANGE_DEP_INDEX_H_

#include <cstddef>
#include <cstdint>
#include <unordered_map>
#include <utility>
#include <vector>

#include "eval/dep_extractor.h"
#include "eval/dep_graph.h"

namespace formulon::eval {

/// Many-to-many index between formula cells and the compact rectangles they
/// depend on.
class RangeDepIndex {
 public:
  /// Rows covered by one band bucket. Chosen so a whole-column rectangle
  /// touches 256 buckets — a fixed, small insertion cost — while an ordinary
  /// data-table rectangle of a few tens of thousands of rows lands in a
  /// handful.
  static constexpr std::uint32_t kBandRows = 4096U;

  RangeDepIndex() = default;

  // Move-only, matching the other recalc-engine-owned containers.
  RangeDepIndex(const RangeDepIndex&) = delete;
  RangeDepIndex& operator=(const RangeDepIndex&) = delete;
  RangeDepIndex(RangeDepIndex&&) noexcept = default;
  RangeDepIndex& operator=(RangeDepIndex&&) noexcept = default;
  ~RangeDepIndex() = default;

  /// Result of `add`: the interned id of the rectangle, and whether this
  /// call interned it (no owner watched it before).
  struct AddResult {
    std::uint32_t range_id = 0;
    bool is_new = false;
  };

  /// Records that `owner` watches `range`. Idempotent: repeating the same
  /// pair leaves the index unchanged.
  AddResult add(CellNodeId owner, const CellRangeDependency& range);

  /// Drops every rectangle watched by `owner` and returns the ids of the
  /// rectangles this left without an owner, which are released for reuse.
  /// Safe on an owner that was never added.
  std::vector<std::uint32_t> erase_owner(CellNodeId owner);

  /// Gives each listed rectangle a new extent under the same id. The new extents must be distinct from each
  /// other and from every rectangle not listed.
  void move_ranges(const std::vector<std::pair<std::uint32_t, CellRangeDependency>>& moves);

  /// Moves every owner `relocation` relocates to its new key. Owners it removes must be erased first.
  void rekey_owners(const CellRelocation& relocation);

  /// The owners of `range_id`; empty once it is released.
  const std::vector<CellNodeId>& owners_of(std::uint32_t range_id) const noexcept { return ranges_[range_id].owners; }

  /// The rectangle interned as `range_id`.
  const CellRangeDependency& range_of(std::uint32_t range_id) const noexcept { return ranges_[range_id].range; }

  /// Whether `range_id` names an interned rectangle that still has an owner.
  bool is_live(std::uint32_t range_id) const noexcept {
    return range_id < ranges_.size() && !ranges_[range_id].owners.empty();
  }

  /// Empties the index.
  void clear() noexcept;

  /// Whether no owner is registered.
  bool empty() const noexcept { return ranges_by_owner_.empty(); }

  /// Number of distinct rectangles currently watched.
  std::size_t distinct_range_count() const noexcept { return live_range_count_; }

  /// Invokes `fn(CellNodeId owner)` for every formula whose rectangle covers
  /// `cell`. An owner watching two covering rectangles is visited twice; both
  /// call sites (dirty marking, edge insertion) are idempotent. `fn` must not
  /// mutate the index.
  template <typename Fn>
  void for_each_owner_covering(CellNodeId cell, Fn&& fn) const {
    const auto band = bands_.find(band_key(cell.sheet_id, cell.row));
    if (band == bands_.end()) {
      return;
    }
    for (const std::uint32_t range_id : band->second) {
      const RangeEntry& entry = ranges_[range_id];
      if (!entry.range.contains(cell)) {
        continue;
      }
      for (const CellNodeId owner : entry.owners) {
        fn(owner);
      }
    }
  }

  /// Like `for_each_owner_covering`, but within one `generation` each owner
  /// slot of a covering rectangle is visited at most once: a later call with
  /// the same generation visits only owners added since. Lets dirty marking,
  /// which is idempotent until the dirty set drops a cell, skip rectangles
  /// whose owners are already marked. Starting a new generation revisits
  /// every owner.
  template <typename Fn>
  void for_each_new_owner_covering(CellNodeId cell, std::uint64_t generation, Fn&& fn) {
    const auto band = bands_.find(band_key(cell.sheet_id, cell.row));
    if (band == bands_.end()) {
      return;
    }
    for (const std::uint32_t range_id : band->second) {
      RangeEntry& entry = ranges_[range_id];
      if (!entry.range.contains(cell)) {
        continue;
      }
      if (entry.visited_generation != generation) {
        entry.visited_generation = generation;
        entry.visited_owners = 0U;
      }
      for (std::size_t i = entry.visited_owners; i < entry.owners.size(); ++i) {
        fn(entry.owners[i]);
      }
      entry.visited_owners = static_cast<std::uint32_t>(entry.owners.size());
    }
  }

  /// Invokes `fn(std::uint32_t range_id)` once per interned rectangle that
  /// covers `cell`. `fn` must not mutate the index.
  template <typename Fn>
  void for_each_range_covering(CellNodeId cell, Fn&& fn) const {
    const auto band = bands_.find(band_key(cell.sheet_id, cell.row));
    if (band == bands_.end()) {
      return;
    }
    for (const std::uint32_t range_id : band->second) {
      if (ranges_[range_id].range.contains(cell)) {
        fn(range_id);
      }
    }
  }

  /// Invokes `fn(std::uint32_t range_id, const CellRangeDependency& range,
  /// const std::vector<CellNodeId>& owners)` once per distinct rectangle.
  /// `range_id` is stable until the index is mutated, so callers running a
  /// fixed point can use it as a "already processed" key. `fn` must not
  /// mutate the index.
  template <typename Fn>
  void for_each_distinct_range(Fn&& fn) const {
    for (std::uint32_t range_id = 0; range_id < ranges_.size(); ++range_id) {
      const RangeEntry& entry = ranges_[range_id];
      if (entry.owners.empty()) {
        continue;  // Released slot awaiting reuse.
      }
      fn(range_id, entry.range, entry.owners);
    }
  }

  /// Invokes `fn(CellNodeId owner)` for every owner of a rectangle on
  /// `query.sheet_id` that intersects `query`. An owner watching several
  /// intersecting rectangles is visited once per rectangle. `fn` must not
  /// mutate the index.
  template <typename Fn>
  void for_each_owner_intersecting(const CellRangeDependency& query, Fn&& fn) const {
    for (const RangeEntry& entry : ranges_) {
      const CellRangeDependency& range = entry.range;
      if (entry.owners.empty() || range.sheet_id != query.sheet_id || range.row_first > query.row_last ||
          range.row_last < query.row_first || range.col_first > query.col_last || range.col_last < query.col_first) {
        continue;
      }
      for (const CellNodeId owner : entry.owners) {
        fn(owner);
      }
    }
  }

  /// Invokes `fn(const CellRangeDependency&)` for every rectangle `owner`
  /// watches. `fn` must not mutate the index.
  template <typename Fn>
  void for_each_range_of_owner(CellNodeId owner, Fn&& fn) const {
    const auto it = ranges_by_owner_.find(owner);
    if (it == ranges_by_owner_.end()) {
      return;
    }
    for (const OwnedRange& owned : it->second) {
      fn(ranges_[owned.range_id].range);
    }
  }

 private:
  // One interned rectangle. An entry whose owner list is empty is a released
  // slot: its id lives in `free_range_ids_` and is skipped by iteration.
  // `owners[0, visited_owners)` were visited by `for_each_new_owner_covering`
  // during `visited_generation`.
  struct RangeEntry {
    CellRangeDependency range;
    std::vector<CellNodeId> owners;
    // Position of this id in each row-band bucket from the range's first
    // band through its last. This makes release independent of the number
    // of unrelated ranges sharing those buckets.
    std::vector<std::size_t> band_positions;
    std::uint64_t visited_generation = 0U;
    std::uint32_t visited_owners = 0U;
  };

  // Back-reference from an owner to its slot inside `RangeEntry::owners`, so
  // removal is O(1) instead of a scan over a rectangle watched by every
  // formula in a dragged column.
  struct OwnedRange {
    std::uint32_t range_id = 0;
    std::uint32_t owner_index = 0;
  };

  static std::uint32_t band_of(std::uint32_t row) noexcept { return row / kBandRows; }

  static std::uint64_t band_bucket_key(std::uint32_t sheet_id, std::uint32_t band) noexcept {
    return (static_cast<std::uint64_t>(sheet_id) << 32U) | band;
  }

  static std::uint64_t band_key(std::uint16_t sheet_id, std::uint32_t row) noexcept {
    return band_bucket_key(sheet_id, band_of(row));
  }

  /// Returns the id of `range`, registering it when absent (`is_new`).
  AddResult intern_range(const CellRangeDependency& range);
  void release_range(std::uint32_t range_id);
  /// Adds or removes `range_id` in the row-band buckets its rectangle spans.
  void band_range(std::uint32_t range_id);
  void unband_range(std::uint32_t range_id);

  std::vector<RangeEntry> ranges_;
  std::vector<std::uint32_t> free_range_ids_;
  std::unordered_map<CellRangeDependency, std::uint32_t, CellRangeDependencyHash> range_ids_;
  std::unordered_map<CellNodeId, std::vector<OwnedRange>, CellNodeIdHash> ranges_by_owner_;
  std::unordered_map<std::uint64_t, std::vector<std::uint32_t>> bands_;
  std::size_t live_range_count_ = 0U;
};

}  // namespace formulon::eval

#endif  // FORMULON_EVAL_RANGE_DEP_INDEX_H_
