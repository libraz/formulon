//
// Implementation of `RangeDepIndex`. See `range_dep_index.h` for the
// contract.

#include "eval/range_dep_index.h"

#include <algorithm>
#include <cassert>
#include <cstdint>
#include <utility>
#include <vector>

namespace formulon::eval {

RangeDepIndex::AddResult RangeDepIndex::intern_range(const CellRangeDependency& range) {
  const auto existing = range_ids_.find(range);
  if (existing != range_ids_.end()) {
    return AddResult{existing->second, false};
  }

  std::uint32_t range_id = 0;
  if (!free_range_ids_.empty()) {
    range_id = free_range_ids_.back();
    free_range_ids_.pop_back();
    RangeEntry entry;
    entry.range = range;
    ranges_[range_id] = std::move(entry);
  } else {
    range_id = static_cast<std::uint32_t>(ranges_.size());
    RangeEntry entry;
    entry.range = range;
    ranges_.push_back(std::move(entry));
  }
  range_ids_.emplace(range, range_id);
  band_range(range_id);
  ++live_range_count_;
  return AddResult{range_id, true};
}

void RangeDepIndex::band_range(std::uint32_t range_id) {
  RangeEntry& entry = ranges_[range_id];
  const std::uint32_t first_band = band_of(entry.range.row_first);
  const std::uint32_t last_band = band_of(entry.range.row_last);
  entry.band_positions.clear();
  if (first_band <= last_band) {
    entry.band_positions.reserve(static_cast<std::size_t>(last_band - first_band) + 1U);
  }
  for (std::uint32_t band = first_band; band <= last_band; ++band) {
    std::vector<std::uint32_t>& ids = bands_[band_bucket_key(entry.range.sheet_id, band)];
    entry.band_positions.push_back(ids.size());
    ids.push_back(range_id);
  }
}

void RangeDepIndex::unband_range(std::uint32_t range_id) {
  RangeEntry& entry = ranges_[range_id];
  const std::uint32_t first_band = band_of(entry.range.row_first);
  const std::uint32_t last_band = band_of(entry.range.row_last);
  std::size_t position_index = 0U;
  for (std::uint32_t band = first_band; band <= last_band; ++band) {
    const std::uint64_t key = band_bucket_key(entry.range.sheet_id, band);
    const auto bucket = bands_.find(key);
    assert(bucket != bands_.end());
    auto& ids = bucket->second;
    assert(position_index < entry.band_positions.size());
    std::size_t position = entry.band_positions[position_index++];
    assert(position < ids.size());
    assert(ids[position] == range_id);
    const std::size_t last_position = ids.size() - 1U;
    if (position != last_position) {
      const std::uint32_t moved_range_id = ids[last_position];
      ids[position] = moved_range_id;
      RangeEntry& moved = ranges_[moved_range_id];
      const std::uint32_t moved_first_band = band_of(moved.range.row_first);
      assert(band >= moved_first_band);
      const std::size_t moved_band_position = static_cast<std::size_t>(band - moved_first_band);
      assert(moved_band_position < moved.band_positions.size());
      moved.band_positions[moved_band_position] = position;
    }
    ids.pop_back();
    if (ids.empty()) {
      bands_.erase(bucket);
    }
  }
  entry.band_positions.clear();
}

void RangeDepIndex::release_range(std::uint32_t range_id) {
  unband_range(range_id);
  RangeEntry& entry = ranges_[range_id];
  range_ids_.erase(entry.range);
  entry = RangeEntry{};
  free_range_ids_.push_back(range_id);
  --live_range_count_;
}

RangeDepIndex::AddResult RangeDepIndex::add(CellNodeId owner, const CellRangeDependency& range) {
  const AddResult interned = intern_range(range);
  const std::uint32_t range_id = interned.range_id;
  const bool is_new = interned.is_new;
  std::vector<OwnedRange>& owned = ranges_by_owner_[owner];
  for (const OwnedRange& existing : owned) {
    if (existing.range_id == range_id) {
      return AddResult{range_id, is_new};  // Already watching this rectangle.
    }
  }
  std::vector<CellNodeId>& owners = ranges_[range_id].owners;
  owned.push_back(OwnedRange{range_id, static_cast<std::uint32_t>(owners.size())});
  owners.push_back(owner);
  return AddResult{range_id, is_new};
}

std::vector<std::uint32_t> RangeDepIndex::erase_owner(CellNodeId owner) {
  std::vector<std::uint32_t> released;
  const auto it = ranges_by_owner_.find(owner);
  if (it == ranges_by_owner_.end()) {
    return released;
  }

  for (const OwnedRange& owned : it->second) {
    RangeEntry& entry = ranges_[owned.range_id];
    std::vector<CellNodeId>& owners = entry.owners;
    const std::size_t last_index = owners.size() - 1U;
    // Keep the visited prefix exact: a not-yet-visited tail owner swapped into it ends the prefix there.
    if (owned.owner_index < entry.visited_owners) {
      entry.visited_owners = last_index < entry.visited_owners ? entry.visited_owners - 1U : owned.owner_index;
    }
    if (owned.owner_index != last_index) {
      // Swap-remove: the owner moved into the vacated slot must learn its new
      // index, otherwise its own erase would target a stranger's slot.
      const CellNodeId moved = owners[last_index];
      owners[owned.owner_index] = moved;
      // `find`, not `operator[]`: inserting here could rehash the map and
      // invalidate the owner list this loop is walking. The moved owner is
      // registered by construction, so a miss is impossible.
      const auto moved_it = ranges_by_owner_.find(moved);
      if (moved_it != ranges_by_owner_.end()) {
        for (OwnedRange& moved_owned : moved_it->second) {
          if (moved_owned.range_id == owned.range_id) {
            moved_owned.owner_index = owned.owner_index;
            break;
          }
        }
      }
    }
    owners.pop_back();
    if (owners.empty()) {
      release_range(owned.range_id);
      released.push_back(owned.range_id);
    }
  }
  ranges_by_owner_.erase(it);
  return released;
}

void RangeDepIndex::erase_range(std::uint32_t range_id) {
  for (const CellNodeId owner : ranges_[range_id].owners) {
    const auto it = ranges_by_owner_.find(owner);
    assert(it != ranges_by_owner_.end());
    std::vector<OwnedRange>& owned = it->second;
    owned.erase(std::find_if(owned.begin(), owned.end(),
                             [range_id](const OwnedRange& slot) { return slot.range_id == range_id; }));
    if (owned.empty()) {
      ranges_by_owner_.erase(it);
    }
  }
  release_range(range_id);
}

void RangeDepIndex::move_ranges(const std::vector<std::pair<std::uint32_t, CellRangeDependency>>& moves) {
  // Every old key leaves before any new one lands, so a rectangle may move onto another's old extent.
  for (const auto& move : moves) {
    unband_range(move.first);
    range_ids_.erase(ranges_[move.first].range);
  }
  for (const auto& move : moves) {
    ranges_[move.first].range = move.second;
    const bool inserted = range_ids_.emplace(move.second, move.first).second;
    assert(inserted && "moved rectangles must stay distinct");
    (void)inserted;
    band_range(move.first);
  }
}

void RangeDepIndex::rekey_owners(const CellRelocation& relocation) {
  std::vector<std::pair<CellNodeId, CellNodeId>> moved;
  for (const auto& entry : ranges_by_owner_) {
    CellNodeId to = entry.first;
    const bool kept = relocation.relocate(to);
    assert(kept && "a removed owner must be erased before the re-key");
    (void)kept;
    if (to != entry.first) {
      moved.emplace_back(entry.first, to);
    }
  }
  using OwnerMap = std::unordered_map<CellNodeId, std::vector<OwnedRange>, CellNodeIdHash>;
  std::vector<OwnerMap::node_type> detached;
  detached.reserve(moved.size());
  for (const auto& [from, to] : moved) {
    OwnerMap::node_type owned = ranges_by_owner_.extract(from);
    for (const OwnedRange& slot : owned.mapped()) {
      ranges_[slot.range_id].owners[slot.owner_index] = to;
    }
    owned.key() = to;
    detached.push_back(std::move(owned));
  }
  for (OwnerMap::node_type& owned : detached) {
    const bool inserted = ranges_by_owner_.insert(std::move(owned)).inserted;
    assert(inserted);
    (void)inserted;
  }
}

void RangeDepIndex::clear() noexcept {
  ranges_.clear();
  free_range_ids_.clear();
  range_ids_.clear();
  ranges_by_owner_.clear();
  bands_.clear();
  live_range_count_ = 0U;
}

}  // namespace formulon::eval
