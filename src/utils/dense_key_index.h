// Numbers distinct 64-bit keys 0..size()-1 in first-insertion order, so per-key walk state lives in flat
// vectors indexed by id. Open addressing with linear probing over one slot array kept at most half full: no
// per-key node or bucket allocation.
//
// Keys whose low four bits change fastest along a walk (a cell key with the row in the low bits) share a
// sixteen-slot block, so the walk's next probe stays in cache; blocks are scattered by Fibonacci hashing,
// which keeps keys differing only in their high bits from clustering under the mask.

#ifndef FORMULON_UTILS_DENSE_KEY_INDEX_H_
#define FORMULON_UTILS_DENSE_KEY_INDEX_H_

#include <cstddef>
#include <cstdint>
#include <vector>

#include "utils/heap_budget.h"

namespace formulon {

class DenseKeyIndex {
 public:
  static constexpr std::uint32_t kAbsent = UINT32_MAX;

  /// Sized so `expected` keys fit without growing; more still fit.
  explicit DenseKeyIndex(std::size_t expected = 0U) {
    keys_.reserve(expected);
    Rehash(expected);
  }

  /// The id of `key`, numbering it next when new. Kept out of line: every walk marks through it, and a copy in each
  /// caller costs about 400 bytes.
  [[gnu::noinline]] std::uint32_t intern(std::uint64_t key) {
    if (2U * (keys_.size() + 1U) > slots_.size()) {
      Rehash(keys_.size() + 1U);
    }
    Slot& slot = slots_[Probe(key)];
    if (slot.id == kAbsent) {
      slot = Slot{key, static_cast<std::uint32_t>(keys_.size())};
      keys_.push_back(key);
    }
    return slot.id;
  }

  /// Adds `key`; true when it was not present.
  bool insert(std::uint64_t key) {
    const std::size_t before = keys_.size();
    intern(key);
    return keys_.size() != before;
  }

  /// The id of `key`, or `kAbsent`.
  std::uint32_t find(std::uint64_t key) const { return slots_[Probe(key)].id; }

  std::uint64_t key(std::uint32_t id) const { return keys_[id]; }
  std::size_t size() const noexcept { return keys_.size(); }
  /// What the next new key makes the table and the key list request: nothing while both have room.
  HeapBlocks next_key_blocks() const;
  /// What an index sized for `expected` keys requests.
  static HeapBlocks blocks_for(std::size_t expected);
  /// Slots of the table; at least twice `size()`.
  std::size_t slot_count() const noexcept { return slots_.size(); }

  /// Forgets every key, keeping the table's capacity; a sparse table costs its keys, not its capacity.
  void clear() {
    if (4U * keys_.size() >= slots_.size()) {
      slots_.assign(slots_.size(), Slot{0U, kAbsent});
    } else {
      // Every slot is located before any is emptied: an emptied slot would cut a later key's probe run.
      for (std::uint64_t& key : keys_) {
        key = Probe(key);
      }
      for (const std::uint64_t slot : keys_) {
        slots_[static_cast<std::size_t>(slot)].id = kAbsent;
      }
    }
    keys_.clear();
  }

 private:
  struct Slot {
    std::uint64_t key;
    std::uint32_t id;
  };
  static constexpr unsigned kBlockBits = 4U;
  static constexpr std::size_t kBlockMask = (std::size_t{1} << kBlockBits) - 1U;

  std::size_t Probe(std::uint64_t key) const {
    std::size_t slot =
        (static_cast<std::size_t>(((key >> kBlockBits) * 0x9E3779B97F4A7C15ULL) >> shift_) & ~kBlockMask) |
        static_cast<std::size_t>(key & kBlockMask);
    while (slots_[slot].id != kAbsent && slots_[slot].key != key) {
      slot = (slot + 1U) & mask_;
    }
    return slot;
  }

  // Sizes the table for `keys` keys at half load and re-files the keys numbered so far under their ids.
  void Rehash(std::size_t keys);

  std::vector<Slot> slots_;
  std::vector<std::uint64_t> keys_;
  unsigned shift_ = 0U;
  std::size_t mask_ = 0U;
};

}  // namespace formulon

#endif  // FORMULON_UTILS_DENSE_KEY_INDEX_H_
