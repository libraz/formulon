#include "utils/dense_key_index.h"

#include <cstddef>
#include <cstdint>

#include "utils/heap_budget.h"

namespace formulon {
namespace {

// The size of a table at most half full with `keys` keys, as a power of two no lower than `least`.
unsigned SlotBits(std::size_t keys, unsigned least) {
  unsigned bits = least;
  while ((std::size_t{1} << bits) < keys * 2U) {
    ++bits;
  }
  return bits;
}

}  // namespace

HeapBlocks DenseKeyIndex::next_key_blocks() const {
  HeapBlocks blocks{next_list_bytes(keys_)};
  if (2U * (keys_.size() + 1U) > slots_.size()) {
    blocks.add(std::uint64_t{2U} * slots_.size() * sizeof(Slot));
  }
  return blocks;
}

HeapBlocks DenseKeyIndex::blocks_for(std::size_t expected) {
  return {std::uint64_t{expected} * sizeof(std::uint64_t),
          (std::uint64_t{1} << SlotBits(expected, kBlockBits)) * sizeof(Slot)};
}

void DenseKeyIndex::Rehash(std::size_t keys) {
  const unsigned bits = SlotBits(keys, kBlockBits);
  shift_ = 64U - bits;
  mask_ = (std::size_t{1} << bits) - 1U;
  slots_.assign(mask_ + 1U, Slot{0U, kAbsent});
  for (std::uint32_t id = 0; id < keys_.size(); ++id) {
    slots_[Probe(keys_[id])] = Slot{keys_[id], id};
  }
}

}  // namespace formulon
