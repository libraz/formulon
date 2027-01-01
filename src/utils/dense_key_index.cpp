#include "utils/dense_key_index.h"

#include <cstddef>
#include <cstdint>

namespace formulon {

void DenseKeyIndex::Rehash(std::size_t keys) {
  unsigned bits = kBlockBits;
  while ((std::size_t{1} << bits) < keys * 2U) {
    ++bits;
  }
  shift_ = 64U - bits;
  mask_ = (std::size_t{1} << bits) - 1U;
  slots_.assign(mask_ + 1U, Slot{0U, kAbsent});
  for (std::uint32_t id = 0; id < keys_.size(); ++id) {
    slots_[Probe(keys_[id])] = Slot{keys_[id], id};
  }
}

}  // namespace formulon
