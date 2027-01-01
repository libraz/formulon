//
// Unit tests for the key table in `utils/dense_key_index.h`: how it grows, and
// that growth keeps every id.

#include "utils/dense_key_index.h"

#include <cstddef>
#include <cstdint>

#include "gtest/gtest.h"

namespace formulon {
namespace {

// The table doubles when it is half full, so it never holds more than four slots per key past its first block.
TEST(DenseKeyIndex, GrowthDoublesTheTableAndKeepsEveryId) {
  DenseKeyIndex index;
  std::size_t slots = index.slot_count();
  for (std::uint32_t id = 0; id < 5000U; ++id) {
    ASSERT_EQ(index.intern(id * 37ULL), id);
    if (index.slot_count() != slots) {
      ASSERT_EQ(index.slot_count(), 2U * slots) << id;
      slots = index.slot_count();
    }
    ASSERT_GE(slots, 2U * index.size());
  }
  for (std::uint32_t id = 0; id < 5000U; ++id) {
    ASSERT_EQ(index.find(id * 37ULL), id);
  }
  EXPECT_EQ(index.find(1U), DenseKeyIndex::kAbsent);
}

// A table sized for its keys up front does not grow while they arrive.
TEST(DenseKeyIndex, ATableSizedUpFrontDoesNotGrow) {
  DenseKeyIndex index(1000U);
  const std::size_t slots = index.slot_count();
  for (std::uint32_t id = 0; id < 1000U; ++id) {
    index.intern(id);
  }
  EXPECT_EQ(index.slot_count(), slots);
}

}  // namespace
}  // namespace formulon
