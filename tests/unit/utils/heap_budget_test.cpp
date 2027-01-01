//
// Unit tests for the questions of `utils/heap_budget.h` and for the sizes the
// growing tables ask with.

#include "utils/heap_budget.h"

#include <cstddef>
#include <cstdint>
#include <vector>

#include "eval/dep_graph.h"
#include "eval/dirty_set.h"
#include "gtest/gtest.h"
#include "utils/dense_key_index.h"
#include "utils/error.h"

namespace formulon {
namespace {

struct UnlimitedAfter {
  ~UnlimitedAfter() { reset_heap_for_testing(); }
};

TEST(HeapBudget, AsksForTheBlocksAndTheReserve) {
  const UnlimitedAfter restore;
  EXPECT_TRUE(static_cast<bool>(check_heap({UINT32_MAX})));
  set_heap_for_testing(kHeapReserveBytes + 300U);
  EXPECT_TRUE(static_cast<bool>(check_heap()));
  EXPECT_TRUE(static_cast<bool>(check_heap({100U, 0U, 200U})));
  auto refused = check_heap({100U, 201U});
  ASSERT_FALSE(static_cast<bool>(refused));
  EXPECT_EQ(refused.error().code, FormulonErrorCode::kOutOfMemory);
  EXPECT_EQ(refused.error().context(), "part=heap requested=33554733");
  EXPECT_EQ(reset_heap_for_testing(), 3);
}

TEST(HeapBudget, OneQuestionCanBeRefusedAlone) {
  const UnlimitedAfter restore;
  set_heap_for_testing(0U, 1);
  EXPECT_TRUE(static_cast<bool>(check_heap()));
  EXPECT_FALSE(static_cast<bool>(check_heap()));
  EXPECT_TRUE(static_cast<bool>(check_heap()));
}

TEST(HeapBudget, AListAsksOnlyWhenItIsFull) {
  std::vector<std::uint64_t> list;
  list.reserve(4U);
  EXPECT_EQ(next_list_bytes(list), 0U);
  list.resize(list.capacity());
  EXPECT_EQ(next_list_bytes(list), 2U * list.size() * sizeof(std::uint64_t));
}

// The table asks for its next size on exactly the key that makes it grow.
TEST(HeapBudget, AKeyTableAsksWhenItsNextKeyGrowsIt) {
  DenseKeyIndex index;
  std::size_t asked = 0U;
  for (std::uint64_t key = 0; key < 5000U; ++key) {
    const std::uint64_t next = index.next_key_blocks().total();
    const std::size_t slots = index.slot_count();
    index.intern(key);
    if (index.slot_count() != slots) {
      EXPECT_GE(next, 16U * index.slot_count()) << key;
      ++asked;
    }
  }
  EXPECT_GT(asked, 5U);
}

TEST(HeapBudget, AMarkIsRefusedOnlyWhenItGrowsTheSet) {
  const UnlimitedAfter restore;
  eval::DirtySet dirty;
  set_heap_for_testing(0U);
  std::uint32_t refused = 0U;
  for (std::uint32_t row = 0; row < 1000U; ++row) {
    refused += dirty.check_room_for_mark() ? 0U : 1U;
    dirty.mark(eval::CellNodeId{0U, row, 0U});
  }
  EXPECT_GT(refused, 0U);
  EXPECT_LT(refused, 50U);
}

}  // namespace
}  // namespace formulon
