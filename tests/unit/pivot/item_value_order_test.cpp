// The order of pivot items sorted by a value, equal values above all.

#include "pivot/item_value_order.h"

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <numeric>
#include <utility>
#include <vector>

#include "gtest/gtest.h"

namespace formulon::pivot {
namespace {

using Order = std::vector<std::uint32_t>;

// Places in the item list, the first being 1.
Order Places(const Order& ranks, bool ascending) {
  Order out = value_sort_order(ranks, ascending);
  for (std::uint32_t& at : out) {
    ++at;
  }
  return out;
}

// The passes as described for a range, each comparison made.
void PlainSort(const Order& ranks, bool ascending, Order& order, std::ptrdiff_t left, std::ptrdiff_t right) {
  if (left >= right) {
    return;
  }
  std::swap(order[static_cast<std::size_t>(left)], order[static_cast<std::size_t>((left + right) / 2)]);
  const std::uint32_t pivot = ranks[order[static_cast<std::size_t>(left)]];
  std::ptrdiff_t last = left;
  for (std::ptrdiff_t i = left + 1; i <= right; ++i) {
    if ((ranks[order[static_cast<std::size_t>(i)]] < pivot) == ascending) {
      ++last;
      std::swap(order[static_cast<std::size_t>(last)], order[static_cast<std::size_t>(i)]);
    }
  }
  std::swap(order[static_cast<std::size_t>(left)], order[static_cast<std::size_t>(last)]);
  PlainSort(ranks, ascending, order, left, last - 1);
  PlainSort(ranks, ascending, order, last + 1, right);
}

// Orders Excel saves.
TEST(PivotItemValueOrder, EqualValuesTakeExcelsOrder) {
  EXPECT_EQ(Places(Order(5U, 0U), true), (Order{3, 1, 4, 2, 5}));
  EXPECT_EQ(Places(Order(5U, 0U), false), (Order{4, 1, 5, 2, 3}));
  EXPECT_EQ(Places(Order(6U, 0U), true), (Order{3, 4, 2, 5, 1, 6}));
  EXPECT_EQ(Places(Order(6U, 0U), false), (Order{4, 6, 5, 2, 1, 3}));
  EXPECT_EQ(Places(Order(7U, 0U), true), (Order{4, 1, 5, 3, 6, 2, 7}));
  EXPECT_EQ(Places(Order(7U, 0U), false), (Order{1, 6, 5, 2, 7, 3, 4}));
  EXPECT_EQ(Places(Order(8U, 0U), true), (Order{4, 5, 2, 6, 1, 7, 3, 8}));
  EXPECT_EQ(Places(Order(8U, 0U), false), (Order{8, 6, 5, 2, 7, 3, 1, 4}));
}

TEST(PivotItemValueOrder, NoItemAndOneItem) {
  EXPECT_TRUE(value_sort_order({}, true).empty());
  EXPECT_EQ(value_sort_order({0U}, false), Order{0U});
}

TEST(PivotItemValueOrder, TheShortcutsGiveTheOrderOfThePlainPasses) {
  std::uint32_t state = 12345U;
  for (std::size_t count = 2U; count <= 40U; ++count) {
    for (const std::uint32_t values : {1U, 2U, 3U, 8U, 1000U}) {
      Order ranks(count);
      for (std::uint32_t& rank : ranks) {
        state = state * 1103515245U + 12345U;
        rank = (state >> 16U) % values;
      }
      for (const bool ascending : {false, true}) {
        Order plain(count);
        std::iota(plain.begin(), plain.end(), 0U);
        PlainSort(ranks, ascending, plain, 0, static_cast<std::ptrdiff_t>(count) - 1);
        EXPECT_EQ(value_sort_order(ranks, ascending), plain) << count << " items of " << values << " values";
      }
    }
  }
}

// Nearly equal values stay within the bound, whatever lies above or below them.
TEST(PivotItemValueOrder, ALongListOfNearlyEqualValuesTakesTheOrderOfThePlainPasses) {
  constexpr std::size_t kItems = 4000U;
  Order ranks(kItems, 1U);
  ranks.front() = 2U;
  ranks.back() = 0U;
  for (const bool ascending : {false, true}) {
    Order plain(kItems);
    std::iota(plain.begin(), plain.end(), 0U);
    PlainSort(ranks, ascending, plain, 0, static_cast<std::ptrdiff_t>(kItems) - 1);
    EXPECT_TRUE(value_sort_order(ranks, ascending) == plain) << ascending;
  }
}

// Values that rise and then fall put a greatest one in the middle of every range, which costs the passes a share of all
// pairs; the bound still leaves them sorted.
TEST(PivotItemValueOrder, ALongListThatRisesAndFallsIsSorted) {
  Order ranks(20000U);
  for (std::size_t i = 0; i < ranks.size(); ++i) {
    ranks[i] = static_cast<std::uint32_t>(std::min(i, ranks.size() - i));
  }
  for (const bool ascending : {false, true}) {
    const Order order = value_sort_order(ranks, ascending);
    EXPECT_TRUE(std::is_sorted(order.begin(), order.end(), [&](std::uint32_t lhs, std::uint32_t rhs) {
      return ascending ? ranks[lhs] < ranks[rhs] : ranks[lhs] > ranks[rhs];
    }));
    Order all = order;
    std::sort(all.begin(), all.end());
    EXPECT_EQ(all.back(), ranks.size() - 1U);
    EXPECT_EQ(std::adjacent_find(all.begin(), all.end()), all.end());
  }
}

}  // namespace
}  // namespace formulon::pivot
