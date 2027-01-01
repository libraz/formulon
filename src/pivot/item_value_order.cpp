#include "pivot/item_value_order.h"

#include <cstddef>
#include <cstdint>
#include <utility>
#include <vector>

namespace formulon::pivot {

namespace {

// Comparisons allowed per item; n items take at most n * n / 2.
constexpr std::uint64_t kStepsPerItem = 1024U;

// The inclusive range of positions still to sort.
struct Range {
  std::size_t left;
  std::size_t right;
};

class ValueSorter {
 public:
  ValueSorter(const std::vector<std::uint32_t>& ranks, bool ascending)
      : ranks_(ranks), ascending_(ascending), steps_(kStepsPerItem * ranks.size()) {
    order_.reserve(ranks.size());
    for (std::uint32_t i = 0; i < ranks.size(); ++i) {
      order_.push_back(i);
    }
  }

  std::vector<std::uint32_t> run() {
    std::vector<Range> pending;
    if (order_.size() > 1U) {
      pending.push_back({0U, order_.size() - 1U});
    }
    while (!pending.empty()) {
      const Range range = pending.back();
      pending.pop_back();
      if (all_equal(range)) {
        order_equal(range);
      } else if (steps_ < range.right - range.left) {
        order_rest(range);
      } else {
        const std::size_t middle = partition(range);
        const std::size_t below = middle - range.left;
        const std::size_t above = range.right - middle;
        // The two sides do not affect each other; the shorter one runs first, which keeps `pending` short.
        for (const bool low : {below > above, below <= above}) {
          if (low && below > 1U) {
            pending.push_back({range.left, middle - 1U});
          } else if (!low && above > 1U) {
            pending.push_back({middle + 1U, range.right});
          }
        }
      }
    }
    return std::move(order_);
  }

 private:
  std::uint32_t rank(std::size_t at) const { return ranks_[order_[at]]; }

  bool all_equal(const Range& range) const {
    for (std::size_t i = range.left + 1U; i <= range.right; ++i) {
      if (rank(i) != rank(range.left)) {
        return false;
      }
    }
    return true;
  }

  // One pass around the middle item, which ends at the returned position. Descending, equal items pass too.
  std::size_t partition(const Range& range) {
    steps_ -= range.right - range.left;
    std::swap(order_[range.left], order_[range.left + (range.right - range.left) / 2U]);
    const std::uint32_t pivot = rank(range.left);
    std::size_t last = range.left;
    for (std::size_t i = range.left + 1U; i <= range.right; ++i) {
      if ((rank(i) < pivot) == ascending_) {
        ++last;
        std::swap(order_[last], order_[i]);
      }
    }
    std::swap(order_[range.left], order_[last]);
    return last;
  }

  // What the passes do to items that are all equal, without comparing: each pass places one item.
  void order_equal(Range range) {
    while (range.left < range.right) {
      std::swap(order_[range.left], order_[range.left + (range.right - range.left) / 2U]);
      if (ascending_) {
        ++range.left;
      } else {
        std::swap(order_[range.left], order_[range.right]);
        --range.right;
      }
    }
  }

  void order_rest(const Range& range) {
    std::vector<std::uint64_t> keys;
    keys.reserve(range.right - range.left + 1U);
    for (std::size_t i = range.left; i <= range.right; ++i) {
      const std::uint32_t by_rank = ascending_ ? rank(i) : ~rank(i);
      keys.push_back((static_cast<std::uint64_t>(by_rank) << 32U) | order_[i]);
    }
    sort_ascending(keys);
    for (std::size_t i = 0; i < keys.size(); ++i) {
      order_[range.left + i] = static_cast<std::uint32_t>(keys[i]);
    }
  }

  const std::vector<std::uint32_t>& ranks_;
  bool ascending_;
  std::uint64_t steps_;
  std::vector<std::uint32_t> order_;
};

}  // namespace

std::vector<std::uint32_t> value_ranks(std::uint32_t count, IndexLess less) {
  std::vector<std::uint32_t> order;
  sorted_index_order(order, count, less);
  std::vector<std::uint32_t> ranks(count);
  std::uint32_t rank = 0;
  for (std::uint32_t i = 0; i < count; ++i) {
    rank += i != 0U && less(order[i - 1U], order[i]) ? 1U : 0U;
    ranks[order[i]] = rank;
  }
  return ranks;
}

std::vector<std::uint32_t> value_sort_order(const std::vector<std::uint32_t>& ranks, bool ascending) {
  return ValueSorter(ranks, ascending).run();
}

}  // namespace formulon::pivot
