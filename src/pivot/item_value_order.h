// The order Excel gives pivot items sorted by a value, and takes them in for a top or bottom filter.
//
// The orders measured are those of a quicksort over the item list that takes the middle item of each range as its
// pivot, so items of equal value come out in an order of their own: not the list's, nor its reverse. The result depends
// on nothing but the values in list order and the direction.

#ifndef FORMULON_PIVOT_ITEM_VALUE_ORDER_H_
#define FORMULON_PIVOT_ITEM_VALUE_ORDER_H_

#include <cstdint>
#include <vector>

#include "utils/index_sort.h"

namespace formulon::pivot {

/// The rank of each of `count` items under `less`: items equal under it share a rank.
std::vector<std::uint32_t> value_ranks(std::uint32_t count, IndexLess less);

/// Positions of `ranks` in Excel's order. `ranks[i]` ranks the value of the `i`-th listed item: equal values share a
/// rank, a greater value has a greater one. Past a bound on the work, linear in the item count and out of reach below
/// 2048 items, what is left is ordered by rank, then by position.
std::vector<std::uint32_t> value_sort_order(const std::vector<std::uint32_t>& ranks, bool ascending);

}  // namespace formulon::pivot

#endif  // FORMULON_PIVOT_ITEM_VALUE_ORDER_H_
