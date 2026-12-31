//
// The `<autoSortScope>` a pivot field keeps as read in `PivotField::raw_children_xml`.
//
// A sort by a data field's totals is lifted into `SortSpec::by_field` on load; every other scope stays as text. One of
// those is a sort by the values of a single item of a field on the other axis (one column of the report), read here in
// the form Excel writes. Its item is a position in that field's item list, which a refresh does not renumber.

#ifndef FORMULON_PIVOT_KEPT_SORT_SCOPE_H_
#define FORMULON_PIVOT_KEPT_SORT_SCOPE_H_

#include <cstddef>
#include <cstdint>
#include <optional>
#include <vector>

#include "pivot/pivot_table.h"
#include "pivot/pivot_types.h"

namespace formulon::pivot {

/// A sort by data field `data_field` within the item at position `item` of field `field`'s items.
struct ItemSort {
  std::uint32_t data_field = 0;
  std::uint32_t field = 0;
  std::uint32_t item = 0;
};

/// The sort by one item that `field` keeps, or `nullopt` when it is sorted another way.
std::optional<ItemSort> kept_item_sort(const PivotField& field);

/// Points the sort by one item that `field` keeps at field `index`; no effect without one.
void set_kept_item_sort_field(PivotField& field, std::uint32_t index);

/// Removes the sort scope `field` keeps.
void erase_kept_sort_scope(PivotField& field);

/// Points the kept sort scope at `new_index` of the data field it names; true when that is `gone`.
bool remap_kept_sort_scope(PivotField& field, const std::vector<std::size_t>& new_index, std::size_t gone);

/// Puts `field`, sorted by values the report no longer shows, in manual order.
void end_value_sort(PivotField& field);

/// Ends every sort by an item of field `field_index`, as Excel does when that field leaves the report.
void end_item_sorts_by(PivotTable& table, std::size_t field_index);

}  // namespace formulon::pivot

#endif  // FORMULON_PIVOT_KEPT_SORT_SCOPE_H_
