//
// Moving a pivot table's definition onto a cache whose fields or shared items
// changed: a refresh rebuilds both, a removed calculated field drops one.
//
// Index-keyed state follows the field and item maps: the field list, the axis
// orders, page fields and their selected item, data fields and their show-as
// base, filters, pivot items, format and chart-format areas. Name-keyed state (`source_name`, a sort's
// `by_field`, a filter's `field_name`) follows a field's new spelling. State
// on a dropped field goes with it.

#ifndef FORMULON_PIVOT_FIELD_REMAP_H_
#define FORMULON_PIVOT_FIELD_REMAP_H_

#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <vector>

#include "pivot/pivot_cache.h"
#include "pivot/pivot_table.h"
#include "pivot/pivot_types.h"
#include "utils/function_ref.h"

namespace formulon::pivot {

/// Per old index, its new index; empty when the entry is gone.
using IndexMap = std::vector<std::optional<std::uint32_t>>;

/// `map[index]`, or empty when `index` is past the map.
inline std::optional<std::uint32_t> mapped(const IndexMap& map, std::size_t index) {
  return index < map.size() ? map[index] : std::nullopt;
}

/// Where each field and item of a cache went.
struct FieldRemap {
  /// Per old field, its new index; empty when the field is gone.
  IndexMap fields;
  /// Per old field, per old item (a shared item, or a group item of a group
  /// field), its new index; empty when the item is gone. A field without an
  /// entry, or with an empty one, keeps its items as they are.
  std::vector<IndexMap> items;
  /// Per new field, the spelling it now has. Empty keeps every name.
  std::vector<std::string> names;
};

/// Rewrites `table` for `cache`, the cache `remap` leads to.
///
/// Fields keep their placement at their new index; a new index no old field
/// reaches gets an unplaced field. A dropped field leaves the axes, its data
/// fields and the filters on it go, and a show-as base on it is cleared.
///
/// A field's items keep their order with indices remapped; an item whose
/// shared item is gone is removed, one kept as missing is marked `m="1"`, and
/// every shared item no item names (missing and calculated ones aside) is
/// appended, hidden when the field still hides an item. A field sorted
/// ascending or descending is re-sorted, missing items included; an in-place
/// group sorts by `in_place_group_item_rank`. Positions
/// into a field's items (a page field's item, a show-as base item) follow.
///
/// A format or chart format's area follows too: its `<x v>` positions into a
/// field's items, and into the data fields for the data pseudo-field. One whose
/// field, item or data field is gone is removed; chart format ids are kept.
///
/// Sorting collates under the caller's `eval::ScopedEvalProfile`.
void remap_table(PivotTable& table, const PivotCache& cache, const FieldRemap& remap);

/// Whether item `a` of `cache_field` sorts before item `b` ascending: an in-place group's items by
/// `in_place_group_item_rank`, shared items by value. The caller holds an `eval::ScopedEvalProfile`.
bool item_order_less(const PivotCacheField& cache_field, std::uint32_t a, std::uint32_t b);

/// Removes the formats, then the chart formats, whose area `drop` returns true for; `drop` may rewrite the area.
void erase_areas_if(PivotTable& table, FunctionRef<bool(PivotTableArea&)> drop);

/// Removes the format and chart-format areas of `table` naming a pivot field
/// `fields` maps to none; a field it keeps maps to its own index, and the field
/// list itself is left as it is.
void drop_formats_on_fields(PivotTable& table, const IndexMap& fields);

/// Empties the item list of field `field_index`, with what addresses its positions: a page selection and a show-as
/// base item are cleared, and the formats and chart formats naming its items are removed.
void clear_field_items(PivotTable& table, std::size_t field_index);

/// Removes the date filters of `table` on a cache field that does not hold nothing but dates (a mixed or
/// numeric field, whose filter Excel drops at refresh). Filters on group fields stay.
void discard_date_filters_on_non_date_fields(PivotTable& table, const PivotCache& cache);

/// The table entry of cache field `field` on no axis. A calculated field's
/// entry cannot be dragged to an axis.
PivotField unplaced_pivot_field(const PivotCacheField& field);

/// Position of `field` on its axis in `table` (rows, columns, then pages), or
/// empty when it is on none.
std::optional<std::uint32_t> axis_position(const PivotTable& table, std::size_t field);

/// Sets each calculated item's `<pivotArea fieldPosition>` to its field's
/// place on `table`'s axes, where the table places it.
void place_calculated_item_areas(PivotCache& cache, const PivotTable& table);

/// Forgets what was derived from the table's definition: its last result,
/// the span read from a file, and the report items written with it.
void clear_derived_state(PivotTable& table);

/// Drops the location offsets read with a span Excel wrote once the span is no
/// longer authored and the report has been projected; the writer then derives
/// them from the model.
void drop_derived_location(PivotTable& table);

}  // namespace formulon::pivot

#endif  // FORMULON_PIVOT_FIELD_REMAP_H_
