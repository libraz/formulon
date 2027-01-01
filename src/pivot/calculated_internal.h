//
// Helpers shared by the calculated-field / calculated-item edit operations
// (`calculated_edit.cpp`) and the evaluation plan (`calculated.cpp`).

#ifndef FORMULON_PIVOT_CALCULATED_INTERNAL_H_
#define FORMULON_PIVOT_CALCULATED_INTERNAL_H_

#include <cstddef>
#include <cstdint>
#include <optional>
#include <string_view>

#include "pivot/pivot_cache.h"
#include "pivot/pivot_types.h"

namespace formulon::pivot::detail {

/// The shared item a `<calculatedItem>` entry defines: the first item its area
/// selects on its own field.
inline std::optional<std::uint32_t> entry_item(const PivotCalculatedItem& entry) {
  if (!entry.has_area) {
    return std::nullopt;
  }
  for (const PivotAreaReference& reference : entry.area.references) {
    if (reference.field == entry.cache_field_index && !reference.items.empty()) {
      return reference.items.front();
    }
  }
  return std::nullopt;
}

/// The first `<calculatedItem>` entry of `cache`, other than `skip`, that defines shared item `item` of cache field
/// `field`. Several can: the report holds one formula per area.
std::optional<std::size_t> entry_of_item(const PivotCache& cache, std::size_t field, std::size_t item,
                                         std::optional<std::size_t> skip = std::nullopt);

/// Whether a `<calculatedItem>` entry of `cache` defines shared item `item` of cache field `field`.
inline bool item_has_formula(const PivotCache& cache, std::size_t field, std::size_t item) {
  return entry_of_item(cache, field, item).has_value();
}

}  // namespace formulon::pivot::detail

#endif  // FORMULON_PIVOT_CALCULATED_INTERNAL_H_
