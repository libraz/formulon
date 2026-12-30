#include "pivot/pivot_table.h"

#include <algorithm>
#include <cstddef>
#include <optional>
#include <utility>
#include <vector>

#include "pivot/field_lookup.h"
#include "pivot/filter_engine.h"
#include "pivot/pivot_types.h"

namespace formulon::pivot {
namespace {

// The field `filter` applies to: the one it names, else the one it was read against.
std::optional<std::size_t> filtered_field(const PivotTable& table, const PivotFilter& filter) {
  if (filter.field_name.empty() && filter.source.has_value()) {
    return filter.source->field_index;
  }
  return resolve_field_by_any_name(table, filter.field_name);
}

}  // namespace

void PivotTable::erase_active_filters_if(FilterRemoval remove, void* ctx) {
  const std::size_t n = active_filters_.size();
  std::vector<std::size_t> kept_before(n + 1U, 0U);
  std::vector<PivotFilter> kept;
  std::vector<bool> unfiltered(fields_.size(), false);
  const auto set_unfiltered = [&](std::optional<std::size_t> field, bool value) {
    if (field.has_value() && *field < unfiltered.size()) {
      unfiltered[*field] = value;
    }
  };
  for (std::size_t i = 0; i < n; ++i) {
    kept_before[i] = kept.size();
    if (!remove(ctx, active_filters_[i])) {
      kept.push_back(std::move(active_filters_[i]));
    } else if (is_value_filter_type(active_filters_[i].type)) {
      set_unfiltered(filtered_field(*this, active_filters_[i]), true);
    }
  }
  kept_before[n] = kept.size();
  active_filters_ = std::move(kept);
  for (RetainedPivotFilter& entry : retained_filters_) {
    entry.active_before = kept_before[entry.active_before < n ? entry.active_before : n];
    set_unfiltered(entry.field_index, false);
  }
  for (const PivotFilter& filter : active_filters_) {
    if (is_value_filter_type(filter.type)) {
      set_unfiltered(filtered_field(*this, filter), false);
    }
  }
  for (std::size_t i = 0; i < unfiltered.size(); ++i) {
    if (unfiltered[i]) {
      auto& attrs = fields_[i].passthrough_attrs;
      attrs.erase(
          std::remove_if(attrs.begin(), attrs.end(), [](const auto& attr) { return attr.first == "measureFilter"; }),
          attrs.end());
    }
  }
}

}  // namespace formulon::pivot
