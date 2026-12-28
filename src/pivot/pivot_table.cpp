#include "pivot/pivot_table.h"

#include <cstddef>
#include <utility>
#include <vector>

namespace formulon::pivot {

void PivotTable::erase_active_filters_if(FilterRemoval remove, void* ctx) {
  const std::size_t n = active_filters_.size();
  std::vector<std::size_t> kept_before(n + 1U, 0U);
  std::vector<PivotFilter> kept;
  for (std::size_t i = 0; i < n; ++i) {
    kept_before[i] = kept.size();
    if (!remove(ctx, active_filters_[i])) {
      kept.push_back(std::move(active_filters_[i]));
    }
  }
  kept_before[n] = kept.size();
  active_filters_ = std::move(kept);
  for (RetainedPivotFilter& entry : retained_filters_) {
    entry.active_before = kept_before[entry.active_before < n ? entry.active_before : n];
  }
}

}  // namespace formulon::pivot
