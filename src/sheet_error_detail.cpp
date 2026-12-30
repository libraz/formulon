//
// The error-detail side table of `Sheet`: the detail kept beside a cell's
// error value, and the per-element details of a spill region's cells, with
// their reads, writes, range clears and replacement.

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <optional>
#include <utility>
#include <vector>

#include "sheet.h"
#include "sheet_spill_table.h"
#include "sheet_structural_edit_internal.h"
#include "utils/index_sort.h"

namespace formulon {

namespace {

bool error_detail_key_less(const std::pair<CellAddress, CellErrorDetail>& entry, CellAddress key) noexcept {
  return entry.first.row != key.row ? entry.first.row < key.row : entry.first.col < key.col;
}

bool element_detail_index_less(const SpillElementDetail& entry, std::size_t index) noexcept {
  return entry.index < index;
}

// Calls `fn(address, detail)` for each spilled element detail inside the inclusive rectangle.
template <typename Fn>
void ForEachElementDetailIn(const SpillTable& table, std::uint32_t first_row, std::uint32_t first_col,
                            std::uint32_t last_row, std::uint32_t last_col, Fn&& fn) {
  table.for_each_region_in(first_row, static_cast<std::uint64_t>(last_row) + 1U, first_col,
                           static_cast<std::uint64_t>(last_col) + 1U, [&](const SpillRegion& region) {
                             if (region.element_details.empty()) {
                               return;
                             }
                             const std::uint32_t top = std::max(first_row, region.anchor_row);
                             const std::uint64_t bottom = std::min<std::uint64_t>(
                                 last_row, static_cast<std::uint64_t>(region.anchor_row) + region.rows - 1U);
                             const std::size_t begin = SpillCellIndex(region, top, region.anchor_col);
                             auto it = std::lower_bound(region.element_details.begin(), region.element_details.end(),
                                                        begin, element_detail_index_less);
                             for (; it != region.element_details.end(); ++it) {
                               const std::uint32_t row = region.anchor_row + it->index / region.cols;
                               if (row > bottom) {
                                 break;
                               }
                               const std::uint32_t col = region.anchor_col + it->index % region.cols;
                               if (col >= first_col && col <= last_col) {
                                 fn(CellAddress{row, col}, it->detail);
                               }
                             }
                           });
}

}  // namespace

std::optional<CellErrorDetail> Sheet::error_detail_at(std::uint32_t row, std::uint32_t col) const {
  if (error_detail_count_.get() == 0U) {
    return std::nullopt;
  }
  const ReadLock guard(*this);
  const CellAddress key{row, col};
  const auto it = std::lower_bound(error_details_.begin(), error_details_.end(), key, error_detail_key_less);
  if (it == error_details_.end() || it->first != key) {
    return std::nullopt;
  }
  return it->second;
}

std::optional<CellErrorDetail> Sheet::spill_element_detail_at(std::uint32_t row, std::uint32_t col) const {
  if (spill_element_detail_count_.get() == 0U) {
    return std::nullopt;
  }
  const ReadLock guard(*this);
  const SpillRegion* region = spill_table_ != nullptr ? find_region_covering(*spill_table_, row, col) : nullptr;
  if (region == nullptr || region->element_details.empty()) {
    return std::nullopt;
  }
  const std::size_t index = SpillCellIndex(*region, row, col);
  const auto it = std::lower_bound(region->element_details.begin(), region->element_details.end(), index,
                                   element_detail_index_less);
  if (it == region->element_details.end() || it->index != index) {
    return std::nullopt;
  }
  return it->detail;
}

bool Sheet::has_error_detail_in(std::uint32_t first_row, std::uint32_t first_col, std::uint32_t last_row,
                                std::uint32_t last_col) const {
  if (!has_error_details()) {
    return false;
  }
  std::vector<std::pair<CellAddress, CellErrorDetail>> found;
  error_details_in(first_row, first_col, last_row, last_col, &found);
  return !found.empty();
}

void Sheet::error_details_in(std::uint32_t first_row, std::uint32_t first_col, std::uint32_t last_row,
                             std::uint32_t last_col, std::vector<std::pair<CellAddress, CellErrorDetail>>* out) const {
  if (!has_error_details()) {
    return;
  }
  const ReadLock guard(*this);
  auto it = std::lower_bound(error_details_.begin(), error_details_.end(), CellAddress{first_row, first_col},
                             error_detail_key_less);
  for (; it != error_details_.end() && it->first.row <= last_row; ++it) {
    if (it->first.col >= first_col && it->first.col <= last_col) {
      out->push_back(*it);
    }
  }
  if (spill_table_ != nullptr && spill_table_->element_detail_total != 0U) {
    ForEachElementDetailIn(
        *spill_table_, first_row, first_col, last_row, last_col,
        [out](CellAddress address, const CellErrorDetail& detail) { out->emplace_back(address, detail); });
  }
}

void Sheet::set_error_detail(std::uint32_t row, std::uint32_t col, CellErrorDetail detail) {
  const WriteLock guard(*this);
  const CellAddress key{row, col};
  const auto it = std::lower_bound(error_details_.begin(), error_details_.end(), key, error_detail_key_less);
  if (it != error_details_.end() && it->first == key) {
    it->second = detail;
  } else {
    error_details_.emplace(it, key, detail);
  }
  error_detail_count_.set(error_details_.size());
}

void Sheet::clear_error_detail(std::uint32_t row, std::uint32_t col) {
  if (error_detail_count_.get() == 0U) {
    return;
  }
  const WriteLock guard(*this);
  const CellAddress key{row, col};
  const auto it = std::lower_bound(error_details_.begin(), error_details_.end(), key, error_detail_key_less);
  if (it != error_details_.end() && it->first == key) {
    error_details_.erase(it);
    error_detail_count_.set(error_details_.size());
  }
}

std::vector<std::pair<CellAddress, CellErrorDetail>> Sheet::spill_element_details() const {
  std::vector<std::pair<CellAddress, CellErrorDetail>> out;
  if (spill_element_detail_count_.get() == 0U) {
    return out;
  }
  const ReadLock guard(*this);
  if (spill_table_ != nullptr) {
    ForEachElementDetailIn(
        *spill_table_, 0U, 0U, kMaxRows - 1U, kMaxCols - 1U,
        [&out](CellAddress address, const CellErrorDetail& detail) { out.emplace_back(address, detail); });
  }
  return out;
}

std::vector<std::pair<CellAddress, CellErrorDetail>> Sheet::error_details() const {
  if (error_detail_count_.get() == 0U) {
    return {};
  }
  const ReadLock guard(*this);
  return error_details_;
}

namespace detail {

void sort_error_details(std::vector<std::pair<CellAddress, CellErrorDetail>>& entries) {
  sort_by_index(entries, [](const std::pair<CellAddress, CellErrorDetail>& lhs,
                            const std::pair<CellAddress, CellErrorDetail>& rhs) {
    return error_detail_key_less(lhs, rhs.first);
  });
}

}  // namespace detail

void Sheet::replace_error_details(std::vector<std::pair<CellAddress, CellErrorDetail>> entries) {
  // Stable order by address; of duplicate addresses the last entry wins.
  detail::sort_error_details(entries);
  std::size_t kept = 0U;
  for (std::size_t i = 0U; i < entries.size(); ++i) {
    if (kept != 0U && entries[kept - 1U].first == entries[i].first) {
      entries[kept - 1U] = entries[i];
    } else {
      entries[kept++] = entries[i];
    }
  }
  entries.resize(kept);
  const WriteLock guard(*this);
  error_details_ = std::move(entries);
  error_detail_count_.set(error_details_.size());
}

}  // namespace formulon
