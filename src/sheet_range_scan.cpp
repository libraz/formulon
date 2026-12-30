//
// Rectangle scans over the sparse cell store: populated extent, ranged
// cell enumeration and bulk range reads. All of them read `rows_` and the
// spill table under the sheet's one lock; see `sheet.h` for the contracts.

#include <algorithm>
#include <cassert>
#include <cstddef>
#include <cstdint>
#include <mutex>
#include <optional>
#include <utility>
#include <vector>

#include "cell.h"
#include "sheet.h"
#include "sheet_spill_table.h"
#include "utils/arena.h"
#include "utils/index_sort.h"
#include "value.h"

namespace formulon {

namespace {

// Calls `fn(row, cells)` for each stored row in [row_begin, row_end), walking
// whichever of the stored rows and the rectangle's rows is the smaller set.
template <typename Rows, typename Fn>
void for_each_stored_row_in(const Rows& rows, std::uint64_t row_begin, std::uint64_t row_end, Fn&& fn) {
  if (row_end <= row_begin) {
    return;
  }
  if (static_cast<std::uint64_t>(rows.size()) <= row_end - row_begin) {
    for (const auto& [row, cells] : rows) {
      if (static_cast<std::uint64_t>(row) >= row_begin && static_cast<std::uint64_t>(row) < row_end) {
        fn(row, cells);
      }
    }
    return;
  }
  for (std::uint64_t row = row_begin; row < row_end; ++row) {
    const auto it = rows.find(static_cast<std::uint32_t>(row));
    if (it != rows.end()) {
      fn(static_cast<std::uint32_t>(row), it->second);
    }
  }
}

// The regions of a scan that meet the current row, left to right, while the rows are visited downwards. Committed
// regions do not overlap, so their column spans in one row are disjoint.
class RowRegions {
 public:
  void add(const SpillRegion& region) { regions_.push_back(&region); }
  bool empty() const noexcept { return regions_.empty(); }
  /// Orders the added regions; call once before the first `at_row`.
  void start() {
    sort_by_index(regions_, [](const SpillRegion* lhs, const SpillRegion* rhs) {
      return lhs->anchor_row != rhs->anchor_row ? lhs->anchor_row < rhs->anchor_row : lhs->anchor_col < rhs->anchor_col;
    });
  }
  /// The regions covering a cell of `row`, which is past every row asked for before.
  const std::vector<const SpillRegion*>& at_row(std::uint32_t row) {
    const auto ended = [row](const SpillRegion* region) {
      return static_cast<std::uint64_t>(region->anchor_row) + region->rows <= row;
    };
    active_.erase(std::remove_if(active_.begin(), active_.end(), ended), active_.end());
    const std::size_t kept = active_.size();
    for (; next_ < regions_.size() && regions_[next_]->anchor_row <= row; ++next_) {
      if (!ended(regions_[next_])) {
        active_.push_back(regions_[next_]);
      }
    }
    if (active_.size() != kept) {
      sort_by_index(active_,
                    [](const SpillRegion* lhs, const SpillRegion* rhs) { return lhs->anchor_col < rhs->anchor_col; });
    }
    return active_;
  }

 private:
  std::vector<const SpillRegion*> regions_;
  std::vector<const SpillRegion*> active_;
  std::size_t next_ = 0;
};

}  // namespace

std::size_t Sheet::materialised_cells_in_rect_locked(std::uint32_t row_begin, std::uint64_t row_end,
                                                     std::uint32_t col_begin, std::uint64_t col_end) const noexcept {
  std::size_t total = 0;
  for_each_stored_row_in(rows_, row_begin, row_end, [&](std::uint32_t, const RowCells& cells) {
    total += cells.count_in(col_begin, col_end) + cells.run_count_in(col_begin, col_end);
  });
  return total;
}

std::vector<std::pair<std::uint32_t, std::uint64_t>> Sheet::enumeration_intervals_locked(std::uint32_t row) const {
  std::vector<std::pair<std::uint32_t, std::uint64_t>> spans;
  if (const auto it = rows_.find(row); it != rows_.end()) {
    for (const RowCells::Entry entry : it->second) {
      spans.emplace_back(entry.col, static_cast<std::uint64_t>(entry.col) + 1U);
    }
    for (const StyleRun& run : it->second.runs()) {
      spans.emplace_back(run.first, static_cast<std::uint64_t>(run.last) + 1U);
    }
  }
  if (spill_table_ != nullptr) {
    spill_table_->for_each_region_in(
        row, static_cast<std::uint64_t>(row) + 1U, 0U, kMaxCols, [&spans, row](const SpillRegion& region) {
          // The anchor is a stored cell, not a phantom.
          const std::uint32_t from = region.anchor_col + (row == region.anchor_row ? 1U : 0U);
          const std::uint64_t to = static_cast<std::uint64_t>(region.anchor_col) + region.cols;
          if (from < to) {
            spans.emplace_back(from, to);
          }
        });
  }
  sort_by_index(spans, [](const std::pair<std::uint32_t, std::uint64_t>& lhs,
                          const std::pair<std::uint32_t, std::uint64_t>& rhs) { return lhs.first < rhs.first; });
  std::size_t kept = 0U;
  for (std::size_t i = 0; i < spans.size(); ++i) {
    if (kept != 0U && spans[i].first <= spans[kept - 1U].second) {
      spans[kept - 1U].second = std::max(spans[kept - 1U].second, spans[i].second);
    } else {
      spans[kept++] = spans[i];
    }
  }
  spans.resize(kept);
  return spans;
}

std::vector<Sheet::EnumerationRow> Sheet::cell_enumeration_rows() const {
  const ReadLock guard(*this);
  std::vector<std::uint32_t> keys;
  keys.reserve(rows_.size());
  for (const auto& [row, cells] : rows_) {
    if (cells.has_any()) {
      keys.push_back(row);
    }
  }
  if (spill_table_ != nullptr) {
    for (const auto& [unused, region] : spill_table_->by_anchor) {
      (void)unused;
      for (std::uint32_t r = 0; r < region.rows; ++r) {
        keys.push_back(region.anchor_row + r);
      }
    }
  }
  sort_ascending(keys);
  keys.erase(std::unique(keys.begin(), keys.end()), keys.end());
  std::vector<EnumerationRow> out;
  out.reserve(keys.size());
  std::uint64_t total = 0U;
  for (const std::uint32_t row : keys) {
    std::uint64_t count = 0U;
    for (const auto& [from, to] : enumeration_intervals_locked(row)) {
      count += to - from;
    }
    if (count != 0U) {
      total += count;
      out.push_back({row, total});
    }
  }
  return out;
}

std::optional<std::uint32_t> Sheet::cell_enumeration_col(std::uint32_t row, std::uint64_t ordinal) const {
  const ReadLock guard(*this);
  for (const auto& [from, to] : enumeration_intervals_locked(row)) {
    if (ordinal < to - from) {
      return static_cast<std::uint32_t>(from + ordinal);
    }
    ordinal -= to - from;
  }
  return std::nullopt;
}

std::optional<Sheet::PopulatedExtent> Sheet::populated_extent(std::uint32_t first_row, std::uint32_t first_col,
                                                              std::uint32_t last_row,
                                                              std::uint32_t last_col) const noexcept {
  if (!rect_in_grid(first_row, first_col, last_row, last_col)) {
    return std::nullopt;
  }

  const ReadLock guard(*this);
  PopulatedExtent extent;
  bool any = false;
  const auto include = [&](std::uint32_t row, std::uint32_t col) {
    if (!any) {
      extent.first_row = extent.last_row = row;
      extent.first_col = extent.last_col = col;
      any = true;
      return;
    }
    extent.first_row = std::min(extent.first_row, row);
    extent.first_col = std::min(extent.first_col, col);
    extent.last_row = std::max(extent.last_row, row);
    extent.last_col = std::max(extent.last_col, col);
  };

  // Only stored cells in the column span are visited; a stored cell with no
  // formula and a blank value is not content.
  const auto scan_row = [&](std::uint32_t row, const RowCells& cells) {
    for (const auto& [col, cell] : cells.entries_in(first_col, static_cast<std::uint64_t>(last_col) + 1U)) {
      if (has_cell_content(cell)) {
        include(row, col);
      }
    }
  };
  for_each_stored_row_in(rows_, first_row, static_cast<std::uint64_t>(last_row) + 1U, scan_row);

  // A committed spill is represented by one rectangle, so fold its clipped
  // intersection into the result without walking its phantom payload.
  if (spill_table_ != nullptr) {
    spill_table_->for_each_region_in(
        first_row, static_cast<std::uint64_t>(last_row) + 1U, first_col, static_cast<std::uint64_t>(last_col) + 1U,
        [&](const SpillRegion& region) {
          const std::uint64_t region_last_row = static_cast<std::uint64_t>(region.anchor_row) + region.rows - 1U;
          const std::uint64_t region_last_col = static_cast<std::uint64_t>(region.anchor_col) + region.cols - 1U;
          const std::uint32_t clipped_first_row = std::max(first_row, region.anchor_row);
          const std::uint32_t clipped_first_col = std::max(first_col, region.anchor_col);
          const std::uint32_t clipped_last_row = std::min(last_row, static_cast<std::uint32_t>(region_last_row));
          const std::uint32_t clipped_last_col = std::min(last_col, static_cast<std::uint32_t>(region_last_col));
          include(clipped_first_row, clipped_first_col);
          include(clipped_last_row, clipped_last_col);
        });
  }

  if (!any) {
    return std::nullopt;
  }
  return extent;
}

void Sheet::raise_used_row(std::uint32_t row) {
  const WriteLock guard(*this);
  raise_used_row_locked(row);
}

void Sheet::raise_used_row_locked(std::uint32_t row) noexcept {
  assert(row < kMaxRows);
  used_rows_ = std::max(used_rows_, row + 1U);
}

void Sheet::keep_used_rows() {
  const WriteLock guard(*this);
  keep_used_rows_locked();
}

void Sheet::keep_used_rows_locked() noexcept {
  if (const std::uint32_t rows = rows_used_without_cells_locked(); rows != 0U) {
    raise_used_row_locked(rows - 1U);
  }
}

std::optional<std::uint32_t> Sheet::last_used_row() const noexcept {
  const ReadLock guard(*this);
  const std::uint32_t rows = std::max(used_rows_, rows_used_without_cells_locked());
  return rows == 0U ? std::nullopt : std::optional<std::uint32_t>(rows - 1U);
}

std::uint32_t Sheet::rows_used_without_cells_locked() const noexcept {
  std::uint32_t rows = 0;
  const auto use = [&rows](std::uint32_t row) { rows = std::max(rows, row + 1U); };
  for (const RowLayout& row : layout_.row_overrides) {
    if (row.has_style || row.custom_height || row.hidden) {
      use(row.row);
    }
    if (row.outline_level != 0U) {
      use(std::min(row.row + 1U, kMaxRows - 1U));
    }
  }
  for (const MergeRange& merge : merges_) {
    if (merge.first_row != 0U || merge.last_row != kMaxRows - 1U) {
      use(merge.last_row);
    }
  }
  for (const CellComment& note : comments_) {
    use(note.row);
  }
  for (const ThreadedComment& thread : threaded_comments_) {
    use(thread.row);
  }
  return rows;
}

std::uint64_t Sheet::cells_in_range(std::uint32_t first_row, std::uint32_t first_col, std::uint32_t last_row,
                                    std::uint32_t last_col, std::uint64_t cursor, std::uint32_t limit,
                                    void (*visit)(const RangeCell& cell, void* ctx), void* ctx) const {
  constexpr std::uint64_t kStride = kMaxCols;
  if (!rect_in_grid(first_row, first_col, last_row, last_col) || cursor >= kStride * kMaxRows) {
    return kCellCursorEnd;
  }
  auto start_row = static_cast<std::uint32_t>(cursor / kStride);
  auto start_col = static_cast<std::uint32_t>(cursor % kStride);
  if (start_row < first_row) {
    start_row = first_row;
    start_col = first_col;
  }
  start_col = std::max(start_col, first_col);
  if (start_col > last_col) {
    ++start_row;
    start_col = first_col;
  }
  if (start_row > last_row) {
    return kCellCursorEnd;
  }

  const ReadLock guard(*this);
  RowRegions regions;
  if (spill_table_ != nullptr) {
    spill_table_->for_each_region_in(start_row, static_cast<std::uint64_t>(last_row) + 1U, first_col,
                                     static_cast<std::uint64_t>(last_col) + 1U,
                                     [&regions](const SpillRegion& region) { regions.add(region); });
    regions.start();
  }

  // Phantom-free rectangles taller than the stored row count walk the sorted
  // stored rows instead of probing every row, as `populated_extent` does.
  std::vector<std::uint32_t> stored_rows;
  const bool walk_stored =
      regions.empty() && static_cast<std::uint64_t>(rows_.size()) <= static_cast<std::uint64_t>(last_row - start_row);
  if (walk_stored) {
    for (const auto& entry : rows_) {
      if (entry.first >= start_row && entry.first <= last_row) {
        stored_rows.push_back(entry.first);
      }
    }
    sort_ascending(stored_rows);
  }

  std::uint32_t emitted = 0;
  std::vector<std::uint32_t> cols;
  const auto scan_row = [&](std::uint32_t row) -> std::uint64_t {
    const std::uint32_t col_begin = row == start_row ? start_col : first_col;
    cols.clear();
    const auto row_it = rows_.find(row);
    const RowCells* cells = row_it == rows_.end() ? nullptr : &row_it->second;
    if (cells != nullptr) {
      for (const auto& [col, cell] : cells->entries_in(col_begin, static_cast<std::uint64_t>(last_col) + 1U)) {
        if (has_cell_content(cell)) {
          cols.push_back(col);
        }
      }
    }
    bool phantom_cols = false;
    for (const SpillRegion* region : regions.at_row(row)) {
      const std::uint32_t span_first = std::max(col_begin, region->anchor_col);
      const std::uint32_t span_last = std::min(last_col, region->anchor_col + region->cols - 1U);
      for (std::uint32_t col = span_first; col <= span_last; ++col) {
        if (row != region->anchor_row || col != region->anchor_col) {
          cols.push_back(col);
          phantom_cols = true;
        }
      }
    }
    if (phantom_cols) {
      sort_ascending(cols);
      cols.erase(std::unique(cols.begin(), cols.end()), cols.end());
    }
    for (const std::uint32_t col : cols) {
      if (emitted == limit) {
        return static_cast<std::uint64_t>(row) * kStride + col;
      }
      RangeCell out;
      out.row = row;
      out.col = col;
      // Same precedence as `read_formula_cell`: formula cell, then phantom,
      // then the stored literal.
      const Cell* cell = cells == nullptr ? nullptr : cells->find(col);
      if (cell != nullptr && !cell->formula_text.empty()) {
        out.formula_text = cell->formula_text;
        out.value = cell->cached_value;
      } else if (const SpillRegion* covering = spill_region_covering_locked(row, col); covering != nullptr) {
        out.value = covering->cells[SpillCellIndex(*covering, row, col)];
      } else if (cell != nullptr) {
        out.value = cell->cached_value;
      }
      visit(out, ctx);
      ++emitted;
    }
    return kCellCursorEnd;
  };

  if (walk_stored) {
    for (const std::uint32_t row : stored_rows) {
      if (const std::uint64_t next = scan_row(row); next != kCellCursorEnd) {
        return next;
      }
    }
  } else {
    for (std::uint32_t row = start_row; row <= last_row; ++row) {
      if (const std::uint64_t next = scan_row(row); next != kCellCursorEnd) {
        return next;
      }
    }
  }
  return kCellCursorEnd;
}

void Sheet::read_range(std::uint32_t first_row, std::uint32_t last_row, std::uint32_t first_col, std::uint32_t last_col,
                       Arena& text_arena, std::vector<Value>& out, std::vector<std::size_t>& formula_indices) const {
  if (!rect_in_grid(first_row, first_col, last_row, last_col)) {
    return;
  }
  const ReadLock guard(*this);

  // Narrow the spill table to the regions this rectangle can actually reach,
  // once, instead of paying a banded-index lookup per cell.
  RowRegions regions;
  if (spill_table_ != nullptr) {
    spill_table_->for_each_region_in(first_row, static_cast<std::uint64_t>(last_row) + 1U, first_col,
                                     static_cast<std::uint64_t>(last_col) + 1U,
                                     [&regions](const SpillRegion& region) { regions.add(region); });
    regions.start();
  }

  for (std::uint32_t row = first_row; row <= last_row; ++row) {
    const std::vector<const SpillRegion*>& in_row = regions.at_row(row);
    std::size_t region_at = 0;  // The first region of the row ending past `col`.
    const auto covering = [&](std::uint32_t col) noexcept -> const SpillRegion* {
      while (region_at < in_row.size() &&
             static_cast<std::uint64_t>(in_row[region_at]->anchor_col) + in_row[region_at]->cols <= col) {
        ++region_at;
      }
      if (region_at == in_row.size() || in_row[region_at]->anchor_col > col) {
        return nullptr;
      }
      // The anchor reads as its own stored cell, matching the scalar path.
      const SpillRegion* region = in_row[region_at];
      return row == region->anchor_row && col == region->anchor_col ? nullptr : region;
    };
    const auto row_it = rows_.find(row);
    RowCells::const_iterator next;
    RowCells::const_iterator stop;
    if (row_it != rows_.end()) {
      const RowCells::EntryRange entries = row_it->second.entries_from(first_col);
      next = entries.begin();
      stop = entries.end();
    }
    for (std::uint32_t col = first_col; col <= last_col; ++col) {
      // The stored entries are ascending, so one cursor per row follows `col`.
      // It starts at `first_col` and never needs the range's end.
      const Cell* cell = nullptr;
      if (next != stop && (*next).col == col) {
        cell = &(*next).cell;
        ++next;
      }
      // Order matters and mirrors the scalar path: a stored formula wins over
      // a covering spill region, which in turn wins over a stored literal.
      if (cell != nullptr && !cell->formula_text.empty()) {
        formula_indices.push_back(out.size());
        out.push_back(adopt_text_into(text_arena, cell->cached_value));
        continue;
      }
      if (const SpillRegion* region = covering(col); region != nullptr) {
        out.push_back(adopt_text_into(text_arena, region->cells[SpillCellIndex(*region, row, col)]));
        continue;
      }
      out.push_back(cell != nullptr ? adopt_text_into(text_arena, cell->cached_value) : Value::blank());
    }
  }
}

}  // namespace formulon
