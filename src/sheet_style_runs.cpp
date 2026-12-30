//
// Style runs and cell XFs for `Sheet`: per-row run storage, the XF map
// applied over a column span, and the slot demotion that keeps a cell's own
// XF and its row's runs one consistent style.

#include <algorithm>
#include <cassert>
#include <cstddef>
#include <cstdint>
#include <iterator>
#include <optional>
#include <utility>
#include <vector>

#include "sheet.h"
#include "style_resolve.h"

namespace formulon {

namespace {

// The part of `run` inside `[first, end)`, as a `[from, to)` piece.
std::pair<std::uint32_t, std::uint64_t> clamped_run_piece(const StyleRun& run, std::uint32_t first,
                                                          std::uint64_t end) noexcept {
  return {std::max<std::uint32_t>(run.first, first),
          std::min<std::uint64_t>(static_cast<std::uint64_t>(run.last) + 1U, end)};
}

}  // namespace

void Sheet::set_cell_xf_index(std::uint32_t row, std::uint32_t col, std::uint32_t xf_index) {
  // A style write into a spill phantom must not clear the region.
  restore_cell_style(row, col, xf_index, true);
}

void Sheet::clear_cell_xf_index(std::uint32_t row, std::uint32_t col) {
  assert(row < kMaxRows && col < kMaxCols);
  const WriteLock guard(*this);
  const auto it = rows_.find(row);
  if (it == rows_.end()) {
    return;
  }
  if (Cell* slot = it->second.find(col); slot != nullptr) {
    slot->xf_index = 0U;
    slot->has_explicit_xf = false;
    demote_locked(row, col);
  } else {
    it->second.clear_runs(col, static_cast<std::uint64_t>(col) + 1U);
  }
  erase_row_if_empty_locked(row);
  cell_enumeration_revision_.bump();
}

void Sheet::restore_cell_style(std::uint32_t row, std::uint32_t col, std::uint32_t xf_index, bool explicit_xf) {
  if (!explicit_xf && xf_index == 0U) {
    clear_cell_xf_index(row, col);
    return;
  }
  assert(row < kMaxRows && col < kMaxCols);
  const WriteLock guard(*this);
  if (const auto it = rows_.find(row); it != rows_.end()) {
    if (Cell* slot = it->second.find(col); slot != nullptr) {
      slot->xf_index = xf_index;
      slot->has_explicit_xf = explicit_xf;
      cell_enumeration_revision_.bump();
      demote_locked(row, col);
      return;
    }
  }
  apply_style_runs_locked(row, col, static_cast<std::uint64_t>(col) + 1U, XfMap::all_to(xf_index));
}

std::optional<StyleSlot> Sheet::cell_style_at(std::uint32_t row, std::uint32_t col) const {
  const ReadLock guard(*this);
  return cell_style_at_locked(row, col);
}

std::optional<StyleSlot> Sheet::cell_style_at_locked(std::uint32_t row, std::uint32_t col) const noexcept {
  const auto it = rows_.find(row);
  return it == rows_.end() ? std::nullopt : it->second.find_style(col);
}

bool Sheet::has_cell_or_style(std::uint32_t row, std::uint32_t col) const {
  const ReadLock guard(*this);
  return has_cell_or_style_locked(row, col);
}

bool Sheet::has_cell_or_style_locked(std::uint32_t row, std::uint32_t col) const noexcept {
  return cell_style_at_locked(row, col).has_value();
}

std::size_t Sheet::set_style_runs(std::uint32_t row, std::uint32_t first, std::uint64_t end, std::uint32_t xf) {
  const WriteLock guard(*this);
  return apply_style_runs_locked(row, first, end, XfMap::all_to(xf));
}

void Sheet::clear_style_runs(std::uint32_t row, std::uint32_t first, std::uint64_t end) {
  const WriteLock guard(*this);
  if (const auto it = rows_.find(row); it != rows_.end()) {
    it->second.clear_runs(first, end);
    erase_row_if_empty_locked(row);
    cell_enumeration_revision_.bump();
  }
}

std::size_t Sheet::remap_style_runs(std::uint32_t row, std::uint32_t first, std::uint64_t end, const XfMap& map) {
  const WriteLock guard(*this);
  if (!map.is_constant) {
    return apply_style_runs_locked(row, first, end, map);
  }
  // A constant map covers whatever it is given, so hand it the run pieces only.
  const auto it = rows_.find(row);
  if (it == rows_.end()) {
    return 0U;
  }
  std::vector<std::pair<std::uint32_t, std::uint64_t>> pieces;
  const auto [lo, hi] = it->second.runs_in(first, end);
  for (const StyleRun* run = lo; run != hi; ++run) {
    pieces.push_back(clamped_run_piece(*run, first, end));
  }
  std::size_t added = 0U;
  for (const auto& [from, to] : pieces) {
    added += apply_style_runs_locked(row, from, to, map);
  }
  return added;
}

std::size_t Sheet::apply_planned_run(std::uint32_t row, std::uint32_t first, std::uint64_t end, std::uint32_t xf) {
  const WriteLock guard(*this);
  std::vector<std::pair<std::uint32_t, std::uint64_t>> gaps;
  if (const auto it = rows_.find(row); it != rows_.end()) {
    RowCells& cells = it->second;
    std::vector<std::uint32_t> inheriting;
    for (const RowCells::Entry entry : cells.entries_in(first, end)) {
      if (!cell_owns_style(entry.cell)) {
        inheriting.push_back(entry.col);
      }
    }
    for (const std::uint32_t col : inheriting) {
      Cell* cell = cells.find(col);
      cell->xf_index = xf;
      cell->has_explicit_xf = true;
    }
    std::uint64_t at = first;
    const auto [lo, hi] = cells.runs_in(first, end);
    for (const StyleRun* run = lo; run != hi; ++run) {
      if (run->first > at) {
        gaps.emplace_back(static_cast<std::uint32_t>(at), run->first);
      }
      at = static_cast<std::uint64_t>(run->last) + 1U;
    }
    if (at < end) {
      gaps.emplace_back(static_cast<std::uint32_t>(at), end);
    }
  } else {
    gaps.emplace_back(first, end);
  }
  std::size_t added = 0U;
  for (const auto& [from, to] : gaps) {
    added += apply_style_runs_locked(row, from, to, XfMap::all_to(xf));
  }
  cell_enumeration_revision_.bump();
  return added;
}

void Sheet::apply_blank_slot_rule() {
  const WriteLock guard(*this);
  for (auto it = rows_.begin(); it != rows_.end();) {
    if (!it->second.runs().empty()) {
      drop_unobservable_default_runs_locked(it->first, it->second, 0U, kMaxCols);
    }
    it = it->second.has_any() ? std::next(it) : rows_.erase(it);
  }
  cell_enumeration_revision_.bump();
}

std::size_t Sheet::load_style_run(std::uint32_t row, std::uint32_t col, std::uint32_t xf) {
  assert(row < kMaxRows && col < kMaxCols);
  const WriteLock guard(*this);
  RowCells& cells = rows_[row];
  const std::size_t before = cells.runs().size();
  cells.set_runs(col, static_cast<std::uint64_t>(col) + 1U, xf);
  cell_enumeration_revision_.bump();
  raise_used_row_locked(row);
  const std::size_t after = cells.runs().size();
  return after > before ? after - before : 0U;
}

void Sheet::erase_row_if_empty_locked(std::uint32_t row) {
  if (const auto it = rows_.find(row); it != rows_.end() && !it->second.has_any()) {
    rows_.erase(it);
  }
}

std::size_t Sheet::apply_style_runs_locked(std::uint32_t row, std::uint32_t first, std::uint64_t end,
                                           const XfMap& map) {
  const std::uint64_t stop = std::min<std::uint64_t>(end, kMaxCols);
  if (first >= stop) {
    return 0U;
  }
  auto it = rows_.find(row);
  const std::size_t before = it == rows_.end() ? 0U : it->second.runs().size();
  if (map.is_constant && map.constant == 0U) {
    // An explicit default is kept only where it overrides an axis format, so
    // a band with none creates no row.
    const std::vector<AxisSegment> axis = axis_segments(layout_, row, first, stop);
    const bool overrides = std::any_of(axis.begin(), axis.end(), [](const AxisSegment& seg) { return seg.xf != 0U; });
    if (!overrides) {
      if (it != rows_.end()) {
        it->second.clear_runs(first, stop);
      }
    } else {
      if (it == rows_.end()) {
        it = rows_.emplace(row, RowCells{}).first;
      }
      it->second.set_runs(first, stop, 0U);
      drop_unobservable_default_runs_locked(row, it->second, first, stop);
    }
  } else if (map.is_constant) {
    if (it == rows_.end()) {
      it = rows_.emplace(row, RowCells{}).first;
    }
    it->second.set_runs(first, stop, map.constant);
  } else if (it != rows_.end()) {
    it->second.remap_runs(first, stop, map);
    drop_unobservable_default_runs_locked(row, it->second, first, stop);
  }
  cell_enumeration_revision_.bump();
  const std::size_t after = it == rows_.end() ? 0U : it->second.runs().size();
  if (after != 0U) {
    raise_used_row_locked(row);
  }
  return after > before ? after - before : 0U;
}

void Sheet::drop_unobservable_default_runs_locked(std::uint32_t row, RowCells& cells, std::uint32_t first,
                                                  std::uint64_t end) {
  std::vector<std::pair<std::uint32_t, std::uint64_t>> zero;
  const auto [lo, hi] = cells.runs_in(first, end);
  for (const StyleRun* run = lo; run != hi; ++run) {
    if (run->xf == 0U) {
      zero.push_back(clamped_run_piece(*run, first, end));
    }
  }
  std::vector<std::pair<std::uint32_t, std::uint64_t>> drop;
  for (const auto& [from, to] : zero) {
    std::uint64_t at = from;
    for (const AxisSegment& seg : axis_segments(layout_, row, from, to)) {
      if (seg.xf == 0U) {
        continue;
      }
      if (seg.first > at) {
        drop.emplace_back(static_cast<std::uint32_t>(at), seg.first);
      }
      at = std::max<std::uint64_t>(at, seg.end);
    }
    if (at < to) {
      drop.emplace_back(static_cast<std::uint32_t>(at), to);
    }
  }
  for (const auto& [from, to] : drop) {
    cells.clear_runs(from, to);
  }
}

void Sheet::demote_locked(std::uint32_t row, std::uint32_t col) {
  const auto it = rows_.find(row);
  if (it == rows_.end()) {
    return;
  }
  if (const std::optional<std::uint32_t> owned = it->second.demote(col)) {
    apply_style_runs_locked(row, col, static_cast<std::uint64_t>(col) + 1U, XfMap::all_to(*owned));
  }
  cell_enumeration_revision_.bump();
}

}  // namespace formulon
