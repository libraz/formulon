//
// Out-of-line implementation of `Sheet`'s dynamic-array spill table: anchor
// and footprint queries, collision probes, commit, and clearing.

#include <algorithm>
#include <cassert>
#include <cstddef>
#include <cstdint>
#include <memory>
#include <mutex>
#include <optional>
#include <string>
#include <unordered_map>
#include <utility>
#include <vector>

#include "cell.h"
#include "sheet.h"
#include "sheet_spill_table.h"
#include "utils/resource_budget.h"
#include "value.h"

namespace formulon {

void SpillTable::visit_regions_in(std::uint64_t row_begin, std::uint64_t row_end, std::uint64_t col_begin,
                                  std::uint64_t col_end, void (*fn)(void* ctx, const SpillRegion& region),
                                  void* ctx) const {
  if (row_end <= row_begin || col_end <= col_begin) {
    return;
  }
  const auto visit = [&](const SpillRegion& region) {
    if (RectIntersectsSpan(region, row_begin, row_end, col_begin, col_end)) {
      fn(ctx, region);
    }
  };
  for (const SpillRegion* region : tall_regions) {
    visit(*region);
  }
  const auto first_band = static_cast<std::uint32_t>(row_begin / kBandRows);
  const auto last_band = static_cast<std::uint32_t>((row_end - 1U) / kBandRows);
  // A region listed in several bands is taken only at its first band inside the query.
  const auto visit_band = [&](std::uint32_t band, const std::vector<const SpillRegion*>& regions) {
    for (const SpillRegion* region : regions) {
      if (std::max(first_band_of(*region), first_band) == band) {
        visit(*region);
      }
    }
  };
  if (static_cast<std::uint64_t>(last_band) - first_band + 1U <= regions_by_band.size()) {
    for (std::uint32_t band = first_band; band <= last_band; ++band) {
      if (const auto bucket = regions_by_band.find(band); bucket != regions_by_band.end()) {
        visit_band(band, bucket->second);
      }
    }
    return;
  }
  // A query spanning more bands than are populated walks the populated ones instead.
  for (const auto& [band, regions] : regions_by_band) {
    if (band >= first_band && band <= last_band) {
      visit_band(band, regions);
    }
  }
}

namespace {

/// Returns the anchors of every rectangle in `table` that overlaps
/// `[first_row, first_row + rows) x [first_col, first_col + cols)`.
///
/// Both anchor tables carry the same four rectangle fields under different
/// payload types, so the walk is shared and only the map type varies. `table`
/// may be null when the sheet has no spill table yet; callers hold the spill
/// mutex.
template <typename AnchorMap>
std::vector<CellAddress> collect_anchors_intersecting(const AnchorMap* table, std::uint32_t first_row,
                                                      std::uint32_t first_col, std::uint32_t rows, std::uint32_t cols) {
  std::vector<CellAddress> out;
  if (table == nullptr || rows == 0U || cols == 0U) {
    return out;
  }
  const std::uint64_t row_end = static_cast<std::uint64_t>(first_row) + rows;
  const std::uint64_t col_end = static_cast<std::uint64_t>(first_col) + cols;
  out.reserve(table->size());
  for (const auto& [address, rect] : *table) {
    if (RectIntersectsSpan(rect, first_row, row_end, first_col, col_end)) {
      out.push_back(address);
    }
  }
  return out;
}

// Allocates the spill table on first use.
void EnsureSpillTable(std::unique_ptr<SpillTable>& table) {
  if (table == nullptr) {
    table = std::make_unique<SpillTable>();
  }
}

// Deep-copies `cells` into `region`, interning every Text payload's bytes
// into `region.owned_strings` and rewriting the corresponding `Value` so its
// `string_view` points at the interned copy. Non-text cells are copied
// verbatim. The strings are reserved up-front so no later push_back can
// invalidate the string_view payloads of earlier cells: a string move from
// SSO to heap (or a vector reallocation) would otherwise corrupt every
// previously interned reference. The exact reservation is the count of Text
// cells in the input.
//
// Pass-by-const-ref is intentional: the input is conceptually consumed (the
// caller has just received it by value from `commit_spill`), but each `Value`
// is trivially copyable and the Text payload must be deep-copied byte-by-byte
// anyway, so a `std::move` of the outer vector would not save any work.
// The same pass asks `details` for each error element after the anchor and keeps
// the details it returns for that element's code.
void CopyCellsWithOwnedText(const std::vector<Value>& src, const SpillElementDetailSource& details,
                            SpillRegion& region) {
  std::size_t text_count = 0;
  for (const Value& v : src) {
    if (v.is_text()) {
      ++text_count;
    }
  }
  region.owned_strings.reserve(text_count);
  // `Value` has no public default constructor, so build the cells vector
  // by reservation + push_back rather than by `resize`.
  region.cells.reserve(src.size());
  for (const Value& v : src) {
    if (v.is_text()) {
      region.owned_strings.emplace_back(v.as_text());
      region.cells.push_back(Value::text(region.owned_strings.back()));
      continue;
    }
    const auto index = static_cast<std::uint32_t>(region.cells.size());
    if (index != 0U && details.detail_of != nullptr && v.is_error()) {
      const std::optional<CellErrorDetail> detail = details.detail_of(details.ctx, index, v);
      if (detail.has_value() && detail->code == v.as_error()) {
        region.element_details.push_back({index, *detail});
      }
    }
    region.cells.push_back(v.without_error_handle());
  }
}

}  // namespace

void Sheet::for_each_spill_phantom(void (*visit)(CellAddress address, void* ctx), void* ctx) const {
  if (visit == nullptr) {
    return;
  }
  const ReadLock guard(*this);
  if (spill_table_ == nullptr) {
    return;
  }
  for (const auto& kv : spill_table_->by_anchor) {
    const SpillRegion& region = kv.second;
    for (std::uint32_t r = 0; r < region.rows; ++r) {
      for (std::uint32_t c = 0; c < region.cols; ++c) {
        if (r == 0U && c == 0U) {
          continue;  // Exclude the anchor; it has a real slot in `rows_`.
        }
        visit(CellAddress{region.anchor_row + r, region.anchor_col + c}, ctx);
      }
    }
  }
}

std::vector<CellAddress> Sheet::spill_phantom_addresses() const {
  std::vector<CellAddress> out;
  for_each_spill_phantom(
      [](CellAddress address, void* ctx) { static_cast<std::vector<CellAddress>*>(ctx)->push_back(address); }, &out);
  return out;
}

std::vector<CellAddress> Sheet::blocked_spill_anchors_intersecting(std::uint32_t first_row, std::uint32_t first_col,
                                                                   std::uint32_t rows, std::uint32_t cols) const {
  const ReadLock guard(*this);
  return collect_anchors_intersecting(spill_table_ == nullptr ? nullptr : &spill_table_->blocked_by_anchor, first_row,
                                      first_col, rows, cols);
}

std::vector<CellAddress> Sheet::committed_spill_anchors_intersecting(std::uint32_t first_row, std::uint32_t first_col,
                                                                     std::uint32_t rows, std::uint32_t cols) const {
  const ReadLock guard(*this);
  if (spill_table_ == nullptr || rows == 0U || cols == 0U) {
    return {};
  }
  // The band index answers the common miss without walking every region.
  const std::uint64_t row_end = static_cast<std::uint64_t>(first_row) + rows;
  const std::uint64_t col_end = static_cast<std::uint64_t>(first_col) + cols;
  const bool any = spill_table_->any_region_near_rows(first_row, row_end, [&](const SpillRegion& region) {
    return RectIntersectsSpan(region, first_row, row_end, first_col, col_end);
  });
  if (!any) {
    return {};
  }
  return collect_anchors_intersecting(&spill_table_->by_anchor, first_row, first_col, rows, cols);
}

std::vector<CellAddress> Sheet::blocked_spill_anchors() const {
  std::vector<CellAddress> out;
  const ReadLock guard(*this);
  if (spill_table_ == nullptr) {
    return out;
  }
  out.reserve(spill_table_->blocked_by_anchor.size());
  for (const auto& [address, unused] : spill_table_->blocked_by_anchor) {
    (void)unused;
    out.push_back(address);
  }
  return out;
}

std::vector<BlockedSpillFootprint> Sheet::blocked_spill_footprints() const {
  std::vector<BlockedSpillFootprint> out;
  const ReadLock guard(*this);
  if (spill_table_ == nullptr) {
    return out;
  }
  out.reserve(spill_table_->blocked_by_anchor.size());
  for (const auto& [unused, footprint] : spill_table_->blocked_by_anchor) {
    (void)unused;
    out.push_back(footprint);
  }
  return out;
}

std::optional<BlockedSpillFootprint> Sheet::blocked_spill_footprint_at(std::uint32_t row, std::uint32_t col) const {
  const ReadLock guard(*this);
  if (spill_table_ == nullptr) {
    return std::nullopt;
  }
  const auto it = spill_table_->blocked_by_anchor.find(CellAddress{row, col});
  if (it == spill_table_->blocked_by_anchor.end()) {
    return std::nullopt;
  }
  return it->second;
}

std::optional<SpillFootprint> Sheet::committed_spill_footprint_covering(std::uint32_t row, std::uint32_t col) const {
  const ReadLock guard(*this);
  if (spill_table_ == nullptr) {
    return std::nullopt;
  }
  const SpillRegion* covering = find_region_covering(*spill_table_, row, col);
  if (covering == nullptr) {
    return std::nullopt;
  }
  return SpillFootprint{covering->anchor_row, covering->anchor_col, covering->rows, covering->cols};
}

std::optional<SpillFootprint> Sheet::array_block_covering(std::uint32_t row, std::uint32_t col) const {
  const ReadLock guard(*this);
  const Cell* anchor = cell_at_locked(row, col);
  if (anchor != nullptr && anchor->array_block_rows != 0U) {
    return SpillFootprint{row, col, anchor->array_block_rows, anchor->array_block_cols};
  }
  if (spill_table_ == nullptr) {
    return std::nullopt;
  }
  const SpillRegion* covering = find_region_covering(*spill_table_, row, col);
  if (covering == nullptr) {
    return std::nullopt;
  }
  anchor = cell_at_locked(covering->anchor_row, covering->anchor_col);
  if (anchor == nullptr || anchor->array_block_rows == 0U || row - covering->anchor_row >= anchor->array_block_rows ||
      col - covering->anchor_col >= anchor->array_block_cols) {
    return std::nullopt;
  }
  return SpillFootprint{covering->anchor_row, covering->anchor_col, anchor->array_block_rows, anchor->array_block_cols};
}

std::vector<SpillFootprint> Sheet::committed_spill_footprints() const {
  std::vector<SpillFootprint> out;
  const ReadLock guard(*this);
  if (spill_table_ == nullptr) {
    return out;
  }
  out.reserve(spill_table_->by_anchor.size());
  for (const auto& [unused, region] : spill_table_->by_anchor) {
    (void)unused;
    out.push_back(SpillFootprint{region.anchor_row, region.anchor_col, region.rows, region.cols});
  }
  return out;
}

std::vector<SpillFootprint> Sheet::committed_spill_footprints_in(std::uint32_t first_row, std::uint32_t first_col,
                                                                 std::uint32_t last_row, std::uint32_t last_col) const {
  std::vector<SpillFootprint> out;
  const ReadLock guard(*this);
  if (spill_table_ != nullptr) {
    spill_table_->for_each_region_in(
        first_row, static_cast<std::uint64_t>(last_row) + 1U, first_col, static_cast<std::uint64_t>(last_col) + 1U,
        [&out](const SpillRegion& region) {
          out.push_back(SpillFootprint{region.anchor_row, region.anchor_col, region.rows, region.cols});
        });
  }
  return out;
}

void Sheet::restore_blocked_spill_footprints(std::vector<BlockedSpillFootprint> footprints) {
  const WriteLock guard(*this);
  for (const BlockedSpillFootprint& footprint : footprints) {
    if (footprint.rows == 0U || footprint.cols == 0U || !coord_in_grid(footprint.anchor_row, footprint.anchor_col)) {
      continue;
    }
    EnsureSpillTable(spill_table_);
    spill_table_->blocked_by_anchor[CellAddress{footprint.anchor_row, footprint.anchor_col}] = footprint;
  }
}

// ---------------------------------------------------------------------------
// Spill API
// ---------------------------------------------------------------------------

const SpillRegion* Sheet::spill_region_at_anchor(std::uint32_t row, std::uint32_t col) const noexcept {
  const ReadLock guard(*this);
  // Not called from within any other locked Sheet method, so the body stays
  // inline rather than delegating to a `_locked` variant.
  if (spill_table_ == nullptr) {
    return nullptr;
  }
  const auto it = spill_table_->by_anchor.find(CellAddress{row, col});
  if (it == spill_table_->by_anchor.end()) {
    return nullptr;
  }
  return &it->second;
}

const SpillRegion* Sheet::spill_region_covering(std::uint32_t row, std::uint32_t col) const noexcept {
  const ReadLock guard(*this);
  return spill_region_covering_locked(row, col);
}

const SpillRegion* Sheet::spill_region_covering_locked(std::uint32_t row, std::uint32_t col) const noexcept {
  if (spill_table_ == nullptr) {
    return nullptr;
  }
  const SpillRegion* covering = find_region_covering(*spill_table_, row, col);
  if (covering != nullptr && row == covering->anchor_row && col == covering->anchor_col) {
    return nullptr;
  }
  return covering;
}

bool Sheet::spill_would_collide(std::uint32_t anchor_row, std::uint32_t anchor_col, std::uint32_t rows,
                                std::uint32_t cols) const noexcept {
  const ReadLock guard(*this);
  return probe_spill_footprint_locked(anchor_row, anchor_col, rows, cols, /*scan_steps=*/nullptr) !=
         SpillAdmission::kAdmissible;
}

bool Sheet::footprint_holds_occupied_cell_locked(std::uint32_t anchor_row, std::uint32_t anchor_col,
                                                 std::uint64_t row_end, std::uint64_t col_end,
                                                 std::uint64_t* scan_steps) const noexcept {
  const auto count_step = [&]() noexcept {
    if (scan_steps != nullptr) {
      ++*scan_steps;
    }
  };

  // Inspect one stored row's cells inside the column span; unstored columns
  // cost nothing.
  const auto row_holds_blocker = [&](std::uint32_t row, const RowCells& cells) noexcept {
    for (const auto& [col, cell] : cells.entries_in(anchor_col, col_end)) {
      if (row == anchor_row && col == anchor_col) {
        continue;
      }
      count_step();
      if (has_cell_content(cell)) {
        return true;
      }
    }
    return false;
  };

  // Whichever of "walk the stored rows" and "probe each row of the rectangle"
  // is smaller wins: the first is proportional to the sheet, the second to
  // the rectangle. A whole-column footprint spans every row of the grid, so
  // only the first strategy keeps it affordable. Mirrors the same choice in
  // `populated_extent`.
  const std::uint64_t rect_rows = row_end - anchor_row;
  if (static_cast<std::uint64_t>(rows_.size()) <= rect_rows) {
    for (const auto& [row, cells] : rows_) {
      count_step();
      if (static_cast<std::uint64_t>(row) < anchor_row || static_cast<std::uint64_t>(row) >= row_end) {
        continue;
      }
      if (row_holds_blocker(row, cells)) {
        return true;
      }
    }
    return false;
  }
  for (std::uint64_t row = anchor_row; row < row_end; ++row) {
    count_step();
    const auto it = rows_.find(static_cast<std::uint32_t>(row));
    if (it == rows_.end()) {
      continue;
    }
    if (row_holds_blocker(static_cast<std::uint32_t>(row), it->second)) {
      return true;
    }
  }
  return false;
}

Sheet::SpillProbe Sheet::probe_spill_footprint(std::uint32_t anchor_row, std::uint32_t anchor_col, std::uint32_t rows,
                                               std::uint32_t cols, std::uint64_t* scan_steps) const noexcept {
  const ReadLock guard(*this);
  return probe_with_cause_locked(anchor_row, anchor_col, rows, cols, scan_steps);
}

Sheet::SpillProbe Sheet::probe_with_cause_locked(std::uint32_t anchor_row, std::uint32_t anchor_col, std::uint32_t rows,
                                                 std::uint32_t cols, std::uint64_t* scan_steps) const noexcept {
  SpillProbe probe;
  probe.admission = probe_spill_footprint_locked(anchor_row, anchor_col, rows, cols, scan_steps);
  if (probe.admission == SpillAdmission::kOutsideGrid) {
    probe.cause = SpillCause::kBeyondEdge;
  } else if (probe.admission == SpillAdmission::kBlocked) {
    probe.cause = first_blocker_cause_locked(anchor_row, anchor_col, rows, cols);
  }
  return probe;
}

SpillCause Sheet::first_blocker_cause_locked(std::uint32_t anchor_row, std::uint32_t anchor_col, std::uint32_t rows,
                                             std::uint32_t cols) const noexcept {
  const std::uint64_t row_end = static_cast<std::uint64_t>(anchor_row) + rows;
  const std::uint64_t col_end = static_cast<std::uint64_t>(anchor_col) + cols;
  // Row-major key of the earliest obstructed cell seen so far.
  std::uint64_t best = UINT64_MAX;
  const auto consider = [&](std::uint64_t row, std::uint64_t col) noexcept {
    const std::uint64_t key = (row << 32U) | col;
    best = key < best ? key : best;
  };
  // A rectangle obstructs from the top-left cell it shares with the footprint.
  const auto consider_rect = [&](std::uint64_t first_row, std::uint64_t first_col) noexcept {
    consider(first_row > anchor_row ? first_row : anchor_row, first_col > anchor_col ? first_col : anchor_col);
  };
  if (spill_table_ != nullptr) {
    spill_table_->any_region_near_rows(anchor_row, row_end, [&](const SpillRegion& region) {
      if (!(region.anchor_row == anchor_row && region.anchor_col == anchor_col) &&
          RectIntersectsSpan(region, anchor_row, row_end, anchor_col, col_end)) {
        consider_rect(region.anchor_row, region.anchor_col);
      }
      return false;
    });
  }
  for (const MergeRange& merge : merges_) {
    if (well_formed(merge) && RectIntersectsMerge(anchor_row, row_end, anchor_col, col_end, merge)) {
      consider_rect(merge.first_row, merge.first_col);
    }
  }
  if (static_cast<std::uint64_t>(rows) * cols > 1U) {
    for (const MergeRange& table : table_spill_barriers_) {
      if (RectIntersectsMerge(anchor_row, row_end, anchor_col, col_end, table)) {
        consider_rect(table.first_row, table.first_col);
      }
    }
  }
  // The first occupied stored cell of one row, the anchor excepted; entries are in column order.
  const auto consider_row = [&](std::uint32_t row, const RowCells& cells) noexcept {
    for (const auto& [col, cell] : cells.entries_in(anchor_col, col_end)) {
      if ((row != anchor_row || col != anchor_col) && has_cell_content(cell)) {
        consider(row, col);
        return;
      }
    }
  };
  if (static_cast<std::uint64_t>(rows_.size()) <= row_end - anchor_row) {
    for (const auto& [row, cells] : rows_) {
      if (row >= anchor_row && static_cast<std::uint64_t>(row) < row_end && (best >> 32U) >= row) {
        consider_row(row, cells);
      }
    }
  } else {
    for (std::uint64_t row = anchor_row; row < row_end && (best >> 32U) >= row; ++row) {
      const auto it = rows_.find(static_cast<std::uint32_t>(row));
      if (it != rows_.end()) {
        consider_row(static_cast<std::uint32_t>(row), it->second);
      }
    }
  }
  const auto best_row = static_cast<std::uint32_t>(best >> 32U);
  const auto best_col = static_cast<std::uint32_t>(best);
  for (const MergeRange& merge : merges_) {
    if (well_formed(merge) && best_row >= merge.first_row && best_row <= merge.last_row &&
        best_col >= merge.first_col && best_col <= merge.last_col) {
      return SpillCause::kMerged;
    }
  }
  return SpillCause::kOccupied;
}

Sheet::SpillAdmission Sheet::probe_spill_footprint_locked(std::uint32_t anchor_row, std::uint32_t anchor_col,
                                                          std::uint32_t rows, std::uint32_t cols,
                                                          std::uint64_t* scan_steps) const noexcept {
  if (scan_steps != nullptr) {
    *scan_steps = 0;
  }
  // Same geometry rule the collision predicate applies, reported as its own
  // verdict: a degenerate shape, an anchor off the grid, or a rectangle whose
  // far edge leaves the grid can never commit.
  if (rows == 0U || cols == 0U || !coord_in_grid(anchor_row, anchor_col)) {
    return SpillAdmission::kOutsideGrid;
  }
  const std::uint64_t row_end = static_cast<std::uint64_t>(anchor_row) + rows;
  const std::uint64_t col_end = static_cast<std::uint64_t>(anchor_col) + cols;
  if (row_end > kMaxRows || col_end > kMaxCols) {
    return SpillAdmission::kOutsideGrid;
  }

  // Spill rectangles and merged ranges are rectangle-intersection tests over
  // their own tables (spills through the row-band index), never the
  // footprint's area; only the stored-cell sweep needed the sparse walk.
  //
  // A pre-existing region at this anchor is the producer's own spill. It is
  // ignored wholesale: ad-hoc evaluation is read-only and cannot clear it,
  // while commit_spill clears it before reaching this predicate.
  if (spill_table_ != nullptr &&
      spill_table_->any_region_near_rows(anchor_row, row_end, [&](const SpillRegion& region) {
        return !(region.anchor_row == anchor_row && region.anchor_col == anchor_col) &&
               RectIntersectsSpan(region, anchor_row, row_end, anchor_col, col_end);
      })) {
    return SpillAdmission::kBlocked;
  }
  // Merged cells occupy their complete rectangle even when only the top-left
  // coordinate has a stored Cell. Any intersection is a blocker, except that a
  // one-cell result occupies only its own cell, so a merge anchored there
  // does not block it.
  const bool anchor_only = rows == 1U && cols == 1U;
  for (const MergeRange& merge : merges_) {
    if (!well_formed(merge)) {
      continue;
    }
    if (anchor_only && merge.first_row == anchor_row && merge.first_col == anchor_col) {
      continue;
    }
    if (RectIntersectsMerge(anchor_row, row_end, anchor_col, col_end, merge)) {
      return SpillAdmission::kBlocked;
    }
  }
  // A table refuses any spill of more than one cell, its anchor included.
  if (static_cast<std::uint64_t>(rows) * cols > 1U) {
    for (const MergeRange& table : table_spill_barriers_) {
      if (RectIntersectsMerge(anchor_row, row_end, anchor_col, col_end, table)) {
        return SpillAdmission::kBlocked;
      }
    }
  }
  if (footprint_holds_occupied_cell_locked(anchor_row, anchor_col, row_end, col_end, scan_steps)) {
    return SpillAdmission::kBlocked;
  }
  return SpillAdmission::kAdmissible;
}

std::vector<MergeRange> Sheet::set_table_spill_barriers(std::vector<MergeRange> rects) {
  const WriteLock guard(*this);
  table_spill_barriers_.swap(rects);
  return rects;
}

void Sheet::reject_spill_footprint(std::uint32_t anchor_row, std::uint32_t anchor_col, std::uint32_t rows,
                                   std::uint32_t cols, SpillCause cause) {
  const WriteLock guard(*this);
  reject_spill_footprint_locked(anchor_row, anchor_col, rows, cols, cause);
}

void Sheet::reject_spill_footprint_locked(std::uint32_t anchor_row, std::uint32_t anchor_col, std::uint32_t rows,
                                          std::uint32_t cols, SpillCause cause) {
  if (!coord_in_grid(anchor_row, anchor_col)) {
    return;
  }
  // Surface #SPILL! at the anchor; preserve the existing literal and all
  // other metadata at the colliding cell.
  RowCells& row_cells = rows_[anchor_row];
  Cell& anchor_slot = row_cells.ensure(anchor_col);
  anchor_slot.cached_value = Value::error(ErrorCode::Spill);
  EnsureSpillTable(spill_table_);
  // Remembering the rectangle is what lets the release machinery retry this
  // anchor once the blocker goes away; dropping it strands the #SPILL!.
  spill_table_->blocked_by_anchor[CellAddress{anchor_row, anchor_col}] =
      BlockedSpillFootprint{anchor_row, anchor_col, rows, cols, cause};
  cell_enumeration_revision_.bump();
}

bool Sheet::commit_spill(std::uint32_t anchor_row, std::uint32_t anchor_col, std::uint32_t rows, std::uint32_t cols,
                         std::vector<Value> cells, SpillElementDetailSource element_details) {
  // Shape validation. These conditions indicate caller bugs; report them
  // via the debug assert and refuse the registration so release builds
  // remain memory-safe.
  if (rows == 0U || cols == 0U) {
    assert(false && "commit_spill: zero-sized spill region");
    return false;
  }
  // Area first, in 64-bit, and before the payload length is derived from it:
  // this is the same ceiling the evaluator's array allocator applies to the
  // result it would spill, and every producer that reaches here has already
  // passed it, so it rejects nothing the engine can build. It exists so the
  // sheet does not depend on its caller having checked — a region this large
  // costs a `Value` per cell here plus one enumerated coordinate per phantom
  // in the C ABI, which is where a 32-bit host runs out of address space.
  // Establishing it first also keeps `rows * cols` from wrapping `size_t` on
  // such a host, which would let a short payload match a huge shape.
  if (static_cast<std::uint64_t>(rows) * cols > kMaxRangeExpansionCells) {
    assert(false && "commit_spill: footprint exceeds the dynamic-array cell ceiling");
    return false;
  }
  const std::size_t expected_size = static_cast<std::size_t>(rows) * static_cast<std::size_t>(cols);
  if (cells.size() != expected_size) {
    assert(false && "commit_spill: cells.size() does not match rows*cols");
    return false;
  }
  // The formula-result boundary drops a GROUPBY / PIVOTBY group's array from its #VALUE!.
  assert(std::none_of(cells.begin(), cells.end(),
                      [](const Value& v) { return v.is_array() || v.error_group_value() != nullptr; }) &&
         "commit_spill: an array or a group's array reached the grid");
  if (!coord_in_grid(anchor_row, anchor_col)) {
    assert(false && "commit_spill: anchor out of bounds");
    return false;
  }
  if (static_cast<std::uint64_t>(anchor_row) + rows > kMaxRows ||
      static_cast<std::uint64_t>(anchor_col) + cols > kMaxCols) {
    assert(false && "commit_spill: footprint exceeds sheet bounds");
    return false;
  }

  // Hold `spill_mutex_` for the whole commit: the collision scan reads and
  // the registration writes `spill_table_` + `rows_` as one atomic unit, so
  // no observer sees a half-registered region.
  // `std::mutex` is non-recursive, so every internal call below routes
  // through the `_locked` helpers rather than the public, self-locking ones.
  std::vector<std::string> replaced_text_storage;
  const WriteLock guard(*this);
  const CellAddress anchor_addr{anchor_row, anchor_col};

  // Drop any region currently anchored at this cell first, regardless of
  // whether the new commit ends up succeeding. The "register over an
  // existing region" case is intentionally idempotent. Its strings outlive
  // the copy below, because `cells` may view into them; a move keeps their addresses.
  if (spill_table_ != nullptr) {
    const auto previous = spill_table_->by_anchor.find(anchor_addr);
    if (previous != spill_table_->by_anchor.end()) {
      replaced_text_storage = std::move(previous->second.owned_strings);
    }
  }
  clear_spill_locked(anchor_row, anchor_col);

  // Admission is shared with the read-only/ad-hoc evaluation path and with
  // producers that probe before materialising, so a refusal here and a
  // refusal there record the same thing.
  const SpillProbe probe = probe_with_cause_locked(anchor_row, anchor_col, rows, cols, /*scan_steps=*/nullptr);
  if (probe.admission != SpillAdmission::kAdmissible) {
    reject_spill_footprint_locked(anchor_row, anchor_col, rows, cols, probe.cause);
    return false;
  }

  // Materialise the spill table on first use.
  EnsureSpillTable(spill_table_);

  // Build the region with deep-copied Text payloads.
  SpillRegion region;
  region.anchor_row = anchor_row;
  region.anchor_col = anchor_col;
  region.rows = rows;
  region.cols = cols;
  CopyCellsWithOwnedText(cells, element_details, region);

  // Register the anchor entry. Capture the first cell up-front because the
  // region is about to be moved into the map; afterwards the by-value
  // `cells[0]` is no longer reachable through `region`.
  Value first_cell = region.cells[0];
  const bool inserted = spill_table_->add_region(anchor_addr, std::move(region));
  assert(inserted && "commit_spill: anchor entry already present after clear");
  (void)inserted;
  spill_element_detail_count_.set(spill_table_->element_detail_total);
  // The region owns its cells, so a detail stored on one of them other than the anchor is stale.
  if (!error_details_.empty()) {
    const auto row_less = [](const std::pair<CellAddress, CellErrorDetail>& e, std::uint32_t row) {
      return e.first.row < row;
    };
    const auto band_first = std::lower_bound(error_details_.begin(), error_details_.end(), anchor_row, row_less);
    const auto band_last = std::lower_bound(band_first, error_details_.end(), anchor_row + rows, row_less);
    const auto kept = std::remove_if(band_first, band_last, [&](const std::pair<CellAddress, CellErrorDetail>& e) {
      return e.first.col >= anchor_col && e.first.col - anchor_col < cols && !(e.first == anchor_addr);
    });
    error_details_.erase(kept, band_last);
    error_detail_count_.set(error_details_.size());
  }

  // Anchor's cached_value mirrors the first cell of the region so that
  // `cell_at(anchor)->cached_value` and `resolve_cell_value(anchor)` agree
  // without a special anchor case.
  RowCells& row_cells = rows_[anchor_row];
  Cell& anchor_slot = row_cells.ensure(anchor_col);
  set_cell_cached_value_locked(anchor_slot, std::move(first_cell));
  cell_enumeration_revision_.bump();
  return true;
}

void Sheet::shift_blocked_spills_locked(const StructuralEdit& edit) {
  if (spill_table_ == nullptr || spill_table_->blocked_by_anchor.empty()) {
    return;
  }
  std::unordered_map<CellAddress, BlockedSpillFootprint, CellAddressHash> shifted;
  shifted.reserve(spill_table_->blocked_by_anchor.size());
  const std::uint32_t bound = a1::axis_extent(edit.row_axis);
  const std::uint64_t delete_end = static_cast<std::uint64_t>(edit.index) + edit.count;
  for (const auto& [address, footprint] : spill_table_->blocked_by_anchor) {
    std::uint32_t coordinate = edit.row_axis ? address.row : address.col;
    const std::uint32_t across = edit.row_axis ? address.col : address.row;
    if (edit.band.has_value() && (across < edit.band->first || across > edit.band->last)) {
      shifted.emplace(address, footprint);
      continue;
    }
    if (edit.is_delete) {
      if (static_cast<std::uint64_t>(coordinate) >= edit.index && static_cast<std::uint64_t>(coordinate) < delete_end) {
        continue;  // The formula anchor itself was deleted.
      }
      if (static_cast<std::uint64_t>(coordinate) >= delete_end) {
        coordinate -= edit.count;
      }
    } else if (coordinate >= edit.index) {
      const std::uint64_t moved = static_cast<std::uint64_t>(coordinate) + edit.count;
      if (moved >= bound) {
        continue;  // The formula anchor moved outside the grid.
      }
      coordinate = static_cast<std::uint32_t>(moved);
    }

    BlockedSpillFootprint moved = footprint;
    moved.anchor_row = edit.row_axis ? coordinate : footprint.anchor_row;
    moved.anchor_col = edit.row_axis ? footprint.anchor_col : coordinate;
    shifted.emplace(CellAddress{moved.anchor_row, moved.anchor_col}, moved);
  }
  spill_table_->blocked_by_anchor = std::move(shifted);
}

void Sheet::clear_spill(std::uint32_t anchor_row, std::uint32_t anchor_col) noexcept {
  const WriteLock guard(*this);
  clear_spill_locked(anchor_row, anchor_col);
}

void Sheet::clear_all_spills() noexcept {
  const WriteLock guard(*this);
  clear_committed_spills_locked();
  if (spill_table_ != nullptr && !spill_table_->blocked_by_anchor.empty()) {
    spill_table_->blocked_by_anchor.clear();
    cell_enumeration_revision_.bump();
  }
}

void Sheet::clear_spill_locked(std::uint32_t anchor_row, std::uint32_t anchor_col) noexcept {
  if (spill_table_ == nullptr) {
    return;
  }
  const CellAddress anchor_addr{anchor_row, anchor_col};
  const auto region_it = spill_table_->by_anchor.find(anchor_addr);
  const auto blocked_it = spill_table_->blocked_by_anchor.find(anchor_addr);
  if (region_it == spill_table_->by_anchor.end() && blocked_it == spill_table_->blocked_by_anchor.end()) {
    return;
  }
  if (region_it != spill_table_->by_anchor.end()) {
    spill_table_->erase_region(region_it);
    spill_element_detail_count_.set(spill_table_->element_detail_total);
  }
  if (blocked_it != spill_table_->blocked_by_anchor.end()) {
    spill_table_->blocked_by_anchor.erase(blocked_it);
  }
  cell_enumeration_revision_.bump();
}

void Sheet::clear_committed_spills_locked() noexcept {
  if (spill_table_ == nullptr || spill_table_->by_anchor.empty()) {
    return;
  }
  spill_table_->clear_regions();
  spill_element_detail_count_.set(0U);
  cell_enumeration_revision_.bump();
}

}  // namespace formulon
