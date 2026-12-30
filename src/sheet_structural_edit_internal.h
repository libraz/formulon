//
// Row and column edit helpers shared by sheet_row_col_edit.cpp and
// sheet_sqref_edit.cpp. Internal to the sheet implementation; not part of the
// public API.

#ifndef FORMULON_SHEET_STRUCTURAL_EDIT_INTERNAL_H_
#define FORMULON_SHEET_STRUCTURAL_EDIT_INTERNAL_H_

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <utility>
#include <vector>

#include "merge_range.h"
#include "sheet.h"
#include "sheet_metadata.h"
#include "utils/a1_ref.h"

namespace formulon {
namespace detail {

// Moves `range` along one axis by the span rules of a row or column insert or
// delete; sets `*out_drop` when no cell of it survives.
void ShiftAxisRange(MergeRange& range, std::uint32_t index, std::uint32_t count, bool is_delete, bool row_axis,
                    bool* out_drop);

// `ShiftAxisRange` over every range of `ranges`, dropping the ones it drops.
void ShiftRangeList(std::vector<MergeRange>& ranges, std::uint32_t index, std::uint32_t count, bool is_delete,
                    bool row_axis);

// Moves the ranges of a conditional format or validation for the whole-row or whole-column delete `edit`: each closes
// up, one with no cell left goes, and one over the sheet's last row (column) keeps covering it.
void CloseUpRanges(std::vector<MergeRange>& ranges, const StructuralEdit& edit);

// Applies `shift` to `ranges` for a whole-row or whole-column edit, except that
// a range over every line of the edit's axis (a whole column under a row edit)
// stays as it is, as Excel keeps it.
template <typename Shift>
void ShiftKeepingWholeAxis(std::vector<MergeRange>& ranges, const StructuralEdit& edit, const Shift& shift) {
  const auto whole = [&edit](const MergeRange& r) {
    return edit.row_axis ? a1::spans_all_rows(r.first_row, r.last_row) : a1::spans_all_cols(r.first_col, r.last_col);
  };
  if (edit.band.has_value() || std::none_of(ranges.begin(), ranges.end(), whole)) {
    shift(ranges);
    return;
  }
  std::vector<std::pair<std::size_t, MergeRange>> kept;
  std::vector<MergeRange> moved;
  for (std::size_t i = 0; i < ranges.size(); ++i) {
    if (whole(ranges[i])) {
      kept.emplace_back(i, ranges[i]);
    } else {
      moved.push_back(ranges[i]);
    }
  }
  shift(moved);
  for (const auto& [at, range] : kept) {
    moved.insert(moved.begin() + static_cast<std::ptrdiff_t>(std::min(at, moved.size())), range);
  }
  ranges = std::move(moved);
}

// Sorts `entries` by cell address, row then column, keeping the order of equal addresses.
void sort_error_details(std::vector<std::pair<CellAddress, CellErrorDetail>>& entries);

}  // namespace detail
}  // namespace formulon

#endif  // FORMULON_SHEET_STRUCTURAL_EDIT_INTERNAL_H_
