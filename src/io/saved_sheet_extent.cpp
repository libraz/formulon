//
// The row formats, column spans and used range a save writes, shared by the .xlsx and .xlsb writers.

#include <algorithm>
#include <cstdint>
#include <iterator>
#include <optional>
#include <unordered_set>
#include <utility>
#include <vector>

#include "cell.h"
#include "cell_style_save_plan.h"
#include "io/ooxml_writer_cell.h"
#include "sheet.h"
#include "sheet_layout.h"
#include "sheet_layout_edit.h"
#include "style_resolve.h"
#include "threaded_comment.h"
#include "utils/index_sort.h"

namespace formulon {
namespace io {
namespace {

// True when the plan writes the merged entry of xf 0, the axis format of a merge spanning a whole axis.
bool WritesAxisFormat(const CellStyleSavePlan* style_plan) {
  return style_plan != nullptr && style_plan->merged_cell_xf_index(0U) != style_plan->cell_xf_index(0U);
}

// True when a column or row keeps its own style under an axis format: a style the plan does not write as xf 0.
bool KeepsOwnStyle(bool has_style, std::uint32_t style_xf, const CellStyleSavePlan& style_plan) {
  return axis_has_own_style(has_style, style_xf) && !style_plan.collapsed_to_default(style_xf);
}

// `columns` with each span joined to the next when they touch and every attribute a save writes is equal, as Excel
// writes adjacent equal columns as one.
std::vector<SavedColumn> JoinEqualColumns(std::vector<SavedColumn> columns, const CellStyleSavePlan* style_plan) {
  const auto written_xf = [style_plan](const SavedColumn& c) -> std::uint64_t {
    if (c.merged_style) {
      return std::uint64_t{1} << 32U;
    }
    if (!c.layout.has_style) {
      return 0U;
    }
    return style_plan != nullptr ? style_plan->cell_xf_index(c.layout.style_xf) : c.layout.style_xf;
  };
  const auto same = [&](const SavedColumn& a, const SavedColumn& b) {
    const ColumnLayout& x = a.layout;
    const ColumnLayout& y = b.layout;
    const bool x_width = HasExplicitColumnWidth(x);
    return x_width == HasExplicitColumnWidth(y) &&
           (!x_width || (x.width == y.width && x.custom_width == y.custom_width && x.best_fit == y.best_fit)) &&
           written_xf(a) == written_xf(b) && x.hidden == y.hidden && x.outline_level == y.outline_level &&
           x.collapsed == y.collapsed && x.show_phonetic == y.show_phonetic;
  };
  std::vector<SavedColumn> out;
  out.reserve(columns.size());
  for (SavedColumn& column : columns) {
    SavedColumn* last = out.empty() ? nullptr : &out.back();
    if (last != nullptr && last->layout.first <= last->layout.last && column.layout.first <= column.layout.last &&
        static_cast<std::uint64_t>(last->layout.last) + 1U == column.layout.first && same(*last, column)) {
      last->layout.last = column.layout.last;
    } else {
      out.push_back(std::move(column));
    }
  }
  return out;
}

// The union of `spans`, ascending and disjoint.
std::vector<std::pair<std::uint32_t, std::uint32_t>> SpanUnion(
    std::vector<std::pair<std::uint32_t, std::uint32_t>> spans) {
  sort_by_index(spans, [](const auto& a, const auto& b) { return a.first < b.first; });
  std::vector<std::pair<std::uint32_t, std::uint32_t>> out;
  for (const auto& span : spans) {
    if (!out.empty() && static_cast<std::uint64_t>(out.back().second) + 1U >= span.first) {
      out.back().second = std::max(out.back().second, span.second);
    } else {
      out.push_back(span);
    }
  }
  return out;
}

}  // namespace

std::vector<std::pair<std::uint32_t, std::uint32_t>> written_merge_rows(const Sheet& sheet) {
  std::vector<std::pair<std::uint32_t, std::uint32_t>> out;
  if (!merges_write_members(sheet.merges())) {
    return out;
  }
  for (const MergeRange& merge : sheet.merges()) {
    if (!merge_spans_whole_axis(merge)) {
      out.emplace_back(merge.first_row, merge.last_row);
    }
  }
  return out;
}

std::vector<SavedColumn> saved_columns(const Sheet& sheet, const CellStyleSavePlan* style_plan) {
  const std::vector<ColumnLayout>& spans = sheet.layout().columns;
  std::vector<std::pair<std::uint32_t, std::uint32_t>> formatted;
  if (WritesAxisFormat(style_plan)) {
    for (const MergeRange& merge : sheet.merges()) {
      if (merge_formats_columns(merge)) {
        formatted.emplace_back(merge.first_col, merge.last_col);
      }
    }
  }
  formatted = SpanUnion(std::move(formatted));
  std::vector<SavedColumn> out;
  out.reserve(spans.size() + 2U * formatted.size());
  if (formatted.empty()) {
    for (const ColumnLayout& span : spans) {
      out.push_back(SavedColumn{span, false});
    }
    return JoinEqualColumns(std::move(out), style_plan);
  }
  // Appends the pieces of `span` over columns [first, last]; those inside `formatted` carry the axis format, the
  // others are written only when `outside` holds.
  const auto add_pieces = [&](const ColumnLayout& span, std::uint64_t first, std::uint64_t last, bool outside) {
    const auto piece = [&](std::uint64_t lo, std::uint64_t hi, bool merged_style) {
      SavedColumn column{span, merged_style};
      column.layout.first = static_cast<std::uint32_t>(lo);
      column.layout.last = static_cast<std::uint32_t>(hi);
      out.push_back(column);
    };
    std::uint64_t at = first;
    for (const auto& [lo, hi] : formatted) {
      if (hi < at) {
        continue;
      }
      if (lo > last) {
        break;
      }
      if (lo > at && outside) {
        piece(at, lo - 1U, false);
      }
      const std::uint64_t end = std::min<std::uint64_t>(hi, last);
      piece(std::max<std::uint64_t>(lo, at), end, true);
      at = end + 1U;
    }
    if (at <= last && outside) {
      piece(at, last, false);
    }
  };
  std::uint64_t next = 0;
  for (const ColumnLayout& span : spans) {
    if (span.first > span.last || span.last >= Sheet::kMaxCols) {
      out.push_back(SavedColumn{span, false});
      continue;
    }
    if (span.first > next) {
      add_pieces(ColumnLayout{}, next, span.first - 1U, false);
    }
    if (KeepsOwnStyle(span.has_style, span.style_xf, *style_plan)) {
      out.push_back(SavedColumn{span, false});
    } else {
      add_pieces(span, span.first, span.last, true);
    }
    next = std::max<std::uint64_t>(next, static_cast<std::uint64_t>(span.last) + 1U);
  }
  if (next < Sheet::kMaxCols) {
    add_pieces(ColumnLayout{}, next, Sheet::kMaxCols - 1U, false);
  }
  return JoinEqualColumns(std::move(out), style_plan);
}

std::vector<std::pair<std::uint32_t, std::uint32_t>> merge_format_rows(const Sheet& sheet,
                                                                       const CellStyleSavePlan* style_plan) {
  std::vector<std::pair<std::uint32_t, std::uint32_t>> rows;
  if (WritesAxisFormat(style_plan)) {
    for (const MergeRange& merge : sheet.merges()) {
      if (merge_formats_rows(merge)) {
        rows.emplace_back(merge.first_row, merge.last_row);
      }
    }
  }
  return SpanUnion(std::move(rows));
}

bool row_takes_merge_format(const std::vector<std::pair<std::uint32_t, std::uint32_t>>& format_rows,
                            const RowLayout* layout, std::uint32_t row, const CellStyleSavePlan* style_plan) {
  if (format_rows.empty() || style_plan == nullptr ||
      (layout != nullptr && KeepsOwnStyle(layout->has_style, layout->style_xf, *style_plan))) {
    return false;
  }
  const auto after = std::upper_bound(format_rows.begin(), format_rows.end(), row,
                                      [](std::uint32_t at, const auto& span) { return at < span.first; });
  return after != format_rows.begin() && std::prev(after)->second >= row;
}

SavedRowSweep::SavedRowSweep(std::vector<std::uint32_t> points,
                             std::vector<std::pair<std::uint32_t, std::uint32_t>> intervals)
    : points_(std::move(points)), intervals_(std::move(intervals)) {
  sort_ascending(points_);
  sort_by_index(intervals_, [](const auto& a, const auto& b) { return a.first < b.first; });
}

std::optional<std::uint32_t> SavedRowSweep::next() {
  constexpr std::uint64_t kDone = UINT64_MAX;
  while (point_ < points_.size() && points_[point_] < cursor_) {
    ++point_;
  }
  while (interval_ < intervals_.size() && intervals_[interval_].first <= cursor_) {
    covered_end_ = std::max<std::uint64_t>(covered_end_, static_cast<std::uint64_t>(intervals_[interval_].second) + 1U);
    ++interval_;
  }
  // Past every interval reached so far, jump to the nearer of the next point and the next interval.
  if (cursor_ >= covered_end_) {
    const std::uint64_t point = point_ < points_.size() ? points_[point_] : kDone;
    const std::uint64_t start = interval_ < intervals_.size() ? intervals_[interval_].first : kDone;
    cursor_ = std::min(point, start);
    if (cursor_ == kDone) {
      return std::nullopt;
    }
  }
  return static_cast<std::uint32_t>(cursor_++);
}

std::optional<SheetDimension> sheet_dimension(const Sheet& sheet, const CellStyleSavePlan* style_plan) {
  const auto collapsed = [style_plan](std::uint32_t xf) {
    return style_plan != nullptr && style_plan->collapsed_to_default(xf);
  };
  using Span = std::optional<std::pair<std::uint32_t, std::uint32_t>>;
  const auto widen = [](Span& span, std::uint32_t lo, std::uint32_t hi) {
    span = span ? std::make_pair(std::min(span->first, lo), std::max(span->second, hi)) : std::make_pair(lo, hi);
  };
  Span rows;
  Span cols;
  std::unordered_set<std::uint32_t> phantom_rows;
  MergedCellIndex merged_cells(sheet.merges());
  for (const CellAddress& phantom : sheet.spill_phantom_addresses()) {
    widen(rows, phantom.row, phantom.row);
    widen(cols, phantom.col, phantom.col);
    phantom_rows.insert(phantom.row);
  }
  for (const auto& [row, cells] : sheet.rows()) {
    bool written = false;
    for (const auto& [col, cell] : cells) {
      const bool merged = !merged_cells.empty() && merged_cells.covers(row, col);
      if (CellIsEmitted(sheet, row, col, cell, style_plan, merged, merged && merged_cells.covers_member(row, col))) {
        widen(cols, col, col);
        written = true;
      }
    }
    const RowEmitPlan plan = row_emit_plan(sheet, row, cells, phantom_rows.count(row) != 0U, style_plan,
                                           merged_cells.empty() ? nullptr : &merged_cells.spans(row),
                                           merged_cells.empty() ? nullptr : &merged_cells.member_spans(row));
    if (!plan.runs.empty()) {
      widen(cols, plan.runs.front().first, static_cast<std::uint32_t>(plan.runs.back().end - 1U));
      written = true;
    }
    if (written || plan.as_row_format) {
      widen(rows, row, row);
    }
  }
  const SheetLayout& layout = sheet.layout();
  const bool default_observable = StyledColumnCrossesEveryRow(layout, style_plan);
  const bool zero_height = sheet.format_defaults().zero_height;
  for (const RowLayout& entry : layout.row_overrides) {
    if (entry.row < Sheet::kMaxRows && RowWrittenWithoutCells(entry, style_plan, default_observable, zero_height)) {
      widen(rows, entry.row, entry.row);
    }
  }
  // A column whose format differs from column XFD's widens the used range, an unformatted one included, as Excel
  // saves it: a format running on to XFD reads as the sheet's own.
  struct FormatRun {
    std::uint32_t first;
    std::uint32_t last;
    std::optional<std::uint32_t> xf;
  };
  std::vector<FormatRun> runs;
  for (const SavedColumn& column : saved_columns(sheet, style_plan)) {
    const ColumnLayout& span = column.layout;
    const bool styled = column.merged_style || (span.has_style && span.style_xf != 0U && !collapsed(span.style_xf));
    runs.push_back(
        FormatRun{span.first, span.last, styled ? std::optional<std::uint32_t>(span.style_xf) : std::nullopt});
  }
  sort_by_index(runs, [](const FormatRun& a, const FormatRun& b) { return a.first < b.first; });
  const std::optional<std::uint32_t> edge =
      !runs.empty() && runs.back().last == Sheet::kMaxCols - 1U ? runs.back().xf : std::nullopt;
  std::uint32_t next = 0;
  for (const FormatRun& run : runs) {
    if (edge.has_value() && run.first > next) {
      widen(cols, next, run.first - 1U);
    }
    if (run.xf != edge) {
      widen(cols, run.first, run.last);
    }
    next = run.last + 1U;
  }
  // Every row of a whole-row merge is written as a row format, its own or the axis format.
  for (const auto& [first, last] : merge_format_rows(sheet, style_plan)) {
    widen(rows, first, last);
  }
  // Every member of a merged range is written, except in a merge spanning a whole axis or on a sheet past the cap.
  const bool write_members = merges_write_members(sheet.merges());
  for (const MergeRange& merge : sheet.merges()) {
    if (write_members && !merge_spans_whole_axis(merge)) {
      widen(rows, merge.first_row, merge.last_row);
      widen(cols, merge.first_col, merge.last_col);
    }
  }
  // A note's or a thread's anchor cell counts as used, written or not, as Excel saves it.
  for (const CellComment& note : sheet.comments()) {
    widen(rows, note.row, note.row);
    widen(cols, note.col, note.col);
  }
  for (const ThreadedComment& thread : sheet.threaded_comments()) {
    widen(rows, thread.row, thread.row);
    widen(cols, thread.col, thread.col);
  }
  if (!rows && !cols) {
    return std::nullopt;
  }
  const std::pair<std::uint32_t, std::uint32_t> row_span = rows.value_or(std::make_pair(0U, 0U));
  const std::pair<std::uint32_t, std::uint32_t> col_span = cols.value_or(std::make_pair(0U, 0U));
  return SheetDimension{row_span.first, col_span.first, row_span.second, col_span.second};
}

}  // namespace io
}  // namespace formulon
