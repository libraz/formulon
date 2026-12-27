#include "cell_style_save_plan.h"

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <string>
#include <string_view>
#include <unordered_map>
#include <utility>
#include <vector>

#include "builtin_style_names.h"
#include "eval/collation.h"
#include "font_metrics.h"
#include "new_workbook_defaults.h"
#include "row_cells.h"
#include "sheet.h"
#include "sheet_layout.h"
#include "sheet_passthrough.h"
#include "style_resolve.h"
#include "utils/index_sort.h"
#include "utils/strings.h"
#include "workbook.h"

namespace formulon {
namespace {

constexpr std::uint32_t kNone = 0xFFFFFFFFU;
constexpr std::uint32_t kNormalBuiltinId = 0U;
constexpr std::uint32_t kRowLevelBuiltinId = 1U;
constexpr std::uint32_t kColLevelBuiltinId = 2U;
// RowLevel_n / ColLevel_n exist for n = 1..7.

bool is_builtin(const CellStyleRecord& record) {
  return record.builtin_id != CellStyleRecord::kBuiltinIdNone;
}

bool is_outline(std::uint32_t builtin_id) {
  return builtin_id == kRowLevelBuiltinId || builtin_id == kColLevelBuiltinId;
}

// One merge group: records whose saved names are equal under kCompare.
struct Group {
  std::uint32_t first = kNone;
  std::uint32_t last = kNone;
  std::uint32_t normal_first = kNone;
  std::uint32_t normal_last = kNone;
  // Filled once every record is grouped.
  std::uint32_t rep = kNone;
  std::uint32_t rep_xf = 0;
  bool survives = false;
};

// Parts written back unread whose records name cell xfs.
constexpr std::string_view kCellXfPartPrefixes[] = {"xl/revisions/", "xl/macrosheets/", "xl/dialogsheets/"};

bool retains_cell_xf_part(const Workbook& wb) {
  for (const PassthroughPart& part : wb.passthrough_parts()) {
    for (const std::string_view prefix : kCellXfPartPrefixes) {
      if (strings::starts_with(part.path, prefix)) {
        return true;
      }
    }
  }
  return false;
}

void mark(UsedCellXfs& out, std::uint32_t xf) {
  if (xf < out.used.size()) {
    out.used[xf] = true;
  }
}

// Appends `xf` to `out.merged` the first time a merged reference names it.
void mark_merged(UsedCellXfs& out, std::vector<bool>& in_merged, std::uint32_t xf) {
  if (xf < in_merged.size() && !in_merged[xf]) {
    in_merged[xf] = true;
    out.merged.push_back(xf);
  }
}

// A stored cell the xlsx writer may emit; a blank xf-0 cell only when its explicit default is written.
bool may_emit(const Cell& cell) {
  return cell_owns_style(cell) || cell.show_phonetic;
}

// The axis format of `merge`, a merge spanning a whole axis, placed before `merged[before]`: its columns when it spans
// every row, else its rows. `seen` marks the own styles already listed.
UsedCellXfs::AxisFormat axis_format_of(const Sheet& sheet, const MergeRange& merge, std::size_t before,
                                       std::vector<bool>& seen) {
  UsedCellXfs::AxisFormat out;
  out.before = before;
  const auto add_own = [&](std::uint32_t xf) {
    if (xf < seen.size() && !seen[xf]) {
      seen[xf] = true;
      out.own_styles.push_back(xf);
    }
  };
  std::uint64_t styled = 0;
  std::uint64_t width = 0;
  if (merge_formats_columns(merge)) {
    width = static_cast<std::uint64_t>(merge.last_col) - merge.first_col + 1U;
    // Spans are sorted by `first`; `next` keeps an overlap from counting twice.
    std::uint64_t next = merge.first_col;
    for (const ColumnLayout& span : sheet.layout().columns) {
      if (span.first > span.last || span.last >= Sheet::kMaxCols ||
          !axis_has_own_style(span.has_style, span.style_xf)) {
        continue;
      }
      const std::uint64_t lo = std::max<std::uint64_t>(span.first, next);
      const std::uint64_t hi = std::min(span.last, merge.last_col);
      if (lo > hi) {
        continue;
      }
      styled += hi - lo + 1U;
      next = hi + 1U;
      add_own(span.style_xf);
    }
  } else {
    width = static_cast<std::uint64_t>(merge.last_row) - merge.first_row + 1U;
    const std::vector<RowLayout>& rows = sheet.layout().row_overrides;
    auto it = std::lower_bound(rows.begin(), rows.end(), merge.first_row,
                               [](const RowLayout& row, std::uint32_t at) { return row.row < at; });
    for (; it != rows.end() && it->row <= merge.last_row; ++it) {
      if (axis_has_own_style(it->has_style, it->style_xf)) {
        ++styled;
        add_own(it->style_xf);
      }
    }
  }
  out.unstyled = styled < width;
  for (const std::uint32_t xf : out.own_styles) {
    seen[xf] = false;
  }
  return out;
}

// The merged references of a merge whose members are not written: the anchor cell's, the axis format of a merge
// spanning a whole axis, then its other stored cells and run columns, row by row, each row in column order.
// `row_order` is the sheet's stored rows, ascending.
void mark_merge_without_members(const Sheet& sheet, const MergeRange& merge,
                                const std::vector<std::uint32_t>& row_order, UsedCellXfs& out,
                                std::vector<bool>& in_merged, std::vector<bool>& seen) {
  bool axis_placed = !merge_spans_whole_axis(merge);
  const auto place_axis = [&]() {
    if (!axis_placed) {
      axis_placed = true;
      out.axis_formats.push_back(axis_format_of(sheet, merge, out.merged.size(), seen));
    }
  };
  std::vector<std::pair<std::uint32_t, std::uint32_t>> refs;
  for (auto it = std::lower_bound(row_order.begin(), row_order.end(), merge.first_row);
       it != row_order.end() && *it <= merge.last_row; ++it) {
    const RowCells& cells = sheet.rows().at(*it);
    refs.clear();
    for (const RowCells::Entry entry : cells) {
      if (entry.col < merge.first_col || entry.col > merge.last_col) {
        continue;
      }
      if (may_emit(entry.cell)) {
        refs.emplace_back(entry.col, entry.cell.xf_index);
      } else {
        mark(out, entry.cell.xf_index);
      }
    }
    for (const StyleRun& run : cells.runs()) {
      if (run.last >= merge.first_col && run.first <= merge.last_col) {
        refs.emplace_back(std::max<std::uint32_t>(run.first, merge.first_col), run.xf);
      }
    }
    sort_by_index(refs, [](const auto& a, const auto& b) { return a.first < b.first; });
    std::size_t at = 0;
    if (*it == merge.first_row && !refs.empty() && refs.front().first == merge.first_col) {
      mark_merged(out, in_merged, refs.front().second);
      at = 1;
    }
    place_axis();
    for (; at < refs.size(); ++at) {
      mark_merged(out, in_merged, refs[at].second);
    }
  }
  place_axis();
}

struct CellXfLayout {
  std::vector<std::uint32_t> order;
  std::vector<std::uint32_t> index;
  std::vector<std::uint32_t> merged_index;
  bool identity = true;
};

// Step 10: `<cellXfs>` compaction. `parent_index[x]` is the written `xfId`
// of model style xf x, kNone when that style xf is not written; `style_xf_order`
// lists the written style xfs as model indices.
CellXfLayout plan_cell_xfs(const StylesTable& styles, const UsedCellXfs& used,
                           const std::vector<std::uint32_t>& parent_index,
                           const std::vector<std::uint32_t>& style_xf_order,
                           const std::unordered_map<std::uint32_t, std::uint32_t>* saved_num_fmt_ids) {
  CellXfLayout out;
  const auto count = static_cast<std::uint32_t>(styles.cell_xfs.size());
  if (count == 0U || used.all_used) {
    for (std::uint32_t c = 0; c < count; ++c) {
      out.order.push_back(c);
      out.index.push_back(c);
    }
    out.merged_index = out.index;
    return out;
  }
  // Compare what the writers emit: font, fill and border clamped to the written lists, the written parent.
  const auto at_least_one = [](std::size_t n) { return n == 0U ? std::size_t{1} : n; };
  const std::size_t fonts = at_least_one(styles.fonts.size());
  const std::size_t fills = at_least_one(styles.fills.size());
  const std::size_t borders = at_least_one(styles.borders.size());
  const std::size_t style_count = parent_index.size();
  const auto saved_num_fmt = [saved_num_fmt_ids](CellXf& xf) {
    if (saved_num_fmt_ids == nullptr) {
      return;
    }
    if (const auto it = saved_num_fmt_ids->find(xf.num_fmt_id); it != saved_num_fmt_ids->end()) {
      xf.num_fmt_id = static_cast<std::uint16_t>(it->second);
    }
  };
  const auto to_written_form = [&](CellXf& xf) {
    xf.font_index = xf.font_index < fonts ? xf.font_index : 0U;
    xf.fill_index = xf.fill_index < fills ? xf.fill_index : 0U;
    xf.border_index = xf.border_index < borders ? xf.border_index : 0U;
    saved_num_fmt(xf);
  };
  std::vector<std::uint32_t> first_of(count);
  {
    std::unordered_map<std::string, std::uint32_t> by_key;
    for (std::uint32_t c = 0; c < count; ++c) {
      CellXf xf = styles.cell_xfs[c];
      to_written_form(xf);
      const std::uint32_t parent = xf.xf_id < style_count ? xf.xf_id : 0U;
      const bool parent_written = parent_index[parent] != kNone;
      // A parent that is not written keeps its model identity, apart from every written index.
      xf.xf_id = parent_written ? parent_index[parent] : parent;
      // The apply flags are recomputed against the style xf written for the parent.
      const std::uint32_t model_parent = parent_written ? style_xf_order[parent_index[parent]] : parent;
      CellXf parent_xf = cell_style_xf_or_default(styles, model_parent);
      to_written_form(parent_xf);
      std::string key = cell_xf_save_key(xf, parent_xf);
      key.push_back(parent_written ? 'w' : 'm');
      key.append(xf.trailing_children_xml);
      first_of[c] = by_key.emplace(std::move(key), c).first->second;
    }
  }
  std::vector<bool> group_used(count, false);
  group_used[0] = true;
  for (std::uint32_t c = 0; c < count; ++c) {
    if (c < used.used.size() && used.used[c]) {
      group_used[first_of[c]] = true;
    }
  }
  std::vector<std::uint32_t> position(count, 0U);
  for (std::uint32_t g = 0; g < count; ++g) {
    if (first_of[g] == g && group_used[g]) {
      position[g] = static_cast<std::uint32_t>(out.order.size());
      out.order.push_back(g);
    }
  }
  // Merged-cell entries follow, one per group, written as the group's first merged member.
  std::vector<std::uint32_t> merged_position(count, kNone);
  std::vector<bool> merged_used(count, false);
  const auto place_merged = [&](std::uint32_t m) {
    if (m < count && merged_position[first_of[m]] == kNone) {
      merged_position[first_of[m]] = static_cast<std::uint32_t>(out.order.size());
      out.order.push_back(m);
    }
    if (m < count) {
      merged_used[m] = true;
    }
  };
  // An axis format is the merged entry of xf 0, written where a covered column or row shows xf 0.
  std::size_t axis = 0;
  const auto place_axis_formats = [&](std::size_t before) {
    for (; axis < used.axis_formats.size() && used.axis_formats[axis].before <= before; ++axis) {
      const UsedCellXfs::AxisFormat& format = used.axis_formats[axis];
      if (format.unstyled || std::any_of(format.own_styles.begin(), format.own_styles.end(),
                                         [&](std::uint32_t xf) { return xf < count && first_of[xf] == 0U; })) {
        place_merged(0U);
      }
    }
  };
  for (std::size_t i = 0; i < used.merged.size(); ++i) {
    place_axis_formats(i);
    place_merged(used.merged[i]);
  }
  place_axis_formats(used.merged.size());
  out.index.resize(count);
  out.merged_index.resize(count);
  bool identity = out.order.size() == count;
  for (std::uint32_t c = 0; c < count; ++c) {
    // Members of a dropped group are never written; 0 keeps the value in range.
    out.index[c] = group_used[first_of[c]] ? position[first_of[c]] : 0U;
    const std::uint32_t merged = merged_position[first_of[c]];
    out.merged_index[c] = merged != kNone ? merged : out.index[c];
    identity = identity && out.order[c] == c && (c == 0U || !used.used[c] || out.index[c] == c) &&
               (!merged_used[c] || out.merged_index[c] == c);
  }
  out.identity = identity;
  return out;
}

}  // namespace

bool merge_spans_whole_axis(const MergeRange& merge) noexcept {
  return (merge.first_row == 0U && merge.last_row == Sheet::kMaxRows - 1U) ||
         (merge.first_col == 0U && merge.last_col == Sheet::kMaxCols - 1U);
}

bool merge_formats_columns(const MergeRange& merge) noexcept {
  return merge.first_row == 0U && merge.last_row == Sheet::kMaxRows - 1U;
}

bool merge_formats_rows(const MergeRange& merge) noexcept {
  return merge.first_col == 0U && merge.last_col == Sheet::kMaxCols - 1U && !merge_formats_columns(merge);
}

bool merges_write_members(const std::vector<MergeRange>& merges) noexcept {
  std::uint64_t members = 0;
  for (const MergeRange& merge : merges) {
    if (!merge_spans_whole_axis(merge)) {
      members += (static_cast<std::uint64_t>(merge.last_row) - merge.first_row + 1U) *
                 (static_cast<std::uint64_t>(merge.last_col) - merge.first_col + 1U);
      if (members > kMaxWrittenMergeMembers) {
        return false;
      }
    }
  }
  return true;
}

MergedCellIndex::MergedCellIndex(const std::vector<MergeRange>& merges)
    : by_first_row_(merges), write_members_(merges_write_members(merges)) {
  sort_by_index(by_first_row_, [](const MergeRange& a, const MergeRange& b) { return a.first_row < b.first_row; });
}

const std::vector<std::pair<std::uint32_t, std::uint32_t>>& MergedCellIndex::spans(std::uint32_t row) {
  if (row == row_) {
    return spans_;
  }
  bool changed = row < row_;
  if (changed) {
    next_ = 0;
    active_.clear();
  }
  row_ = row;
  for (; next_ < by_first_row_.size() && by_first_row_[next_].first_row <= row; ++next_) {
    active_.push_back(next_);
    changed = true;
  }
  const auto still_active = std::remove_if(active_.begin(), active_.end(),
                                           [this, row](std::size_t i) { return by_first_row_[i].last_row < row; });
  changed = changed || still_active != active_.end();
  active_.erase(still_active, active_.end());
  // A row inside the same merges as the last one keeps its spans.
  if (!changed) {
    return spans_;
  }
  spans_.clear();
  member_spans_.clear();
  for (const std::size_t i : active_) {
    spans_.emplace_back(by_first_row_[i].first_col, by_first_row_[i].last_col);
    if (write_members_ && !merge_spans_whole_axis(by_first_row_[i])) {
      member_spans_.emplace_back(by_first_row_[i].first_col, by_first_row_[i].last_col);
    }
  }
  sort_by_index(spans_, [](const auto& a, const auto& b) { return a < b; });
  sort_by_index(member_spans_, [](const auto& a, const auto& b) { return a < b; });
  return spans_;
}

const std::vector<std::pair<std::uint32_t, std::uint32_t>>& MergedCellIndex::member_spans(std::uint32_t row) {
  (void)spans(row);
  return member_spans_;
}

namespace {

bool spans_cover(const std::vector<std::pair<std::uint32_t, std::uint32_t>>& spans, std::uint32_t col) {
  for (const auto& span : spans) {
    if (span.first > col) {
      break;
    }
    if (col <= span.second) {
      return true;
    }
  }
  return false;
}

}  // namespace

bool MergedCellIndex::covers(std::uint32_t row, std::uint32_t col) {
  return !by_first_row_.empty() && spans_cover(spans(row), col);
}

bool MergedCellIndex::covers_member(std::uint32_t row, std::uint32_t col) {
  return !by_first_row_.empty() && spans_cover(member_spans(row), col);
}

UsedCellXfs collect_used_cell_xfs(const Workbook& wb) {
  UsedCellXfs out;
  out.used.assign(wb.styles().cell_xfs.size(), false);
  out.all_used = retains_cell_xf_part(wb);
  std::vector<bool> in_merged(out.used.size(), false);
  std::vector<bool> seen(out.used.size(), false);
  for (std::size_t si = 0; si < wb.sheet_count(); ++si) {
    const Sheet& sheet = wb.sheet(si);
    if (sheet.is_opaque_ooxml_sheet()) {
      // A chartsheet holds no cells.
      out.all_used = out.all_used || !strings::ends_with(sheet.opaque_ooxml_relationship_type(), "/chartsheet");
      continue;
    }
    MergedCellIndex merges(sheet.merges());
    std::vector<std::uint32_t> row_order;
    row_order.reserve(sheet.rows().size());
    for (const auto& row : sheet.rows()) {
      row_order.push_back(row.first);
    }
    if (!merges.empty()) {
      sort_ascending(row_order);
    }
    for (const std::uint32_t r : row_order) {
      const RowCells& cells = sheet.rows().at(r);
      for (const RowCells::Entry entry : cells) {
        if (merges.empty() || !merges.covers(r, entry.col)) {
          mark(out, entry.cell.xf_index);
        }
      }
      for (const StyleRun& run : cells.runs()) {
        if (merges.empty()) {
          mark(out, run.xf);
          continue;
        }
        // Columns of the run outside every merge are plain references; the merged ones are counted below.
        std::uint32_t next = run.first;
        for (const auto& span : merges.spans(r)) {
          if (span.second < next || span.first > run.last) {
            continue;
          }
          if (span.first > next) {
            mark(out, run.xf);
          }
          next = span.second + 1U;
          if (next > run.last) {
            break;
          }
        }
        if (next <= run.last) {
          mark(out, run.xf);
        }
      }
    }
    // Every member of every merge is written, each a merged reference; they are recorded in merge-list order, each
    // merge row by row, the order Excel appends their entries in.
    const bool write_members = merges_write_members(sheet.merges());
    for (const MergeRange& merge : sheet.merges()) {
      if (!write_members || merge_spans_whole_axis(merge)) {
        mark_merge_without_members(sheet, merge, row_order, out, in_merged, seen);
        continue;
      }
      for (std::uint64_t r = merge.first_row; r <= merge.last_row; ++r) {
        for (std::uint64_t c = merge.first_col; c <= merge.last_col; ++c) {
          mark_merged(
              out, in_merged,
              select_effective_xf(sheet, static_cast<std::uint32_t>(r), static_cast<std::uint32_t>(c)).xf_index);
        }
      }
    }
    for (const RowLayout& row : sheet.layout().row_overrides) {
      if (row.has_style) {
        mark(out, row.style_xf);
      }
    }
    for (const ColumnLayout& column : sheet.layout().columns) {
      if (column.has_style) {
        mark(out, column.style_xf);
      }
    }
  }
  return out;
}

namespace {

// Out-of-range style xf ids read as 0, as the writers clamp them.
std::uint32_t clamp_style_xf(std::uint32_t xf, std::uint32_t xf_count) {
  return xf < xf_count ? xf : 0U;
}

// The records to plan, in cellStyles order with a synthesized Normal first when none is present,
// and each record's saved name.
struct StyleRecords {
  std::vector<CellStyleRecord> records;
  std::vector<std::string> saved_names;
  bool has_normal = false;
};

StyleRecords collect_style_records(const StylesTable& styles, ExcelLocale locale) {
  StyleRecords out;
  for (const CellStyleRecord& record : styles.cell_styles) {
    out.has_normal = out.has_normal || record.builtin_id == kNormalBuiltinId;
  }
  if (!out.has_normal) {
    CellStyleRecord normal;
    normal.name = builtin_style_name(kNormalBuiltinId, 0U, locale);
    normal.builtin_id = kNormalBuiltinId;
    out.records.push_back(std::move(normal));
  }
  out.records.insert(out.records.end(), styles.cell_styles.begin(), styles.cell_styles.end());
  out.saved_names.reserve(out.records.size());
  for (const CellStyleRecord& record : out.records) {
    out.saved_names.push_back(is_builtin(record) ? builtin_style_name(record.builtin_id, record.i_level, locale)
                                                 : record.name);
  }
  return out;
}

struct MergeGroups {
  std::vector<Group> groups;
  std::vector<std::uint32_t> group_of;  // per record
  std::uint32_t normal_group = 0;
};

// Step 1: merge groups, numbered by first appearance; each group's representative and its style xf.
MergeGroups group_records(const StyleRecords& in, ExcelProfile profile, std::uint32_t xf_count) {
  const auto record_count = static_cast<std::uint32_t>(in.records.size());
  MergeGroups out;
  out.group_of.resize(record_count);
  std::unordered_map<std::string, std::uint32_t> by_key;
  for (std::uint32_t r = 0; r < record_count; ++r) {
    std::string key = eval::collation_key(in.saved_names[r], profile, eval::CollationStrength::kCompare);
    const auto inserted = by_key.emplace(std::move(key), static_cast<std::uint32_t>(out.groups.size()));
    if (inserted.second) {
      out.groups.emplace_back();
    }
    const std::uint32_t g = inserted.first->second;
    out.group_of[r] = g;
    Group& group = out.groups[g];
    if (group.first == kNone) {
      group.first = r;
    }
    group.last = r;
    if (in.records[r].builtin_id == kNormalBuiltinId) {
      if (group.normal_first == kNone) {
        group.normal_first = r;
      }
      group.normal_last = r;
    }
  }
  for (std::uint32_t g = 0; g < out.groups.size(); ++g) {
    Group& group = out.groups[g];
    // Normal represents any group it is in, with its own style xf.
    if (group.normal_first != kNone) {
      out.normal_group = g;
      group.rep = group.normal_first;
      group.rep_xf = clamp_style_xf(in.records[group.normal_last].xf_id, xf_count);
    } else {
      group.rep = group.first;
      group.rep_xf = clamp_style_xf(in.records[group.last].xf_id, xf_count);
    }
  }
  return out;
}

struct StyleXfRoutes {
  std::vector<std::uint32_t> dest;  // per style xf: the style xf it folds into
  std::vector<bool> orphan;         // per style xf: no record names it
};

// Step 2: a style xf goes where the first record naming it goes; an orphan stays.
StyleXfRoutes route_style_xfs(const StyleRecords& in, const MergeGroups& merged, std::uint32_t xf_count) {
  StyleXfRoutes out;
  out.dest.assign(xf_count, kNone);
  for (std::uint32_t r = 0; r < in.records.size(); ++r) {
    const std::uint32_t x = clamp_style_xf(in.records[r].xf_id, xf_count);
    if (out.dest[x] == kNone) {
      out.dest[x] = merged.groups[merged.group_of[r]].rep_xf;
    }
  }
  out.orphan.assign(xf_count, false);
  for (std::uint32_t x = 0; x < xf_count; ++x) {
    if (out.dest[x] == kNone) {
      out.dest[x] = x;
      out.orphan[x] = true;
    }
  }
  return out;
}

// Step 3: the destinations some used cell xf reaches.
std::vector<bool> reached_style_xfs(const StylesTable& styles, const UsedCellXfs& used,
                                    const std::vector<std::uint32_t>& dest, std::uint32_t xf_count) {
  std::vector<bool> reached(xf_count, false);
  for (std::size_t c = 0; c < styles.cell_xfs.size(); ++c) {
    if (used.all_used || (c < used.used.size() && used.used[c])) {
      reached[dest[clamp_style_xf(styles.cell_xfs[c].xf_id, xf_count)]] = true;
    }
  }
  return reached;
}

struct StyleXfOrder {
  std::vector<std::uint32_t> order;      // saved position -> model style xf
  std::vector<std::uint32_t> new_index;  // model style xf -> saved position, kNone when dropped
};

// Step 5: Normal's xf, then the outline styles by (level, Row before Col), then model order.
StyleXfOrder order_style_xfs(const StyleRecords& in, const MergeGroups& merged, const StyleXfRoutes& routes,
                             const std::vector<bool>& reached, std::uint32_t xf_count) {
  const std::vector<Group>& groups = merged.groups;
  const std::vector<CellStyleRecord>& records = in.records;
  StyleXfOrder out;
  out.new_index.assign(xf_count, kNone);
  const auto emit = [&out](std::uint32_t x) {
    if (out.new_index[x] == kNone) {
      out.new_index[x] = static_cast<std::uint32_t>(out.order.size());
      out.order.push_back(x);
    }
  };
  emit(groups[merged.normal_group].rep_xf);
  std::vector<std::uint32_t> outlines;
  for (std::uint32_t g = 0; g < groups.size(); ++g) {
    if (groups[g].survives && is_outline(records[groups[g].rep].builtin_id)) {
      outlines.push_back(g);
    }
  }
  const auto outline_less = [&groups, &records](std::uint32_t lhs, std::uint32_t rhs) {
    const CellStyleRecord& a = records[groups[lhs].rep];
    const CellStyleRecord& b = records[groups[rhs].rep];
    return a.i_level != b.i_level ? a.i_level < b.i_level : a.builtin_id < b.builtin_id;
  };
  const auto outline_index_less = [&outlines, &outline_less](std::uint32_t lhs, std::uint32_t rhs) {
    return outline_less(outlines[lhs], outlines[rhs]);
  };
  std::vector<std::uint32_t> outline_order;
  sorted_index_order(outline_order, static_cast<std::uint32_t>(outlines.size()), make_index_less(outline_index_less));
  for (const std::uint32_t i : outline_order) {
    emit(groups[outlines[i]].rep_xf);
  }
  std::vector<bool> kept_xf(xf_count, false);
  for (const Group& group : groups) {
    if (group.survives) {
      kept_xf[group.rep_xf] = true;
    }
  }
  for (std::uint32_t x = 0; x < xf_count; ++x) {
    if (kept_xf[x] || (routes.orphan[x] && reached[x])) {
      emit(x);
    }
  }
  return out;
}

struct SurvivorOrder {
  std::vector<std::uint32_t> survivors;  // surviving groups, in group order
  std::vector<std::uint32_t> by_name;    // positions into `survivors`, in saved order
};

// Step 6: survivors by saved name under the sort collation, ties in group order.
SurvivorOrder order_survivors(const StyleRecords& in, const MergeGroups& merged, ExcelProfile profile) {
  SurvivorOrder out;
  std::vector<std::string> sort_keys;
  for (std::uint32_t g = 0; g < merged.groups.size(); ++g) {
    if (merged.groups[g].survives) {
      out.survivors.push_back(g);
      sort_keys.push_back(
          eval::collation_key(in.saved_names[merged.groups[g].rep], profile, eval::CollationStrength::kDynamic));
    }
  }
  const auto name_less = [&sort_keys](std::uint32_t lhs, std::uint32_t rhs) {
    return eval::collate_key_compare(sort_keys[lhs], sort_keys[rhs]) < 0;
  };
  sorted_index_order(out.by_name, static_cast<std::uint32_t>(out.survivors.size()), make_index_less(name_less));
  return out;
}

}  // namespace

CellStyleSavePlan build_cell_style_save_plan(
    const StylesTable& styles, const UsedCellXfs& used, ExcelProfile profile,
    const std::unordered_map<std::uint32_t, std::uint32_t>* saved_num_fmt_ids) {
  const bool synthesized_xf = styles.cell_style_xfs.empty();
  const auto xf_count = static_cast<std::uint32_t>(synthesized_xf ? 1U : styles.cell_style_xfs.size());
  const StyleRecords in = collect_style_records(styles, profile.locale);
  const auto record_count = static_cast<std::uint32_t>(in.records.size());

  MergeGroups merged = group_records(in, profile, xf_count);
  const auto group_count = static_cast<std::uint32_t>(merged.groups.size());
  const StyleXfRoutes routes = route_style_xfs(in, merged, xf_count);
  const std::vector<bool> reached = reached_style_xfs(styles, used, routes.dest, xf_count);

  // Step 4: survivors by the representative's flags or use.
  for (Group& group : merged.groups) {
    const CellStyleRecord& rep = in.records[group.rep];
    group.survives = rep.builtin_id == kNormalBuiltinId || !is_builtin(rep) || rep.custom_builtin || rep.hidden ||
                     used.all_used || reached[group.rep_xf];
  }

  CellStyleSavePlan plan;
  plan.profile_ = profile;
  StyleXfOrder xf_order = order_style_xfs(in, merged, routes, reached, xf_count);
  plan.style_xf_order_ = std::move(xf_order.order);
  plan.parent_of_.resize(xf_count);
  std::vector<std::uint32_t> parent_index(xf_count);
  for (std::uint32_t x = 0; x < xf_count; ++x) {
    parent_index[x] = xf_order.new_index[routes.dest[x]];
    plan.parent_of_[x] = parent_index[x] == kNone ? 0U : parent_index[x];
  }

  const SurvivorOrder names = order_survivors(in, merged, profile);
  plan.planned_names_.reserve(group_count);
  for (const Group& group : merged.groups) {
    plan.planned_names_.push_back(in.saved_names[group.rep]);
  }
  plan.cell_styles_.reserve(names.survivors.size());
  for (const std::uint32_t i : names.by_name) {
    const Group& group = merged.groups[names.survivors[i]];
    CellStyleRecord out = in.records[group.rep];
    out.name = in.saved_names[group.rep];
    out.xf_id = xf_order.new_index[group.rep_xf];
    plan.cell_styles_.push_back(std::move(out));
  }

  // Step 9: identity when no record was synthesized, merged, dropped or renamed and both orders hold.
  bool identity = in.has_normal && !synthesized_xf && group_count == record_count &&
                  names.survivors.size() == group_count && plan.style_xf_order_.size() == xf_count;
  for (std::uint32_t i = 0; identity && i < names.by_name.size(); ++i) {
    identity = names.by_name[i] == i && in.saved_names[i] == in.records[i].name;
  }
  for (std::uint32_t x = 0; identity && x < xf_count; ++x) {
    identity = plan.style_xf_order_[x] == x;
  }
  // A table with no named styles has nothing to plan; the writers' default Normal is not a change.
  plan.identity_ = identity || (styles.cell_styles.empty() && styles.cell_style_xfs.empty());
  CellXfLayout cell_xfs = plan_cell_xfs(styles, used, parent_index, plan.style_xf_order_, saved_num_fmt_ids);
  plan.cell_xf_order_ = std::move(cell_xfs.order);
  plan.cell_xf_index_ = std::move(cell_xfs.index);
  plan.merged_cell_xf_index_ = std::move(cell_xfs.merged_index);
  plan.cell_xfs_identity_ = cell_xfs.identity;
  return plan;
}

CellStyleSavePlan stored_cell_style_save_plan(const StylesTable& styles, ExcelProfile profile) {
  CellStyleSavePlan plan;
  plan.profile_ = profile;
  plan.cell_styles_ = styles.cell_styles;
  const std::size_t xf_count = styles.cell_style_xfs.empty() ? 1U : styles.cell_style_xfs.size();
  for (std::uint32_t x = 0; x < xf_count; ++x) {
    plan.style_xf_order_.push_back(x);
    plan.parent_of_.push_back(x);
  }
  for (const CellStyleRecord& record : styles.cell_styles) {
    plan.planned_names_.push_back(record.name);
  }
  for (std::uint32_t c = 0; c < styles.cell_xfs.size(); ++c) {
    plan.cell_xf_order_.push_back(c);
  }
  plan.identity_ = true;
  return plan;
}

bool saved_file_names_cell_style(const CellStyleSavePlan& plan, std::string_view name) {
  const eval::CollateQuery query(name, plan.profile(), eval::CollationStrength::kCompare);
  for (const std::string& planned : plan.planned_names_) {
    if (query.compare(planned) == 0) {
      return true;
    }
  }
  return false;
}

namespace {

// `<phoneticPr>` ordinals (`PhoneticProperties`) and the phonetic font's `<family>`.
constexpr std::uint8_t kPhoneticFullwidthKatakana = 1U;
constexpr std::uint8_t kPhoneticNoConversion = 3U;
constexpr std::uint8_t kPhoneticAlignLeft = 1U;
constexpr std::uint8_t kPhoneticFontFamily = 3U;

bool any_sheet_without_phonetic(const Workbook& wb) {
  const auto slot = static_cast<std::uint32_t>(worksheet_child::slot_of("phoneticPr"));
  for (std::size_t i = 0; i < wb.sheet_count(); ++i) {
    const WorksheetRawExtensions& children = wb.sheet(i).raw_extensions();
    if (std::none_of(children.begin(), children.end(),
                     [slot](const WorksheetRawChild& child) { return child.slot == slot; })) {
      return true;
    }
  }
  return false;
}

// True when `font` writes the same `<font>` as `phonetic`, which states only a face, size, family, charset and scheme.
bool writes_phonetic_font(const FontRecord& font, const FontRecord& phonetic) {
  return font.name == phonetic.name && font.size == phonetic.size && font.has_family &&
         font.family == phonetic.family && font.has_charset && font.charset == phonetic.charset &&
         font.scheme == phonetic.scheme && !font.bold && !font.italic && !font.strike && !font.outline &&
         !font.shadow && !font.condense && !font.extend && font.underline == 0U && font.vert_align == 0U &&
         font.color.kind == ColorSpec::Kind::kNone && font.color_argb == 0xFF000000U;
}

}  // namespace

FontSavePlan build_font_save_plan(const Workbook& wb) {
  FontSavePlan plan;
  plan.fonts_ = wb.styles().fonts;
  const ExcelLocale locale = wb.excel_profile().locale;

  const NewWorkbookDefaults& row = new_workbook_defaults(locale);
  if (row.phonetic_size == 0U || plan.fonts_.empty() || plan.fonts_[0].scheme == 0U ||
      !any_sheet_without_phonetic(wb)) {
    return plan;
  }
  FontRecord phonetic;
  phonetic.name = plan.fonts_[0].name;
  phonetic.size = row.phonetic_size;
  phonetic.has_family = true;
  phonetic.family = kPhoneticFontFamily;
  phonetic.has_charset = true;
  phonetic.charset = row.charset;
  phonetic.scheme = plan.fonts_[0].scheme;
  std::size_t id = 0;
  while (id < plan.fonts_.size() && !writes_phonetic_font(plan.fonts_[id], phonetic)) {
    ++id;
  }
  if (id == plan.fonts_.size()) {
    plan.fonts_.push_back(std::move(phonetic));
    plan.identity_ = false;
  }
  PhoneticProperties props;
  props.font_id = static_cast<std::uint16_t>(id);
  props.type = row.phonetic_no_conversion ? kPhoneticNoConversion : kPhoneticFullwidthKatakana;
  props.alignment = kPhoneticAlignLeft;
  plan.absent_sheet_phonetic_ = props;
  return plan;
}

}  // namespace formulon
