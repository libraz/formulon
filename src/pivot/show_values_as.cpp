
#include "pivot/show_values_as.h"

#include <algorithm>
#include <cmath>
#include <cstddef>
#include <cstdint>
#include <map>
#include <optional>
#include <string>
#include <utility>
#include <vector>

#include "pivot/field_lookup.h"
#include "pivot/pivot_index.h"
#include "pivot/pivot_result.h"
#include "pivot/pivot_table.h"
#include "pivot/pivot_types.h"
#include "pivot/value_order.h"
#include "utils/error.h"
#include "utils/index_sort.h"
#include "value.h"

namespace formulon::pivot {
namespace {

using Path = std::vector<std::string>;

// One rendered cell as the transforms see it: blank, number or error.
struct Cell {
  enum class Kind { Blank, Num, Err };
  Kind kind = Kind::Blank;
  double n = 0.0;
  ErrorCode err = ErrorCode::Null;

  bool blank() const { return kind == Kind::Blank; }
  bool num() const { return kind == Kind::Num; }
  bool error() const { return kind == Kind::Err; }
};

Cell make_num(double n) {
  Cell c;
  c.kind = Cell::Kind::Num;
  c.n = n == 0.0 ? 0.0 : n;  // Excel never renders -0
  return c;
}

Cell make_err(ErrorCode e) {
  Cell c;
  c.kind = Cell::Kind::Err;
  c.err = e;
  return c;
}

Cell from_value(const Value& v) {
  if (v.is_number()) {
    return make_num(v.as_number());
  }
  if (v.is_error()) {
    return make_err(v.as_error());
  }
  return Cell{};
}

Value to_value(const Cell& c) {
  switch (c.kind) {
    case Cell::Kind::Num:
      return Value::number(c.n);
    case Cell::Kind::Err:
      return Value::error(c.err);
    case Cell::Kind::Blank:
      break;
  }
  return Value::blank();
}

// Blank reads as 0; numbers and errors pass through.
Cell zero_if_blank(const Cell& c) {
  return c.blank() ? make_num(0.0) : c;
}

// a / b: an error operand wins (a first), a zero or blank divisor is #DIV/0!.
Cell divide(const Cell& a, const Cell& b) {
  if (a.error()) {
    return a;
  }
  if (b.error()) {
    return b;
  }
  if (b.blank() || b.n == 0.0) {
    return make_err(ErrorCode::Div0);
  }
  return make_num(a.n / b.n);
}

/// `c` over its parent's value `pv`; blank when the parent cannot divide.
Cell share_of_parent(const Cell& c, const Cell& pv) {
  if (pv.error() || pv.blank() || pv.n == 0.0) {
    return Cell{};
  }
  return c.error() ? c : make_num(zero_if_blank(c).n / pv.n);
}

struct Line {
  enum class Kind { Leaf, Sub, Grand };
  Kind kind = Kind::Leaf;
  std::size_t idx = 0;
  Path path;
  // Custom-function subtotal; addressed by index only, never by path.
  bool custom = false;
};

// Leaves, subtotals and the grand total of one axis, addressable by item path.
struct Axis {
  std::vector<Line> lines;
  std::size_t grand = 0;
  // First non-custom line of each path; filled by `index_paths` once `lines` is complete.
  std::map<Path, std::size_t> by_path;

  void index_paths() {
    for (std::size_t i = 0; i < lines.size(); ++i) {
      if (!lines[i].custom) {
        by_path.emplace(lines[i].path, i);
      }
    }
  }

  std::optional<std::size_t> find(const Path& path) const {
    const auto it = by_path.find(path);
    return it == by_path.end() ? std::nullopt : std::optional<std::size_t>(it->second);
  }
};

// Groups of lines whose paths agree everywhere except at one depth, in display order.
struct SiblingIndex {
  static constexpr std::size_t kNone = static_cast<std::size_t>(-1);
  std::vector<std::vector<std::size_t>> groups;
  std::vector<std::size_t> group_of;  // per line; kNone for custom, grand and too-shallow lines
  std::vector<std::size_t> pos_of;    // per line: position within its group
};

SiblingIndex build_sibling_index(const Axis& axis, std::size_t depth) {
  SiblingIndex idx;
  idx.group_of.assign(axis.lines.size(), SiblingIndex::kNone);
  idx.pos_of.assign(axis.lines.size(), 0);
  std::map<Path, std::size_t> group_by_key;
  for (std::size_t i = 0; i < axis.lines.size(); ++i) {
    const Line& l = axis.lines[i];
    if (l.custom || l.kind == Line::Kind::Grand || l.path.size() <= depth) {
      continue;
    }
    Path key = l.path;
    key[depth].clear();
    const auto [it, inserted] = group_by_key.emplace(std::move(key), idx.groups.size());
    if (inserted) {
      idx.groups.emplace_back();
    }
    std::vector<std::size_t>& group = idx.groups[it->second];
    idx.group_of[i] = it->second;
    idx.pos_of[i] = group.size();
    group.push_back(i);
  }
  return idx;
}

// The label path of every leaf below `nodes`, in display order.
void leaf_label_paths(const std::vector<AxisHierarchyNode>& nodes, Path& path, std::vector<Path>& leaves) {
  for (const AxisHierarchyNode& node : nodes) {
    path.push_back(node.label);
    if (node.children.empty()) {
      leaves.push_back(path);
    } else {
      leaf_label_paths(node.children, path, leaves);
    }
    path.pop_back();
  }
}

template <typename Labels, typename Custom>
bool build_axis(const std::vector<AxisHierarchyNode>& tree, std::size_t leaf_count, std::size_t sub_count,
                const Labels& sub_labels, const Custom& sub_custom, Axis& axis) {
  std::vector<Path> leaves;
  if (tree.empty()) {
    leaves.assign(leaf_count, Path{});
  } else {
    Path path;
    leaf_label_paths(tree, path, leaves);
  }
  if (leaves.size() != leaf_count) {
    return false;
  }
  for (std::size_t i = 0; i < leaves.size(); ++i) {
    axis.lines.push_back({Line::Kind::Leaf, i, std::move(leaves[i]), false});
  }
  for (std::size_t i = 0; i < sub_count; ++i) {
    axis.lines.push_back({Line::Kind::Sub, i, sub_labels(i), sub_custom(i)});
  }
  axis.grand = axis.lines.size();
  axis.lines.push_back({Line::Kind::Grand, 0, Path{}, false});
  axis.index_paths();
  return true;
}

// Storage slot of data field `df` at the crossing of a row line and a column line.
Value* slot(PivotResult& res, std::size_t df, const Line& r, const Line& c) {
  const auto at = [df](std::vector<Value>& v) -> Value* { return df < v.size() ? &v[df] : nullptr; };
  using K = Line::Kind;
  switch (r.kind) {
    case K::Leaf:
      switch (c.kind) {
        case K::Leaf:
          return r.idx < res.values.size() && c.idx < res.values[r.idx].size() ? at(res.values[r.idx][c.idx]) : nullptr;
        case K::Sub:
          return c.idx < res.col_subtotals.size() && r.idx < res.col_subtotals[c.idx].values.size()
                     ? at(res.col_subtotals[c.idx].values[r.idx])
                     : nullptr;
        case K::Grand:
          return r.idx < res.row_leaf_totals.size() ? at(res.row_leaf_totals[r.idx]) : nullptr;
      }
      break;
    case K::Sub: {
      if (r.idx >= res.row_subtotals.size()) {
        return nullptr;
      }
      RowSubtotal& sub = res.row_subtotals[r.idx];
      switch (c.kind) {
        case K::Leaf:
          return c.idx < sub.col_values.size() ? at(sub.col_values[c.idx]) : nullptr;
        case K::Sub:
          return c.idx < sub.col_subtotal_values.size() ? at(sub.col_subtotal_values[c.idx]) : nullptr;
        case K::Grand:
          return at(sub.values);
      }
      break;
    }
    case K::Grand:
      switch (c.kind) {
        case K::Leaf:
          return c.idx < res.col_leaf_totals.size() ? at(res.col_leaf_totals[c.idx]) : nullptr;
        case K::Sub:
          return c.idx < res.col_subtotals.size() ? at(res.col_subtotals[c.idx].total) : nullptr;
        case K::Grand:
          return at(res.grand_totals);
      }
      break;
  }
  return nullptr;
}

// Label of the first node at `depth` whose identity is `key`: the base item as
// drawn, whatever caption or number format renders it.
std::optional<std::string> label_with_identity(const std::vector<AxisHierarchyNode>& nodes, std::size_t depth,
                                               const ItemIdentity& key) {
  for (const AxisHierarchyNode& node : nodes) {
    if (depth == 0) {
      if (node.identity.has_value() && same_identity(ItemIdentity{*node.identity, node.identity_is_date}, key)) {
        return node.label;
      }
      continue;
    }
    if (std::optional<std::string> found = label_with_identity(node.children, depth - 1U, key)) {
      return found;
    }
  }
  return std::nullopt;
}

// True when some node at `depth` carries an identity, so an item is drawn there only under its own.
bool level_has_identity(const std::vector<AxisHierarchyNode>& nodes, std::size_t depth) {
  for (const AxisHierarchyNode& node : nodes) {
    if (depth == 0 ? node.identity.has_value() : level_has_identity(node.children, depth - 1U)) {
      return true;
    }
  }
  return false;
}

struct BaseRef {
  bool on_row = true;
  std::size_t depth = 0;
};

// Axis and depth of the data field's base field. Without a base field a running total follows
// its mode's direction, else the other axis when only that one holds a field; the other
// base-field modes follow a lone single-level axis.
std::optional<BaseRef> resolve_base(const PivotTable& table, const PivotDataField& df, std::size_t row_leaves,
                                    std::size_t col_leaves) {
  if (df.show_as_base_field.has_value()) {
    if (const auto d = field_position_in_order(table.row_field_order(), *df.show_as_base_field); d.has_value()) {
      return BaseRef{true, *d};
    }
    if (const auto d = field_position_in_order(table.col_field_order(), *df.show_as_base_field); d.has_value()) {
      return BaseRef{false, *d};
    }
    return std::nullopt;
  }
  if (df.show_as == ShowValuesAs::RunningTotalInCol || df.show_as == ShowValuesAs::RunningTotalInRow) {
    // A saved running total carries its direction only through a base field, so an unset base runs
    // along the axis that has one.
    const bool on_row = df.show_as == ShowValuesAs::RunningTotalInCol;
    const bool fielded = !(on_row ? table.row_field_order() : table.col_field_order()).empty();
    const bool other_fielded = !(on_row ? table.col_field_order() : table.row_field_order()).empty();
    return BaseRef{fielded || !other_fielded ? on_row : !on_row, 0};
  }
  if (table.row_field_order().size() == 1 && row_leaves > 1) {
    return BaseRef{true, 0};
  }
  if (table.col_field_order().size() == 1 && col_leaves > 1) {
    return BaseRef{false, 0};
  }
  return std::nullopt;
}

// Everything one cell's transform reads: the snapshot of the untransformed grid and both axes.
struct Grid {
  const Axis& rows;
  const Axis& cols;
  std::vector<std::vector<Cell>> n;  // n[row line][col line]

  const Cell& at(std::size_t ri, std::size_t ci) const { return n[ri][ci]; }
  Cell grand() const { return n[rows.grand][cols.grand]; }
};

struct BaseSpec {
  ShowValuesAs mode;
  BaseRef base;
  std::optional<std::uint32_t> item;
  std::optional<std::string> item_label;  // resolved label of a specific baseItem
  SiblingIndex siblings;                  // sibling groups of the base axis at the base depth
  // Rank modes: sorted distinct numbers of each sibling group with the other axis fixed, at
  // `group * other_lines + other_line`; filled by `build_rank_values` once the grid is.
  std::vector<std::vector<double>> rank_values;
  // The specific baseItem is bound to a value no node of its level draws.
  bool item_undrawn = false;
};

// Line of the axis that `base_cell` holds fixed.
std::size_t other_line(const BaseSpec& s, std::size_t ri, std::size_t ci) {
  return s.base.on_row ? ci : ri;
}

std::size_t other_line_count(const Grid& g, const BaseSpec& s) {
  return s.base.on_row ? g.cols.lines.size() : g.rows.lines.size();
}

// Cell on the base axis at line `li`, other axis fixed at the current cell.
Cell base_cell(const Grid& g, const BaseSpec& s, std::size_t ri, std::size_t ci, std::size_t li) {
  return s.base.on_row ? g.at(li, ci) : g.at(ri, li);
}

Cell base_cell_by_path(const Grid& g, const BaseSpec& s, std::size_t ri, std::size_t ci, const Path& q) {
  const Axis& ax = s.base.on_row ? g.rows : g.cols;
  const std::optional<std::size_t> li = ax.find(q);
  return li.has_value() ? base_cell(g, s, ri, ci, *li) : Cell{};
}

// Sum of the base-axis cells at the lines in [first, last), left to right; the first error wins, blanks are
// skipped, and a sum with no value is blank.
template <class It>
Cell sum_base_cells(const Grid& g, const BaseSpec& s, std::size_t ri, std::size_t ci, It first, It last) {
  Cell sum;
  for (; first != last; ++first) {
    const Cell x = base_cell(g, s, ri, ci, *first);
    if (x.error()) {
      return x;
    }
    if (!x.blank()) {
      sum = sum.blank() ? x : make_num(sum.n + x.n);
    }
  }
  return sum;
}

// Every cell of one sibling group, with the other axis fixed, ranks against the same values.
void build_rank_values(const Grid& g, BaseSpec& s) {
  const std::size_t others = other_line_count(g, s);
  s.rank_values.assign(s.siblings.groups.size() * others, {});
  for (std::size_t group = 0; group < s.siblings.groups.size(); ++group) {
    for (std::size_t other = 0; other < others; ++other) {
      std::vector<double>& distinct = s.rank_values[group * others + other];
      for (const std::size_t li : s.siblings.groups[group]) {
        const Cell x = s.base.on_row ? g.at(li, other) : g.at(other, li);
        if (x.num() && !std::isnan(x.n)) {
          distinct.push_back(x.n);
        }
      }
      sort_by_index(distinct, [](double a, double b) { return a < b; });
      distinct.erase(std::unique(distinct.begin(), distinct.end()), distinct.end());
    }
  }
}

// Running total, or percent of running total, of the current cell over its siblings up to `pos`.
Cell running_total_cell(const Grid& g, const BaseSpec& s, std::size_t ri, std::size_t ci,
                        const std::vector<std::size_t>& sib, std::size_t pos) {
  Cell run = sum_base_cells(g, s, ri, ci, sib.begin(), sib.begin() + static_cast<std::ptrdiff_t>(pos) + 1);
  if (run.blank()) {
    run = make_num(0.0);
  }
  if (s.mode != ShowValuesAs::PercentOfRunningTotal || run.error()) {
    return run;
  }
  // At the base level the total across the base field is the cell with that level collapsed;
  // deeper rows divide by the sum over all their siblings. A total with no value is blank.
  const Axis& ax = s.base.on_row ? g.rows : g.cols;
  const Path& p = ax.lines[s.base.on_row ? ri : ci].path;
  const std::size_t d = s.base.depth;
  Cell total;
  if (p.size() == d + 1) {
    total = base_cell_by_path(g, s, ri, ci, Path(p.begin(), p.begin() + static_cast<std::ptrdiff_t>(d)));
  } else {
    total = sum_base_cells(g, s, ri, ci, sib.begin(), sib.end());
  }
  if (total.blank()) {
    return Cell{};
  }
  if (total.error() || total.n == 0.0) {
    return make_err(ErrorCode::Div0);
  }
  return make_num(run.n / total.n);
}

// Rank of `c` among its siblings in sibling group `group`; ties share a rank.
Cell rank_cell(const Grid& g, const BaseSpec& s, std::size_t ri, std::size_t ci, const Cell& c, std::size_t group) {
  if (!c.num()) {
    return Cell{};
  }
  const std::vector<double>& distinct = s.rank_values[group * other_line_count(g, s) + other_line(s, ri, ci)];
  std::size_t rank = 1;
  if (!std::isnan(c.n)) {
    rank += s.mode == ShowValuesAs::RankAscending
                ? static_cast<std::size_t>(std::lower_bound(distinct.begin(), distinct.end(), c.n) - distinct.begin())
                : static_cast<std::size_t>(distinct.end() - std::upper_bound(distinct.begin(), distinct.end(), c.n));
  }
  return make_num(static_cast<double>(rank));
}

// Difference / percent difference / percent of a base item.
Cell base_item_cell(const Grid& g, const BaseSpec& s, std::size_t ri, std::size_t ci, const Cell& c,
                    const std::vector<std::size_t>& sib, std::size_t pos) {
  const Axis& ax = s.base.on_row ? g.rows : g.cols;
  const std::size_t cur = s.base.on_row ? ri : ci;
  std::optional<std::size_t> bq;
  if (s.item == kShowAsBasePrev) {
    bq = pos > 0 ? sib[pos - 1] : cur;
  } else if (s.item == kShowAsBaseNext) {
    bq = pos + 1 < sib.size() ? sib[pos + 1] : cur;
  } else if (s.item_undrawn) {
    return make_err(ErrorCode::NA);
  } else if (s.item_label.has_value()) {
    for (const std::size_t li : sib) {
      if (ax.lines[li].path[s.base.depth] == *s.item_label) {
        bq = li;
        break;
      }
    }
    // A named base item this group does not draw, hidden ones included, has no value to compare with.
    if (!bq.has_value()) {
      return make_err(ErrorCode::NA);
    }
  }
  const Cell b = bq.has_value() ? base_cell(g, s, ri, ci, *bq) : Cell{};
  const bool self = bq.has_value() && *bq == cur;
  if (s.mode == ShowValuesAs::DifferenceFrom) {
    if (self) {
      return Cell{};
    }
    if (c.error()) {
      return c;
    }
    if (b.error()) {
      return b;
    }
    return make_num(zero_if_blank(c).n - zero_if_blank(b).n);
  }
  if (self && s.mode == ShowValuesAs::PercentDifferenceFrom) {
    return Cell{};
  }
  if (c.error()) {
    return c;
  }
  if (b.blank()) {
    return Cell{};
  }
  if (c.blank()) {
    return make_err(ErrorCode::Null);
  }
  if (b.error()) {
    return Cell{};
  }
  if (b.n == 0.0) {
    return make_err(ErrorCode::Div0);
  }
  return make_num(s.mode == ShowValuesAs::PercentDifferenceFrom ? (c.n - b.n) / b.n : c.n / b.n);
}

Cell base_mode_cell(const Grid& g, const BaseSpec& s, std::size_t ri, std::size_t ci) {
  const Axis& ax = s.base.on_row ? g.rows : g.cols;
  const std::size_t cur = s.base.on_row ? ri : ci;
  const Line& line = ax.lines[cur];
  const Path& p = line.path;
  const std::size_t d = s.base.depth;
  const Cell c = g.at(ri, ci);
  const ShowValuesAs mode = s.mode;
  if (line.kind == Line::Kind::Grand || p.size() <= d) {
    if (mode == ShowValuesAs::PercentOfRunningTotal && c.error()) {
      return c;
    }
    return Cell{};
  }
  if (mode == ShowValuesAs::PercentOfParent) {
    const Path parent(p.begin(), p.begin() + static_cast<std::ptrdiff_t>(d) + 1);
    const Cell pv = base_cell_by_path(g, s, ri, ci, parent);
    return share_of_parent(c, pv);
  }
  const std::size_t group = s.siblings.group_of[cur];
  if (group == SiblingIndex::kNone) {
    return Cell{};
  }
  const std::vector<std::size_t>& sib = s.siblings.groups[group];
  const std::size_t pos = s.siblings.pos_of[cur];
  switch (mode) {
    case ShowValuesAs::RunningTotalInRow:
    case ShowValuesAs::RunningTotalInCol:
    case ShowValuesAs::PercentOfRunningTotal:
      return running_total_cell(g, s, ri, ci, sib, pos);
    case ShowValuesAs::RankAscending:
    case ShowValuesAs::RankDescending:
      return rank_cell(g, s, ri, ci, c, group);
    default:
      return base_item_cell(g, s, ri, ci, c, sib, pos);
  }
}

Cell parent_axis_cell(const Grid& g, ShowValuesAs mode, std::size_t ri, std::size_t ci) {
  const bool on_row = mode == ShowValuesAs::PercentOfParentRow;
  const Axis& ax = on_row ? g.rows : g.cols;
  const std::size_t cur = on_row ? ri : ci;
  const Path& p = ax.lines[cur].path;
  // A grand total is its own parent; so is an item of an axis with no fields.
  std::optional<std::size_t> parent = cur;
  if (!p.empty()) {
    parent = ax.find(Path(p.begin(), p.end() - 1));
  }
  if (!parent.has_value()) {
    return Cell{};
  }
  const Cell c = g.at(ri, ci);
  const Cell pv = on_row ? g.at(*parent, ci) : g.at(ri, *parent);
  return share_of_parent(c, pv);
}

Cell transform_cell(const Grid& g, const BaseSpec* base, ShowValuesAs mode, std::size_t ri, std::size_t ci) {
  const Cell c = g.at(ri, ci);
  switch (mode) {
    case ShowValuesAs::PercentOfTotal:
      return divide(zero_if_blank(c), g.grand());
    case ShowValuesAs::PercentOfRow:
      return divide(zero_if_blank(c), g.at(ri, g.cols.grand));
    case ShowValuesAs::PercentOfCol:
      return divide(zero_if_blank(c), g.at(g.rows.grand, ci));
    case ShowValuesAs::Index: {
      const Cell x = zero_if_blank(c);
      const Cell gt = g.grand();
      const Cell rt = g.at(ri, g.cols.grand);
      const Cell ct = g.at(g.rows.grand, ci);
      for (const Cell* e : {&x, &gt, &rt, &ct}) {
        if (e->error()) {
          return *e;
        }
      }
      if (rt.blank() || ct.blank() || rt.n == 0.0 || ct.n == 0.0) {
        return make_err(ErrorCode::Div0);
      }
      return make_num(((x.n * gt.n) / rt.n) / ct.n);
    }
    case ShowValuesAs::PercentOfParentRow:
    case ShowValuesAs::PercentOfParentCol:
      return parent_axis_cell(g, mode, ri, ci);
    case ShowValuesAs::Normal:
      return c;
    default:
      return base != nullptr ? base_mode_cell(g, *base, ri, ci) : c;
  }
}

// Keeps the legacy mirrors in step: the flat `subtotals` view tracks `row_subtotals[i].values`
// and `grand_total` tracks `grand_totals[0]`.
void sync_legacy_mirrors(PivotResult& result) {
  for (std::size_t i = 0; i < result.row_subtotals.size() && i < result.subtotals.size(); ++i) {
    const std::size_t n = std::min(result.subtotals[i].size(), result.row_subtotals[i].values.size());
    for (std::size_t df_idx = 0; df_idx < n; ++df_idx) {
      result.subtotals[i][df_idx] = result.row_subtotals[i].values[df_idx];
    }
  }
  sync_grand_total(result);
}

void apply_transforms(const PivotTable& table, const PivotCache& cache, PivotResult& result) {
  const std::size_t data_field_count = table.data_fields().size();
  if (result.values.empty() || data_field_count == 0) {
    return;
  }
  bool any = false;
  for (const PivotDataField& df : table.data_fields()) {
    any = any || df.show_as != ShowValuesAs::Normal;
  }
  if (!any) {
    return;
  }

  Axis rows;
  Axis cols;
  const bool built = build_axis(
                         result.rows, result.values.size(), result.row_subtotals.size(),
                         [&](std::size_t i) { return result.row_subtotals[i].labels; },
                         [&](std::size_t i) { return result.row_subtotals[i].aggregation.has_value(); }, rows) &&
                     build_axis(
                         result.cols, result.values[0].size(), result.col_subtotals.size(),
                         [&](std::size_t i) { return result.col_subtotals[i].labels; },
                         [&](std::size_t i) { return result.col_subtotals[i].aggregation.has_value(); }, cols);
  if (!built) {
    return;
  }
  const std::size_t row_leaves = result.values.size();
  const std::size_t col_leaves = result.values[0].size();

  for (std::size_t df_idx = 0; df_idx < data_field_count; ++df_idx) {
    const PivotDataField& df = table.data_fields()[df_idx];
    const ShowValuesAs mode = df.show_as;
    if (mode == ShowValuesAs::Normal) {
      continue;
    }
    std::optional<BaseSpec> base;
    if (is_base_mode(mode)) {
      const std::optional<BaseRef> ref = resolve_base(table, df, row_leaves, col_leaves);
      if (!ref.has_value()) {
        continue;
      }
      BaseSpec spec{
          mode, *ref, df.show_as_base_item, std::nullopt, build_sibling_index(ref->on_row ? rows : cols, ref->depth),
          {}};
      if (!spec.item.has_value()) {
        spec.item = kShowAsBasePrev;
      }
      if (*spec.item != kShowAsBasePrev && *spec.item != kShowAsBaseNext && df.show_as_base_field.has_value() &&
          *df.show_as_base_field < table.fields().size()) {
        const auto& items = table.fields()[*df.show_as_base_field].items;
        if (*spec.item < items.size()) {
          // The node holding the item's record value names it as drawn. An item
          // no node holds by value (built by name, or on a level whose keys are
          // synthetic) is matched by its label.
          const PivotItem& item = items[*spec.item];
          const std::vector<AxisHierarchyNode>& nodes = ref->on_row ? result.rows : result.cols;
          if (const std::optional<ItemIdentity> key = pivot_item_identity(cache, *df.show_as_base_field, item)) {
            spec.item_label = label_with_identity(nodes, ref->depth, *key);
            spec.item_undrawn = !spec.item_label.has_value() && level_has_identity(nodes, ref->depth);
          }
          if (!spec.item_label.has_value() && !spec.item_undrawn) {
            spec.item_label =
                item_has_caption(item) ? item.caption : pivot_item_label(cache, *df.show_as_base_field, item);
          }
        }
      }
      base = std::move(spec);
    }

    Grid grid{rows, cols, {}};
    grid.n.assign(rows.lines.size(), std::vector<Cell>(cols.lines.size()));
    for (std::size_t ri = 0; ri < rows.lines.size(); ++ri) {
      for (std::size_t ci = 0; ci < cols.lines.size(); ++ci) {
        if (const Value* v = slot(result, df_idx, rows.lines[ri], cols.lines[ci]); v != nullptr) {
          grid.n[ri][ci] = from_value(*v);
        }
      }
    }
    if (base.has_value() && (mode == ShowValuesAs::RankAscending || mode == ShowValuesAs::RankDescending)) {
      build_rank_values(grid, *base);
    }
    for (std::size_t ri = 0; ri < rows.lines.size(); ++ri) {
      for (std::size_t ci = 0; ci < cols.lines.size(); ++ci) {
        Value* v = slot(result, df_idx, rows.lines[ri], cols.lines[ci]);
        if (v == nullptr) {
          continue;
        }
        *v = to_value(transform_cell(grid, base.has_value() ? &*base : nullptr, mode, ri, ci));
      }
    }
  }
}

}  // namespace

bool is_base_mode(ShowValuesAs mode) {
  switch (mode) {
    case ShowValuesAs::RunningTotalInRow:
    case ShowValuesAs::RunningTotalInCol:
    case ShowValuesAs::DifferenceFrom:
    case ShowValuesAs::PercentDifferenceFrom:
    case ShowValuesAs::PercentOf:
    case ShowValuesAs::PercentOfRunningTotal:
    case ShowValuesAs::PercentOfParent:
    case ShowValuesAs::RankAscending:
    case ShowValuesAs::RankDescending:
      return true;
    default:
      return false;
  }
}

bool reads_base_item(ShowValuesAs mode) {
  return mode == ShowValuesAs::DifferenceFrom || mode == ShowValuesAs::PercentDifferenceFrom ||
         mode == ShowValuesAs::PercentOf;
}

std::optional<ShowAsBase> show_as_base(const PivotTable& table, const PivotDataField& df,
                                       std::optional<PivotLeafCounts> leaves) {
  if (!is_base_mode(df.show_as)) {
    return ShowAsBase{df.show_as_base_field.value_or(0U), df.show_as_base_item.value_or(0U)};
  }
  // Only the base-item modes read the item; Excel saves `0` on the others.
  const std::uint32_t item = df.show_as_base_item.value_or(reads_base_item(df.show_as) ? kShowAsBasePrev : 0U);
  if (df.show_as_base_field.has_value()) {
    return ShowAsBase{*df.show_as_base_field, item};
  }
  const PivotLeafCounts counts = leaves.value_or(PivotLeafCounts{});
  const std::optional<BaseRef> ref = resolve_base(table, df, counts.rows, counts.cols);
  if (!ref.has_value()) {
    return std::nullopt;
  }
  const std::vector<std::uint32_t>& order = ref->on_row ? table.row_field_order() : table.col_field_order();
  if (ref->depth >= order.size()) {
    return std::nullopt;
  }
  return ShowAsBase{order[ref->depth], item};
}

void apply_show_values_as_transforms(const PivotTable& table, const PivotCache& cache, PivotResult& result) {
  apply_transforms(table, cache, result);
  sync_legacy_mirrors(result);
}

}  // namespace formulon::pivot
