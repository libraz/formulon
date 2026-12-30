//
// Row and column edits of a sheet's sqref range lists: the shift, cut and
// join rules for conditional formats, data validations and the other
// range-list records, and the order a band edit leaves their pieces in.

#include <algorithm>
#include <cassert>
#include <cstddef>
#include <cstdint>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "cf/cf_rule_traits.h"
#include "cf/cf_types.h"
#include "sheet.h"
#include "sheet_metadata.h"
#include "sheet_structural_edit_internal.h"
#include "utils/index_sort.h"

namespace formulon {

using detail::ShiftAxisRange;
using detail::ShiftKeepingWholeAxis;
using detail::ShiftRangeList;

namespace {

// Joins the two ranges a delete at `index` brings edge to edge across the removed band when they share the other
// axis's span, as Excel does: deleting column B turns `A1:A6 C1:C6` into `A1:B6`.
void JoinDeleteSeams(std::vector<MergeRange>& ranges, std::uint32_t index, bool row_axis) {
  if (index == 0U) {
    return;
  }
  const auto seam = [index, row_axis](const MergeRange& before, const MergeRange& after) {
    return row_axis ? before.last_row + 1U == index && after.first_row == index &&
                          before.first_col == after.first_col && before.last_col == after.last_col
                    : before.last_col + 1U == index && after.first_col == index &&
                          before.first_row == after.first_row && before.last_row == after.last_row;
  };
  for (std::size_t i = 0; i < ranges.size(); ++i) {
    for (std::size_t j = 0; j < ranges.size(); ++j) {
      if (i == j || !seam(ranges[i], ranges[j])) {
        continue;
      }
      (row_axis ? ranges[i].last_row : ranges[i].last_col) = row_axis ? ranges[j].last_row : ranges[j].last_col;
      ranges.erase(ranges.begin() + static_cast<std::ptrdiff_t>(j));
      i = static_cast<std::size_t>(-1);
      break;
    }
  }
}

}  // namespace

void shift_sqref_ranges(std::vector<MergeRange>& ranges, std::uint32_t index, std::uint32_t count, bool is_delete,
                        bool row_axis) {
  ShiftRangeList(ranges, index, count, is_delete, row_axis);
  if (is_delete) {
    JoinDeleteSeams(ranges, index, row_axis);
  }
}

namespace {

// Whether a conditional format or validation range keeps covering the sheet's last row or column through `edit`: a
// delete closes the lines up under a range over that line and leaves the range there.
bool KeepsLastLine(const MergeRange& range, const StructuralEdit& edit) noexcept {
  return edit.is_delete &&
         (edit.row_axis ? range.last_row == Sheet::kMaxRows - 1U : range.last_col == Sheet::kMaxCols - 1U);
}

// `range` run on to the sheet's last line along the edit's axis.
void RunToLastLine(MergeRange& range, bool row_axis) noexcept {
  (row_axis ? range.last_row : range.last_col) = (row_axis ? Sheet::kMaxRows : Sheet::kMaxCols) - 1U;
}

}  // namespace

namespace detail {

void CloseUpRanges(std::vector<MergeRange>& ranges, const StructuralEdit& edit) {
  std::vector<MergeRange> out;
  for (MergeRange range : ranges) {
    const bool keeps_last_line = KeepsLastLine(range, edit);
    bool drop = false;
    ShiftAxisRange(range, edit.index, edit.count, /*is_delete=*/true, edit.row_axis, &drop);
    if (drop) {
      continue;
    }
    if (keeps_last_line) {
      RunToLastLine(range, edit.row_axis);
    }
    out.push_back(range);
  }
  ranges = std::move(out);
}

}  // namespace detail

namespace {

// The smallest rectangle covering both `a` and `b`.
MergeRange BoundingBox(const MergeRange& a, const MergeRange& b) {
  return MergeRange{std::min(a.first_row, b.first_row), std::min(a.first_col, b.first_col),
                    std::max(a.last_row, b.last_row), std::max(a.last_col, b.last_col)};
}

// Whether `ranges` (two or more) tile exactly one rectangle.
bool TilesOneRectangle(const std::vector<MergeRange>& ranges) {
  if (ranges.size() < 2U) {
    return false;
  }
  MergeRange bounds = ranges.front();
  std::uint64_t area = 0;
  for (std::size_t i = 0; i < ranges.size(); ++i) {
    const MergeRange& r = ranges[i];
    bounds = BoundingBox(bounds, r);
    area += (static_cast<std::uint64_t>(r.last_row) - r.first_row + 1U) * (r.last_col - r.first_col + 1U);
    for (std::size_t j = 0; j < i; ++j) {
      const MergeRange& o = ranges[j];
      if (r.first_row <= o.last_row && o.first_row <= r.last_row && r.first_col <= o.last_col &&
          o.first_col <= r.last_col) {
        return false;
      }
    }
  }
  return area == (static_cast<std::uint64_t>(bounds.last_row) - bounds.first_row + 1U) *
                     (bounds.last_col - bounds.first_col + 1U);
}

// True for a rule whose conditional format takes the rank order: an icon set
// with custom icons whatever its id, and any other rank rule without an id.
// An id-bearing rank rule and an icon set with a formula threshold keep their
// pieces in place.
bool TakesRankOrder(const cf::CFRule& rule) noexcept {
  switch (rule.type) {
    case cf::RuleType::IconSet:
      if (rule.icon_set.has_value()) {
        if (cf::cfvo_holds_formula(rule.icon_set->floor) ||
            std::any_of(rule.icon_set->thresholds.begin(), rule.icon_set->thresholds.end(), cf::cfvo_holds_formula)) {
          return false;
        }
        if (!rule.icon_set->custom_icons.empty()) {
          return true;
        }
      }
      return rule.id.empty();
    case cf::RuleType::Top10:
    case cf::RuleType::AboveAverage:
    case cf::RuleType::DuplicateValues:
    case cf::RuleType::UniqueValues:
      return rule.id.empty();
    default:
      return false;
  }
}

// The order a band edit leaves a conditional format's sqref pieces in: the
// value, text, blank, error and date rules share one, the rank rules another;
// any other rule keeps each range's pieces in place. An icon set whose
// threshold names a sheet other than `own_sheet` is stored in the x14
// records, which order it with the value rules.
SqrefOrder CfSqrefOrder(const std::vector<cf::CFRule>& rules, std::string_view own_sheet,
                        const std::vector<std::string>* sheet_list) noexcept {
  if (!rules.empty() && std::all_of(rules.begin(), rules.end(), TakesRankOrder)) {
    return SqrefOrder::kRankRule;
  }
  bool value_rules = !rules.empty();
  for (const cf::CFRule& rule : rules) {
    switch (rule.type) {
      case cf::RuleType::Expression:
      case cf::RuleType::CellIs:
      case cf::RuleType::ContainsText:
      case cf::RuleType::NotContainsText:
      case cf::RuleType::BeginsWith:
      case cf::RuleType::EndsWith:
      case cf::RuleType::ContainsBlanks:
      case cf::RuleType::NotContainsBlanks:
      case cf::RuleType::ContainsErrors:
      case cf::RuleType::NotContainsErrors:
      case cf::RuleType::TimePeriod:
        break;
      case cf::RuleType::IconSet:
        value_rules = value_rules && cf::rule_is_x14_only(rule, own_sheet, sheet_list);
        break;
      default:
        value_rules = false;
        break;
    }
  }
  return value_rules ? SqrefOrder::kValueRule : SqrefOrder::kInPlace;
}

// Appends `range` as an edit moves a cut sqref: the part before the edit stays
// put, the rest moves as a range of its own.
void CutOneRange(const MergeRange& range, std::uint32_t index, std::uint32_t count, bool is_delete, bool row_axis,
                 std::vector<MergeRange>& out) {
  MergeRange rest = range;
  if ((row_axis ? range.first_row : range.first_col) < index && index <= (row_axis ? range.last_row : range.last_col)) {
    MergeRange head = range;
    (row_axis ? head.last_row : head.last_col) = index - 1U;
    out.push_back(head);
    (row_axis ? rest.first_row : rest.first_col) = index;
  }
  bool drop = false;
  ShiftAxisRange(rest, index, count, is_delete, row_axis, &drop);
  if (!drop) {
    out.push_back(rest);
  }
}

// How an sqref follows a `StructuralEdit`; the modes differ only under a band.
enum class SqrefMode : std::uint8_t {
  kShift,      // A range reaching the moving region splits into its unmoved and moved parts.
  kCf,         // `kShift`, then a delete joins what it brings into one tiled rectangle.
  kReference,  // Only a range inside the band moves.
  kCut,        // Only a range inside the band is cut.
};

// Appends `rect` minus `hole` (which lies inside it) row by row: the rows
// above, the parts left and right of it in its rows, the rows below.
void AppendDifference(const MergeRange& rect, const MergeRange& hole, std::vector<MergeRange>& out) {
  if (rect.first_row < hole.first_row) {
    out.push_back(MergeRange{rect.first_row, rect.first_col, hole.first_row - 1U, rect.last_col});
  }
  if (rect.first_col < hole.first_col) {
    out.push_back(MergeRange{hole.first_row, rect.first_col, hole.last_row, hole.first_col - 1U});
  }
  if (hole.last_col < rect.last_col) {
    out.push_back(MergeRange{hole.first_row, hole.last_col + 1U, hole.last_row, rect.last_col});
  }
  if (hole.last_row < rect.last_row) {
    out.push_back(MergeRange{hole.last_row + 1U, rect.first_col, rect.last_row, rect.last_col});
  }
}

// Whether `ranges` cover every cell of line `line` (a row when `row_axis`,
// else a column) from cross index `first` through `last`.
bool CoversLine(const std::vector<MergeRange>& ranges, bool row_axis, std::uint32_t line, std::uint32_t first,
                std::uint32_t last) noexcept {
  std::uint32_t at = first;
  for (bool advanced = true; advanced && at <= last;) {
    advanced = false;
    for (const MergeRange& r : ranges) {
      const bool on_line =
          row_axis ? r.first_row <= line && line <= r.last_row : r.first_col <= line && line <= r.last_col;
      const std::uint32_t lo = row_axis ? r.first_col : r.first_row;
      const std::uint32_t hi = row_axis ? r.last_col : r.last_row;
      if (on_line && lo <= at && at <= hi) {
        if (hi >= last) {
          return true;
        }
        at = hi + 1U;
        advanced = true;
      }
    }
  }
  return at > last;
}

// Appends `rect` minus `hole` (which lies inside it), cut around `around`: the
// rows above `around`, the parts left and right of it in its rows, the rows
// below. Each part is split into column runs row by row, and consecutive rows
// with the same runs make one piece.
void AppendDifferenceAround(const MergeRange& rect, const MergeRange& hole, const MergeRange& around,
                            std::vector<MergeRange>& out) {
  struct Run {
    std::uint32_t first;
    std::uint32_t last;
  };
  std::vector<std::uint32_t> cuts = {rect.first_row,     rect.last_row + 1U, hole.first_row,
                                     hole.last_row + 1U, around.first_row,   around.last_row + 1U};
  for (std::uint32_t& row : cuts) {
    row = std::clamp(row, rect.first_row, rect.last_row + 1U);
  }
  sort_ascending(cuts);
  cuts.erase(std::unique(cuts.begin(), cuts.end()), cuts.end());
  // The runs of row segment [first, last] between columns `lo` and `hi`.
  const auto runs = [&](std::uint32_t first, std::uint32_t last, std::uint32_t lo, std::uint32_t hi) {
    std::vector<Run> found;
    const bool holed = hole.first_row <= first && last <= hole.last_row;
    const auto add = [&](std::uint32_t a, std::uint32_t b) {
      a = std::max(a, lo);
      b = std::min(b, hi);
      if (a <= b) {
        found.push_back(Run{a, b});
      }
    };
    if (!holed) {
      add(rect.first_col, rect.last_col);
      return found;
    }
    if (rect.first_col < hole.first_col) {
      add(rect.first_col, hole.first_col - 1U);
    }
    if (hole.last_col < rect.last_col) {
      add(hole.last_col + 1U, rect.last_col);
    }
    return found;
  };
  const auto emit = [&](std::uint32_t row_first, std::uint32_t row_last, std::uint32_t lo, std::uint32_t hi) {
    std::vector<Run> open;
    std::uint32_t open_first = 0;
    std::uint32_t open_last = 0;
    const auto flush = [&]() {
      for (const Run& run : open) {
        out.push_back(MergeRange{open_first, run.first, open_last, run.last});
      }
      open.clear();
    };
    for (std::size_t i = 0; i + 1U < cuts.size(); ++i) {
      const std::uint32_t first = cuts[i];
      const std::uint32_t last = cuts[i + 1U] - 1U;
      if (first < row_first || last > row_last) {
        continue;
      }
      std::vector<Run> here = runs(first, last, lo, hi);
      const bool same = !open.empty() && here.size() == open.size() && open_last + 1U == first &&
                        std::equal(here.begin(), here.end(), open.begin(),
                                   [](const Run& a, const Run& b) { return a.first == b.first && a.last == b.last; });
      if (same) {
        open_last = last;
        continue;
      }
      flush();
      open = std::move(here);
      open_first = first;
      open_last = last;
    }
    flush();
  };
  if (rect.first_row < around.first_row) {
    emit(rect.first_row, around.first_row - 1U, rect.first_col, rect.last_col);
  }
  if (rect.first_col < around.first_col) {
    emit(around.first_row, around.last_row, rect.first_col, around.first_col - 1U);
  }
  emit(around.first_row, around.last_row, around.last_col + 1U, rect.last_col);
  if (around.last_row < rect.last_row) {
    emit(around.last_row + 1U, rect.last_row, rect.first_col, rect.last_col);
  }
}

// Whether `a` and `b` together are exactly one rectangle, edge to edge.
bool JoinsAsRectangle(const MergeRange& a, const MergeRange& b) noexcept {
  const bool same_cols = a.first_col == b.first_col && a.last_col == b.last_col;
  const bool same_rows = a.first_row == b.first_row && a.last_row == b.last_row;
  return (same_cols && (a.last_row + 1U == b.first_row || b.last_row + 1U == a.first_row)) ||
         (same_rows && (a.last_col + 1U == b.first_col || b.last_col + 1U == a.first_col));
}

// What a piece is to the edit that produced it.
enum class Piece : std::uint8_t {
  kWhole,      // A range the edit leaves where it is.
  kRemainder,  // The unmoved part of a split range.
  kMoved,      // The moved part of a split range, or a piece a join produced.
  kShifted,    // A range that only moved.
};

bool IsMoved(Piece kind) noexcept {
  return kind == Piece::kMoved || kind == Piece::kShifted;
}

// How a band edit arranges the pieces of the ranges it splits or cuts.
enum class Arrangement : std::uint8_t {
  kInPlace,  // Each range's pieces where the range was; a join takes the earlier piece's place.
  kFront,    // As `kInPlace`, but a join takes the moved piece's place, and the first range that only
             // moved, unjoined, then goes to the front.
  kToEnd,    // After the other ranges, in order; a join takes the moved piece's place.
};

// Joins, pairwise until none is left, a moved piece with another moved piece
// or a remainder when their union is a rectangle; the joined piece is a moved
// piece; a range the edit leaves alone joins nothing. Under `kInPlace` the
// joined piece takes the earlier one's place, else the moved piece's (the
// earlier one's when both moved).
void JoinSplitPieces(std::vector<MergeRange>& ranges, std::vector<Piece>& kinds, Arrangement arrangement) {
  bool joined = true;
  while (joined) {
    joined = false;
    for (std::size_t i = 0; !joined && i < ranges.size(); ++i) {
      for (std::size_t j = i + 1U; !joined && kinds[i] != Piece::kWhole && j < ranges.size(); ++j) {
        const bool moved = IsMoved(kinds[i]) || IsMoved(kinds[j]);
        if (!moved || kinds[j] == Piece::kWhole || !JoinsAsRectangle(ranges[i], ranges[j])) {
          continue;
        }
        const bool later = arrangement != Arrangement::kInPlace && !IsMoved(kinds[i]);
        const std::size_t kept = later ? j : i;
        const std::size_t gone = later ? i : j;
        ranges[kept] = BoundingBox(ranges[i], ranges[j]);
        kinds[kept] = Piece::kMoved;
        ranges.erase(ranges.begin() + static_cast<std::ptrdiff_t>(gone));
        kinds.erase(kinds.begin() + static_cast<std::ptrdiff_t>(gone));
        joined = true;
      }
    }
  }
}

// Joins, pairwise until none is left, two remainders whose union is a
// rectangle; the joined piece takes the earlier one's place.
void FuseRemainders(std::vector<MergeRange>& ranges, std::vector<Piece>& kinds) {
  bool fused = true;
  while (fused) {
    fused = false;
    for (std::size_t i = 0; !fused && i < ranges.size(); ++i) {
      for (std::size_t j = i + 1U; !fused && kinds[i] == Piece::kRemainder && j < ranges.size(); ++j) {
        if (kinds[j] != Piece::kRemainder || !JoinsAsRectangle(ranges[i], ranges[j])) {
          continue;
        }
        ranges[i] = BoundingBox(ranges[i], ranges[j]);
        ranges.erase(ranges.begin() + static_cast<std::ptrdiff_t>(j));
        kinds.erase(kinds.begin() + static_cast<std::ptrdiff_t>(j));
        fused = true;
      }
    }
  }
}

// The inserted cells of an insert `edit` across `band` that join `ranges` beside the pieces already made (`made`),
// one list per range: a cell joins when the cell on the line before the insert, in its column (row), was in the range.
std::vector<std::vector<MergeRange>> InheritedCells(const std::vector<MergeRange>& ranges, const StructuralEdit& edit,
                                                    const Band& band,
                                                    const std::vector<const std::vector<MergeRange>*>& made) {
  const std::uint32_t line = edit.index - 1U;
  std::vector<MergeRange> taken;
  for (const std::vector<MergeRange>* list : made) {
    taken.insert(taken.end(), list->begin(), list->end());
  }
  std::vector<std::vector<MergeRange>> inherited(ranges.size());
  for (std::size_t i = 0; i < ranges.size(); ++i) {
    const MergeRange& r = ranges[i];
    const bool on_line =
        edit.row_axis ? r.first_row <= line && line <= r.last_row : r.first_col <= line && line <= r.last_col;
    const std::uint32_t lo = std::max(edit.row_axis ? r.first_col : r.first_row, band.first);
    const std::uint32_t hi = std::min(edit.row_axis ? r.last_col : r.last_row, band.last);
    if (!on_line || lo > hi) {
      continue;
    }
    // An insert may reach past the grid; the inherited cells stop at its last line.
    const std::uint32_t axis_last = (edit.row_axis ? Sheet::kMaxRows : Sheet::kMaxCols) - 1U;
    const auto last_line = static_cast<std::uint32_t>(std::min<std::uint64_t>(edit.end() - 1U, axis_last));
    std::vector<MergeRange> cells{edit.row_axis ? MergeRange{edit.index, lo, last_line, hi}
                                                : MergeRange{lo, edit.index, hi, last_line}};
    for (const MergeRange& hole : taken) {
      std::vector<MergeRange> rest;
      for (const MergeRange& cell : cells) {
        const MergeRange cut{std::max(cell.first_row, hole.first_row), std::max(cell.first_col, hole.first_col),
                             std::min(cell.last_row, hole.last_row), std::min(cell.last_col, hole.last_col)};
        if (cut.first_row > cut.last_row || cut.first_col > cut.last_col) {
          rest.push_back(cell);
        } else {
          AppendDifference(cell, cut, rest);
        }
      }
      cells = std::move(rest);
    }
    taken.insert(taken.end(), cells.begin(), cells.end());
    inherited[i] = std::move(cells);
  }
  return inherited;
}

// Whether a band delete takes cells of `range` only from its last line along the axis, and not that whole line.
// A range one line deep has no far line apart from its first.
bool DeleteTouchesFarLineOnly(const MergeRange& range, const StructuralEdit& edit) noexcept {
  const std::uint32_t axial_first = edit.row_axis ? range.first_row : range.first_col;
  const std::uint32_t axial_last = edit.row_axis ? range.last_row : range.last_col;
  if (axial_first == axial_last || edit.index > axial_last || edit.end() <= axial_last ||
      std::max(axial_first, edit.index) != axial_last) {
    return false;
  }
  const std::uint32_t cross_first = edit.row_axis ? range.first_col : range.first_row;
  const std::uint32_t cross_last = edit.row_axis ? range.last_col : range.last_row;
  return edit.band->first > cross_first || edit.band->last < cross_last;
}

// With `grow`, the ranges of a conditional format or validation: inserted cells they border join them, and a delete
// leaves one over the sheet's last line covering it.
void EditSqrefRanges(std::vector<MergeRange>& ranges, const StructuralEdit& edit, SqrefMode mode, SqrefOrder order,
                     bool grow, bool far_edge_whole = false) {
  if (!edit.band.has_value()) {
    if (mode == SqrefMode::kCut) {
      cut_sqref_ranges(ranges, edit.index, edit.count, edit.is_delete, edit.row_axis);
    } else if (grow && !edit.is_delete && edit.index > 0U) {
      // An insert moves each range whole; the inserted cells a range inherits follow it.
      std::vector<MergeRange> out;
      std::vector<std::size_t> ends;
      std::vector<bool> kept;
      for (MergeRange range : ranges) {
        bool drop = false;
        ShiftAxisRange(range, edit.index, edit.count, false, edit.row_axis, &drop);
        if (!drop) {
          out.push_back(range);
        }
        ends.push_back(out.size());
        kept.push_back(!drop);
      }
      const Band whole{0U, (edit.row_axis ? Sheet::kMaxCols : Sheet::kMaxRows) - 1U};
      const std::vector<std::vector<MergeRange>> inherited = InheritedCells(ranges, edit, whole, {&out});
      for (std::size_t i = ranges.size(); i-- > 0U;) {
        // An inherited line that extends its source range into a rectangle joins it, as Excel saves it.
        std::vector<MergeRange> rest;
        for (const MergeRange& cell : inherited[i]) {
          MergeRange& source = out[ends[i] - 1U];
          if (kept[i] && JoinsAsRectangle(source, cell)) {
            source = BoundingBox(source, cell);
          } else {
            rest.push_back(cell);
          }
        }
        out.insert(out.begin() + static_cast<std::ptrdiff_t>(ends[i]), rest.begin(), rest.end());
      }
      ranges = std::move(out);
    } else if (grow && edit.is_delete) {
      detail::CloseUpRanges(ranges, edit);
      JoinDeleteSeams(ranges, edit.index, edit.row_axis);
    } else {
      shift_sqref_ranges(ranges, edit.index, edit.count, edit.is_delete, edit.row_axis);
    }
    return;
  }
  const bool join_tiles = mode == SqrefMode::kCf && edit.is_delete && !TilesOneRectangle(ranges);
  const bool splits = mode == SqrefMode::kShift || mode == SqrefMode::kCf;
  const Band band = *edit.band;
  const bool several_ranges = ranges.size() > 1U;
  const Arrangement arrangement = order == SqrefOrder::kInPlace    ? Arrangement::kInPlace
                                  : order == SqrefOrder::kRankRule ? Arrangement::kFront
                                                                   : Arrangement::kToEnd;
  std::vector<MergeRange> out;
  out.reserve(ranges.size() * 3U);
  std::vector<Piece> kinds;
  // Under `kToEnd`, the pieces of the ranges the edit splits or cuts.
  std::vector<MergeRange> edited;
  std::vector<Piece> edited_kinds;
  // Where each range's pieces end: in `edited` or `out`, and at which size.
  std::vector<std::pair<bool, std::size_t>> ends;
  ends.reserve(ranges.size());
  // Closes a range whose pieces were appended to `out` unsplit.
  const auto close_whole_range = [&] {
    kinds.resize(out.size(), Piece::kWhole);
    ends.emplace_back(false, out.size());
  };
  for (const MergeRange& range : ranges) {
    const BandFit fit = band_fit(range, edit);
    if (fit == BandFit::kOutside || (fit == BandFit::kStraddles && !splits) ||
        (far_edge_whole && edit.is_delete && DeleteTouchesFarLineOnly(range, edit))) {
      out.push_back(range);
      close_whole_range();
      continue;
    }
    if (mode == SqrefMode::kCut) {
      CutOneRange(range, edit.index, edit.count, edit.is_delete, edit.row_axis, out);
      close_whole_range();
      continue;
    }
    // The part in the moving region (the band from the edit's edge on) moves;
    // the rest of the range stays where it is.
    MergeRange moving = range;
    std::uint32_t& axial_first = edit.row_axis ? moving.first_row : moving.first_col;
    axial_first = std::max(axial_first, edit.index);
    (edit.row_axis ? moving.first_col : moving.first_row) =
        std::max(edit.row_axis ? range.first_col : range.first_row, band.first);
    (edit.row_axis ? moving.last_col : moving.last_row) =
        std::min(edit.row_axis ? range.last_col : range.last_row, band.last);
    const MergeRange source = moving;
    const bool cuts = edit.is_delete && axial_first < edit.index + edit.count;
    bool drop = false;
    ShiftAxisRange(moving, edit.index, edit.count, edit.is_delete, edit.row_axis, &drop);
    if (grow && KeepsLastLine(source, edit)) {
      if (drop && (edit.row_axis ? range.first_row : range.first_col) < edit.index) {
        // The line above the delete runs on over all of it: the range covers what it did.
        out.push_back(range);
        close_whole_range();
        continue;
      }
      if (!drop) {
        RunToLastLine(moving, edit.row_axis);
      }
    }
    // An insert inside the element leaves the inserted cells covered: inside
    // the range, or on its edge when the line before is covered too.
    if (!edit.is_delete) {
      const std::uint32_t range_first = edit.row_axis ? range.first_row : range.first_col;
      const bool inside = range_first < edit.index || (range_first == edit.index && edit.index > 0U &&
                                                       CoversLine(ranges, edit.row_axis, edit.index - 1U,
                                                                  edit.row_axis ? moving.first_col : moving.first_row,
                                                                  edit.row_axis ? moving.last_col : moving.last_row));
      if (inside) {
        axial_first = edit.index;
      }
    }
    // A moved part one cell deep along the shift re-cuts the unmoved part
    // around where it lands, except in a validation of several ranges;
    // anything else is cut around the moving region.
    const bool one_deep = edit.row_axis ? moving.first_row == moving.last_row : moving.first_col == moving.last_col;
    const bool recut = !drop && arrangement != Arrangement::kInPlace && one_deep &&
                       !(order == SqrefOrder::kValidation && several_ranges);
    std::vector<MergeRange> remainder;
    if (recut) {
      AppendDifferenceAround(range, source, moving, remainder);
    } else {
      AppendDifference(range, source, remainder);
    }
    const bool splits_range = !remainder.empty();
    const bool to_end = arrangement == Arrangement::kToEnd && (splits_range || cuts);
    std::vector<MergeRange>& target = to_end ? edited : out;
    std::vector<Piece>& target_kinds = to_end ? edited_kinds : kinds;
    // A validation of several ranges puts each range's moved part before its unmoved parts.
    const bool moved_first = !drop && to_end && order == SqrefOrder::kValidation && several_ranges;
    if (moved_first) {
      target.push_back(moving);
      target_kinds.push_back(Piece::kMoved);
    }
    target.insert(target.end(), remainder.begin(), remainder.end());
    target_kinds.resize(target.size(), Piece::kRemainder);
    if (!drop && !moved_first) {
      target.push_back(moving);
      target_kinds.push_back(splits_range || cuts ? Piece::kMoved : Piece::kShifted);
    }
    ends.emplace_back(to_end, target.size());
  }
  // Inserted cells a range inherits follow that range's pieces; later ranges first, so the recorded ends hold.
  if (grow && !edit.is_delete && edit.index > 0U) {
    const std::vector<std::vector<MergeRange>> inherited = InheritedCells(ranges, edit, band, {&out, &edited});
    for (std::size_t i = ranges.size(); i-- > 0U;) {
      std::vector<MergeRange>& target = ends[i].first ? edited : out;
      std::vector<Piece>& target_kinds = ends[i].first ? edited_kinds : kinds;
      const auto at = static_cast<std::ptrdiff_t>(ends[i].second);
      target.insert(target.begin() + at, inherited[i].begin(), inherited[i].end());
      target_kinds.insert(target_kinds.begin() + at, inherited[i].size(), Piece::kMoved);
    }
  }
  out.insert(out.end(), edited.begin(), edited.end());
  kinds.insert(kinds.end(), edited_kinds.begin(), edited_kinds.end());
  JoinSplitPieces(out, kinds, arrangement);
  if (arrangement != Arrangement::kInPlace) {
    FuseRemainders(out, kinds);
  }
  if (arrangement == Arrangement::kFront) {
    const auto first = std::find(kinds.begin(), kinds.end(), Piece::kShifted);
    if (first != kinds.end()) {
      const auto at = out.begin() + (first - kinds.begin());
      std::rotate(out.begin(), at, at + 1);
    }
  }
  ranges = std::move(out);
  if (!join_tiles || !TilesOneRectangle(ranges)) {
    return;
  }
  MergeRange joined = ranges.front();
  for (const MergeRange& r : ranges) {
    joined = BoundingBox(joined, r);
  }
  ranges.assign(1U, joined);
}

}  // namespace

void cut_sqref_ranges(std::vector<MergeRange>& ranges, std::uint32_t index, std::uint32_t count, bool is_delete,
                      bool row_axis) {
  std::vector<MergeRange> out;
  out.reserve(ranges.size() * 2U);
  for (const MergeRange& range : ranges) {
    CutOneRange(range, index, count, is_delete, row_axis, out);
  }
  ranges = std::move(out);
}

void shift_sqref_ranges(std::vector<MergeRange>& ranges, const StructuralEdit& edit, SqrefOrder order) {
  EditSqrefRanges(ranges, edit, SqrefMode::kShift, order, /*grow=*/false);
}

void shift_cf_sqref_ranges(std::vector<MergeRange>& ranges, const StructuralEdit& edit, SqrefOrder order,
                           bool far_edge_whole) {
  ShiftKeepingWholeAxis(ranges, edit, [&edit, order, far_edge_whole](std::vector<MergeRange>& moved) {
    EditSqrefRanges(moved, edit, SqrefMode::kCf, order, /*grow=*/true, far_edge_whole);
  });
}

void shift_validation_sqref_ranges(std::vector<MergeRange>& ranges, const StructuralEdit& edit) {
  ShiftKeepingWholeAxis(ranges, edit, [&edit](std::vector<MergeRange>& moved) {
    EditSqrefRanges(moved, edit, SqrefMode::kShift, SqrefOrder::kValidation, /*grow=*/true);
  });
}

std::uint32_t rotated_window_row(std::uint32_t row, std::uint32_t first_row, std::uint32_t last_row,
                                 RowRotation rotation) noexcept {
  if (rotation == RowRotation::kLastToFirst) {
    return row == last_row ? first_row : row + 1U;
  }
  return row == first_row ? last_row : row - 1U;
}

std::vector<MergeRange> ranges_from_rects(const std::vector<MergeRange>& rects) {
  // Every rectangle starts and ends on a cut, so the cells of each row run between two cuts are alike.
  std::vector<std::uint32_t> cuts;
  cuts.reserve(rects.size() * 2U);
  for (const MergeRange& rect : rects) {
    cuts.push_back(rect.first_row);
    cuts.push_back(rect.last_row + 1U);
  }
  sort_ascending(cuts);
  cuts.erase(std::unique(cuts.begin(), cuts.end()), cuts.end());
  using Run = std::pair<std::uint32_t, std::uint32_t>;
  std::vector<MergeRange> out;
  std::vector<Run> open_runs;
  std::vector<std::size_t> open_rects;
  std::vector<Run> runs;
  for (std::size_t i = 0; i + 1U < cuts.size(); ++i) {
    const std::uint32_t top = cuts[i];
    const std::uint32_t bottom = cuts[i + 1U] - 1U;
    runs.clear();
    for (const MergeRange& rect : rects) {
      if (rect.first_row <= top && top <= rect.last_row) {
        runs.emplace_back(rect.first_col, rect.last_col);
      }
    }
    sort_by_index(runs, [](const Run& lhs, const Run& rhs) { return lhs < rhs; });
    std::size_t kept = 0;
    for (const Run& run : runs) {
      if (kept != 0U && run.first <= runs[kept - 1U].second + 1U) {
        runs[kept - 1U].second = std::max(runs[kept - 1U].second, run.second);
      } else {
        runs[kept++] = run;
      }
    }
    runs.resize(kept);
    if (!runs.empty() && runs == open_runs) {
      for (const std::size_t index : open_rects) {
        out[index].last_row = bottom;
      }
      continue;
    }
    open_runs = runs;
    open_rects.clear();
    for (const Run& run : runs) {
      open_rects.push_back(out.size());
      out.push_back(MergeRange{top, run.first, bottom, run.second});
    }
  }
  return out;
}

std::vector<MergeRange> rotate_sqref_ranges(const std::vector<MergeRange>& ranges, std::uint32_t first_row,
                                            std::uint32_t last_row, Band band, RowRotation rotation) {
  assert(first_row < last_row && band.first <= band.last);
  const auto meets_window = [&](const MergeRange& range) {
    return range.first_row <= last_row && first_row <= range.last_row && range.first_col <= band.last &&
           band.first <= range.last_col;
  };
  if (std::none_of(ranges.begin(), ranges.end(), meets_window)) {
    return ranges;
  }
  std::vector<MergeRange> rects;
  for (const MergeRange& range : ranges) {
    if (!meets_window(range)) {
      rects.push_back(range);
      continue;
    }
    const std::uint32_t lo_col = std::max(range.first_col, band.first);
    const std::uint32_t hi_col = std::min(range.last_col, band.last);
    if (range.first_col < lo_col) {
      rects.push_back(MergeRange{range.first_row, range.first_col, range.last_row, lo_col - 1U});
    }
    if (hi_col < range.last_col) {
      rects.push_back(MergeRange{range.first_row, hi_col + 1U, range.last_row, range.last_col});
    }
    if (range.first_row < first_row) {
      rects.push_back(MergeRange{range.first_row, lo_col, first_row - 1U, hi_col});
    }
    if (last_row < range.last_row) {
      rects.push_back(MergeRange{last_row + 1U, lo_col, range.last_row, hi_col});
    }
    // Inside the window the rows shift by one and the end row that leaves goes to the other end.
    const std::uint32_t top = std::max(range.first_row, first_row);
    const std::uint32_t bottom = std::min(range.last_row, last_row);
    if (rotation == RowRotation::kLastToFirst) {
      if (top < last_row) {
        rects.push_back(MergeRange{top + 1U, lo_col, std::min(bottom, last_row - 1U) + 1U, hi_col});
      }
      if (bottom == last_row) {
        rects.push_back(MergeRange{first_row, lo_col, first_row, hi_col});
      }
    } else {
      if (first_row < bottom) {
        rects.push_back(MergeRange{std::max(top, first_row + 1U) - 1U, lo_col, bottom - 1U, hi_col});
      }
      if (top == first_row) {
        rects.push_back(MergeRange{last_row, lo_col, last_row, hi_col});
      }
    }
  }
  return ranges_from_rects(rects);
}

SqrefOrder cf_sqref_order(const cf::ConditionalFormat& format, std::string_view own_sheet,
                          const std::vector<std::string>* sheet_list) noexcept {
  return CfSqrefOrder(format.rules, own_sheet, sheet_list);
}

void shift_reference_ranges(std::vector<MergeRange>& ranges, const StructuralEdit& edit) {
  EditSqrefRanges(ranges, edit, SqrefMode::kReference, SqrefOrder::kInPlace, /*grow=*/false);
}

void cut_sqref_ranges(std::vector<MergeRange>& ranges, const StructuralEdit& edit) {
  EditSqrefRanges(ranges, edit, SqrefMode::kCut, SqrefOrder::kInPlace, /*grow=*/false);
}

}  // namespace formulon
