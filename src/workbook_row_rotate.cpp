// The totals-row move of a table resize: rows of one sheet rotate inside a column band, every reference follows by
// `parser::RowRotationTransform`, the sheet's conditional format and validation rules are rebuilt cell by cell, and
// the engine is re-keyed with its spills, cycle state and host subscriptions carried to the moved cells.
//
// A rule formula is read per cell: its instance at the cell (wrapping at the grid edge) is mapped once by the
// rotation and moved back to a common origin, and the cells whose texts agree form one element. The keys are taken
// over pieces of each range, cut where a cell or one of its relative references enters or leaves the window, the
// band or the rows at the grid end that a shrink pushes off, so each piece has one key.

#include <algorithm>
#include <cassert>
#include <cstddef>
#include <cstdint>
#include <functional>
#include <limits>
#include <map>
#include <memory>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "cell.h"
#include "cf/cf_rule_traits.h"
#include "cf/cf_types.h"
#include "chart/chart_ref.h"
#include "eval/dep_graph.h"
#include "eval/host_tokens.h"
#include "eval/recalc_engine.h"
#include "io/ext_lst_refs.h"
#include "io/xlsb/tail_refs.h"
#include "merge_range.h"
#include "parser/ast_format.h"
#include "parser/ast_shift.h"
#include "parser/parser.h"
#include "parser/ref_transforms.h"
#include "parser/reference.h"
#include "pivot/pivot_cache.h"
#include "sheet.h"
#include "sheet_metadata.h"
#include "sheet_name.h"
#include "utils/a1_ref.h"
#include "utils/arena.h"
#include "utils/band.h"
#include "utils/formula_text.h"
#include "utils/index_sort.h"
#include "workbook.h"
#include "workbook_formula_index.h"
#include "workbook_internal.h"
#include "workbook_ref_rewrite.h"

namespace formulon {

namespace {

using parser::CopyTransform;
using parser::RowRotationTransform;

// One sheet's rotation: rows `first_row`..`last_row` inside the columns of `band`.
struct RotationWindow {
  std::uint32_t first_row;
  std::uint32_t last_row;
  Band band;
  RowRotation rotation;

  bool holds(std::uint32_t row, std::uint32_t col) const noexcept {
    return row >= first_row && row <= last_row && col >= band.first && col <= band.last;
  }
  // The row the cell at (`row`, `col`) moves to.
  std::uint32_t moved_row(std::uint32_t row, std::uint32_t col) const noexcept {
    return holds(row, col) ? rotated_window_row(row, first_row, last_row, rotation) : row;
  }
  // Whether a shrink cuts its last dropped row into the grid's last row before the rows close up, so a conditional
  // format over that row keeps the grid's last rows too.
  bool fills_grid_end() const noexcept {
    return rotation == RowRotation::kLastToFirst &&
           std::uint64_t{last_row} + (last_row - first_row) == std::uint64_t{a1::kLastRow};
  }
  // The rows below the window that the cells of `range` on the last dropped row also cover; none unless
  // `fills_grid_end`.
  std::optional<MergeRange> grid_end_rows(const MergeRange& range) const noexcept {
    const std::uint32_t dropped = last_row - 1U;
    const std::uint32_t left = std::max(range.first_col, band.first);
    const std::uint32_t right = std::min(range.last_col, band.last);
    if (!fills_grid_end() || range.first_row > dropped || range.last_row < dropped || left > right) {
      return std::nullopt;
    }
    return MergeRange{last_row + 1U, left, a1::kLastRow, right};
  }
};

// A conditional format's ranges after the rotation of `window`, with the grid's last rows it keeps.
std::vector<MergeRange> rotated_cf_ranges(const std::vector<MergeRange>& ranges, const RotationWindow& window) {
  std::vector<MergeRange> moved =
      rotate_sqref_ranges(ranges, window.first_row, window.last_row, window.band, window.rotation);
  std::vector<MergeRange> added;
  for (const MergeRange& range : ranges) {
    if (const std::optional<MergeRange> rows = window.grid_end_rows(range)) {
      added.push_back(*rows);
    }
  }
  if (added.empty()) {
    return moved;
  }
  moved.insert(moved.end(), added.begin(), added.end());
  return ranges_from_rects(moved);
}

// `eval::CellRelocation::apply` for a `RotationWindow`; every cell is kept.
bool relocate_in_window(const void* context, std::uint32_t& row, std::uint32_t& col) noexcept {
  row = static_cast<const RotationWindow*>(context)->moved_row(row, col);
  return true;
}

// What the rotated sheet's rule formulas are rebuilt against: the window, the rotation local to the sheet, and the
// number of rows at the grid end whose single references a shrink makes #REF! (zero on a grow).
struct RuleRotation {
  const RotationWindow& window;
  const RowRotationTransform& local;
  std::uint32_t ref_rows;
};

// A closed run of rows or columns.
using Span = std::pair<std::uint32_t, std::uint32_t>;

// Records, mapping nothing, the offset from `anchor` of every relative row and column a formula holds.
class OffsetRecorder final : public parser::RefTransform {
 public:
  explicit OffsetRecorder(CellAddress anchor) noexcept : anchor_(anchor) {}

  std::optional<parser::Reference> apply(const parser::Reference& ref) const override {
    if (!ref.is_full_col && !ref.row_abs) {
      rows_.push_back(std::int64_t{ref.row} - std::int64_t{anchor_.row});
    }
    if (!ref.is_full_row && !ref.col_abs) {
      cols_.push_back(std::int64_t{ref.col} - std::int64_t{anchor_.col});
    }
    return ref;
  }

  const std::vector<std::int64_t>& rows() const noexcept { return rows_; }
  const std::vector<std::int64_t>& cols() const noexcept { return cols_; }

 private:
  CellAddress anchor_;
  mutable std::vector<std::int64_t> rows_;
  mutable std::vector<std::int64_t> cols_;
};

// A rule formula's instance at one cell (`to_cell`), mapped by `rotation`, then moved to a common origin
// (`to_origin`).
class InstanceKeyTransform final : public parser::RefTransform {
 public:
  InstanceKeyTransform(CopyTransform to_cell, const RowRotationTransform& rotation, CopyTransform to_origin) noexcept
      : to_cell_(to_cell), rotation_(rotation), to_origin_(to_origin) {}

  std::optional<parser::Reference> apply(const parser::Reference& ref) const override {
    const std::optional<parser::Reference> at = to_cell_.apply(ref);
    if (!at.has_value()) {
      return std::nullopt;
    }
    const std::optional<parser::Reference> moved = rotation_.apply(*at);
    if (!moved.has_value()) {
      return std::nullopt;
    }
    return to_origin_.apply(*moved);
  }

  std::optional<std::pair<parser::Reference, parser::Reference>> apply_range(
      const parser::Reference& lhs, const parser::Reference& rhs) const override {
    const std::optional<std::pair<parser::Reference, parser::Reference>> at = to_cell_.apply_range(lhs, rhs);
    if (!at.has_value()) {
      return std::nullopt;
    }
    const std::optional<std::pair<parser::Reference, parser::Reference>> moved =
        rotation_.apply_range(at->first, at->second);
    if (!moved.has_value()) {
      return std::nullopt;
    }
    return to_origin_.apply_range(moved->first, moved->second);
  }

  bool preserves_ref3d_coordinates() const noexcept override { return rotation_.preserves_ref3d_coordinates(); }
  parser::RefCollapse collapse_form() const noexcept override { return rotation_.collapse_form(); }

 private:
  CopyTransform to_cell_;
  const RowRotationTransform& rotation_;
  CopyTransform to_origin_;
};

// `text` as the formula printer spells it, its `=` kept; nullopt when it does not parse.
std::optional<std::string> printed_formula(std::string_view text) {
  const std::string_view body = strip_formula_prefix(text);
  if (body.empty()) {
    return std::nullopt;
  }
  Arena arena;
  const parser::AstNode* root = parser::parse_strict(body, arena);
  if (root == nullptr) {
    return std::nullopt;
  }
  std::string out(text.substr(0, text.size() - body.size()));
  out.append(parser::format_formula(*root));
  return out;
}

// `text` with its relative references moved by (`rows`, `cols`), wrapping at the grid edge.
std::string shifted_formula(const std::string& text, std::int64_t rows, std::int64_t cols) {
  if (rows == 0 && cols == 0) {
    return text;
  }
  return parser::rewrite_formula(text, CopyTransform(static_cast<std::int32_t>(rows), static_cast<std::int32_t>(cols),
                                                     CopyTransform::GridEdge::kWrap))
      .text;
}

// The top-left corner of the bounding box of `ranges`.
CellAddress top_left(const std::vector<MergeRange>& ranges) {
  return cf::sqref_anchor(cf::sqref_of(ranges));
}

std::uint32_t wrapped(std::int64_t at, std::uint32_t extent) noexcept {
  const std::int64_t rest = at % std::int64_t{extent};
  return static_cast<std::uint32_t>(rest < 0 ? rest + std::int64_t{extent} : rest);
}

// The first index of each run of `[0, extent)` whose members, moved by each of `offsets`, enter or leave a span of
// `spans`; sorted.
std::vector<std::uint32_t> span_cuts(const std::vector<Span>& spans, const std::vector<std::int64_t>& offsets,
                                     std::uint32_t extent) {
  std::vector<std::uint32_t> cuts;
  for (const std::int64_t offset : offsets) {
    for (const Span& span : spans) {
      cuts.push_back(wrapped(std::int64_t{span.first} - offset, extent));
      cuts.push_back(wrapped(std::int64_t{span.second} + 1 - offset, extent));
    }
  }
  sort_ascending(cuts);
  cuts.erase(std::unique(cuts.begin(), cuts.end()), cuts.end());
  return cuts;
}

// Whether `at`, moved by one of `offsets`, lies in a span of `spans`.
bool reaches_span(std::uint32_t at, const std::vector<std::int64_t>& offsets, const std::vector<Span>& spans,
                  std::uint32_t extent) {
  for (const std::int64_t offset : offsets) {
    const std::uint32_t moved = wrapped(std::int64_t{at} + offset, extent);
    for (const Span& span : spans) {
      if (moved >= span.first && moved <= span.second) {
        return true;
      }
    }
  }
  return false;
}

// Calls `visit(first, last)` for each run of `first..last` that the sorted `cuts` split it into.
template <typename Visit>
void for_each_run(std::uint32_t first, std::uint32_t last, const std::vector<std::uint32_t>& cuts, Visit&& visit) {
  std::uint32_t start = first;
  for (auto cut = std::upper_bound(cuts.begin(), cuts.end(), first); cut != cuts.end() && *cut <= last; ++cut) {
    visit(start, *cut - 1U);
    start = *cut;
  }
  visit(start, last);
}

// Sorted, distinct `offsets` with zero, the cell itself, among them.
std::vector<std::int64_t> with_own_cell(std::vector<std::int64_t> offsets) {
  offsets.push_back(0);
  sort_by_index(offsets, [](std::int64_t lhs, std::int64_t rhs) { return lhs < rhs; });
  offsets.erase(std::unique(offsets.begin(), offsets.end()), offsets.end());
  return offsets;
}

// Cells of one rule element whose formulas read the same after the rotation: where they were, where they land, and
// the index of their key.
struct KeyedPiece {
  MergeRange from;
  MergeRange to;
  std::size_t key;
};

// The formulas of one rule element (a conditional format's rules or a validation) over the element's cells, each
// mapped by the rotation and moved to `origin`, the top-left of the element's moved cells.
struct ElementKeys {
  CellAddress anchor{};
  CellAddress origin{};
  std::vector<MergeRange> moved;
  // Each formula as printed; nullopt for one that does not parse, which keeps its text.
  std::vector<std::optional<std::string>> printed;
  std::vector<std::string> texts;
  std::vector<std::vector<std::string>> keys;
  std::vector<KeyedPiece> pieces;
};

// The key of the cell at (`row`, `col`): each formula's instance there, mapped, moved to the origin.
std::vector<std::string> key_at(const ElementKeys& element, std::uint32_t row, std::uint32_t col,
                                const RuleRotation& rotation) {
  const std::uint32_t to_row = rotation.window.moved_row(row, col);
  const InstanceKeyTransform transform(
      CopyTransform(static_cast<std::int32_t>(std::int64_t{row} - element.anchor.row),
                    static_cast<std::int32_t>(std::int64_t{col} - element.anchor.col), CopyTransform::GridEdge::kWrap),
      rotation.local,
      CopyTransform(static_cast<std::int32_t>(std::int64_t{element.origin.row} - to_row),
                    static_cast<std::int32_t>(std::int64_t{element.origin.col} - col), CopyTransform::GridEdge::kWrap));
  std::vector<std::string> key;
  for (std::size_t i = 0; i < element.printed.size(); ++i) {
    key.push_back(element.printed[i].has_value() ? parser::rewrite_formula(*element.printed[i], transform).text
                                                 : element.texts[i]);
  }
  return key;
}

// `conditional_format` when the element is one, whose cells on the last dropped row keep the grid's last rows.
ElementKeys element_keys(const std::vector<MergeRange>& sqref, const std::vector<std::string_view>& texts,
                         const RuleRotation& rotation, bool conditional_format) {
  const RotationWindow& window = rotation.window;
  ElementKeys out;
  out.anchor = top_left(sqref);
  out.moved = conditional_format
                  ? rotated_cf_ranges(sqref, window)
                  : rotate_sqref_ranges(sqref, window.first_row, window.last_row, window.band, window.rotation);
  out.origin = top_left(out.moved);
  const OffsetRecorder offsets(out.anchor);
  for (const std::string_view text : texts) {
    std::optional<std::string> printed = printed_formula(text);
    if (printed.has_value()) {
      parser::rewrite_formula(*printed, offsets);
    }
    out.printed.push_back(std::move(printed));
    out.texts.emplace_back(text);
  }
  std::vector<Span> row_spans{{window.first_row, window.last_row}};
  if (rotation.ref_rows > 0U) {
    row_spans.emplace_back(a1::kMaxRows - rotation.ref_rows, a1::kLastRow);
  }
  const std::vector<Span> col_spans{{window.band.first, window.band.last}};
  const std::vector<std::int64_t> row_offsets = with_own_cell(offsets.rows());
  const std::vector<std::int64_t> col_offsets = with_own_cell(offsets.cols());
  const std::vector<std::uint32_t> row_cuts = span_cuts(row_spans, row_offsets, a1::kMaxRows);
  const std::vector<std::uint32_t> col_cuts = span_cuts(col_spans, col_offsets, a1::kMaxCols);
  std::map<std::vector<std::string>, std::size_t> index;
  const auto add_piece = [&](const MergeRange& from) {
    std::vector<std::string> key = key_at(out, from.first_row, from.first_col, rotation);
    const auto [found, added] = index.emplace(std::move(key), out.keys.size());
    if (added) {
      out.keys.push_back(found->first);
    }
    const std::uint32_t to_row = window.moved_row(from.first_row, from.first_col);
    const MergeRange to = to_row == from.first_row ? from : MergeRange{to_row, from.first_col, to_row, from.last_col};
    out.pieces.push_back(KeyedPiece{from, to, found->second});
    if (!conditional_format) {
      return;
    }
    if (const std::optional<MergeRange> rows = window.grid_end_rows(from)) {
      out.pieces.push_back(KeyedPiece{from, *rows, found->second});
    }
  };
  for (const MergeRange& range : sqref) {
    for_each_run(range.first_row, range.last_row, row_cuts, [&](std::uint32_t top, std::uint32_t bottom) {
      // A row whose cell or references meet the window or the pushed-off rows keys on its own.
      const bool by_row = reaches_span(top, row_offsets, row_spans, a1::kMaxRows);
      for_each_run(range.first_col, range.last_col, col_cuts, [&](std::uint32_t left, std::uint32_t right) {
        if (!by_row) {
          add_piece(MergeRange{top, left, bottom, right});
          return;
        }
        for (std::uint32_t row = top;; ++row) {
          add_piece(MergeRange{row, left, row, right});
          if (row == bottom) {
            break;
          }
        }
      });
    });
  }
  return out;
}

bool all_parsed(const ElementKeys& element) {
  return std::all_of(element.printed.begin(), element.printed.end(),
                     [](const std::optional<std::string>& printed) { return printed.has_value(); });
}

// The formulas of an element kept whole over its moved cells: each formula's key when every cell agrees on it, else
// the anchor's; a formula that does not parse, or that reads as before, keeps its text.
std::vector<std::string> whole_texts(const ElementKeys& element, const RuleRotation& rotation) {
  std::vector<std::string> out;
  std::optional<std::vector<std::string>> at_anchor;
  for (std::size_t i = 0; i < element.printed.size(); ++i) {
    if (!element.printed[i].has_value() || element.keys.empty()) {
      out.push_back(element.texts[i]);
      continue;
    }
    const std::string& first = element.keys.front()[i];
    const bool agree = std::all_of(element.keys.begin(), element.keys.end(),
                                   [&](const std::vector<std::string>& key) { return key[i] == first; });
    if (!agree && !at_anchor.has_value()) {
      at_anchor = key_at(element, element.anchor.row, element.anchor.col, rotation);
    }
    const std::string& text = agree ? first : (*at_anchor)[i];
    out.push_back(element.anchor == element.origin && text == *element.printed[i] ? element.texts[i] : text);
  }
  return out;
}

// One element of the cells sharing a key.
struct KeyGroup {
  std::vector<MergeRange> ranges;
  std::vector<std::string> texts;
  // Whether the element's anchor cell lands in it.
  bool anchor = false;
};

// The elements an element splits into, one per key, in the order of their first cells.
std::vector<KeyGroup> split_groups(const ElementKeys& element) {
  std::vector<std::vector<MergeRange>> rects(element.keys.size());
  std::optional<std::size_t> anchor_key;
  const CellAddress anchor = element.anchor;
  for (const KeyedPiece& piece : element.pieces) {
    rects[piece.key].push_back(piece.to);
    if (anchor.row >= piece.from.first_row && anchor.row <= piece.from.last_row && anchor.col >= piece.from.first_col &&
        anchor.col <= piece.from.last_col) {
      anchor_key = piece.key;
    }
  }
  std::vector<KeyGroup> groups;
  for (std::size_t k = 0; k < rects.size(); ++k) {
    KeyGroup group;
    group.ranges = ranges_from_rects(rects[k]);
    const CellAddress corner = top_left(group.ranges);
    for (const std::string& text : element.keys[k]) {
      group.texts.push_back(shifted_formula(text, std::int64_t{corner.row} - element.origin.row,
                                            std::int64_t{corner.col} - element.origin.col));
    }
    group.anchor = anchor_key == k;
    groups.push_back(std::move(group));
  }
  sort_by_index(groups, [](const KeyGroup& lhs, const KeyGroup& rhs) {
    const MergeRange& l = lhs.ranges.front();
    const MergeRange& r = rhs.ranges.front();
    return l.first_row != r.first_row ? l.first_row < r.first_row : l.first_col < r.first_col;
  });
  return groups;
}

// The formula texts of `format`'s rules, rule by rule in `for_each_rule_formula` order.
std::vector<std::string_view> rule_texts(const cf::ConditionalFormat& format) {
  std::vector<std::string_view> texts;
  for (const cf::CFRule& rule : format.rules) {
    cf::for_each_rule_formula(rule, [&texts](const std::string& text) { texts.emplace_back(text); });
  }
  return texts;
}

// Writes `texts` over the formulas of `format`'s rules, in the order `rule_texts` reads them.
void put_rule_texts(cf::ConditionalFormat& format, const std::vector<std::string>& texts) {
  std::size_t next = 0;
  for (cf::CFRule& rule : format.rules) {
    cf::for_each_rule_formula(rule, [&](std::string& text) { text = texts[next++]; });
  }
}

// Whether the cells of `format` may split into several elements: expression and cell-value rules with a formula and
// no linked x14 counterpart, as a band edit re-adjusts them. A rule stored only in the x14 extension splits too.
bool cf_splits(const cf::ConditionalFormat& format, std::string_view own_sheet,
               const std::vector<std::string>& sheet_texts) {
  if (format.rules.empty() || format.pivot_scope || format.ext_lst_raw.has_value()) {
    return false;
  }
  return std::all_of(format.rules.begin(), format.rules.end(), [&](const cf::CFRule& rule) {
    return (rule.type == cf::RuleType::Expression || rule.type == cf::RuleType::CellIs) &&
           !rule.ext_lst_raw.has_value() && rule.formula1.has_value() &&
           (rule.id.empty() || cf::rule_is_x14_only(rule, own_sheet, &sheet_texts));
  });
}

// Renumbers the priorities of `formats`, element `i` being copy `sources[i].second` of original element
// `sources[i].first`, which split into `copies[e]` elements: the copies of a rule number on from its own priority,
// and every rule after it on the sheet moves down by the copies added before it. When that would pass the int32
// maximum, the same order is numbered densely from 1 instead.
void renumber_priorities(std::vector<cf::ConditionalFormat>& formats,
                         const std::vector<std::pair<std::size_t, std::size_t>>& sources,
                         const std::vector<std::size_t>& copies) {
  struct Slot {
    std::int32_t priority;
    std::size_t element;
    std::size_t rule;
  };
  std::vector<Slot> slots;
  for (std::size_t i = 0; i < formats.size(); ++i) {
    if (sources[i].second != 0U) {
      continue;
    }
    for (std::size_t j = 0; j < formats[i].rules.size(); ++j) {
      slots.push_back(Slot{formats[i].rules[j].priority, sources[i].first, j});
    }
  }
  sort_by_index(slots, [](const Slot& lhs, const Slot& rhs) {
    if (lhs.priority != rhs.priority) {
      return lhs.priority < rhs.priority;
    }
    return lhs.element != rhs.element ? lhs.element < rhs.element : lhs.rule < rhs.rule;
  });
  std::vector<std::vector<std::int64_t>> base(copies.size());
  std::int64_t added = 0;
  for (const Slot& slot : slots) {
    std::vector<std::int64_t>& rules = base[slot.element];
    if (rules.size() <= slot.rule) {
      rules.resize(slot.rule + 1U);
    }
    rules[slot.rule] = std::int64_t{slot.priority} + added;
    added += static_cast<std::int64_t>(copies[slot.element]) - 1;
  }
  if (added == 0) {
    return;
  }
  std::vector<std::int64_t> wanted;
  for (std::size_t i = 0; i < formats.size(); ++i) {
    const auto [element, copy] = sources[i];
    for (std::size_t j = 0; j < formats[i].rules.size(); ++j) {
      wanted.push_back(base[element][j] + static_cast<std::int64_t>(copy));
    }
  }
  std::vector<std::int64_t> ranks;
  if (*std::max_element(wanted.begin(), wanted.end()) > std::numeric_limits<std::int32_t>::max()) {
    ranks = wanted;
    sort_by_index(ranks, std::less<std::int64_t>());
    ranks.erase(std::unique(ranks.begin(), ranks.end()), ranks.end());
  }
  std::size_t next = 0;
  for (cf::ConditionalFormat& format : formats) {
    for (cf::CFRule& rule : format.rules) {
      const std::int64_t priority = wanted[next++];
      rule.priority = static_cast<std::int32_t>(
          ranks.empty() ? priority : std::lower_bound(ranks.begin(), ranks.end(), priority) - ranks.begin() + 1);
    }
  }
}

// Rebuilds the conditional formats of `sheet` cell by cell for the rotation, before the cells move.
void rebuild_conditional_formats(Sheet& sheet, const RuleRotation& rotation,
                                 const std::vector<std::string>& sheet_texts) {
  std::vector<cf::ConditionalFormat>& formats = sheet.mutable_conditional_formats();
  std::vector<cf::ConditionalFormat> rebuilt;
  std::vector<std::pair<std::size_t, std::size_t>> sources;
  std::vector<std::size_t> copies(formats.size(), 1U);
  for (std::size_t e = 0; e < formats.size(); ++e) {
    cf::ConditionalFormat& format = formats[e];
    const ElementKeys element =
        element_keys(cf::merge_ranges_of(format.sqref), rule_texts(format), rotation, /*conditional_format=*/true);
    if (element.keys.size() > 1U && all_parsed(element) && cf_splits(format, sheet.name(), sheet_texts)) {
      std::vector<KeyGroup> groups = split_groups(element);
      copies[e] = groups.size();
      for (std::size_t t = 0; t < groups.size(); ++t) {
        cf::ConditionalFormat copy = format;
        copy.sqref = cf::sqref_of(groups[t].ranges);
        put_rule_texts(copy, groups[t].texts);
        if (groups[t].anchor) {
          for (std::size_t j = 0; j < copy.rules.size(); ++j) {
            copy.rules[j].runtime_id.assign(format.rules[j].runtime_id.value());
          }
        }
        rebuilt.push_back(std::move(copy));
        sources.emplace_back(e, t);
      }
      continue;
    }
    const std::vector<std::string> texts = whole_texts(element, rotation);
    format.sqref = cf::sqref_of(element.moved);
    put_rule_texts(format, texts);
    rebuilt.push_back(std::move(format));
    sources.emplace_back(e, 0U);
  }
  renumber_priorities(rebuilt, sources, copies);
  formats = std::move(rebuilt);
}

// The formulas of `validation`, `formula1` then `formula2`, each when set.
std::vector<std::string_view> validation_texts(const DataValidation& validation) {
  std::vector<std::string_view> texts;
  for (const std::string* formula : {&validation.formula1, &validation.formula2}) {
    if (!formula->empty()) {
      texts.emplace_back(*formula);
    }
  }
  return texts;
}

// Writes `texts` over the formulas `validation_texts` reads.
void put_validation_texts(DataValidation& validation, const std::vector<std::string>& texts) {
  std::size_t next = 0;
  for (std::string* formula : {&validation.formula1, &validation.formula2}) {
    if (!formula->empty()) {
      *formula = texts[next++];
    }
  }
}

// Rebuilds the validations of `sheet` cell by cell for the rotation, before the cells move.
void rebuild_validations(Sheet& sheet, const RuleRotation& rotation) {
  std::vector<DataValidation>& validations = sheet.mutable_validations();
  std::vector<DataValidation> rebuilt;
  for (DataValidation& validation : validations) {
    const ElementKeys element =
        element_keys(validation.ranges, validation_texts(validation), rotation, /*conditional_format=*/false);
    if (element.keys.size() > 1U && all_parsed(element)) {
      for (const KeyGroup& group : split_groups(element)) {
        DataValidation copy = validation;
        copy.ranges = group.ranges;
        put_validation_texts(copy, group.texts);
        if (group.anchor) {
          copy.runtime_id.assign(validation.runtime_id.value());
        }
        rebuilt.push_back(std::move(copy));
      }
      continue;
    }
    const std::vector<std::string> texts = whole_texts(element, rotation);
    validation.ranges = element.moved;
    put_validation_texts(validation, texts);
    rebuilt.push_back(std::move(validation));
  }
  validations = std::move(rebuilt);
}

// Cuts each shared-formula group of `sheet` that meets rows `first_row`..`last_row` back to its rows above them, and
// drops one with none; its members from there on are written as individual formulas.
void clip_shared_formula_groups(Sheet& sheet, std::uint32_t first_row, std::uint32_t last_row) {
  std::vector<SharedFormulaGroup>& groups = sheet.mutable_shared_formula_groups();
  std::vector<SharedFormulaGroup> kept;
  for (SharedFormulaGroup& group : groups) {
    if (group.ref.last_row >= first_row && group.ref.first_row <= last_row) {
      if (group.ref.first_row >= first_row) {
        continue;
      }
      group.ref.last_row = first_row - 1U;
    }
    kept.push_back(group);
  }
  groups = std::move(kept);
}

// Whether `sheet` holds a committed or blocked spill anchored at (`row`, `col`).
bool anchors_spill(const Sheet& sheet, std::uint32_t row, std::uint32_t col) {
  if (sheet.blocked_spill_footprint_at(row, col).has_value()) {
    return true;
  }
  const std::optional<SpillFootprint> committed = sheet.committed_spill_footprint_covering(row, col);
  return committed.has_value() && committed->anchor_row == row && committed->anchor_col == col;
}

}  // namespace

void Workbook::rotate_table_rows_locked(std::size_t sheet_index, std::uint32_t first_row, std::uint32_t last_row,
                                        Band band, RowRotation rotation, parser::RotatedTable table) {
  const eval::RecalcEngine::LockedMutator mutator = engine_->locked_mutator();
  const RotationWindow window{first_row, last_row, band, rotation};
  Sheet& target = sheets_[sheet_index];

  // The rotation local to the sheet and for the others, and both for defined-name bodies.
  const std::string target_name = target.name();
  const sheet_names::NameList sheet_list = detail::sheet_name_list(sheets_);
  const RowRotationTransform name_transform(target_name, first_row, last_row, band, rotation, table,
                                            /*local_means_target=*/false, &sheet_list);
  const RowRotationTransform local_transform(target_name, first_row, last_row, band, rotation, table,
                                             /*local_means_target=*/true, &sheet_list);
  const RowRotationTransform name_body_transform = name_transform.for_name_body();
  const RowRotationTransform local_body_transform = local_transform.for_name_body();
  std::vector<const parser::RefTransform*> per_sheet(sheets_.size(), &name_transform);
  per_sheet[sheet_index] = &local_transform;
  std::vector<const parser::RefTransform*> per_sheet_body(sheets_.size(), &name_body_transform);
  per_sheet_body[sheet_index] = &local_body_transform;

  // Host subscriptions of the formulas that move, under their keys before the move.
  std::vector<std::pair<eval::CellNodeId, eval::HostTouchSet>> touches;
  for (std::uint32_t row = first_row; row <= last_row; ++row) {
    const auto found = target.rows().find(row);
    if (found == target.rows().end()) {
      continue;
    }
    for (const auto& [col, cell] : found->second) {
      const auto column = static_cast<std::uint32_t>(col);
      if (!cell.formula_text.empty() && window.holds(row, column)) {
        const eval::CellNodeId node = make_node(sheet_index, row, column);
        touches.emplace_back(node, host_tokens().capture_touches(node));
      }
    }
  }

  // Every spill kept across the re-index; one anchored in the window respills from its new place.
  Arena spill_arena;
  std::vector<std::vector<BlockedSpillFootprint>> blocked(sheets_.size());
  std::vector<FrozenBlock> committed;
  for (std::size_t s = 0; s < sheets_.size(); ++s) {
    const auto stays = [&](std::uint32_t row, std::uint32_t col) {
      return s != sheet_index || !window.holds(row, col);
    };
    for (const BlockedSpillFootprint& footprint : sheets_[s].blocked_spill_footprints()) {
      if (stays(footprint.anchor_row, footprint.anchor_col)) {
        blocked[s].push_back(footprint);
      }
    }
    for (const SpillFootprint& footprint : sheets_[s].committed_spill_footprints()) {
      if (!stays(footprint.anchor_row, footprint.anchor_col)) {
        continue;
      }
      if (std::optional<FrozenBlock> block =
              read_committed_spill(sheets_[s], make_node(s, footprint.anchor_row, footprint.anchor_col), spill_arena)) {
        committed.push_back(std::move(*block));
      }
    }
  }

  // Texts are rewritten against the cells before the move.
  std::vector<std::vector<FormulaCellUpdate>> updates(sheets_.size());
  for (std::size_t s = 0; s < sheets_.size(); ++s) {
    updates[s] = rewritten_formula_cells(sheets_[s], *per_sheet[s]);
  }
  for (std::size_t s = 0; s < sheets_.size(); ++s) {
    for (FormulaCellUpdate& update : updates[s]) {
      rewrite_cell_formula_text(sheets_[s], update.row, update.col, std::move(update.formula), kept_tree_bytes_);
    }
  }
  rewrite_defined_names(defined_names_, per_sheet_body, name_body_transform);
  rewrite_sheet_metadata_formulas(*this, sheets_, per_sheet, tables_, pivot_caches_, {}, {}, {}, name_transform,
                                  sheet_index);
  const RuleRotation rules{window, local_transform, rotation == RowRotation::kLastToFirst ? last_row - first_row : 0U};
  // The sheet's retained x14 rule formulas are read per cell like the modelled ones, but never split.
  const io::RuleFormulaRemap rule_remap = [&rules](const std::vector<MergeRange>& sqref,
                                                   std::string_view text) -> std::optional<std::string> {
    const ElementKeys element = element_keys(sqref, {text}, rules, /*conditional_format=*/true);
    std::string out = whole_texts(element, rules).front();
    return out == text ? std::nullopt : std::optional<std::string>(std::move(out));
  };
  const io::FormulaRemap other_remap = [&local_transform](std::string_view text) -> std::optional<std::string> {
    parser::FormulaRewriteResult result = parser::rewrite_formula(text, local_transform);
    return result.changed ? std::optional<std::string>(std::move(result.text)) : std::nullopt;
  };
  std::string ext_lst = target.ext_lst_xml();
  if (io::remap_ext_lst_rule_formulas(ext_lst, rule_remap, other_remap)) {
    target.set_ext_lst_xml(std::move(ext_lst));
  }
  // Chart refs are always sheet-qualified, so the unowned policy is the right one.
  chart_ref::rewrite_all(*this, name_transform);
  clip_shared_formula_groups(target, first_row, last_row);

  std::vector<std::string> sheet_texts;
  sheet_texts.reserve(sheets_.size());
  for (const Sheet& sheet : sheets_) {
    sheet_texts.push_back(sheet.name());
  }
  rebuild_conditional_formats(target, rules, sheet_texts);
  rebuild_validations(target, rules);

  target.rotate_rows_in_band(first_row, last_row, band, rotation);
  // A hyperlink maps as a range reference does; one reaching both into and out of the band stays.
  for (Hyperlink& link : target.mutable_hyperlinks()) {
    if (local_transform.straddles_band(link.col, link.last_col)) {
      continue;
    }
    parser::Reference top;
    top.row = link.row;
    top.col = link.col;
    parser::Reference bottom;
    bottom.row = link.last_row;
    bottom.col = link.last_col;
    // Outside the band the pair comes back unchanged, and inside it the rotation always gives a range.
    const auto moved = local_transform.apply_range(top, bottom);
    assert(moved.has_value());
    link.row = moved->first.row;
    link.col = moved->first.col;
    link.last_row = moved->second.row;
    link.last_col = moved->second.col;
  }

  // The retained ranges move cell by cell, as the modelled sqrefs do.
  const io::SqrefRemap remap = [&window](std::vector<MergeRange>& ranges) {
    ranges = rotate_sqref_ranges(ranges, window.first_row, window.last_row, window.band, window.rotation);
  };
  const io::CfSqrefRemap cf_remap = [&window](std::vector<MergeRange>& ranges,
                                              const std::vector<io::X14CfRuleRef>& /*rules*/) {
    ranges = rotated_cf_ranges(ranges, window);
  };
  std::string moved_ext_lst = target.ext_lst_xml();
  if (io::remap_ext_lst_sqrefs(moved_ext_lst, remap, /*clone=*/nullptr, /*translate=*/nullptr,
                               /*removed_groups=*/nullptr, &cf_remap, &remap)) {
    target.set_ext_lst_xml(std::move(moved_ext_lst));
  }
  if (!target.xlsb_tail().empty()) {
    XlsbSheetTail tail = target.xlsb_tail();
    io::xlsb::remap_tail_sqrefs(tail, remap, &cf_remap);
    target.set_xlsb_tail(std::move(tail));
  }

  // A range source on this sheet reads as edited, as any row edit there marks it.
  for (const std::unique_ptr<pivot::PivotCache>& cache : pivot_caches_) {
    if (cache == nullptr) {
      continue;
    }
    const pivot::WorksheetSource& source = cache->worksheet_source();
    if (source.name.empty() && !source.sheet.empty() &&
        detail::find_sheet_index(sheets_, source.sheet) == sheet_index) {
      cache->set_source_clean(false);
    }
  }

  const eval::CellRelocation relocation{static_cast<std::uint16_t>(sheet_index), &relocate_in_window, &window};
  reindex_all_formulas(sheets_, mutator, *this, nullptr, &relocation);
  // A spill the cycle state put back is its own; the rest come back from the snapshot.
  for (std::size_t s = 0; s < sheets_.size(); ++s) {
    std::vector<BlockedSpillFootprint> restored;
    for (const BlockedSpillFootprint& footprint : blocked[s]) {
      if (!anchors_spill(sheets_[s], footprint.anchor_row, footprint.anchor_col)) {
        restored.push_back(footprint);
      }
    }
    if (!restored.empty()) {
      sheets_[s].restore_blocked_spill_footprints(std::move(restored));
    }
  }
  for (const FrozenBlock& block : committed) {
    Sheet& sheet = sheets_[block.cell.sheet_id];
    if (!anchors_spill(sheet, block.cell.row, block.cell.col)) {
      commit_frozen_block(sheet, block);
    }
  }

  // Carried subscriptions land only after every old key is released, so a reused key never loses them.
  for (const std::pair<eval::CellNodeId, eval::HostTouchSet>& touch : touches) {
    host_tokens().release_cell(touch.first);
  }
  for (const std::pair<eval::CellNodeId, eval::HostTouchSet>& touch : touches) {
    if (!touch.second.empty()) {
      eval::CellNodeId moved = touch.first;
      moved.row = window.moved_row(moved.row, moved.col);
      host_tokens().commit_cell(moved, touch.second);
    }
  }
  bump_reference_epoch();
}

}  // namespace formulon
