#include "io/sqref_text.h"

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <string>
#include <string_view>
#include <vector>

#include "io/cell_parser.h"
#include "utils/a1_column.h"
#include "utils/a1_ref.h"

namespace formulon::io {

namespace {

std::string_view DropAnchor(std::string_view s) {
  return !s.empty() && s.front() == '$' ? s.substr(1) : s;
}

/// Whole columns (`B:D`) or whole rows (`2:3`) from the two sides of a colon;
/// `*inverted` reports a right side before the left one.
bool ParseWholeAxis(std::string_view head, std::string_view tail, MergeRange* out, bool* inverted) {
  head = DropAnchor(head);
  tail = DropAnchor(tail);
  std::size_t head_pos = 0;
  std::size_t tail_pos = 0;
  std::uint32_t first = 0;
  std::uint32_t last = 0;
  if (a1::parse_column_letters(head, &head_pos, &first) && head_pos == head.size() &&
      a1::parse_column_letters(tail, &tail_pos, &last) && tail_pos == tail.size()) {
    if (first > Sheet::kMaxCols || last > Sheet::kMaxCols) {
      return false;
    }
    *inverted = last < first;
    *out = {0U, std::min(first, last) - 1U, Sheet::kMaxRows - 1U, std::max(first, last) - 1U};
    return true;
  }
  head_pos = 0;
  tail_pos = 0;
  if (a1::parse_uint(head, &head_pos, &first) && head_pos == head.size() && a1::parse_uint(tail, &tail_pos, &last) &&
      tail_pos == tail.size()) {
    if (first == 0U || last == 0U || first > Sheet::kMaxRows || last > Sheet::kMaxRows) {
      return false;
    }
    *inverted = last < first;
    *out = {std::min(first, last) - 1U, 0U, std::max(first, last) - 1U, Sheet::kMaxCols - 1U};
    return true;
  }
  return false;
}

bool ParseToken(std::string_view token, MergeRange* out, bool* inverted) {
  const std::size_t colon = token.find(':');
  if (colon == std::string_view::npos) {
    *inverted = false;
    return parse_a1_corners(token, token, out);
  }
  const std::string_view head = token.substr(0, colon);
  const std::string_view tail = token.substr(colon + 1U);
  if (ParseWholeAxis(head, tail, out, inverted)) {
    return true;
  }
  std::uint32_t head_row = 0;
  std::uint32_t head_col = 0;
  std::uint32_t tail_row = 0;
  std::uint32_t tail_col = 0;
  if (!a1::parse_a1_ref(head, &head_row, &head_col) || !a1::parse_a1_ref(tail, &tail_row, &tail_col)) {
    return false;
  }
  *inverted = tail_row < head_row || tail_col < head_col;
  return parse_a1_corners(head, tail, out);
}

}  // namespace

bool parse_sqref_token(std::string_view token, MergeRange* out) {
  bool inverted = false;
  return ParseToken(token, out, &inverted);
}

bool parse_sqref_text(std::string_view text, std::vector<MergeRange>& out) {
  std::size_t pos = 0;
  std::string_view token;
  while (next_sqref_token(text, &pos, &token)) {
    MergeRange range;
    if (!parse_sqref_token(token, &range)) {
      return false;
    }
    out.push_back(range);
  }
  return !out.empty();
}

void parse_selection_sqref_text(std::string_view text, std::vector<MergeRange>& out) {
  std::size_t pos = 0;
  std::string_view token;
  while (next_sqref_token(text, &pos, &token)) {
    MergeRange range;
    bool inverted = false;
    if (ParseToken(token, &range, &inverted) && !inverted) {
      out.push_back(range);
    }
  }
}

std::string format_sqref_text(const std::vector<MergeRange>& ranges) {
  std::string out;
  const auto cell = [&out](std::uint32_t row, std::uint32_t col) {
    a1::append_column_letters(out, col);
    out += std::to_string(static_cast<std::uint64_t>(row) + 1U);
  };
  for (const MergeRange& r : ranges) {
    if (!out.empty()) {
      out += ' ';
    }
    cell(r.first_row, r.first_col);
    if (r.first_row != r.last_row || r.first_col != r.last_col) {
      out += ':';
      cell(r.last_row, r.last_col);
    }
  }
  return out;
}

namespace {

// Excel's save order of the four panes.
constexpr std::string_view kSaveOrder[] = {"topLeft", "topRight", "bottomLeft", "bottomRight"};

}  // namespace

void pane_origin(const SheetView& view, std::uint32_t* row, std::uint32_t* col) {
  *row = view.is_frozen() ? view.freeze_rows : 0U;
  *col = view.is_frozen() ? view.freeze_cols : 0U;
  if (view.divides_rows() || view.divides_cols()) {
    (void)a1::parse_a1_ref(view.pane_top_left_cell, row, col);
  }
}

std::vector<ResolvedSelection> resolve_view_selections(const SheetView& view) {
  std::vector<ResolvedSelection> out;
  for (std::string_view pane : kSaveOrder) {
    if (!view.has_pane(pane)) {
      continue;
    }
    ResolvedSelection resolved;
    resolved.pane = pane;
    const SheetSelection* stored = nullptr;
    for (const SheetSelection& selection : view.selections) {
      if (SheetView::pane_key(selection.pane) == pane) {
        stored = &selection;
        break;
      }
    }
    bool has_active = false;
    if (stored != nullptr) {
      parse_selection_sqref_text(stored->sqref, resolved.ranges);
      has_active = a1::parse_a1_ref(stored->active_cell, &resolved.active_row, &resolved.active_col);
    } else if (pane == "bottomRight") {
      pane_origin(view, &resolved.active_row, &resolved.active_col);
      has_active = true;
    } else if (pane != "topLeft") {
      has_active = a1::parse_a1_ref(view.top_left_cell, &resolved.active_row, &resolved.active_col);
    }
    if (resolved.ranges.empty()) {
      resolved.ranges.push_back({resolved.active_row, resolved.active_col, resolved.active_row, resolved.active_col});
    }
    const bool inside = std::any_of(resolved.ranges.begin(), resolved.ranges.end(), [&](const MergeRange& r) {
      return resolved.active_row >= r.first_row && resolved.active_row <= r.last_row &&
             resolved.active_col >= r.first_col && resolved.active_col <= r.last_col;
    });
    if (!has_active || !inside) {
      resolved.active_row = resolved.ranges.front().first_row;
      resolved.active_col = resolved.ranges.front().first_col;
    } else if (stored != nullptr && stored->active_cell_id < resolved.ranges.size()) {
      resolved.active_cell_id = stored->active_cell_id;
    }
    out.push_back(std::move(resolved));
  }
  return out;
}

}  // namespace formulon::io
