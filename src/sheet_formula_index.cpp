//
// The formula-cell index of `Sheet`: the ordered set of formula cells kept
// beside the cell store, its range and array-block queries, and its
// rebuild and shift under row and column edits.

#include <cstddef>
#include <cstdint>
#include <iterator>
#include <set>
#include <utility>
#include <vector>

#include "cell.h"
#include "sheet.h"
#include "utils/index_sort.h"

namespace formulon {

bool Sheet::has_formula_cells() const {
  const ReadLock guard(*this);
  return !formula_cells_.empty();
}

namespace {

std::uint64_t formula_cell_key(std::uint32_t row, std::uint32_t col) noexcept {
  return (static_cast<std::uint64_t>(col) << 32U) | row;
}

// Hands `visit(row, col)` every key of `cells` inside the rectangle, column-major: one ordered interval per column,
// seeking to `(col, first_row)`, taking rows up to `last_row`, then seeking straight to the next column.
template <typename Visit>
void walk_formula_cells(const std::set<std::uint64_t>& cells, std::uint32_t first_row, std::uint32_t first_col,
                        std::uint32_t last_row, std::uint32_t last_col, Visit&& visit) {
  auto it = cells.lower_bound(formula_cell_key(first_row, first_col));
  while (it != cells.end()) {
    const auto col = static_cast<std::uint32_t>(*it >> 32U);
    const auto row = static_cast<std::uint32_t>(*it & 0xFFFFFFFFU);
    if (col > last_col) {
      break;
    }
    if (row < first_row) {
      it = cells.lower_bound(formula_cell_key(first_row, col));
      continue;
    }
    if (row > last_row) {
      if (col == last_col) {
        break;
      }
      it = cells.lower_bound(formula_cell_key(first_row, col + 1U));
      continue;
    }
    visit(row, col);
    ++it;
  }
}

}  // namespace

std::vector<CellAddress> Sheet::formula_cells_in(std::uint32_t first_row, std::uint32_t first_col,
                                                 std::uint32_t last_row, std::uint32_t last_col) const {
  std::vector<CellAddress> out;
  if (!rect_in_grid(first_row, first_col, last_row, last_col)) {
    return out;
  }
  const ReadLock guard(*this);
  walk_formula_cells(formula_cells_, first_row, first_col, last_row, last_col,
                     [&out](std::uint32_t row, std::uint32_t col) { out.push_back(CellAddress{row, col}); });
  return out;
}

std::vector<Sheet::FormulaCellRef> Sheet::formula_cell_refs_in(std::uint32_t first_row, std::uint32_t first_col,
                                                               std::uint32_t last_row, std::uint32_t last_col) const {
  std::vector<FormulaCellRef> out;
  if (!rect_in_grid(first_row, first_col, last_row, last_col)) {
    return out;
  }
  const ReadLock guard(*this);
  walk_formula_cells(formula_cells_, first_row, first_col, last_row, last_col,
                     [this, &out](std::uint32_t row, std::uint32_t col) {
                       out.push_back(FormulaCellRef{CellAddress{row, col}, cell_at_locked(row, col)});
                     });
  return out;
}

std::vector<MergeRange> Sheet::array_blocks_in(std::uint32_t last_row, std::uint32_t last_col) const {
  std::vector<MergeRange> out;
  if (!rect_in_grid(0U, 0U, last_row, last_col)) {
    return out;
  }
  const auto block_at = [&out](std::uint32_t row, std::uint32_t col, const Cell& anchor) {
    if (anchor.array_block_rows != 0U) {
      out.push_back(MergeRange{row, col, row + anchor.array_block_rows - 1U, col + anchor.array_block_cols - 1U});
    }
  };
  {
    const ReadLock guard(*this);
    // A sheet with fewer formulas than stored rows is read through the formula index, already in order; a denser one
    // by one walk of its rows, which spares a row lookup per formula.
    if (formula_cells_.size() < rows_.size()) {
      auto it = formula_cells_.begin();
      while (it != formula_cells_.end()) {
        const auto col = static_cast<std::uint32_t>(*it >> 32U);
        const auto row = static_cast<std::uint32_t>(*it & 0xFFFFFFFFU);
        if (col > last_col) {
          break;
        }
        if (row > last_row) {
          it = formula_cells_.lower_bound(formula_cell_key(0U, col + 1U));
          continue;
        }
        if (const Cell* anchor = cell_at_locked(row, col); anchor != nullptr) {
          block_at(row, col, *anchor);
        }
        ++it;
      }
      return out;
    }
    for (const auto& [row, cells] : rows_) {
      if (row > last_row) {
        continue;
      }
      for (const RowCells::Entry& entry : cells.entries_in(0U, last_col + 1ULL)) {
        if (!entry.cell.formula_text.empty()) {
          block_at(row, entry.col, entry.cell);
        }
      }
    }
  }
  sort_by_index(out, [](const MergeRange& lhs, const MergeRange& rhs) {
    return lhs.first_col != rhs.first_col ? lhs.first_col < rhs.first_col : lhs.first_row < rhs.first_row;
  });
  return out;
}

void Sheet::index_formula_cell_locked(std::uint32_t row, std::uint32_t col, bool has_formula) {
  if (has_formula) {
    formula_cells_.insert(formula_cell_key(row, col));
  } else {
    formula_cells_.erase(formula_cell_key(row, col));
  }
}

void Sheet::rebuild_formula_index_locked() {
  formula_cells_.clear();
  for (const auto& [row, cells] : rows_) {
    for (const auto& [col, cell] : cells) {
      if (!cell.formula_text.empty()) {
        formula_cells_.insert(formula_cell_key(row, col));
      }
    }
  }
}

void Sheet::shift_formula_index_locked(const StructuralEdit& edit) {
  using Index = std::set<std::uint64_t>;
  const auto key_row = [](std::uint64_t key) { return static_cast<std::uint32_t>(key & 0xFFFFFFFFU); };
  const auto key_col = [](std::uint64_t key) { return static_cast<std::uint32_t>(key >> 32U); };
  // Moves one key, or drops it when the edit removes its cell; `after` is the key that followed it.
  const auto move_key = [&](Index::iterator at, Index::iterator after) {
    Index::node_type node = formula_cells_.extract(at);
    std::uint32_t row = key_row(node.value());
    std::uint32_t col = key_col(node.value());
    if (!shift_cell(edit, row, col)) {
      return after;
    }
    node.value() = formula_cell_key(row, col);
    return formula_cells_.insert(after, std::move(node));
  };
  // A run that keeps its order under the shift moves in place, each key landing just before its old successor: a
  // delete walks it upwards and an insert downwards, so no key lands on one that has not moved yet.
  const auto shift_run = [&](Index::iterator first, Index::iterator last) {
    std::size_t count = static_cast<std::size_t>(std::distance(first, last));
    if (edit.is_delete) {
      for (Index::iterator it = first; count != 0U; --count) {
        const Index::iterator after = std::next(it);
        (void)move_key(it, after);
        it = after;
      }
    } else {
      for (Index::iterator it = last; count != 0U; --count) {
        it = move_key(std::prev(it), it);
      }
    }
  };
  if (edit.row_axis) {
    // Each column's keys from row `index` on (the band's columns only, for a band edit).
    const std::uint32_t last_col = edit.band.has_value() ? edit.band->last : kMaxCols - 1U;
    auto it = formula_cells_.lower_bound(formula_cell_key(0U, edit.band.has_value() ? edit.band->first : 0U));
    while (it != formula_cells_.end() && key_col(*it) <= last_col) {
      const std::uint32_t col = key_col(*it);
      const Index::iterator end = formula_cells_.lower_bound(formula_cell_key(0U, col + 1U));
      shift_run(formula_cells_.lower_bound(formula_cell_key(edit.index, col)), end);
      it = end;
    }
    return;
  }
  if (!edit.band.has_value()) {
    shift_run(formula_cells_.lower_bound(formula_cell_key(0U, edit.index)), formula_cells_.end());
    return;
  }
  // A band of rows moving across columns interleaves with the rows that stay, so its keys all leave before any lands.
  std::vector<Index::node_type> moving;
  for (auto it = formula_cells_.lower_bound(formula_cell_key(0U, edit.index)); it != formula_cells_.end();) {
    const auto next = std::next(it);
    const std::uint32_t row = key_row(*it);
    if (row >= edit.band->first && row <= edit.band->last) {
      moving.push_back(formula_cells_.extract(it));
    }
    it = next;
  }
  for (Index::node_type& node : moving) {
    std::uint32_t row = key_row(node.value());
    std::uint32_t col = key_col(node.value());
    if (shift_cell(edit, row, col)) {
      node.value() = formula_cell_key(row, col);
      formula_cells_.insert(std::move(node));
    }
  }
}

}  // namespace formulon
