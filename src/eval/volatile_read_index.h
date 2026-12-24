//
// The volatile chain behind the saved recalculation mark: every volatile cell
// and every formula whose last committed evaluation read a chain cell. Keys
// are ordered per sheet by column then row, so a rectangle test seeks each
// column that holds a key instead of scanning the rectangle or the set.

#ifndef FORMULON_EVAL_VOLATILE_READ_INDEX_H_
#define FORMULON_EVAL_VOLATILE_READ_INDEX_H_

#include <cstddef>
#include <cstdint>
#include <set>
#include <utility>
#include <vector>

#include "eval/declared_rect.h"
#include "eval/dep_graph.h"

namespace formulon {
namespace eval {

class VolatileReadIndex {
 public:
  void insert(CellNodeId cell) {
    if (by_sheet_.size() <= cell.sheet_id) {
      by_sheet_.resize(static_cast<std::size_t>(cell.sheet_id) + 1U);
    }
    by_sheet_[cell.sheet_id].insert(key(cell.col, cell.row));
  }

  void erase(CellNodeId cell) {
    if (cell.sheet_id < by_sheet_.size()) {
      by_sheet_[cell.sheet_id].erase(key(cell.col, cell.row));
    }
  }

  bool contains(CellNodeId cell) const {
    return cell.sheet_id < by_sheet_.size() && by_sheet_[cell.sheet_id].count(key(cell.col, cell.row)) != 0U;
  }

  /// True when a key lies inside `rect` on `sheet_id`.
  bool any_in(std::uint16_t sheet_id, const DeclaredRect& rect) const {
    if (sheet_id >= by_sheet_.size()) {
      return false;
    }
    const std::set<std::uint64_t>& keys = by_sheet_[sheet_id];
    const std::uint64_t last = key(rect.col_last, rect.row_last);
    auto it = keys.lower_bound(key(rect.col_first, rect.row_first));
    while (it != keys.end() && *it <= last) {
      const auto col = static_cast<std::uint32_t>(*it >> 32U);
      const auto row = static_cast<std::uint32_t>(*it);
      if (row >= rect.row_first && row <= rect.row_last) {
        return true;
      }
      it = keys.lower_bound(key(row < rect.row_first ? col : col + 1U, rect.row_first));
    }
    return false;
  }

  template <typename Visit>
  void for_each(Visit&& visit) const {
    for (std::size_t sheet = 0; sheet < by_sheet_.size(); ++sheet) {
      for (const std::uint64_t k : by_sheet_[sheet]) {
        visit(CellNodeId{static_cast<std::uint16_t>(sheet), static_cast<std::uint32_t>(k),
                         static_cast<std::uint32_t>(k >> 32U)});
      }
    }
  }

  /// Moves the keys of `relocation`'s sheet and drops the ones it removes.
  void rekey(const CellRelocation& relocation) {
    if (relocation.sheet_id >= by_sheet_.size() || by_sheet_[relocation.sheet_id].empty()) {
      return;
    }
    std::set<std::uint64_t> moved;
    for (const std::uint64_t k : by_sheet_[relocation.sheet_id]) {
      CellNodeId cell{relocation.sheet_id, static_cast<std::uint32_t>(k), static_cast<std::uint32_t>(k >> 32U)};
      if (relocation.relocate(cell)) {
        moved.insert(key(cell.col, cell.row));
      }
    }
    by_sheet_[relocation.sheet_id] = std::move(moved);
  }

  bool empty() const noexcept {
    for (const std::set<std::uint64_t>& keys : by_sheet_) {
      if (!keys.empty()) {
        return false;
      }
    }
    return true;
  }

  void clear() noexcept { by_sheet_.clear(); }

 private:
  static std::uint64_t key(std::uint32_t col, std::uint32_t row) noexcept {
    return (static_cast<std::uint64_t>(col) << 32U) | row;
  }

  std::vector<std::set<std::uint64_t>> by_sheet_;
};

}  // namespace eval
}  // namespace formulon

#endif  // FORMULON_EVAL_VOLATILE_READ_INDEX_H_
