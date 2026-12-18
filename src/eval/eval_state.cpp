//
// Implementation of `EvalState`. See `eval_state.h` for the public contract.

#include "eval/eval_state.h"

#include <cassert>
#include <cstdint>
#include <vector>

#include "cell.h"
#include "eval/declared_rect.h"
#include "eval/dep_graph.h"
#include "eval/recalc_engine.h"
#include "sheet.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace eval {

bool EvalState::push_cell(const Sheet* sheet, std::uint32_t row, std::uint32_t col) {
  const CellKey key{sheet, row, col};
  for (const Frame& entry : stack_) {
    if (entry.key == key) {
      return false;
    }
  }
  stack_.push_back(Frame{key, false});
  return true;
}

void EvalState::mark_cycle_through(const Sheet* sheet, std::uint32_t row, std::uint32_t col) noexcept {
  const CellKey key{sheet, row, col};
  for (auto it = stack_.rbegin(); it != stack_.rend(); ++it) {
    it->in_cycle = true;
    if (it->key == key) {
      return;
    }
  }
}

void EvalState::pop_cell(const Sheet* sheet, std::uint32_t row, std::uint32_t col) {
  // The braced initializer is wrapped in an extra pair of parens so the
  // commas inside don't look like argument separators to the `assert`
  // function-like macro.
  const CellKey expected{sheet, row, col};
  assert(!stack_.empty() && stack_.back().key == expected);
  (void)expected;
  stack_.pop_back();
}

const Value* EvalState::lookup_memo(const Sheet* sheet, std::uint32_t row, std::uint32_t col) const noexcept {
  const auto found = memo_.find(CellKey{sheet, row, col});
  if (found == memo_.end()) {
    return nullptr;
  }
  return &found->second;
}

void EvalState::memoize(const Sheet* sheet, std::uint32_t row, std::uint32_t col, Value value) {
  // The memo can outlive the evaluation whose error-origin table a handle indexes.
  value = contain_escape(value).without_error_handle();
  // `unordered_map::operator[]` requires a default-constructible mapped
  // type; `Value`'s default ctor is private. `insert_or_assign` constructs
  // the pair from the supplied Value directly. `Value` is trivially
  // copyable, so no move is needed.
  memo_.insert_or_assign(CellKey{sheet, row, col}, value);
}

void EvalState::observe_reads_of(const Sheet* sheet, std::uint32_t row, std::uint32_t col, std::size_t tag) {
  observing_reads_ = true;
  observed_.insert_or_assign(CellKey{sheet, row, col}, tag);
}

void EvalState::observe_hits(const RecalcEngine* hits, const Workbook* workbook) {
  if (workbook_ != workbook) {
    sheet_ids_.clear();
  }
  cycle_hits_ = hits;
  workbook_ = workbook;
  cycle_hit_ = false;
  observed_ranges_.clear();
}

void EvalState::note_reads(const Sheet* sheet, std::uint32_t first_row, std::uint32_t first_col, std::uint32_t last_row,
                           std::uint32_t last_col) {
  if (first_row == last_row && first_col == last_col) {
    if (const auto found = observed_.find(CellKey{sheet, first_row, first_col}); found != observed_.end()) {
      observed_reads_.push_back(found->second);
    }
  } else {
    // Walk the observed cells instead of scanning the read rectangle.
    for (const auto& [key, tag] : observed_) {
      if (key.sheet == sheet && key.row >= first_row && key.row <= last_row && key.col >= first_col &&
          key.col <= last_col) {
        observed_reads_.push_back(tag);
      }
    }
  }
  auto sheet_id = sheet_ids_.find(sheet);
  if (sheet_id == sheet_ids_.end() && workbook_ != nullptr) {
    for (std::size_t i = 0; i < workbook_->sheet_count(); ++i) {
      if (&workbook_->sheet(i) == sheet) {
        sheet_id = sheet_ids_.emplace(sheet, static_cast<std::uint16_t>(i)).first;
        break;
      }
    }
  }
  const DeclaredRect rect{first_row, last_row, first_col, last_col};
  if (sheet_id != sheet_ids_.end()) {
    if (cycle_hits_ != nullptr && cycle_hits_->cycle_hit_in_range_locked(sheet_id->second, rect)) {
      cycle_hit_ = true;
    }
    if (observing_reads_) {
      observed_ranges_.push_back(ObservedReadRegion{sheet_id->second, rect});
    }
  }
  const std::vector<CellAddress> anchors = sheet->committed_spill_anchors_intersecting(
      first_row, first_col, last_row - first_row + 1U, last_col - first_col + 1U);
  for (const CellAddress anchor : anchors) {
    if (const auto found = observed_.find(CellKey{sheet, anchor.row, anchor.col}); found != observed_.end()) {
      observed_reads_.push_back(found->second);
    }
    if (sheet_id != sheet_ids_.end()) {
      const CellNodeId node{sheet_id->second, anchor.row, anchor.col};
      if (cycle_hits_ != nullptr && cycle_hits_->cycle_hit_locked(node)) {
        cycle_hit_ = true;
      }
      if (observing_reads_) {
        observed_ranges_.push_back(
            ObservedReadRegion{sheet_id->second, DeclaredRect{anchor.row, anchor.row, anchor.col, anchor.col}});
      }
    }
  }
}

}  // namespace eval
}  // namespace formulon
