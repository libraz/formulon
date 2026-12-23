//
// Implementation of `DynamicReadLog`. See `dynamic_read_log.h`.

#include "eval/dynamic_read_log.h"

#include <cassert>
#include <cstdint>
#include <optional>
#include <string>
#include <string_view>
#include <unordered_set>
#include <vector>

#include "eval/array_context.h"
#include "eval/cell_evaluator.h"
#include "eval/host_tokens.h"
#include "eval/spill_committer.h"
#include "eval/volatile_tracker.h"
#include "sheet.h"
#include "workbook.h"

namespace formulon {
namespace eval {

bool DynamicReadLog::observes(CellNodeId cell) const {
  return volatiles_.contains_dynamic_reference(cell) || graph_.has_dynamic_dependencies(cell);
}

void DynamicReadLog::observe(CellNodeId cell, std::uint64_t ordinal, EvaluateCellOptions& opts, const Sheet* sheet) {
  if (!observes(cell)) {
    return;
  }
  // The reader is registered even when it ends up reading nothing, so its
  // learned edges from an earlier recalc are dropped.
  readers_[cell] = static_cast<std::size_t>(ordinal);
  current_ = cell;
  current_ordinal_ = ordinal;
  active_ = true;
  opts.dynamic_read_callback = &DynamicReadLog::record_trampoline;
  opts.dynamic_read_user_data = this;
  if (sheet != nullptr) {
    if (full_capture_) {
      capture_prior(cell, *sheet);
    } else {
      Sheet::CellRead read;
      sheet->read_formula_cell(cell.row, cell.col, read);
      keep_prior_value(cell, read.value());
    }
  }
}

void DynamicReadLog::record(std::string_view sheet, const DeclaredRect& rect) {
  if (!active_) {
    return;
  }
  const std::size_t sheet_id = sheet.empty() ? current_.sheet_id : workbook_.sheet_index_by_name(sheet);
  reads_.push_back(DynamicRead{current_, current_ordinal_, sheet_id, rect});
}

void DynamicReadLog::record_trampoline(void* user_data, std::string_view sheet, const DeclaredRect& rect) {
  static_cast<DynamicReadLog*>(user_data)->record(sheet, rect);
}

void DynamicReadLog::note_commit(CellNodeId cell, std::uint64_t ordinal) {
  assert(!commits_indexed_);
  commit_log_.emplace_back(cell, ordinal);
  if (full_capture_) {
    committed_in_recalc_.push_back(cell);
  }
}

void DynamicReadLog::note_iterative_member(CellNodeId cell, std::uint64_t component) {
  iterative_members_[cell] = static_cast<std::size_t>(component);
}

const DynamicReadLog::PriorValue* DynamicReadLog::find_prior(CellNodeId cell) const {
  if (lent_ != nullptr) {
    if (const PriorValue* lent = lent_->find_prior(cell); lent != nullptr) {
      return lent;
    }
  }
  const auto found = prior_values_.find(cell);
  return found == prior_values_.end() ? nullptr : &found->second;
}

void DynamicReadLog::keep_prior_value(CellNodeId cell, const Value& prior) {
  if (find_prior(cell) != nullptr) {
    return;
  }
  switch (prior.kind()) {
    case ValueKind::Blank:
    case ValueKind::Number:
    case ValueKind::Bool:
    case ValueKind::Error:
    case ValueKind::Picture:
      prior_values_.emplace(cell, PriorValue{prior, {}, workbook_.host_tokens().capture_touches(cell)});
      return;
    case ValueKind::Text: {
      PriorValue& kept = prior_values_
                             .emplace(cell, PriorValue{Value::blank(), std::string(prior.as_text()),
                                                       workbook_.host_tokens().capture_touches(cell)})
                             .first->second;
      kept.value = Value::text(kept.text);
      return;
    }
    default:
      return;
  }
}

void DynamicReadLog::keep_prior_values_fed_by_readers(const std::vector<CellNodeId>& nodes) {
  walk_fed_by_readers(nodes);
}

void DynamicReadLog::walk_fed_by_readers(const std::vector<CellNodeId>& nodes) {
  std::vector<CellNodeId> queue;
  std::unordered_set<CellNodeId, CellNodeIdHash> seen;
  for (const CellNodeId c : nodes) {
    if (observes(c)) {
      queue.push_back(c);
      seen.insert(c);
    }
  }
  for (std::size_t head = 0; head < queue.size(); ++head) {
    const CellNodeId c = queue[head];
    if (c.sheet_id < workbook_.sheet_count()) {
      Sheet::CellRead read;
      workbook_.sheet(c.sheet_id).read_formula_cell(c.row, c.col, read);
      if (read.is_formula()) {
        if (full_capture_) {
          capture_prior(c, workbook_.sheet(c.sheet_id));
        } else {
          keep_prior_value(c, read.value());
        }
      }
    }
    for (const CellNodeId dependent : graph_.dependents(c)) {
      if (sorted_cells_contain(nodes, dependent) && seen.insert(dependent).second) {
        queue.push_back(dependent);
      }
    }
  }
}

bool DynamicReadLog::committed_in_recalc(CellNodeId cell) {
  for (; committed_indexed_ < committed_in_recalc_.size(); ++committed_indexed_) {
    committed_index_.insert(committed_in_recalc_[committed_indexed_]);
  }
  return committed_index_.count(cell) != 0U;
}

void DynamicReadLog::capture_prior(CellNodeId cell, const Sheet& sheet) {
  if (find_prior(cell) != nullptr) {
    return;
  }
  Sheet::CellRead read;
  sheet.read_formula_cell(cell.row, cell.col, read);
  if (!read.is_formula()) {
    return;
  }
  PriorValue& prior = prior_values_.try_emplace(cell).first->second;
  if (committed_in_recalc(cell)) {
    prior.absent = true;
    return;
  }

  const Value cached = read.value();
  if (cached.is_text()) {
    prior.text = std::string(cached.as_text());
    prior.value = Value::text(prior.text);
  } else {
    prior.value = cached;
  }
  prior.error_detail = sheet.error_detail_at(cell.row, cell.col);
  prior.blocked = sheet.blocked_spill_footprint_at(cell.row, cell.col);
  prior.host_touches = workbook_.host_tokens().capture_touches(cell);

  std::vector<Value> cells;
  std::uint32_t rows = 0U;
  std::uint32_t cols = 0U;
  if (sheet.read_spill_region_at_anchor(cell.row, cell.col, prior_arena_, cells, &rows, &cols)) {
    if (prior_arena_.exhausted()) {
      prior.value = Value::error(ErrorCode::Num);
      prior.error_detail.reset();
      prior.blocked.reset();
    } else {
      prior.value = detail::array_value_or_num_error(detail::make_array_value(prior_arena_, rows, cols, cells));
      if (prior.value.is_error() && prior.value.as_error() == ErrorCode::Num) {
        prior.error_detail.reset();
        prior.blocked.reset();
      }
    }
  }
}

void DynamicReadLog::capture_fed_by_readers(const std::vector<CellNodeId>& nodes) {
  walk_fed_by_readers(nodes);
}

void DynamicReadLog::restore_frozen(Workbook& workbook, CellNodeId cell, SpillReleaseCallback release_callback,
                                    void* release_user_data, bool keep_blank) const {
  if (cell.sheet_id >= workbook.sheet_count()) {
    return;
  }
  Sheet& sheet = workbook.sheet(cell.sheet_id);
  const PriorValue* prior = find_prior(cell);
  const bool uncomputed = prior == nullptr || prior->absent || prior->value.is_blank();
  const Value value = !uncomputed ? prior->value : keep_blank ? Value::blank() : Value::number(0.0);
  SpillCommitter committer(&sheet, cell.row, cell.col, release_callback, release_user_data);
  sheet.set_cell_calculated_value(cell.row, cell.col, committer.commit(value));
  if (prior != nullptr && prior->error_detail.has_value()) {
    sheet.set_error_detail(cell.row, cell.col, *prior->error_detail);
  } else {
    sheet.clear_error_detail(cell.row, cell.col);
  }
  if (prior != nullptr && prior->blocked.has_value()) {
    sheet.restore_blocked_spill_footprints({*prior->blocked});
  }
  if (prior != nullptr) {
    publish_host_touches(workbook, cell, prior->host_touches);
  } else {
    publish_host_touches(workbook, cell, {});
  }
}

void DynamicReadLog::restore_frozen_cells(Workbook& workbook, const std::vector<CellNodeId>& cells,
                                          SpillReleaseCallback release_callback, void* release_user_data) const {
  std::vector<CellNodeId> ordered = cells;
  sort_unique_cell_ids(ordered);
  for (const CellNodeId cell : ordered) {
    if (cell.sheet_id >= workbook.sheet_count()) {
      continue;
    }
    Sheet& sheet = workbook.sheet(cell.sheet_id);
    const std::optional<SpillFootprint> current = sheet.committed_spill_footprint_covering(cell.row, cell.col);
    const PriorValue* prior = find_prior(cell);
    const bool is_anchor = current.has_value() && current->anchor_row == cell.row && current->anchor_col == cell.col;
    const bool same_prior_shape = is_anchor && prior != nullptr && !prior->absent && prior->value.is_array() &&
                                  prior->value.as_array_rows() == current->rows &&
                                  prior->value.as_array_cols() == current->cols;
    if (same_prior_shape) {
      continue;
    }
    if (is_anchor) {
      if (release_callback != nullptr) {
        release_callback(release_user_data, sheet, current->anchor_row, current->anchor_col, current->rows,
                         current->cols);
      }
    }
    sheet.clear_spill(cell.row, cell.col);
    sheet.set_cell_calculated_value(cell.row, cell.col, Value::number(0.0));
    sheet.clear_error_detail(cell.row, cell.col);
  }
  for (const CellNodeId cell : ordered) {
    restore_frozen(workbook, cell, release_callback, release_user_data);
  }
}

void DynamicReadLog::restore_prior_values(Workbook& workbook, const std::vector<CellNodeId>& cells) const {
  for (const CellNodeId c : cells) {
    if (c.sheet_id >= workbook.sheet_count()) {
      continue;
    }
    if (const PriorValue* kept = find_prior(c); kept != nullptr) {
      const Value& prior = kept->value;
      Sheet& sheet = workbook.sheet(c.sheet_id);
      sheet.set_cell_calculated_value(c.row, c.col, prior.is_blank() ? Value::number(0.0) : prior);
      sheet.clear_error_detail(c.row, c.col);
    }
  }
}

void DynamicReadLog::restore_prior_touches(Workbook& workbook, const std::vector<CellNodeId>& cells) const {
  for (const CellNodeId cell : cells) {
    const PriorValue* kept = find_prior(cell);
    if (cell.sheet_id < workbook.sheet_count() && kept != nullptr) {
      publish_host_touches(workbook, cell, kept->host_touches);
    }
  }
}

void DynamicReadLog::clear_wave() {
  readers_.clear();
  reads_.clear();
  commit_log_.clear();
  commits_.clear();
  commits_indexed_ = false;
  iterative_members_.clear();
  active_ = false;
}

std::optional<std::uint64_t> DynamicReadLog::commit_ordinal(CellNodeId cell) const {
  if (!commits_indexed_) {
    commits_.reserve(commit_log_.size());
    for (const auto& [committed, ordinal] : commit_log_) {
      commits_[committed] = static_cast<std::size_t>(ordinal);
    }
    commits_indexed_ = true;
  }
  const auto pos = commits_.find(cell);
  if (pos == commits_.end()) {
    return std::nullopt;
  }
  return pos->second;
}

std::optional<std::uint64_t> DynamicReadLog::iterative_component(CellNodeId cell) const {
  const auto pos = iterative_members_.find(cell);
  if (pos == iterative_members_.end()) {
    return std::nullopt;
  }
  return pos->second;
}

}  // namespace eval
}  // namespace formulon
