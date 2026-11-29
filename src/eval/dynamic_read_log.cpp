//
// Implementation of `DynamicReadLog`. See `dynamic_read_log.h`.

#include "eval/dynamic_read_log.h"

#include <cstdint>
#include <optional>
#include <string>
#include <string_view>
#include <unordered_set>
#include <vector>

#include "eval/cell_evaluator.h"
#include "eval/host_tokens.h"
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
    Sheet::CellRead read;
    sheet->read_formula_cell(cell.row, cell.col, read);
    keep_prior_value(cell, read.value());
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
  commits_[cell] = static_cast<std::size_t>(ordinal);
}

void DynamicReadLog::note_iterative_member(CellNodeId cell, std::uint64_t component) {
  iterative_members_[cell] = static_cast<std::size_t>(component);
}

void DynamicReadLog::keep_prior_value(CellNodeId cell, const Value& prior) {
  if (prior_values_.count(cell) != 0U) {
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

void DynamicReadLog::keep_prior_values_fed_by_readers(const std::unordered_set<CellNodeId, CellNodeIdHash>& nodes) {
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
        keep_prior_value(c, read.value());
      }
    }
    for (const CellNodeId dependent : graph_.dependents_of_ref(c)) {
      if (nodes.count(dependent) != 0U && seen.insert(dependent).second) {
        queue.push_back(dependent);
      }
    }
  }
}

void DynamicReadLog::restore_prior_values(Workbook& workbook, const std::vector<CellNodeId>& cells) const {
  for (const CellNodeId c : cells) {
    if (c.sheet_id >= workbook.sheet_count()) {
      continue;
    }
    const auto kept = prior_values_.find(c);
    if (kept != prior_values_.end()) {
      const Value& prior = kept->second.value;
      Sheet& sheet = workbook.sheet(c.sheet_id);
      sheet.set_cell_cached_value(c.row, c.col, prior.is_blank() ? Value::number(0.0) : prior);
      sheet.clear_error_detail(c.row, c.col);
    }
  }
}

void DynamicReadLog::restore_prior_touches(Workbook& workbook, const std::vector<CellNodeId>& cells) const {
  for (const CellNodeId cell : cells) {
    const auto kept = prior_values_.find(cell);
    if (cell.sheet_id < workbook.sheet_count() && kept != prior_values_.end()) {
      publish_host_touches(workbook, cell, kept->second.host_touches);
    }
  }
}

void DynamicReadLog::clear_wave() {
  readers_.clear();
  reads_.clear();
  commits_.clear();
  iterative_members_.clear();
  active_ = false;
}

std::optional<std::uint64_t> DynamicReadLog::commit_ordinal(CellNodeId cell) const {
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
