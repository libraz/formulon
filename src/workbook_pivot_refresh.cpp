// @size-budget: 8 KB
//
// `Workbook::refresh_pivot_cache`: Excel's Refresh of a worksheet-source
// pivot cache.
//
// The refresh runs in two phases. The first writes nothing: it resolves and
// reads the source, builds the new cache apart from the old one, and
// evaluates and lays out a remapped copy of every dependent pivot against it,
// so any error surfaces before a change. The second swaps the cache and the
// definitions in and projects each report, blocking one whose new range is
// occupied.

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <memory>
#include <mutex>
#include <optional>
#include <string>
#include <string_view>
#include <unordered_map>
#include <utility>
#include <vector>

#include "eval/eval_profile_scope.h"
#include "eval/pivot_formula.h"
#include "eval/recalc_engine.h"
#include "eval/text_format/display_text.h"
#include "merge_range.h"
#include "parser/token.h"
#include "parser/tokenizer.h"
#include "pivot/field_grouping.h"
#include "pivot/field_remap.h"
#include "pivot/filter_engine.h"
#include "pivot/pivot_cache.h"
#include "pivot/pivot_evaluator.h"
#include "pivot/pivot_layout.h"
#include "pivot/pivot_locale.h"
#include "pivot/pivot_refresh.h"
#include "pivot/pivot_source.h"
#include "pivot/pivot_table.h"
#include "sheet.h"
#include "style_resolve.h"
#include "styles.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "utils/index_sort.h"
#include "utils/resource_budget.h"
#include "utils/status_macros.h"
#include "value.h"
#include "workbook.h"
#include "workbook_internal.h"

namespace formulon {
namespace {

// The source rectangle's header text, values, date marks and number formats.
// A merged cell other than its top-left reads as blank.
pivot::RefreshSource read_source(const Workbook& wb, const Sheet& sheet, const MergeRange& rect) {
  pivot::RefreshSource source;
  source.columns = rect.last_col - rect.first_col + 1U;
  source.rows = rect.last_row - rect.first_row;
  // Row-major over `rect`, header row included; empty when no merge reaches it.
  std::vector<bool> covered_mask;
  for (const MergeRange& raw : sheet.merges()) {
    const MergeRange merge = normalized(raw);
    if (!intersects(merge, rect)) {
      continue;
    }
    if (covered_mask.empty()) {
      covered_mask.assign(static_cast<std::size_t>(rect.last_row - rect.first_row + 1U) * source.columns, false);
    }
    const std::uint32_t top = std::max(merge.first_row, rect.first_row);
    const std::uint32_t bottom = std::min(merge.last_row, rect.last_row);
    const std::uint32_t left = std::max(merge.first_col, rect.first_col);
    const std::uint32_t right = std::min(merge.last_col, rect.last_col);
    for (std::uint32_t row = top; row <= bottom; ++row) {
      for (std::uint32_t col = left; col <= right; ++col) {
        if (row != merge.first_row || col != merge.first_col) {
          covered_mask[static_cast<std::size_t>(row - rect.first_row) * source.columns + (col - rect.first_col)] = true;
        }
      }
    }
  }
  const auto covered = [&covered_mask, &rect, columns = source.columns](std::uint32_t row, std::uint32_t col) {
    return !covered_mask.empty() &&
           covered_mask[static_cast<std::size_t>(row - rect.first_row) * columns + (col - rect.first_col)];
  };
  const StylesTable& styles = wb.styles();
  const ExcelProfile profile = wb.excel_profile();
  std::unordered_map<std::uint32_t, bool> date_format_of;
  const auto xf_of = [&](std::uint32_t row, std::uint32_t col) -> const CellXf* {
    if (styles.cell_xfs.empty()) {
      return nullptr;
    }
    const std::uint32_t index = select_effective_xf(sheet, row, col).xf_index;
    return &styles.cell_xfs[index < styles.cell_xfs.size() ? index : 0U];
  };

  source.headers.reserve(source.columns);
  for (std::uint32_t col = rect.first_col; col <= rect.last_col; ++col) {
    source.headers.push_back(covered(rect.first_row, col)
                                 ? std::string()
                                 : text_format::format_cell_for_display(wb, sheet, rect.first_row, col).text);
  }
  source.num_fmt_ids.assign(source.columns, 0U);
  std::vector<bool> fmt_seen(source.columns, false);
  std::vector<bool> fmt_mixed(source.columns, false);
  source.cells.reserve(static_cast<std::size_t>(source.rows) * source.columns);
  for (std::uint32_t row = rect.first_row + 1U; row <= rect.last_row && rect.last_row > rect.first_row; ++row) {
    for (std::uint32_t col = rect.first_col; col <= rect.last_col; ++col) {
      const std::size_t c = col - rect.first_col;
      Value value = covered(row, col) ? Value::blank() : sheet.resolve_cell_value(row, col);
      if (value.is_text()) {
        source.text.emplace_back(value.as_text());
        value = Value::text(source.text.back());
      } else if (!value.is_number() && !value.is_boolean() && !value.is_error() && !value.is_picture()) {
        value = Value::blank();
      }
      const CellXf* xf = xf_of(row, col);
      const std::uint32_t fmt = xf == nullptr ? 0U : static_cast<std::uint32_t>(xf->num_fmt_id);
      if (!fmt_seen[c]) {
        fmt_seen[c] = true;
        source.num_fmt_ids[c] = fmt;
      } else if (source.num_fmt_ids[c] != fmt) {
        fmt_mixed[c] = true;
      }
      bool is_date = false;
      if (value.is_number() && xf != nullptr) {
        auto it = date_format_of.find(fmt);
        if (it == date_format_of.end()) {
          it = date_format_of.emplace(fmt, detail::cell_is_date_value(styles, xf, profile, value)).first;
        }
        is_date = it->second;
      }
      source.cells.push_back(value);
      source.cell_is_date.push_back(is_date);
    }
  }
  for (std::size_t c = 0; c < source.columns; ++c) {
    if (fmt_mixed[c]) {
      source.num_fmt_ids[c] = 0U;
    }
  }
  return source;
}

// `formula` with every reference to a field named in `dropped` spelled `#NAME?`.
std::string name_dropped_fields(const std::string& formula, const std::vector<std::string>& dropped) {
  parser::Tokenizer tokenizer(formula);
  std::string out;
  std::size_t done = 0;
  for (const parser::Token& token : tokenizer.tokens()) {
    if (token.kind != parser::TokenKind::Ident && token.kind != parser::TokenKind::SheetName) {
      continue;
    }
    const std::string_view name = token.kind == parser::TokenKind::SheetName ? token.text : token.lexeme;
    bool gone = false;
    for (const std::string& field : dropped) {
      gone = gone || pivot::same_header(name, field);
    }
    if (!gone) {
      continue;
    }
    const auto start = static_cast<std::size_t>(token.lexeme.data() - formula.data());
    out.append(formula, done, start - done);
    out.append("#NAME?");
    done = start + token.lexeme.size();
  }
  out.append(formula, done, std::string::npos);
  return out;
}

}  // namespace

void Workbook::request_pivot_refresh_on_load() noexcept {
  pivot_refresh_on_load_pending_ = std::any_of(pivot_caches_.begin(), pivot_caches_.end(), [](const auto& cache) {
    return cache != nullptr && cache->refresh_on_load();
  });
}

void Workbook::refresh_pivot_caches_pending_on_load(const eval::FunctionRegistry& registry) {
  // Cleared first: the refresh itself enters ensure_calculated.
  pivot_refresh_on_load_pending_ = false;
  std::vector<std::uint32_t> cache_ids;
  for (const auto& cache : pivot_caches_) {
    if (cache != nullptr && cache->refresh_on_load()) {
      cache_ids.push_back(cache->cache_id());
    }
  }
  for (const std::uint32_t cache_id : cache_ids) {
    // A failed refresh leaves the cache as stored, as Excel still opens the file.
    (void)refresh_pivot_cache(cache_id, registry, PivotRefreshTrigger::kOpen);
  }
}

Expected<void, Error> Workbook::refresh_pivot_cache(std::uint32_t cache_id, const eval::FunctionRegistry& registry) {
  return refresh_pivot_cache(cache_id, registry, PivotRefreshTrigger::kCommand);
}

Expected<void, Error> Workbook::refresh_pivot_cache(std::uint32_t cache_id, const eval::FunctionRegistry& registry,
                                                    PivotRefreshTrigger trigger) {
  const std::size_t slot = detail::pivot_cache_slot(pivot_caches_, cache_id);
  if (slot == pivot_caches_.size()) {
    return detail::unknown_pivot_cache(cache_id);
  }
  RETURN_IF_ERROR(ensure_calculated(registry));
  const pivot::PivotCache& old = *pivot_caches_[slot];
  ASSIGN_OR_RETURN(const pivot::WorksheetSourceRange range, pivot::resolve_worksheet_source(*this, old));
  const MergeRange rect = range.rect;
  const std::uint64_t record_cells = static_cast<std::uint64_t>(rect.last_row - rect.first_row) *
                                     static_cast<std::uint64_t>(rect.last_col - rect.first_col + 1U);
  if (record_cells > kMaxPivotCacheRecordCells) {
    return make_error(FormulonErrorCode::kSecurityResourceLimit, "The pivot cache source exceeds the record cell limit",
                      limit_context("pivot_cache_record_cells", record_cells, kMaxPivotCacheRecordCells));
  }

  const eval::ScopedEvalProfile profile_scope(excel_profile_, text_index_unit());
  const pivot::RefreshSource source = read_source(*this, sheets_[range.sheet], rect);
  pivot::RefreshContext context;
  context.axis_fields.assign(old.fields().size(), false);
  for (const pivot::PivotTable* table : pivots_of_cache(cache_id)) {
    for (std::size_t f = 0; f < table->fields().size() && f < context.axis_fields.size(); ++f) {
      context.axis_fields[f] = context.axis_fields[f] || pivot::is_item_axis(table->fields()[f].axis);
    }
  }
  context.blank_header_word = pivot::blank_header_field_word(excel_profile_);
  context.picture_word = pivot::picture_item_word(excel_profile_);
  context.profile = excel_profile_;
  context.date1904 = date1904_;
  ASSIGN_OR_RETURN(pivot::RefreshPlan plan, pivot::build_refreshed_cache(old, source, context));

  // A calculated field naming a field the source lost names `#NAME?` instead.
  std::vector<std::string> dropped;
  for (std::size_t i = 0; i < old.fields().size(); ++i) {
    if (!plan.remap.fields[i].has_value() && old.fields()[i].is_database_field) {
      dropped.push_back(old.fields()[i].name);
    }
  }
  if (!dropped.empty()) {
    for (pivot::PivotCacheField& field : plan.cache.mutable_fields()) {
      if (field.formula.has_value()) {
        field.formula = name_dropped_fields(*field.formula, dropped);
      }
    }
  }
  pivot::materialize_group_fields(plan.cache, date1904_);

  // Phase 1: lay every dependent pivot out against the new cache, writing nothing.
  struct Planned {
    std::size_t sheet = 0;
    std::size_t pivot = 0;
    std::unique_ptr<pivot::PivotTable> table;
    detail::PivotReportPlan report;
  };
  std::vector<Planned> planned;
  for (std::size_t s = 0; s < sheets_.size(); ++s) {
    const std::vector<std::unique_ptr<pivot::PivotTable>>& tables = sheets_[s].pivot_tables();
    for (std::size_t p = 0; p < tables.size(); ++p) {
      if (tables[p] != nullptr && tables[p]->pivot_cache_id() == cache_id) {
        std::unique_ptr<pivot::PivotTable> copy = tables[p]->clone();
        pivot::remap_table(*copy, plan.cache, plan.remap);
        pivot::discard_date_filters_on_non_date_fields(*copy, plan.cache);
        pivot::clear_derived_state(*copy);
        planned.push_back(Planned{s, p, std::move(copy), detail::PivotReportPlan{}});
      }
    }
  }
  // The first pivot placing a calculated item's field fixes its area position.
  for (auto it = planned.rbegin(); it != planned.rend(); ++it) {
    pivot::place_calculated_item_areas(plan.cache, *it->table);
  }
  const pivot::PivotLayoutOptions options = pivot::pivot_layout_options_for(excel_profile_);
  eval::PivotFormulaEvaluator formulas;
  // The plans are what projection would compute: nothing below changes a definition, the cache, the styles' number
  // formats or the evaluation context before each report is projected.
  for (Planned& entry : planned) {
    ASSIGN_OR_RETURN(auto result, pivot::evaluate(*entry.table, plan.cache, options,
                                                  pivot::PivotFilterEnv{pinned_now(), date1904_, &styles_, &formulas}));
    entry.table->set_last_result(std::move(result));
    ASSIGN_OR_RETURN(auto cells, pivot::layout(*entry.table, *entry.table->last_result(), options));
    entry.report = detail::plan_from_layout(*entry.table, std::move(cells));
  }

  // Phase 2: swap the cache and the definitions in, then project every report. A report whose new range meets
  // another pivot's current range or any other occupant is blocked; which one blocks depends on position only.
  pivot_caches_[slot] = std::make_unique<pivot::PivotCache>(std::move(plan.cache));
  pivot_caches_[slot]->mark_records_from_source();
  const bool reuse_plans = detail::cache_can_reevaluate(*pivot_caches_[slot]);
  for (Planned& entry : planned) {
    pivot::PivotTable& table = *sheets_[entry.sheet].mutable_pivot_tables()[entry.pivot];
    // The copy is a clone, whose runtime id is zero; the table stays the same pivot.
    const std::uint32_t runtime_id = table.runtime_id().value();
    table = std::move(*entry.table);
    table.runtime_id().assign(runtime_id);
    // The copy's derived state was cleared before it was planned; a reused plan keeps the result it published.
    if (!reuse_plans) {
      pivot::clear_derived_state(table);
    }
  }
  // Creation order decides which of two colliding reports renders: the earlier-created one projects first.
  const auto earlier = [&](std::uint32_t a, std::uint32_t b) {
    const Planned& x = planned[a];
    const Planned& y = planned[b];
    if (x.sheet != y.sheet) {
      return x.sheet < y.sheet;
    }
    const std::vector<std::unique_ptr<pivot::PivotTable>>& tables = sheets_[x.sheet].pivot_tables();
    return detail::created_before(*tables[x.pivot], x.pivot, *tables[y.pivot], y.pivot);
  };
  std::vector<std::uint32_t> order;
  sorted_index_order(order, static_cast<std::uint32_t>(planned.size()), make_index_less(earlier));
  for (const std::uint32_t index : order) {
    const Planned& entry = planned[index];
    pivot::PivotTable& table = *sheets_[entry.sheet].mutable_pivot_tables()[entry.pivot];
    const auto projected = [&]() -> Expected<void, Error> {
      if (!reuse_plans) {
        return project_pivot(entry.sheet, entry.pivot, ReportPlacement::kBlock);
      }
      std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
      return project_planned_pivot_locked(entry.sheet, entry.pivot, ReportPlacement::kBlock, entry.report);
    }();
    if (!projected) {
      table.set_projection_pending(true);
    } else if (!table.blocked().has_value()) {
      pivot::drop_derived_location(table);
    }
  }
  (void)settle_blocked_pivots();
  if (trigger == PivotRefreshTrigger::kOpen) {
    mark_all_formulas_dirty();
  } else {
    mark_pivot_data_readers_dirty();
  }
  return Expected<void, Error>::Ok();
}

}  // namespace formulon
