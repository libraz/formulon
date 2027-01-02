// @size-budget: 20 KB
//
// `Workbook::show_pivot_details`: Excel's Show Details on a pivot value cell.
// The records are selected and ordered before anything is mutated; the new
// sheet is then appended, filled, given its table, and moved in front of the
// pivot's sheet.

#include <cstddef>
#include <cstdint>
#include <map>
#include <memory>
#include <mutex>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "drawing/slicer_edit.h"
#include "eval/eval_profile_scope.h"
#include "eval/pivot_formula.h"
#include "eval/recalc_engine.h"
#include "io/ooxml_defs.h"
#include "io/xlsb/pivot_part_plan.h"
#include "io/xml_utils.h"
#include "new_workbook_defaults.h"
#include "pivot/calculated.h"
#include "pivot/field_grouping.h"
#include "pivot/field_remap.h"
#include "pivot/filter_engine.h"
#include "pivot/pivot_cache.h"
#include "pivot/pivot_evaluator.h"
#include "pivot/pivot_index.h"
#include "pivot/pivot_layout.h"
#include "pivot/pivot_locale.h"
#include "pivot/pivot_refresh.h"
#include "pivot/pivot_result.h"
#include "pivot/pivot_table.h"
#include "pivot/record_access.h"
#include "pivot/value_order.h"
#include "pugixml.hpp"
#include "sheet.h"
#include "sheet_index_error.h"
#include "sheet_name.h"
#include "styles.h"
#include "table.h"
#include "utils/a1_ref.h"
#include "utils/date_time.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "utils/index_sort.h"
#include "utils/status_macros.h"
#include "value.h"
#include "workbook.h"
#include "workbook_internal.h"

namespace formulon {
namespace {

using ItemRank = std::map<pivot::ItemIdentity, std::size_t, pivot::ItemIdentityLess>;

constexpr std::string_view kDetailTableStyle = "TableStyleMedium9";

bool record_on_path(const pivot::PivotCache& cache, const pivot::PivotCacheRecord& record,
                    const std::vector<pivot::PivotItemRef>& items, bool date1904) {
  for (const pivot::PivotItemRef& item : items) {
    if (!pivot::same_identity(pivot::axis_cell_identity(cache, record, item.field_index, date1904),
                              pivot::ItemIdentity{item.identity, item.is_date})) {
      return false;
    }
  }
  return true;
}

/// Identities of the axis nodes `depth` levels down, in display order.
void collect_level(const std::vector<pivot::AxisHierarchyNode>& nodes, std::size_t depth,
                   std::vector<pivot::ItemIdentity>& out) {
  for (const pivot::AxisHierarchyNode& node : nodes) {
    if (depth > 0U) {
      collect_level(node.children, depth - 1U, out);
    } else if (node.identity.has_value()) {
      out.push_back(pivot::ItemIdentity{*node.identity, node.identity_is_date});
    }
  }
}

/// Display position of field `field`'s value in each record of `records`.
/// `axis` is the evaluated axis the field sits on, at `depth`; `date1904` is the workbook epoch.
std::vector<std::size_t> display_ranks(const pivot::PivotTable& table, const pivot::PivotCache& cache,
                                       std::uint32_t field, const std::vector<pivot::AxisHierarchyNode>& axis,
                                       std::size_t depth, const std::vector<std::size_t>& records, bool date1904) {
  const pivot::PivotField* spec = field < table.fields().size() ? &table.fields()[field] : nullptr;
  ItemRank rank;
  if (spec != nullptr && spec->sort.manual) {
    for (std::size_t i = 0; i < spec->items.size(); ++i) {
      if (std::optional<pivot::ItemIdentity> key = pivot::pivot_item_identity(cache, field, spec->items[i])) {
        rank.emplace(std::move(*key), i);
      }
    }
    // Values `items` never lists follow in source first-appearance order.
    std::size_t next = spec->items.size();
    for (const std::size_t r : records) {
      if (rank.emplace(pivot::axis_cell_identity(cache, cache.records()[r], field, date1904), next).second) {
        ++next;
      }
    }
  } else {
    ItemRank labels;
    for (const std::size_t r : records) {
      labels.emplace(pivot::axis_cell_identity(cache, cache.records()[r], field, date1904), 0U);
    }
    std::size_t position = 0;
    for (auto& entry : labels) {
      entry.second = position++;
    }
    if (spec != nullptr && !spec->sort.by_field.empty()) {
      // A value-sorted field ranks as the evaluated axis shows it; items it no longer shows follow by label.
      std::vector<pivot::ItemIdentity> shown;
      collect_level(axis, depth, shown);
      for (const pivot::ItemIdentity& identity : shown) {
        rank.emplace(identity, rank.size());
      }
      const std::size_t base = rank.size();
      for (const auto& entry : labels) {
        rank.emplace(entry.first, base + entry.second);
      }
    } else {
      const bool ascending = spec == nullptr || spec->sort.ascending;
      for (const auto& entry : labels) {
        rank.emplace(entry.first, ascending ? entry.second : labels.size() - 1U - entry.second);
      }
    }
  }
  std::vector<std::size_t> out;
  out.reserve(records.size());
  for (const std::size_t r : records) {
    out.push_back(rank.find(pivot::axis_cell_identity(cache, cache.records()[r], field, date1904))->second);
  }
  return out;
}

}  // namespace

Expected<void, Error> Workbook::check_show_pivot_details(std::size_t sheet, std::size_t pivot) const {
  RETURN_IF_ERROR(check_pivot_slot(sheet, pivot));
  const pivot::PivotTable& table = *sheets_[sheet].pivot_tables()[pivot];
  if (!table.enable_drill()) {
    return make_error(FormulonErrorCode::kPreconditionFailed, "The pivot disables drill-down");
  }
  const pivot::PivotCache* cache = find_pivot_cache(table.pivot_cache_id());
  if (cache == nullptr) {
    return make_error(FormulonErrorCode::kEvalPivotMissing, "pivot cache not found",
                      "cache_id=" + std::to_string(table.pivot_cache_id()));
  }
  if (pivot::cache_refuses_relayout(*cache)) {
    return make_error(FormulonErrorCode::kPreconditionFailed, pivot::kRelayoutRefusal,
                      "sheet=" + std::to_string(sheet) + " pivot=" + std::to_string(pivot));
  }
  return Expected<void, Error>::Ok();
}

Expected<std::size_t, Error> Workbook::show_pivot_details(std::size_t sheet, std::size_t pivot, std::uint32_t row,
                                                          std::uint32_t col) {
  RETURN_IF_ERROR(check_show_pivot_details(sheet, pivot));
  const pivot::PivotTable& table = *sheets_[sheet].pivot_tables()[pivot];
  const pivot::PivotCache* cache = find_pivot_cache(table.pivot_cache_id());

  std::vector<std::size_t> records;
  std::vector<std::vector<std::size_t>> keys;
  {
    // Evaluation, selection and order collate items under the workbook's profile.
    const eval::ScopedEvalProfile profile_scope(excel_profile_, text_index_unit());
    const pivot::PivotLayoutOptions options = pivot::pivot_layout_options_for(excel_profile_, text_index_unit());
    // Calculated fields and items are evaluated through the formula host.
    eval::PivotFormulaEvaluator formulas;
    pivot::PivotFilterEnv env{pinned_now_, date1904_, &styles_, &formulas};
    if (!env.pinned_now.has_value()) {
      env.pinned_now = date_time::host_civil_time();
    }
    std::shared_ptr<const pivot::PivotResult> result = table.last_result();
    if (!result) {
      ASSIGN_OR_RETURN(auto evaluated, pivot::evaluate(table, *cache, options, env));
      table.set_last_result(std::move(evaluated));
      result = table.last_result();
    }
    ASSIGN_OR_RETURN(auto path, pivot::cell_item_path(table, *result, options, row, col));
    const pivot::PreparedRecordFilter filter(table, *cache, env);
    for (std::size_t r = 0; r < cache->records().size(); ++r) {
      const pivot::PivotCacheRecord& record = cache->records()[r];
      if (filter.passes(record) && record_on_path(*cache, record, path.row_items, date1904_) &&
          record_on_path(*cache, record, path.col_items, date1904_)) {
        records.push_back(r);
      }
    }
    const auto add_axis_keys = [&](const std::vector<std::uint32_t>& order,
                                   const std::vector<pivot::AxisHierarchyNode>& axis) {
      for (std::size_t depth = order.size(); depth-- > 0U;) {
        keys.push_back(display_ranks(table, *cache, order[depth], axis, depth, records, date1904_));
      }
    };
    add_axis_keys(table.row_field_order(), result->rows);
    add_axis_keys(table.col_field_order(), result->cols);
  }
  const auto key_less = [&keys](std::uint32_t lhs, std::uint32_t rhs) {
    for (const std::vector<std::size_t>& key : keys) {
      if (key[lhs] != key[rhs]) {
        return key[lhs] < key[rhs];
      }
    }
    return false;
  };
  std::vector<std::uint32_t> order;
  sorted_index_order(order, static_cast<std::uint32_t>(records.size()), make_index_less(key_less));

  std::vector<std::size_t> columns;
  for (std::size_t f = 0; f < cache->fields().size(); ++f) {
    if (cache->fields()[f].is_database_field) {
      columns.push_back(f);
    }
  }

  const NewWorkbookDefaults& defaults = new_workbook_defaults(excel_profile_.locale);
  const std::string name = next_default_sheet_name();

  TableMetadata detail;
  detail.name = next_default_table_name(defaults.table_word);
  detail.display_name = detail.name;
  detail.ref = "A1:";
  a1::append_a1(detail.ref, static_cast<std::uint32_t>(records.size()),
                static_cast<std::uint32_t>(columns.empty() ? 0U : columns.size() - 1U));
  detail.totals_row_shown = false;
  for (const std::size_t f : columns) {
    TableColumn column;
    column.name = cache->fields()[f].name;
    detail.columns.push_back(std::move(column));
  }
  detail.style_info.present = true;
  detail.style_info.name = std::string(kDetailTableStyle);
  detail.style_info.show_row_stripes = true;

  ASSIGN_OR_RETURN(std::string book_views,
                   book_views_after_move(static_cast<std::uint32_t>(sheet_count()), static_cast<std::uint32_t>(sheet)));

  // Mutation starts here.
  auto added = add_sheet_entered(name);
  if (!added) {
    return std::move(added.error());
  }
  const std::size_t appended = sheet_count() - 1U;
  detail.sheet_index = appended;
  if (auto made = add_table(std::move(detail)); !made) {
    std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
    remove_sheet_locked(static_cast<std::uint32_t>(appended), book_views_xml_, std::nullopt);
    return std::move(made.error());
  }

  for (std::size_t c = 0; c < columns.size(); ++c) {
    const pivot::PivotCacheField& field = cache->fields()[columns[c]];
    const auto out_col = static_cast<std::uint32_t>(c);
    (void)set_cell_text(appended, 0U, out_col, field.name);
    std::optional<std::uint32_t> xf;
    if (field.num_fmt_id.value_or(0U) != 0U && *field.num_fmt_id <= kMaxNumFmtId) {
      CellXf format = styles_.cell_xfs.empty() ? CellXf{} : styles_.cell_xfs.front();
      format.num_fmt_id = static_cast<std::uint16_t>(*field.num_fmt_id);
      format.apply_number_format = true;
      xf = intern_cell_xf(styles_, std::move(format));
    }
    for (std::size_t i = 0; i < order.size(); ++i) {
      const auto out_row = static_cast<std::uint32_t>(i + 1U);
      const Value value = pivot::cell_value(*cache, cache->records()[records[order[i]]], columns[c]);
      if (value.is_text()) {
        (void)set_cell_text(appended, out_row, out_col, value.as_text());
      } else if (!value.is_blank()) {
        (void)set_cell_value(appended, out_row, out_col, value);
      }
      if (xf.has_value()) {
        (void)set_cell_xf_index(appended, out_row, out_col, *xf);
      }
    }
  }

  {
    // A new sheet is no span endpoint, so its placement rewrites nothing.
    std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
    move_sheet_locked(static_cast<std::uint32_t>(appended), static_cast<std::uint32_t>(sheet), std::move(book_views));
  }
  set_active_sheet(static_cast<std::uint32_t>(sheet));
  return sheet;
}

namespace {

// `Table` is `PivotTable` for the mutable view, `const PivotTable` for the read-only one.
template <typename Table>
std::vector<Table*> tables_of_cache(const std::vector<Sheet>& sheets, std::uint32_t cache_id) {
  std::vector<Table*> tables;
  for (const Sheet& sheet : sheets) {
    for (const std::unique_ptr<pivot::PivotTable>& table : sheet.pivot_tables()) {
      if (table != nullptr && table->pivot_cache_id() == cache_id) {
        tables.push_back(table.get());
      }
    }
  }
  return tables;
}

}  // namespace

std::vector<pivot::PivotTable*> Workbook::pivots_of_cache(std::uint32_t cache_id) {
  return tables_of_cache<pivot::PivotTable>(sheets_, cache_id);
}

std::vector<const pivot::PivotTable*> Workbook::pivots_of_cache(std::uint32_t cache_id) const {
  return tables_of_cache<const pivot::PivotTable>(sheets_, cache_id);
}

Expected<void, Error> Workbook::check_add_calculated_field(std::uint32_t cache_id, std::string_view name,
                                                           std::string_view formula,
                                                           pivot::PivotFormulaHost& host) const {
  const pivot::PivotCache* cache = find_pivot_cache(cache_id);
  if (cache == nullptr) {
    return detail::unknown_pivot_cache(cache_id);
  }
  return pivot::check_add_calculated_field(*cache, pivots_of_cache(cache_id), name, formula, host);
}

Expected<void, Error> Workbook::check_set_calculated_field_formula(std::uint32_t cache_id, std::size_t field_index,
                                                                   std::string_view formula,
                                                                   pivot::PivotFormulaHost& host) const {
  const pivot::PivotCache* cache = find_pivot_cache(cache_id);
  if (cache == nullptr) {
    return detail::unknown_pivot_cache(cache_id);
  }
  return pivot::check_set_calculated_field_formula(*cache, field_index, formula, host);
}

Expected<void, Error> Workbook::check_remove_calculated_field(std::uint32_t cache_id, std::size_t field_index,
                                                              pivot::PivotFormulaHost& host) const {
  const pivot::PivotCache* cache = find_pivot_cache(cache_id);
  if (cache == nullptr) {
    return detail::unknown_pivot_cache(cache_id);
  }
  return pivot::check_remove_calculated_field(*cache, field_index, host);
}

Expected<void, Error> Workbook::check_add_calculated_item(std::uint32_t cache_id, std::size_t field_index,
                                                          std::string_view name, std::string_view formula,
                                                          pivot::PivotFormulaHost& host) const {
  const pivot::PivotCache* cache = find_pivot_cache(cache_id);
  if (cache == nullptr) {
    return detail::unknown_pivot_cache(cache_id);
  }
  const auto checked =
      pivot::check_add_calculated_item(*cache, pivots_of_cache(cache_id), field_index, name, formula, host);
  if (!checked) {
    return checked.error();
  }
  return Expected<void, Error>::Ok();
}

Expected<void, Error> Workbook::check_set_calculated_item_formula(std::uint32_t cache_id, std::size_t index,
                                                                  std::string_view formula,
                                                                  pivot::PivotFormulaHost& host) const {
  const pivot::PivotCache* cache = find_pivot_cache(cache_id);
  if (cache == nullptr) {
    return detail::unknown_pivot_cache(cache_id);
  }
  const auto checked = pivot::check_set_calculated_item_formula(*cache, index, formula, host);
  if (!checked) {
    return checked.error();
  }
  return Expected<void, Error>::Ok();
}

Expected<void, Error> Workbook::check_move_calculated_item(std::uint32_t cache_id, std::size_t index,
                                                           std::size_t new_index) const {
  const pivot::PivotCache* cache = find_pivot_cache(cache_id);
  if (cache == nullptr) {
    return detail::unknown_pivot_cache(cache_id);
  }
  return pivot::check_move_calculated_item(*cache, index, new_index);
}

Expected<void, Error> Workbook::check_remove_calculated_item(std::uint32_t cache_id, std::size_t index,
                                                             pivot::PivotFormulaHost& host) const {
  const pivot::PivotCache* cache = find_pivot_cache(cache_id);
  if (cache == nullptr) {
    return detail::unknown_pivot_cache(cache_id);
  }
  return pivot::check_remove_calculated_item(*cache, index, host);
}

Expected<void, Error> Workbook::check_date_group(std::size_t sheet, std::size_t pivot, std::size_t field,
                                                 std::uint32_t periods, pivot::CalendarSystem calendar,
                                                 std::uint32_t interval_days, std::optional<double> start,
                                                 std::optional<double> end) const {
  return pivot::check_date_group(*this, sheet, pivot, field, periods, calendar, interval_days, start, end);
}

Expected<bool, Error> Workbook::check_clear_date_group(std::size_t sheet, std::size_t pivot, std::size_t field) const {
  return pivot::check_clear_date_group(*this, sheet, pivot, field);
}

Expected<void, Error> Workbook::check_numeric_group(std::size_t sheet, std::size_t pivot, std::size_t field,
                                                    std::optional<double> start, std::optional<double> end,
                                                    double interval) const {
  return pivot::check_numeric_group(*this, sheet, pivot, field, start, end, interval);
}

Expected<bool, Error> Workbook::check_clear_numeric_group(std::size_t sheet, std::size_t pivot,
                                                          std::size_t field) const {
  return pivot::check_clear_numeric_group(*this, sheet, pivot, field);
}

void Workbook::invalidate_pivot_results(std::uint32_t cache_id) {
  // Group fields follow their base, so an edited cache re-derives them.
  if (pivot::PivotCache* cache = detail::find_mutable_pivot_cache(*this, cache_id); cache != nullptr) {
    pivot::materialize_group_fields(*cache, date1904_);
  }
  const std::vector<pivot::PivotTable*> tables = pivots_of_cache(cache_id);
  for (pivot::PivotTable* table : tables) {
    pivot::clear_derived_state(*table);
    table->set_projection_pending(true);
  }
  if (!tables.empty()) {
    mark_pivot_data_readers_dirty();
  }
}

std::size_t detail::pivot_cache_slot(const std::vector<std::unique_ptr<pivot::PivotCache>>& caches,
                                     std::uint32_t cache_id) {
  for (std::size_t i = 0; i < caches.size(); ++i) {
    if (caches[i] != nullptr && caches[i]->cache_id() == cache_id) {
      return i;
    }
  }
  return caches.size();
}

pivot::PivotCache* detail::find_mutable_pivot_cache(Workbook& wb, std::uint32_t cache_id) {
  std::vector<std::unique_ptr<pivot::PivotCache>>& caches = wb.mutable_pivot_caches();
  const std::size_t slot = pivot_cache_slot(caches, cache_id);
  return slot == caches.size() ? nullptr : caches[slot].get();
}

Error detail::unknown_pivot_cache(std::uint32_t cache_id) {
  return make_error(FormulonErrorCode::kNotFound, "cache_id does not name a pivot cache",
                    "cache_id=" + std::to_string(cache_id));
}

Expected<void, Error> Workbook::check_pivot_name(const Sheet& sheet, std::string_view name, std::size_t self) {
  if (name.empty()) {
    return make_error(FormulonErrorCode::kInvalidArgument, "name is empty");
  }
  if (pivot::pivot_name_taken(sheet, name, self)) {
    return make_error(FormulonErrorCode::kAlreadyExists, "name is already in use by another pivot",
                      "name=\"" + std::string(name) + "\"");
  }
  return Expected<void, Error>::Ok();
}

Expected<std::size_t, Error> Workbook::add_pivot_cache_field(std::uint32_t cache_id, pivot::PivotCacheField field) {
  pivot::PivotCache* cache = detail::find_mutable_pivot_cache(*this, cache_id);
  if (cache == nullptr) {
    return detail::unknown_pivot_cache(cache_id);
  }
  cache->mutable_fields().push_back(std::move(field));
  pivot::sync_table_fields(*cache, pivots_of_cache(cache_id));
  return cache->fields().size() - 1U;
}

Expected<std::size_t, Error> Workbook::add_pivot(std::size_t sheet, std::unique_ptr<pivot::PivotTable> table) {
  if (sheet >= sheet_count()) {
    return sheet_index_out_of_range(sheet, sheet_count());
  }
  if (table == nullptr) {
    return make_error(FormulonErrorCode::kInvalidArgument, "table is missing", "sheet=" + std::to_string(sheet));
  }
  Sheet& target = this->sheet(sheet);
  RETURN_IF_ERROR(check_pivot_name(target, table->name(), target.pivot_tables().size()));
  pivot::PivotCache* cache = detail::find_mutable_pivot_cache(*this, table->pivot_cache_id());
  if (cache == nullptr) {
    return detail::unknown_pivot_cache(table->pivot_cache_id());
  }
  // A new report lays out from the cache, which Excel refuses while it keeps the cache's reports as drawn.
  if (pivot::cache_refuses_relayout(*cache)) {
    return make_error(FormulonErrorCode::kPreconditionFailed, pivot::kRelayoutRefusal,
                      "sheet=" + std::to_string(sheet));
  }
  pivot::sync_table_fields(*cache, {table.get()});
  pivot::share_axis_fields(*cache, *table);
  {
    const eval::ScopedEvalProfile scope(excel_profile(), text_index_unit());
    pivot::list_axis_field_items(*table, *cache);
  }
  // Creation order: one past every pivot of the workbook, so it stays monotonic after removals.
  std::uint64_t order = 0;
  for (const Sheet& each : sheets_) {
    for (const std::unique_ptr<pivot::PivotTable>& other : each.pivot_tables()) {
      order = other != nullptr && other->creation_order() > order ? other->creation_order() : order;
    }
  }
  table->set_creation_order(order + 1U);
  target.add_pivot_table(std::move(table));
  bump_reference_epoch();
  return target.pivot_tables().size() - 1U;
}

Expected<void, Error> Workbook::rename_pivot(std::size_t sheet, std::size_t pivot, std::string_view name) {
  RETURN_IF_ERROR(check_pivot_slot(sheet, pivot));
  Sheet& target = this->sheet(sheet);
  RETURN_IF_ERROR(check_pivot_name(target, name, pivot));
  target.mutable_pivot_tables()[pivot]->set_name(std::string(name));
  return Expected<void, Error>::Ok();
}

std::vector<std::uint32_t> Workbook::kept_pivot_cache_ids() const {
  std::vector<std::uint32_t> ids;
  for (const UnmodelledPivotCache& cache : unmodelled_pivot_caches_) {
    ids.push_back(cache.cache_id);
  }
  for (const std::uint32_t id : io::xlsb::passthrough_pivot_cache_ids(*this)) {
    ids.push_back(id);
  }
  pugi::xml_document doc;
  if (workbook_ext_lst_xml_.empty() || !doc.load_string(workbook_ext_lst_xml_.c_str())) {
    return ids;
  }
  for (const pugi::xml_node& ext : doc.document_element().children()) {
    if (io::kPivotCachesExtUri != ext.attribute("uri").value()) {
      continue;
    }
    for (const pugi::xml_node& cache : io::first_element_child(ext).children()) {
      if (const pugi::xml_attribute id = cache.attribute("cacheId")) {
        ids.push_back(io::parse_xml_u32_attr(id, 0));
      }
    }
  }
  return ids;
}

Expected<void, Error> Workbook::remove_pivot(std::size_t sheet, std::size_t pivot) {
  RETURN_IF_ERROR(clear_pivot_projection(sheet, pivot));
  auto& pivots = this->sheet(sheet).mutable_pivot_tables();
  disconnect_pivot_from_slicers(*this, sheet, pivots[pivot]->name());
  // The removed table's part points at no pivot afterwards, so it reads as stale.
  for (PassthroughPart& part : passthrough_parts_) {
    if (part.retained_origin != PassthroughPart::RetainedOrigin::kPivotTable || part.origin_sheet_index != sheet ||
        part.origin_pivot_index == PassthroughPart::kRemovedPivot) {
      continue;
    }
    if (part.origin_pivot_index == pivot) {
      part.origin_pivot_index = PassthroughPart::kRemovedPivot;
    } else if (part.origin_pivot_index > pivot) {
      --part.origin_pivot_index;
    }
  }
  pivots.erase(pivots.begin() + static_cast<std::ptrdiff_t>(pivot));
  bump_reference_epoch();
  return Expected<void, Error>::Ok();
}

}  // namespace formulon
