// Workbook-facing date- and numeric-group editing: the pivot-field and axis
// rewiring that follows a cache regroup, behind set_date_group /
// clear_date_group and set_numeric_group / clear_numeric_group.

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <memory>
#include <optional>
#include <string>
#include <utility>
#include <vector>

#include "pivot/field_grouping.h"
#include "pivot/field_grouping_internal.h"
#include "pivot/field_remap.h"
#include "pivot/filter_engine.h"
#include "pivot/kept_sort_scope.h"
#include "pivot/pivot_cache.h"
#include "pivot/pivot_index.h"
#include "pivot/pivot_refresh.h"
#include "pivot/pivot_table.h"
#include "pivot/pivot_types.h"
#include "pivot/record_access.h"
#include "pivot/show_values_as.h"
#include "sheet.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "utils/function_ref.h"
#include "utils/status_macros.h"
#include "workbook.h"

namespace formulon::pivot {
namespace {

// Removes the format and chart-format areas of `table` naming pivot field `field`.
void drop_formats_on_field(PivotTable& table, std::size_t field) {
  std::vector<bool> gone(table.fields().size(), false);
  if (field < gone.size()) {
    gone[field] = true;
  }
  drop_formats_on_fields(table, gone);
}

using detail::group_error;
using detail::group_run;
using detail::GroupRun;
using detail::resolve_date_group_bounds;
using detail::resolve_numeric_group;

// A row or column axis in document order, the Values marker included.
std::vector<std::int64_t> axis_entries(const PivotTable& table, bool row) {
  const std::vector<std::uint32_t>& order = row ? table.row_field_order() : table.col_field_order();
  const std::optional<std::size_t> values = row ? table.row_values_position() : table.col_values_position();
  std::vector<std::int64_t> entries(order.begin(), order.end());
  if (values.has_value()) {
    entries.insert(entries.begin() + static_cast<std::ptrdiff_t>(std::min(*values, entries.size())),
                   kValuesFieldPosition);
  }
  return entries;
}

void set_axis_entries(PivotTable& table, bool row, const std::vector<std::int64_t>& entries) {
  std::vector<std::uint32_t> order;
  std::optional<std::size_t> values;
  for (std::size_t i = 0; i < entries.size(); ++i) {
    if (entries[i] == kValuesFieldPosition) {
      values = i;
    } else {
      order.push_back(static_cast<std::uint32_t>(entries[i]));
    }
  }
  if (row) {
    table.mutable_row_field_order() = std::move(order);
    table.set_row_values_position(values);
  } else {
    table.mutable_col_field_order() = std::move(order);
    table.set_col_values_position(values);
  }
}

PivotAxis axis_of(bool row) {
  return row ? PivotAxis::Row : PivotAxis::Col;
}

// Gives `table` a pivot field for each cache field from `first` on and puts
// them on the axis that holds the base: in its place on the grouped pivot,
// before it on the others.
void add_group_pivot_fields(PivotTable& table, const PivotCache& cache, std::size_t base, std::size_t first,
                            bool replace_base) {
  std::vector<PivotField>& fields = table.mutable_fields();
  while (fields.size() < cache.fields().size()) {
    const std::size_t fi = fields.size();
    PivotField field;
    field.source_name = cache.fields()[fi].name;
    field.axis = PivotAxis::None;
    if (fi >= first) {
      // Excel lists group items in group order, with no sort stated.
      field.sort.manual = true;
      const std::size_t item_count = cache.fields()[fi].field_group->group_items.size();
      for (std::size_t i = 0; i < item_count; ++i) {
        PivotItem item;
        item.has_cache_index = true;
        item.cache_index = static_cast<std::uint32_t>(i);
        field.items.push_back(std::move(item));
      }
    }
    fields.push_back(std::move(field));
  }
  for (const bool row : {true, false}) {
    std::vector<std::int64_t> entries = axis_entries(table, row);
    const auto at = std::find(entries.begin(), entries.end(), static_cast<std::int64_t>(base));
    if (at == entries.end()) {
      continue;
    }
    // Coarsest outermost.
    std::vector<std::int64_t> groups;
    for (std::size_t fi = cache.fields().size(); fi > first; --fi) {
      groups.push_back(static_cast<std::int64_t>(fi - 1U));
      fields[fi - 1U].axis = axis_of(row);
    }
    const auto pos = entries.erase(at, replace_base ? at + 1 : at);
    entries.insert(pos, groups.begin(), groups.end());
    if (replace_base) {
      fields[base].axis = PivotAxis::None;
      end_item_sorts_by(table, base);
    }
    set_axis_entries(table, row, entries);
  }
}

// Drops `table`'s pivot fields from `first` on; the base takes the axis
// position the first of them held unless it is on an axis already.
void remove_group_pivot_fields(PivotTable& table, std::size_t base, std::size_t first) {
  std::vector<PivotField>& fields = table.mutable_fields();
  if (fields.size() <= first) {
    return;
  }
  for (const bool row : {true, false}) {
    std::vector<std::int64_t> entries = axis_entries(table, row);
    std::vector<std::int64_t> kept;
    for (const std::int64_t entry : entries) {
      if (entry < 0 || static_cast<std::size_t>(entry) < first) {
        kept.push_back(entry);
        continue;
      }
      if (base < fields.size() && fields[base].axis == PivotAxis::None) {
        kept.push_back(static_cast<std::int64_t>(base));
        fields[base].axis = axis_of(row);
      }
    }
    if (kept != entries) {
      set_axis_entries(table, row, kept);
    }
  }
  std::vector<PivotPageField>& pages = table.mutable_page_fields();
  pages.erase(std::remove_if(pages.begin(), pages.end(),
                             [first](const PivotPageField& page) { return page.field_index >= first; }),
              pages.end());
  for (std::size_t f = fields.size(); f > first; --f) {
    drop_field_aggregates(table, f - 1U);
  }
  IndexMap kept_fields(fields.size());
  for (std::size_t i = 0; i < first; ++i) {
    kept_fields[i] = static_cast<std::uint32_t>(i);
  }
  remap_retained_filter_fields(table, kept_fields);
  std::vector<bool> gone(fields.size(), false);
  std::fill(gone.begin() + static_cast<std::ptrdiff_t>(first), gone.end(), true);
  drop_formats_on_fields(table, gone);
  auto drop = [first](const PivotFilter& filter) {
    return filter.source.has_value() && filter.source->field_index >= first;
  };
  table.erase_active_filters_if(&call_filter_removal<decltype(drop)>, &drop);
  // A data field shown against a removed field loses its base, as when a remap drops the base.
  for (PivotDataField& data_field : table.mutable_data_fields()) {
    if (data_field.show_as != ShowValuesAs::Normal && data_field.show_as_base_field.has_value() &&
        *data_field.show_as_base_field >= first) {
      data_field.show_as_base_field.reset();
      data_field.show_as_base_item.reset();
    }
  }
  fields.resize(first);
}

// Calls `fn` for every pivot table on cache `cache_id`.
void for_each_cache_table(Workbook& wb, std::uint32_t cache_id, FunctionRef<void(PivotTable&)> fn) {
  for (std::size_t si = 0; si < wb.sheet_count(); ++si) {
    for (std::unique_ptr<PivotTable>& table : wb.sheet(si).mutable_pivot_tables()) {
      if (table != nullptr && table->pivot_cache_id() == cache_id) {
        fn(*table);
      }
    }
  }
}

// Shares the fields every pivot on `cache` places on an axis, as a pivot edit
// does: a cleared group puts its base back on the axes.
void share_cache_axis_fields(Workbook& wb, PivotCache& cache) {
  const auto share = [&](const PivotTable& table) { share_axis_fields(cache, table); };
  for_each_cache_table(wb, cache.cache_id(), share);
}

// Marks the shared items of a date group's base as dates, so the base keeps
// its date-ness when it was shared from numbers.
void mark_base_dates(PivotCache& cache, std::size_t base) {
  PivotCacheField& field = cache.mutable_fields()[base];
  field.shared_item_is_date.resize(field.shared_items.size(), false);
  for (std::size_t k = 0; k < field.shared_items.size(); ++k) {
    field.shared_item_is_date[k] = field.shared_item_is_date[k] || field.shared_items[k].is_number();
  }
}

// Lists `base`'s own items again on every pivot of `cache` that shows it on an
// axis or listed items for it, as its grouping changed what they stand for. A
// grouped field lists its items in group order, with no sort stated. Formats
// and a page selection addressing the old items go. The caller holds an
// `eval::ScopedEvalProfile`.
void relist_base_items(Workbook& wb, const PivotCache& cache, std::size_t base, bool grouped) {
  const auto relist = [&](PivotTable& table) {
    if (base >= table.fields().size() || base >= cache.fields().size()) {
      return;
    }
    PivotField& field = table.mutable_fields()[base];
    const bool listed = is_item_axis(field.axis) || !field.items.empty();
    clear_field_items(table, base);
    drop_formats_on_field(table, base);
    if (grouped) {
      field.sort.manual = true;
    }
    if (listed) {
      keep_field_items(field, cache.fields()[base]);
    }
  };
  for_each_cache_table(wb, cache.cache_id(), relist);
}

void invalidate_tables(Workbook& wb, std::uint32_t cache_id) {
  const auto clear = [](PivotTable& table) { clear_derived_state(table); };
  for_each_cache_table(wb, cache_id, clear);
  wb.mark_pivot_data_readers_dirty();
}

// The pivot `(sheet, pivot)`, its cache and the base of its field `field`.
struct GroupTarget {
  std::size_t cache;
  std::size_t base;
};

struct DateGroupEditCheck {
  GroupTarget target;
  GroupRun run;
};

struct NumericGroupEditCheck {
  GroupTarget target;
  GroupRun run;
  NumericGroupState state;
};

struct ClearGroupEditCheck {
  GroupTarget target;
  GroupRun run;
  bool grouped = false;
};

Expected<GroupTarget, Error> resolve_group_target(const Workbook& wb, std::size_t sheet, std::size_t pivot,
                                                  std::size_t field) {
  const std::string where =
      "sheet=" + std::to_string(sheet) + " pivot=" + std::to_string(pivot) + " field=" + std::to_string(field);
  RETURN_IF_ERROR(wb.check_pivot_slot(sheet, pivot));
  const PivotTable* table = wb.sheet(sheet).pivot_tables()[pivot].get();
  const auto& caches = wb.pivot_caches();
  std::size_t cache_index = caches.size();
  for (std::size_t i = 0; i < caches.size(); ++i) {
    if (caches[i] != nullptr && caches[i]->cache_id() == table->pivot_cache_id()) {
      cache_index = i;
      break;
    }
  }
  if (cache_index == caches.size()) {
    return group_error(FormulonErrorCode::kInvalidArgument, "the pivot table has no cache", where);
  }
  const PivotCache& cache = *caches[cache_index];
  if (field >= table->fields().size() || field >= cache.fields().size()) {
    return group_error(FormulonErrorCode::kIndexOutOfRange, "no such pivot field", where);
  }
  if (cache_refuses_relayout(cache)) {
    return group_error(FormulonErrorCode::kPreconditionFailed, kRelayoutRefusal, where);
  }
  return GroupTarget{cache_index, group_base_index(cache, field)};
}

Expected<DateGroupEditCheck, Error> prepare_date_group(const Workbook& wb, std::size_t sheet, std::size_t pivot,
                                                       std::size_t field, const DateGroupSpec& spec) {
  ASSIGN_OR_RETURN(GroupTarget target, resolve_group_target(wb, sheet, pivot, field));
  const PivotCache& cache = *wb.pivot_caches()[target.cache];
  RETURN_IF_ERROR(resolve_date_group_bounds(cache, target.base, spec, wb.date1904()));
  ASSIGN_OR_RETURN(GroupRun run, group_run(cache, target.base));
  return DateGroupEditCheck{target, run};
}

Expected<NumericGroupEditCheck, Error> prepare_numeric_group(const Workbook& wb, std::size_t sheet, std::size_t pivot,
                                                             std::size_t field, std::optional<double> start,
                                                             std::optional<double> end, double interval) {
  ASSIGN_OR_RETURN(GroupTarget target, resolve_group_target(wb, sheet, pivot, field));
  const PivotCache& cache = *wb.pivot_caches()[target.cache];
  ASSIGN_OR_RETURN(NumericGroupState state, resolve_numeric_group(cache, target.base, start, end, interval));
  ASSIGN_OR_RETURN(GroupRun run, group_run(cache, target.base));
  return NumericGroupEditCheck{target, run, state};
}

namespace {

// Resolves the field to ungroup; `is_grouped(cache, base)` tells whether it carries the kind of group to clear.
Expected<ClearGroupEditCheck, Error> prepare_clear_group(const Workbook& wb, std::size_t sheet, std::size_t pivot,
                                                         std::size_t field,
                                                         FunctionRef<bool(const PivotCache&, std::size_t)> is_grouped) {
  ASSIGN_OR_RETURN(GroupTarget target, resolve_group_target(wb, sheet, pivot, field));
  const PivotCache& cache = *wb.pivot_caches()[target.cache];
  const bool grouped = is_grouped(cache, target.base);
  GroupRun run;
  if (grouped) {
    ASSIGN_OR_RETURN(run, group_run(cache, target.base));
  }
  return ClearGroupEditCheck{target, run, grouped};
}

}  // namespace

Expected<ClearGroupEditCheck, Error> prepare_clear_date_group(const Workbook& wb, std::size_t sheet, std::size_t pivot,
                                                              std::size_t field) {
  const auto is_grouped = [&wb](const PivotCache& cache, std::size_t base) {
    return date_group_periods(cache, base, wb.date1904()) != 0U;
  };
  return prepare_clear_group(wb, sheet, pivot, field, is_grouped);
}

Expected<ClearGroupEditCheck, Error> prepare_clear_numeric_group(const Workbook& wb, std::size_t sheet,
                                                                 std::size_t pivot, std::size_t field) {
  const auto is_grouped = [](const PivotCache& cache, std::size_t base) {
    return numeric_group_state(cache, base).has_value();
  };
  return prepare_clear_group(wb, sheet, pivot, field, is_grouped);
}

// A data field shown against an item of `base` or of a group field from `first` on goes back to Normal, as
// regrouping or ungrouping the base resets it, whichever item it named.
void reset_base_item_show_as(PivotTable& table, std::size_t base, std::size_t first) {
  for (PivotDataField& data_field : table.mutable_data_fields()) {
    if (reads_base_item(data_field.show_as) && data_field.show_as_base_field.has_value() &&
        (*data_field.show_as_base_field == base || *data_field.show_as_base_field >= first)) {
      data_field.show_as = ShowValuesAs::Normal;
      data_field.show_as_base_field.reset();
      data_field.show_as_base_item.reset();
    }
  }
}

// Takes the group fields over `base` off every pivot on `cache` and out of
// the cache; `run` is their checked position.
void remove_group(Workbook& wb, PivotCache& cache, std::size_t base, const GroupRun& run) {
  const auto remove = [&](PivotTable& table) {
    reset_base_item_show_as(table, base, run.first);
    remove_group_pivot_fields(table, base, run.first);
  };
  for_each_cache_table(wb, cache.cache_id(), remove);
  (void)ungroup_cache_field(cache, base);
}

// Takes a date group kept in place on `base` off the field; true when there was one.
bool drop_in_place_date_group(PivotCache& cache, std::size_t base) {
  if (!is_in_place_date_group(cache.fields()[base])) {
    return false;
  }
  cache.mutable_fields()[base].field_group.reset();
  return true;
}

// Gives every table of `cache` the group fields from `first` (replacing the base on `target_table`) and
// re-shares the cache's axis items.
void attach_group_fields(Workbook& wb, PivotCache& cache, std::size_t base, std::size_t first,
                         const PivotTable* target_table) {
  const auto add = [&](PivotTable& table) {
    add_group_pivot_fields(table, cache, base, first, &table == target_table);
    resolve_pivot_names(table, cache);
  };
  for_each_cache_table(wb, cache.cache_id(), add);
  share_cache_axis_fields(wb, cache);
}

}  // namespace

Expected<void, Error> set_date_group(Workbook& wb, std::size_t sheet, std::size_t pivot, std::size_t field,
                                     std::uint32_t periods, CalendarSystem calendar, std::uint32_t interval_days,
                                     std::optional<double> start, std::optional<double> end) {
  const DateGroupSpec spec{periods, calendar, interval_days, start, end};
  ASSIGN_OR_RETURN(DateGroupEditCheck checked, prepare_date_group(wb, sheet, pivot, field, spec));
  const GroupTarget target = checked.target;
  PivotCache& cache = *wb.mutable_pivot_caches()[target.cache];
  const std::size_t base = target.base;
  const GroupRun run = checked.run;
  remove_group(wb, cache, base, run);
  const bool was_in_place = drop_in_place_date_group(cache, base);
  ASSIGN_OR_RETURN(std::size_t first, group_cache_by_date(cache, base, spec, wb.date1904(), wb.excel_profile()));
  attach_group_fields(wb, cache, base, first, wb.sheet(sheet).pivot_tables()[pivot].get());
  if (was_in_place) {
    relist_base_items(wb, cache, base, /*grouped=*/false);
  }
  mark_base_dates(cache, base);
  invalidate_tables(wb, cache.cache_id());
  return Expected<void, Error>::Ok();
}

Expected<void, Error> clear_date_group(Workbook& wb, std::size_t sheet, std::size_t pivot, std::size_t field) {
  ASSIGN_OR_RETURN(ClearGroupEditCheck checked, prepare_clear_date_group(wb, sheet, pivot, field));
  const GroupTarget target = checked.target;
  PivotCache& cache = *wb.mutable_pivot_caches()[target.cache];
  const GroupRun run = checked.run;
  const bool in_place = is_in_place_date_group(cache.fields()[target.base]);
  if (run.count == 0U && !in_place) {
    return Expected<void, Error>::Ok();
  }
  if (run.count != 0U) {
    remove_group(wb, cache, target.base, run);
  } else {
    const auto reset = [&](PivotTable& table) { reset_base_item_show_as(table, target.base, run.first); };
    for_each_cache_table(wb, cache.cache_id(), reset);
  }
  const bool dropped = drop_in_place_date_group(cache, target.base);
  share_cache_axis_fields(wb, cache);
  if (dropped) {
    relist_base_items(wb, cache, target.base, /*grouped=*/false);
  }
  invalidate_tables(wb, cache.cache_id());
  return Expected<void, Error>::Ok();
}

Expected<void, Error> set_numeric_group(Workbook& wb, std::size_t sheet, std::size_t pivot, std::size_t field,
                                        std::optional<double> start, std::optional<double> end, double interval) {
  ASSIGN_OR_RETURN(NumericGroupEditCheck checked, prepare_numeric_group(wb, sheet, pivot, field, start, end, interval));
  const GroupTarget target = checked.target;
  PivotCache& cache = *wb.mutable_pivot_caches()[target.cache];
  const std::size_t base = target.base;
  const NumericGroupState& state = checked.state;
  const GroupRun run = checked.run;
  remove_group(wb, cache, base, run);
  // The group sits on the field, whose values Excel keeps as shared items.
  share_field_items(cache, base);
  RETURN_IF_ERROR(detail::group_cache_by_number(cache, base, state, wb.excel_profile()));
  share_cache_axis_fields(wb, cache);
  relist_base_items(wb, cache, base, /*grouped=*/true);
  invalidate_tables(wb, cache.cache_id());
  return Expected<void, Error>::Ok();
}

Expected<void, Error> clear_numeric_group(Workbook& wb, std::size_t sheet, std::size_t pivot, std::size_t field) {
  ASSIGN_OR_RETURN(ClearGroupEditCheck checked, prepare_clear_numeric_group(wb, sheet, pivot, field));
  const GroupTarget target = checked.target;
  PivotCache& cache = *wb.mutable_pivot_caches()[target.cache];
  if (!checked.grouped) {
    return Expected<void, Error>::Ok();
  }
  const GroupRun run = checked.run;
  if (is_in_place_group(cache.fields()[target.base])) {
    cache.mutable_fields()[target.base].field_group.reset();
    const auto reset = [&](PivotTable& table) { reset_base_item_show_as(table, target.base, run.first); };
    for_each_cache_table(wb, cache.cache_id(), reset);
    share_cache_axis_fields(wb, cache);
    relist_base_items(wb, cache, target.base, /*grouped=*/false);
    invalidate_tables(wb, cache.cache_id());
    return Expected<void, Error>::Ok();
  }
  // A range group sits on its field, so the field's own formats go with the grouping.
  const auto drop_formats = [&](PivotTable& table) { drop_formats_on_field(table, target.base); };
  for_each_cache_table(wb, cache.cache_id(), drop_formats);
  remove_group(wb, cache, target.base, run);
  share_cache_axis_fields(wb, cache);
  invalidate_tables(wb, cache.cache_id());
  return Expected<void, Error>::Ok();
}

Expected<void, Error> check_date_group(const Workbook& wb, std::size_t sheet, std::size_t pivot, std::size_t field,
                                       std::uint32_t periods, CalendarSystem calendar, std::uint32_t interval_days,
                                       std::optional<double> start, std::optional<double> end) {
  RETURN_IF_ERROR(
      prepare_date_group(wb, sheet, pivot, field, DateGroupSpec{periods, calendar, interval_days, start, end}));
  return Expected<void, Error>::Ok();
}

Expected<bool, Error> check_clear_date_group(const Workbook& wb, std::size_t sheet, std::size_t pivot,
                                             std::size_t field) {
  ASSIGN_OR_RETURN(const ClearGroupEditCheck checked, prepare_clear_date_group(wb, sheet, pivot, field));
  return checked.grouped;
}

Expected<void, Error> check_numeric_group(const Workbook& wb, std::size_t sheet, std::size_t pivot, std::size_t field,
                                          std::optional<double> start, std::optional<double> end, double interval) {
  RETURN_IF_ERROR(prepare_numeric_group(wb, sheet, pivot, field, start, end, interval));
  return Expected<void, Error>::Ok();
}

Expected<bool, Error> check_clear_numeric_group(const Workbook& wb, std::size_t sheet, std::size_t pivot,
                                                std::size_t field) {
  ASSIGN_OR_RETURN(const ClearGroupEditCheck checked, prepare_clear_numeric_group(wb, sheet, pivot, field));
  return checked.grouped;
}

}  // namespace formulon::pivot
