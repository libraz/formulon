//
// C ABI - PivotTable field grouping: date and numeric groups set on a field's
// shared cache, and their read-back. Shared helpers come from `pivot_internal.h`.

#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <vector>

#include "c_api/formulon_c.h"
#include "c_api/parts/common.h"
#include "c_api/parts/pivot_internal.h"
#include "c_api/parts/struct_v1_sizes.h"
#include "drawing/slicer_edit.h"
#include "eval/eval_profile_scope.h"
#include "pivot/field_grouping.h"
#include "pivot/pivot_cache.h"
#include "pivot/pivot_refresh.h"
#include "pivot/pivot_table.h"
#include "utils/error.h"
#include "utils/status_macros.h"

using formulon::c_api::parts::begin_record;
using formulon::c_api::parts::check_enum_domain;
using formulon::c_api::parts::check_finite;
using formulon::c_api::parts::check_record_size;
using formulon::c_api::parts::check_sheet;
using formulon::c_api::parts::check_tristate;
using formulon::c_api::parts::check_wb_pointers;
using formulon::c_api::parts::clear_last_error;
using formulon::c_api::parts::find_cache;
using formulon::c_api::parts::finish_status;
using formulon::c_api::parts::lookup_pivot_field;
using formulon::c_api::parts::mark_cache_pivots_pending;
using formulon::c_api::parts::member_path;
using formulon::c_api::parts::pivot_calendar_from_fm;
using formulon::c_api::parts::reproject_edited_pivot;
using formulon::c_api::parts::set_last_error;
using formulon::c_api::parts::SheetUse;
using formulon::c_api::parts::tristate_of;

namespace {

// A grouping edit one of the setters has checked: a clear when `clear`, else a set from the date or numeric settings.
struct GroupEdit {
  bool date = false;
  bool clear = false;
  formulon::EditSettle settle = formulon::EditSettle::kWhenCounting;
  std::optional<double> start;
  std::optional<double> end;
  std::uint32_t periods = 0;
  formulon::pivot::CalendarSystem calendar{};
  std::uint32_t interval_days = 0;
  double interval = 0.0;
};

// Makes the workbook's refusals of `edit` without changing it. Clearing an ungrouped field changes nothing, so it
// settles nothing.
fm_status_t check_group_edit(fm_workbook_t* wb, std::size_t sheet_index, std::size_t pivot_index,
                             std::size_t field_index, GroupEdit* edit) {
  const formulon::Workbook& book = wb->workbook();
  if (edit->clear) {
    ASSIGN_OR_RETURN_WITH(const auto grouped,
                          edit->date ? book.check_clear_date_group(sheet_index, pivot_index, field_index)
                                     : book.check_clear_numeric_group(sheet_index, pivot_index, field_index),
                          set_last_error);
    edit->settle = grouped ? formulon::EditSettle::kWhenCounting : formulon::EditSettle::kNever;
    return 0;
  }
  if (edit->date) {
    return finish_status(book.check_date_group(sheet_index, pivot_index, field_index, edit->periods, edit->calendar,
                                               edit->interval_days, edit->start, edit->end));
  }
  return finish_status(
      book.check_numeric_group(sheet_index, pivot_index, field_index, edit->start, edit->end, edit->interval));
}

// Makes the cache change `edit` asks for; the caller holds the workbook's profile.
formulon::Expected<void, formulon::Error> edit_cache_grouping(formulon::Workbook& book, std::size_t sheet_index,
                                                              std::size_t pivot_index, std::size_t field_index,
                                                              const GroupEdit& edit) {
  if (edit.clear) {
    return edit.date ? formulon::pivot::clear_date_group(book, sheet_index, pivot_index, field_index)
                     : formulon::pivot::clear_numeric_group(book, sheet_index, pivot_index, field_index);
  }
  if (edit.date) {
    return formulon::pivot::set_date_group(book, sheet_index, pivot_index, field_index, edit.periods, edit.calendar,
                                           edit.interval_days, edit.start, edit.end);
  }
  return formulon::pivot::set_numeric_group(book, sheet_index, pivot_index, field_index, edit.start, edit.end,
                                            edit.interval);
}

// Applies `edit` to the pivot's shared cache and projects every pivot drawing from it, each as an edited pivot is,
// both under the workbook's profile, which relisting the field's items collates by. A report that cannot be placed
// is withheld with `#SPILL!` at its anchor and the grouping succeeds; a projection failure of another kind leaves
// that report pending.
fm_status_t apply_group_edit(fm_workbook_t* wb, std::size_t sheet_index, std::size_t pivot_index,
                             std::size_t field_index, const GroupEdit& edit) {
  formulon::Workbook& book = wb->workbook();
  const formulon::eval::ScopedEvalProfile scope(book.excel_profile(), book.text_index_unit());
  const std::uint32_t cache_id = book.sheet(sheet_index).pivot_tables()[pivot_index]->pivot_cache_id();
  const formulon::pivot::PivotCache* const cache = find_cache(book, cache_id);
  const std::vector<std::string> old_fields =
      cache != nullptr ? formulon::pivot::cache_field_names(*cache) : std::vector<std::string>();
  const formulon::Expected<void, formulon::Error> grouped =
      edit_cache_grouping(book, sheet_index, pivot_index, field_index, edit);
  if (grouped) {
    if (cache != nullptr) {
      formulon::remove_lost_field_slicers(book, *cache, old_fields);
    }
    mark_cache_pivots_pending(book, cache_id);
    for (std::size_t si = 0; si < book.sheet_count(); ++si) {
      for (std::size_t pi = 0; pi < book.sheet(si).pivot_tables().size(); ++pi) {
        const formulon::pivot::PivotTable* table = book.sheet(si).pivot_tables()[pi].get();
        if (table != nullptr && table->pivot_cache_id() == cache_id) {
          (void)reproject_edited_pivot(book, si, pi);
        }
      }
    }
  }
  return finish_status(grouped);
}

// Checks the `auto_start` / `auto_end` pair of a grouping record, then reads
// each bound whose flag is false, which must be finite. A bound that follows
// the data stays empty and its value is not read.
fm_status_t read_group_bounds(std::int32_t auto_start, double start_value, std::int32_t auto_end, double end_value,
                              const std::string& path, std::optional<double>* start, std::optional<double>* end) {
  if (auto rc = check_tristate(auto_start, path, "auto_start"); rc != 0) {
    return rc;
  }
  if (auto rc = check_tristate(auto_end, path, "auto_end"); rc != 0) {
    return rc;
  }
  if (auto_start == FM_TRISTATE_FALSE) {
    if (auto rc = check_finite(start_value, path, "start"); rc != 0) {
      return rc;
    }
    *start = start_value;
  }
  if (auto_end == FM_TRISTATE_FALSE) {
    if (auto rc = check_finite(end_value, path, "end"); rc != 0) {
      return rc;
    }
    *end = end_value;
  }
  return 0;
}

// Front half of the group getters; `*out_cache` is NULL when the table's cache is missing.
template <typename Record>
fm_status_t open_group_read(const fm_workbook_t* wb, std::size_t sheet_index, std::size_t pivot_index,
                            std::size_t field_index, std::int32_t* out_present, Record* out,
                            const formulon::pivot::PivotCache** out_cache) {
  if (auto rc = check_wb_pointers(wb, {out_present, out}); rc != 0) {
    return rc;
  }
  const formulon::pivot::PivotTable* table = nullptr;
  const formulon::pivot::PivotField* field = nullptr;
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheetOrChartsheet); rc != 0) {
    return rc;
  }
  if (auto rc = lookup_pivot_field(wb, sheet_index, pivot_index, field_index, &table, &field); rc != 0) {
    return rc;
  }
  if (auto rc = begin_record(out); rc != 0) {
    return rc;
  }
  *out_present = 0;
  *out_cache = find_cache(wb->workbook(), table->pivot_cache_id());
  return 0;
}

}  // namespace

extern "C" fm_status_t fm_sheet_set_pivot_field_date_group(fm_workbook_t* wb, std::size_t sheet_index,
                                                           std::size_t pivot_index, std::size_t field_index,
                                                           const fm_pivot_date_group_t* group) {
  clear_last_error();
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheet); rc != 0) {
    return rc;
  }
  GroupEdit edit;
  edit.date = true;
  edit.clear = group == nullptr;
  if (group != nullptr) {
    if (auto rc = check_record_size(*group); rc != 0) {
      return rc;
    }
    if (fm_status_t rc = check_enum_domain(group->calendar, 0, FM_PIVOT_CALENDAR_JAPANESE, "group.calendar"); rc != 0) {
      return rc;
    }
    if (auto rc = read_group_bounds(group->auto_start, group->start, group->auto_end, group->end, "group", &edit.start,
                                    &edit.end);
        rc != 0) {
      return rc;
    }
    edit.periods = group->periods;
    edit.calendar = pivot_calendar_from_fm(static_cast<fm_pivot_calendar_t>(group->calendar));
    edit.interval_days = group->interval_days;
  }
  if (auto rc = check_group_edit(wb, sheet_index, pivot_index, field_index, &edit); rc != 0) {
    return rc;
  }
  if (fm_status_t gate = formulon::c_api::parts::begin_counted_edit(wb, edit.settle); gate != 0) {
    return gate;
  }
  const fm_status_t applied = apply_group_edit(wb, sheet_index, pivot_index, field_index, edit);
  return formulon::c_api::parts::finish_counted_edit(wb, applied, formulon::EditPasses{1, true});
}

extern "C" fm_status_t fm_sheet_set_pivot_field_numeric_group(fm_workbook_t* wb, std::size_t sheet_index,
                                                              std::size_t pivot_index, std::size_t field_index,
                                                              const fm_pivot_numeric_group_t* group) {
  clear_last_error();
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheet); rc != 0) {
    return rc;
  }
  GroupEdit edit;
  edit.clear = group == nullptr;
  if (group != nullptr) {
    if (auto rc = check_record_size(*group); rc != 0) {
      return rc;
    }
    if (auto rc = read_group_bounds(group->auto_start, group->start, group->auto_end, group->end, "group", &edit.start,
                                    &edit.end);
        rc != 0) {
      return rc;
    }
    if (auto rc = check_finite(group->interval, "group.interval"); rc != 0) {
      return rc;
    }
    edit.interval = group->interval;
  }
  if (auto rc = check_group_edit(wb, sheet_index, pivot_index, field_index, &edit); rc != 0) {
    return rc;
  }
  if (fm_status_t gate = formulon::c_api::parts::begin_counted_edit(wb, edit.settle); gate != 0) {
    return gate;
  }
  const fm_status_t applied = apply_group_edit(wb, sheet_index, pivot_index, field_index, edit);
  return formulon::c_api::parts::finish_counted_edit(wb, applied, formulon::EditPasses{1, true});
}

extern "C" fm_status_t fm_sheet_get_pivot_field_date_group(const fm_workbook_t* wb, std::size_t sheet_index,
                                                           std::size_t pivot_index, std::size_t field_index,
                                                           std::int32_t* out_present, fm_pivot_date_group_t* out) {
  clear_last_error();
  const formulon::pivot::PivotCache* cache = nullptr;
  if (auto rc = open_group_read(wb, sheet_index, pivot_index, field_index, out_present, out, &cache); rc != 0) {
    return rc;
  }
  if (cache != nullptr) {
    if (const auto state = formulon::pivot::date_group_state(*cache, field_index, wb->workbook().date1904())) {
      out->periods = state->periods;
      out->calendar = static_cast<std::int32_t>(state->calendar);
      out->interval_days = state->interval_days;
      out->auto_start = tristate_of(state->auto_start);
      out->start = state->start;
      out->auto_end = tristate_of(state->auto_end);
      out->end = state->end;
      *out_present = 1;
    }
  }
  return 0;
}

extern "C" fm_status_t fm_sheet_get_pivot_field_numeric_group(const fm_workbook_t* wb, std::size_t sheet_index,
                                                              std::size_t pivot_index, std::size_t field_index,
                                                              std::int32_t* out_present,
                                                              fm_pivot_numeric_group_t* out) {
  clear_last_error();
  const formulon::pivot::PivotCache* cache = nullptr;
  if (auto rc = open_group_read(wb, sheet_index, pivot_index, field_index, out_present, out, &cache); rc != 0) {
    return rc;
  }
  if (cache != nullptr) {
    if (const auto state = formulon::pivot::numeric_group_state(*cache, field_index)) {
      out->auto_start = tristate_of(state->auto_start);
      out->start = state->start;
      out->auto_end = tristate_of(state->auto_end);
      out->end = state->end;
      out->interval = state->interval;
      *out_present = 1;
    }
  }
  return 0;
}
