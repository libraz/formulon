//
// Shared private helpers for the pivot-related TUs (`pivot_layout.cpp`,
// `pivot_cache.cpp`, `pivot_table.cpp`, `pivot_field.cpp`, `pivot_filter.cpp`,
// `pivot_calculated.cpp`, `pivot_data_field.cpp`, `pivot_options.cpp`, `pivot_group.cpp`,
// `pivot_shared_items.cpp`).
//
// The pivot mutation surface is split into one TU per cache/table axis; this
// header holds the helpers that more than one of them needs (mutable-cache
// lookups, fm_* enum -> engine-enum mapping, pivot-result cache invalidation,
// cache-text interning).

#ifndef FORMULON_C_API_PARTS_PIVOT_INTERNAL_H_
#define FORMULON_C_API_PARTS_PIVOT_INTERNAL_H_

#include <cstddef>
#include <cstdint>
#include <initializer_list>
#include <memory>
#include <optional>
#include <string_view>
#include <vector>

#include "c_api/formulon_c.h"
#include "pivot/field_patch.h"
#include "pivot/pivot_cache.h"
#include "pivot/pivot_table.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace c_api {
namespace parts {

formulon::pivot::PivotCache* find_cache_mut(formulon::Workbook& wb, std::uint32_t cache_id);
const formulon::pivot::PivotCache* find_cache(const formulon::Workbook& wb, std::uint32_t cache_id);

// Longest pivot caption, item caption, field name or calculated name, in
// UTF-16 code units.
using formulon::pivot::kMaxPivotNameUnits;

// kNotFound binding error for an unknown `cache_id`.
fm_status_t cache_not_found(std::uint32_t cache_id);

// Resolves `cache_id` to its cache, writing the binding error and returning
// its status on a miss.
fm_status_t resolve_cache(const fm_workbook_t* wb, std::uint32_t cache_id, const formulon::pivot::PivotCache** out);

// Mutable variant of `resolve_cache` that also rejects a NULL workbook.
fm_status_t resolve_cache_mut(fm_workbook_t* wb, std::uint32_t cache_id, formulon::pivot::PivotCache** out);

// Sheet+pivot resolution. Returns 0 with `*out` set, or the error status with
// the binding error populated (a bad sheet is kSheetIndexOutOfRange, a bad
// pivot kIndexOutOfRange).
fm_status_t resolve_pivot_mut(fm_workbook_t* wb, std::size_t sheet_index, std::size_t pivot_index,
                              formulon::pivot::PivotTable** out);
fm_status_t resolve_pivot(const fm_workbook_t* wb, std::size_t sheet_index, std::size_t pivot_index,
                          const formulon::pivot::PivotTable** out);

// Mutable-handle variant for the table-level setters: rejects a NULL `wb`,
// then resolves like `resolve_pivot_mut`. Returns 0 with `*out` set, or the
// error status with the binding error populated.
fm_status_t resolve_pivot_checked(fm_workbook_t* wb, std::size_t sheet_index, std::size_t pivot_index,
                                  formulon::pivot::PivotTable** out);

// Read-path variant: `check_wb_pointers` over `wb` and `out_args`, then
// resolves like `resolve_pivot`. Returns 0 with `*out` set, or the error
// status with the binding error populated.
fm_status_t resolve_pivot_checked(const fm_workbook_t* wb, std::initializer_list<const void*> out_args,
                                  std::size_t sheet_index, std::size_t pivot_index,
                                  const formulon::pivot::PivotTable** out);

// Invalidates the pivot's derived state so the next layout call
// recomputes. Called after every mutation that could affect projection.
//
// That state is both the `last_result_` cache and the "this span is
// Excel's own" mark: a span read out of a file described the report as it
// then stood, so a field, an order, a filter or a move all invalidate it
// as surely as they invalidate the aggregates. Positioning stays the
// caller's; the extent goes back to being projected at save time. Every
// formula is also marked dirty so GETPIVOTDATA recomputes against the change.
void invalidate_pivot_result(formulon::Workbook& wb, formulon::pivot::PivotTable& table);

// Re-derives the group fields of cache `cache_id` and invalidates derived
// state on every pivot table (across all sheets) that draws from it. Called
// after any pivot-cache mutation so a subsequent layout or GETPIVOTDATA
// recomputes against the changed cache instead of returning stale memoised
// state. Formula cells are dirtied once
// when at least one matching table exists. Each such table's report is left
// pending (see `mark_cache_pivots_pending`).
void invalidate_pivot_results_for_cache(formulon::Workbook& wb, std::uint32_t cache_id);

// Marks every pivot drawing from cache `cache_id` as projection-pending: its
// sheet cells are stale until its next table edit, `fm_sheet_project_pivot`
// or a save. A cache edit does not project, so building records one by one
// never re-evaluates every pivot per call.
void mark_cache_pivots_pending(formulon::Workbook& wb, std::uint32_t cache_id);

// Every pivot table, across all sheets, drawing from cache `cache_id`.
std::vector<formulon::pivot::PivotTable*> cache_tables(formulon::Workbook& wb, std::uint32_t cache_id);

// Writes pivot `(sheet_index, pivot_index)`'s report into the sheet cells. A
// table whose span is no longer Excel's own also drops the location offsets
// read with it, which would otherwise outrank the ones the writer derives.
formulon::Expected<void, formulon::Error> project_pivot(formulon::Workbook& wb, std::size_t sheet_index,
                                                        std::size_t pivot_index, formulon::ReportPlacement placement);

// Projects every pending pivot as `project_pivot` does; one that cannot be
// placed stays pending.
void project_pending_pivots(formulon::Workbook& wb);

// Fills `rect`, `blocked` and `cause` of `*out` with what the report reports
// as a spill: a blocked report's needed range, from the page-field rows above
// its anchor and clipped to the grid, or the range a drawn report was last
// drawn over, else the location it was read with. False, `*out` untouched,
// for a report with neither.
bool pivot_spill_info(const formulon::pivot::PivotTable& table, fm_spill_info_t* out);

// Re-projects pivot `(sheet_index, pivot_index)` after an edit: shares its
// axis fields (`pivot::share_axis_fields`), invalidates its derived state and
// projects the report. A report that cannot be placed is withheld with
// `#SPILL!` at its anchor, which is success; any other failed projection
// leaves the report pending and is returned.
formulon::Expected<void, formulon::Error> reproject_edited_pivot(formulon::Workbook& wb, std::size_t sheet_index,
                                                                 std::size_t pivot_index);

// One table-level pivot edit. Construct it before touching the table; it keeps
// a `clone()` of the definition to tell which fields moved. `commit()` lists
// the items of a field the edit put on or took off every axis
// (`pivot::keep_field_items`), then re-projects the report
// (`reproject_edited_pivot`) and returns 0: a report that cannot be placed is
// withheld with `#SPILL!` at its anchor, and any other projection failure
// keeps the edit and leaves the report pending; the layout API reports that
// error. On a report Excel keeps as drawn (`pivot::report_kept_as_drawn`)
// it restores the definition and fails with `kPreconditionFailed`, as Excel
// refuses the re-layout.
class PivotEdit {
 public:
  PivotEdit(formulon::Workbook& wb, std::size_t sheet_index, std::size_t pivot_index,
            formulon::pivot::PivotTable& table);

  fm_status_t commit();

 private:
  formulon::Workbook& wb_;
  std::size_t sheet_index_;
  std::size_t pivot_index_;
  formulon::pivot::PivotTable& table_;
  std::unique_ptr<formulon::pivot::PivotTable> snapshot_;
};

// Sets the Values-level position of the row (`row`) or column order.
void set_values_position(formulon::pivot::PivotTable& table, bool row, std::optional<std::size_t> position);

// Interns `utf8` in the cache's text storage and returns a Value::text
// referencing the stable backing string.
formulon::Value intern_cache_text(formulon::pivot::PivotCache& cache, std::string_view utf8);

// fm_* enum to engine-enum mapping.
formulon::pivot::PivotAxis pivot_axis_from_fm(fm_pivot_axis_t axis);
formulon::pivot::Aggregation pivot_agg_from_fm(fm_pivot_aggregation_t agg);
formulon::pivot::SubtotalFn pivot_subtotal_from_fm(fm_pivot_aggregation_t agg);
formulon::pivot::ShowValuesAs pivot_show_as_from_fm(fm_pivot_show_values_as_t show_as);
formulon::pivot::FilterType pivot_filter_type_from_fm(fm_pivot_filter_kind_t t);
formulon::pivot::CalendarSystem pivot_calendar_from_fm(fm_pivot_calendar_t c);

// Engine axis to `fm_pivot_axis_t`; `nullopt` for `PivotAxis::None`.
std::optional<fm_pivot_axis_t> pivot_axis_to_fm(formulon::pivot::PivotAxis axis);

// Shared body of the `fm_workbook_pivot_*_count` getters: validates the
// arguments, resolves the table and stores `count(table)` in `*out_count`.
using TableCount = std::size_t (*)(const formulon::pivot::PivotTable& table);
fm_status_t pivot_count(const fm_workbook_t* wb, std::size_t sheet_index, std::size_t pivot_index,
                        std::size_t* out_count, TableCount count);

// Shared body of the table-level pivot edits: checks the worksheet, resolves
// the table, then runs `apply` inside one counted edit.
using TableEdit = fm_status_t (*)(fm_workbook_t* wb, std::size_t sheet_index, std::size_t pivot_index);
fm_status_t pivot_table_edit(fm_workbook_t* wb, std::size_t sheet_index, std::size_t pivot_index, TableEdit apply);

// The counted edit of a patch that changes nothing: the gate without a settle, then a finish with no pass.
fm_status_t finish_unchanged_edit(fm_workbook_t* wb);

// Ensures the record's cell vector has at least `field_index + 1` slots.
// Newly-added slots are initialised to Blank so existing semantics
// match the cache reader's behaviour for short rows.
void grow_record_cells(formulon::pivot::PivotCacheRecord& rec, std::size_t field_index);

// Resolves `field_index` on a const pivot. Returns 0 with `*out_field` (and
// `*out_table` when non-NULL) set, or the error status with the binding error
// populated.
fm_status_t lookup_pivot_field(const fm_workbook_t* wb, std::size_t sheet_index, std::size_t pivot_index,
                               std::size_t field_index, const formulon::pivot::PivotTable** out_table,
                               const formulon::pivot::PivotField** out_field);

// Read-only lookup and field-bounds check shared by the cache-field getters.
// Returns NULL after writing the binding error and reporting its status
// through `out_status`.
const formulon::pivot::PivotCacheField* lookup_cache_field(const fm_workbook_t* wb, std::uint32_t cache_id,
                                                           std::size_t field_index, fm_status_t* out_status);

// NULL guard for `wb` and the valid-date check for `serial`.
fm_status_t check_date_serial(const fm_workbook_t* wb, double serial);

// The default style the desktop spreadsheet gives a new PivotTable.
formulon::pivot::PivotStyleInfo new_pivot_style(const formulon::Workbook& book);

// `text` as a read-record string: `NULL` when it is empty (absent).
inline const char* text_or_null(const char* text) noexcept {
  return text != nullptr && text[0] != '\0' ? text : nullptr;
}

}  // namespace parts
}  // namespace c_api
}  // namespace formulon

#endif  // FORMULON_C_API_PARTS_PIVOT_INTERNAL_H_
