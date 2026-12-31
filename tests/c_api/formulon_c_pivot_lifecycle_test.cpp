// Stable C ABI PivotTable lifecycle, number-format and runtime-id tests.

#include <cstdint>
#include <limits>
#include <optional>
#include <string>

#include "c_api/parts/common.h"
#include "formulon_c_out_index.h"
#include "formulon_c_pivot_test_helpers.h"
#include "formulon_c_record_arg.h"
#include "pivot/pivot_cache.h"
#include "pivot/pivot_table.h"
#include "pivot/pivot_types.h"
#include "workbook.h"

TEST(FormulonCApiPivot, RemovePivotAndCache) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::uint32_t cache_id = 0;
  std::size_t pivot_index = 0;
  ASSERT_EQ(BuildScratchPivot(wb.handle, &cache_id, &pivot_index), 0) << fm_get_last_error_message();

  std::size_t before_pivots = 0;
  std::size_t before_caches = 0;
  ASSERT_EQ(fm_sheet_get_pivot_count(wb.handle, 0, &before_pivots), 0);
  ASSERT_EQ(fm_workbook_get_pivot_cache_count(wb.handle, &before_caches), 0);
  EXPECT_EQ(before_pivots, 1U);
  EXPECT_EQ(before_caches, 1U);

  // Remove the pivot first, then the cache.
  ASSERT_EQ(fm_sheet_remove_pivot(wb.handle, 0, pivot_index), 0);
  std::size_t after_remove_pivots = 99;
  ASSERT_EQ(fm_sheet_get_pivot_count(wb.handle, 0, &after_remove_pivots), 0);
  EXPECT_EQ(after_remove_pivots, 0U);

  ASSERT_EQ(fm_workbook_remove_pivot_cache(wb.handle, cache_id), 0);
  std::size_t after_caches = 99;
  ASSERT_EQ(fm_workbook_get_pivot_cache_count(wb.handle, &after_caches), 0);
  EXPECT_EQ(after_caches, 0U);
}

TEST(FormulonCApiPivot, AutoPivotCacheIdRejectsOverflowAndPreservesOutput) {
  const std::uint32_t max_id = std::numeric_limits<std::uint32_t>::max();
  const fm_status_t invalid = static_cast<fm_status_t>(formulon::FormulonErrorCode::kInvalidArgument);

  WorkbookGuard at_ceiling;
  ASSERT_EQ(fm_workbook_create_default(&at_ceiling.handle), 0);
  std::uint32_t assigned = 0;
  ASSERT_EQ(fm_workbook_add_pivot_cache(at_ceiling.handle, max_id, &assigned), 0) << fm_get_last_error_message();
  EXPECT_EQ(assigned, max_id);
  std::size_t cache_count = 0;
  ASSERT_EQ(fm_workbook_get_pivot_cache_count(at_ceiling.handle, &cache_count), 0);
  EXPECT_EQ(cache_count, 1U);

  assigned = 0xA5A5A5A5U;
  EXPECT_EQ(fm_workbook_add_pivot_cache(at_ceiling.handle, 0U, &assigned), invalid);
  EXPECT_EQ(assigned, 0xA5A5A5A5U);
  ASSERT_EQ(fm_workbook_get_pivot_cache_count(at_ceiling.handle, &cache_count), 0);
  EXPECT_EQ(cache_count, 1U);

  // A free explicit id below the ceiling remains valid, and auto-assignment
  // can still allocate the next id when max(existing_ids) is max-1.
  WorkbookGuard below_ceiling;
  ASSERT_EQ(fm_workbook_create_default(&below_ceiling.handle), 0);
  assigned = 0;
  ASSERT_EQ(fm_workbook_add_pivot_cache(below_ceiling.handle, max_id - 1U, &assigned), 0)
      << fm_get_last_error_message();
  EXPECT_EQ(assigned, max_id - 1U);
  assigned = 0;
  ASSERT_EQ(fm_workbook_add_pivot_cache(below_ceiling.handle, 0U, &assigned), 0) << fm_get_last_error_message();
  EXPECT_EQ(assigned, max_id);
}

TEST(FormulonCApiPivot, RecreatedPivotWakesGetPivotDataAfterRef) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::uint32_t cache_id = 0;
  std::size_t pivot_index = 0;
  ASSERT_EQ(BuildScratchPivot(wb.handle, &cache_id, &pivot_index), 0) << fm_get_last_error_message();
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 0, 0, "=GETPIVOTDATA(\"Sum of Amount\",D1,\"Region\",\"North\")"), 0);
  ASSERT_EQ(fm_workbook_recalc(wb.handle), 0);

  ASSERT_EQ(fm_sheet_remove_pivot(wb.handle, 0, pivot_index), 0) << fm_get_last_error_message();
  ASSERT_EQ(fm_workbook_recalc(wb.handle), 0);
  fm_value_t value{};
  ASSERT_EQ(fm_sheet_get_value(wb.handle, 0, 0, 0, &value), 0);
  ASSERT_EQ(value.kind, FM_VALUE_KIND_ERROR);
  EXPECT_EQ(value.u.error_code, static_cast<std::int32_t>(formulon::ErrorCode::Ref));

  // Recreating and configuring a pivot at the same anchor must dirty the
  // already existing formula, so a subsequent recalc recovers from #REF!.
  std::uint32_t recreated_cache_id = 0;
  std::size_t recreated_pivot_index = 0;
  ASSERT_EQ(BuildScratchPivot(wb.handle, &recreated_cache_id, &recreated_pivot_index), 0)
      << fm_get_last_error_message();
  ASSERT_EQ(fm_workbook_recalc(wb.handle), 0);
  ASSERT_EQ(fm_sheet_get_value(wb.handle, 0, 0, 0, &value), 0);
  ASSERT_EQ(value.kind, FM_VALUE_KIND_NUMBER);
  EXPECT_EQ(value.u.number, 400.0);
}

TEST(FormulonCApiPivot, CacheRemoveBlockedByPivot) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::uint32_t cache_id = 0;
  std::size_t pivot_index = 0;
  ASSERT_EQ(BuildScratchPivot(wb.handle, &cache_id, &pivot_index), 0) << fm_get_last_error_message();

  EXPECT_EQ(fm_workbook_remove_pivot_cache(wb.handle, cache_id), FM_STATUS_PRECONDITION_FAILED);

  // Removing a non-existent cache id is a missing key.
  EXPECT_EQ(fm_workbook_remove_pivot_cache(wb.handle, 9999U), FM_STATUS_NOT_FOUND);
}

TEST(FormulonCApiPivot, NullPointerArgumentsRejected) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::uint32_t cache_id = 0;
  ASSERT_EQ(fm_workbook_add_pivot_cache(wb.handle, 0, &cache_id), 0);
  std::size_t field_index = 99;
  ASSERT_EQ(fm_workbook_add_pivot_cache_field(wb.handle, cache_id, "F", &field_index), 0);

  std::size_t out_count = 0;
  EXPECT_EQ(fm_workbook_get_pivot_cache_count(nullptr, &out_count),
            static_cast<fm_status_t>(formulon::FormulonErrorCode::kBindingNullPointer));
  EXPECT_EQ(fm_workbook_get_pivot_cache_count(wb.handle, nullptr),
            static_cast<fm_status_t>(formulon::FormulonErrorCode::kBindingNullPointer));

  std::size_t fc = 0;
  EXPECT_EQ(fm_workbook_get_pivot_cache_field_count(nullptr, cache_id, &fc),
            static_cast<fm_status_t>(formulon::FormulonErrorCode::kBindingNullPointer));

  EXPECT_EQ(fm_workbook_add_pivot_cache_field(wb.handle, cache_id, nullptr, &field_index),
            static_cast<fm_status_t>(formulon::FormulonErrorCode::kBindingNullPointer));

  EXPECT_EQ(
      fm_workbook_add_pivot_cache_field_shared_item_text(wb.handle, cache_id, field_index, nullptr, ignored_index()),
      static_cast<fm_status_t>(formulon::FormulonErrorCode::kBindingNullPointer));

  std::size_t pivot_index = 99;
  EXPECT_EQ(AddPivot(wb.handle, 0, nullptr, cache_id, 0, 0, &pivot_index),
            static_cast<fm_status_t>(formulon::FormulonErrorCode::kBindingNullPointer));
  EXPECT_STREQ(fm_get_last_error_message(), "spec.name must not be NULL");

  // spec arguments
  EXPECT_EQ(fm_sheet_add_pivot_filter(wb.handle, 0, 0, nullptr, ignored_index()),
            static_cast<fm_status_t>(formulon::FormulonErrorCode::kBindingNullPointer));
}

TEST(FormulonCApiPivot, NullHandleStatusMatchesRecordedError) {
  // The shared-item and record setters resolve their target through a
  // common lookup helper. The status each returns must be the code that
  // helper recorded, so a caller branching on the return value and a
  // caller reading `fm_get_last_error_message` reach the same conclusion.
  const auto null_pointer = static_cast<fm_status_t>(formulon::FormulonErrorCode::kBindingNullPointer);

  const auto expect_null_handle = [&](fm_status_t status) {
    EXPECT_EQ(status, null_pointer);
    EXPECT_NE(std::string(fm_get_last_error_message()).find("wb must not be NULL"), std::string::npos)
        << "message: " << fm_get_last_error_message();
  };

  expect_null_handle(fm_workbook_add_pivot_cache_field_shared_item_number(nullptr, 0U, 0U, 1.0, ignored_index()));
  expect_null_handle(fm_workbook_add_pivot_cache_field_shared_item_bool(nullptr, 0U, 0U, 1, ignored_index()));
  expect_null_handle(fm_workbook_add_pivot_cache_field_shared_item_blank(nullptr, 0U, 0U, ignored_index()));
  expect_null_handle(
      fm_workbook_add_pivot_cache_field_shared_item_error(nullptr, 0U, 0U, /*error=*/1, ignored_index()));
  expect_null_handle(fm_workbook_clear_pivot_cache_field_shared_items(nullptr, 0U, 0U));
  expect_null_handle(fm_workbook_set_pivot_cache_record_number(nullptr, 0U, 0U, 0U, 1.0));
  expect_null_handle(fm_workbook_set_pivot_cache_record_text(nullptr, 0U, 0U, 0U, "x"));
  expect_null_handle(fm_workbook_set_pivot_cache_record_bool(nullptr, 0U, 0U, 0U, 1));
  expect_null_handle(fm_workbook_set_pivot_cache_record_blank(nullptr, 0U, 0U, 0U));
  expect_null_handle(fm_workbook_set_pivot_cache_record_error(nullptr, 0U, 0U, 0U, /*error=*/1));

  // A live handle with an out-of-range field index reports kIndexOutOfRange and
  // an unknown cache id kNotFound, through the same helpers.
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::uint32_t cache_id = 0;
  ASSERT_EQ(fm_workbook_add_pivot_cache(wb.handle, 0, &cache_id), 0);
  std::size_t field_index = 99;
  ASSERT_EQ(fm_workbook_add_pivot_cache_field(wb.handle, cache_id, "F", &field_index), 0);

  EXPECT_EQ(
      fm_workbook_add_pivot_cache_field_shared_item_number(wb.handle, cache_id, field_index + 1U, 1.0, ignored_index()),
      FM_STATUS_INDEX_OUT_OF_RANGE);
  EXPECT_EQ(fm_workbook_add_pivot_cache_field_shared_item_number(wb.handle, cache_id + 100U, field_index, 1.0,
                                                                 ignored_index()),
            FM_STATUS_NOT_FOUND);
  EXPECT_EQ(fm_workbook_set_pivot_cache_record_number(wb.handle, cache_id, /*record_index=*/0U, field_index, 1.0),
            FM_STATUS_INDEX_OUT_OF_RANGE);
}

TEST(FormulonCApiPivot, MissingCacheIdIsNotFound) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::size_t field_count = 0;
  EXPECT_EQ(fm_workbook_get_pivot_cache_field_count(wb.handle, 9999U, &field_count), FM_STATUS_NOT_FOUND);
  std::size_t field_index = 0;
  EXPECT_EQ(fm_workbook_add_pivot_cache_field(wb.handle, 9999U, "F", &field_index), FM_STATUS_NOT_FOUND);
  EXPECT_EQ(fm_workbook_clear_pivot_cache_records(wb.handle, 9999U), FM_STATUS_NOT_FOUND);
  std::size_t pivot_index = 0;
  EXPECT_EQ(AddPivot(wb.handle, 0, "PT", 9999U, 0U, 0U, &pivot_index), FM_STATUS_NOT_FOUND);
}

TEST(FormulonCApiPivot, ShowDetailsRejectsAnOutOfGridCell) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::uint32_t cache_id = 0;
  std::size_t pivot_index = 0;
  ASSERT_EQ(BuildScratchPivot(wb.handle, &cache_id, &pivot_index), 0) << fm_get_last_error_message();
  const auto invalid = static_cast<fm_status_t>(formulon::FormulonErrorCode::kInvalidArgument);
  std::size_t created = 0;
  EXPECT_EQ(fm_sheet_show_pivot_details(wb.handle, 0, pivot_index, 1'048'576U, 0U, &created), invalid);
  EXPECT_EQ(fm_sheet_show_pivot_details(wb.handle, 0, pivot_index, 0U, 16'384U, &created), invalid);
}

TEST(FormulonCApiPivot, OutOfGridAnchorRejected) {
  // Excel grid ceilings; kept as literals so this test needs no core
  // header. Mirrors Sheet::kMaxRows / kMaxCols.
  constexpr std::uint32_t kMaxRows = 1'048'576U;
  constexpr std::uint32_t kMaxCols = 16'384U;

  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::uint32_t cache_id = 0;
  ASSERT_EQ(fm_workbook_add_pivot_cache(wb.handle, 0, &cache_id), 0);
  std::size_t field_index = 99;
  ASSERT_EQ(fm_workbook_add_pivot_cache_field(wb.handle, cache_id, "F", &field_index), 0);

  // create() with an anchor past the grid must be rejected, not stored.
  std::size_t pivot_index = 99;
  EXPECT_EQ(AddPivot(wb.handle, 0, "PT", cache_id, kMaxRows, 0U, &pivot_index),
            static_cast<fm_status_t>(formulon::FormulonErrorCode::kInvalidArgument));
  EXPECT_EQ(AddPivot(wb.handle, 0, "PT", cache_id, 0U, kMaxCols, &pivot_index),
            static_cast<fm_status_t>(formulon::FormulonErrorCode::kInvalidArgument));

  // A valid create succeeds, then set_anchor must reject a cell outside the grid.
  ASSERT_EQ(AddPivot(wb.handle, 0, "PT", cache_id, 0U, 0U, &pivot_index), 0);
  EXPECT_EQ(fm_sheet_set_pivot_anchor(wb.handle, 0, pivot_index, kMaxRows, 0U),
            static_cast<fm_status_t>(formulon::FormulonErrorCode::kInvalidArgument));
  EXPECT_EQ(fm_sheet_set_pivot_anchor(wb.handle, 0, pivot_index, 0U, kMaxCols),
            static_cast<fm_status_t>(formulon::FormulonErrorCode::kInvalidArgument));
  EXPECT_EQ(fm_sheet_set_pivot_anchor(nullptr, 0, pivot_index, 0U, 0U),
            static_cast<fm_status_t>(formulon::FormulonErrorCode::kBindingNullPointer));
  // An in-grid cell still succeeds.
  EXPECT_EQ(fm_sheet_set_pivot_anchor(wb.handle, 0, pivot_index, 1U, 2U), 0);
}

TEST(FormulonCApiPivot, MutationAndClearExportsCompleteTheirLifecycles) {
  // Exercise the C ABI setters that are not needed by the projected-layout
  // examples above.  Each mutation is followed by the corresponding clear
  // where one exists, which also verifies that the handle remains usable
  // across each invalidation boundary.
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::uint32_t cache_id = 0;
  std::size_t pivot_index = 0;
  ASSERT_EQ(BuildScratchPivot(wb.handle, &cache_id, &pivot_index), 0) << fm_get_last_error_message();

  std::uint32_t id_at_zero = 0;
  ASSERT_EQ(fm_workbook_get_pivot_cache_id_at(wb.handle, 0, &id_at_zero), 0);
  EXPECT_EQ(id_at_zero, cache_id);

  const char* field_name = nullptr;
  ASSERT_EQ(fm_workbook_get_pivot_cache_field_name(wb.handle, cache_id, 0, &field_name), 0);
  EXPECT_STREQ(field_name, "Region");

  ASSERT_EQ(fm_workbook_add_pivot_cache_field_shared_item_number(wb.handle, cache_id, 0, 7.0, ignored_index()), 0);
  ASSERT_EQ(fm_workbook_add_pivot_cache_field_shared_item_bool(wb.handle, cache_id, 0, 1, ignored_index()), 0);
  ASSERT_EQ(fm_workbook_add_pivot_cache_field_shared_item_blank(wb.handle, cache_id, 0, ignored_index()), 0);
  ASSERT_EQ(fm_workbook_clear_pivot_cache_field_shared_items(wb.handle, cache_id, 0), 0);
  std::size_t shared_count = 99;
  ASSERT_EQ(fm_workbook_get_pivot_cache_field_shared_item_count(wb.handle, cache_id, 0, &shared_count), 0);
  EXPECT_EQ(shared_count, 0U);

  std::size_t record_index = 99;
  ASSERT_EQ(fm_workbook_add_pivot_cache_record(wb.handle, cache_id, &record_index), 0);
  ASSERT_EQ(fm_workbook_set_pivot_cache_record_text(wb.handle, cache_id, record_index, 0, "North"), 0);
  ASSERT_EQ(fm_workbook_set_pivot_cache_record_bool(wb.handle, cache_id, record_index, 0, 1), 0);
  ASSERT_EQ(fm_workbook_set_pivot_cache_record_blank(wb.handle, cache_id, record_index, 0), 0);
  ASSERT_EQ(fm_workbook_set_pivot_cache_record_error(wb.handle, cache_id, record_index, 0, 1), 0);
  ASSERT_EQ(fm_workbook_clear_pivot_cache_records(wb.handle, cache_id), 0);
  std::size_t record_count = 99;
  ASSERT_EQ(fm_workbook_get_pivot_cache_record_count(wb.handle, cache_id, &record_count), 0);
  EXPECT_EQ(record_count, 0U);

  ASSERT_EQ(fm_sheet_rename_pivot(wb.handle, 0, pivot_index, "Renamed"), 0);
  fm_pivot_grand_totals_patch_t grand_totals = FM_STRUCT_INIT(fm_pivot_grand_totals_patch_t);
  grand_totals.rows_op = FM_PATCH_OP_SET;
  grand_totals.rows = 0;
  grand_totals.columns_op = FM_PATCH_OP_SET;
  grand_totals.columns = 1;
  ASSERT_EQ(fm_sheet_update_pivot_grand_totals(wb.handle, 0, pivot_index, &grand_totals), 0);
  std::size_t field_count = 99;
  ASSERT_EQ(fm_sheet_get_pivot_field_count(wb.handle, 0, pivot_index, &field_count), 0);
  ASSERT_EQ(field_count, 2U);

  ASSERT_EQ(fm_sheet_set_pivot_field_axis(wb.handle, 0, pivot_index, 0, FM_PIVOT_AXIS_ROW), 0);
  ASSERT_EQ(SetPivotFieldSort(wb.handle, 0, pivot_index, 0, FM_PIVOT_SORT_ORDER_ASCENDING, "Amount"), 0);
  ASSERT_EQ(SetPivotFieldSubtotalTop(wb.handle, 0, pivot_index, 0, 1), 0);
  ASSERT_EQ(SetPivotFieldItemVisible(wb.handle, 0, pivot_index, 0, 0, 0), 0);
  ASSERT_EQ(fm_sheet_clear_pivot_field_items(wb.handle, 0, pivot_index, 0), 0);
  const std::int32_t count_only[] = {FM_PIVOT_AGGREGATION_COUNT};
  ASSERT_EQ(fm_sheet_set_pivot_field_subtotal_functions(wb.handle, 0, pivot_index, 0, count_only, 1), 0);
  ASSERT_EQ(fm_sheet_set_pivot_field_subtotal_functions(wb.handle, 0, pivot_index, 0, nullptr, 0), 0);
  // Region holds text: grouping it by date is refused, and clearing a
  // grouping it does not have changes nothing.
  ASSERT_EQ(SetPivotFieldDateGroup(wb.handle, 0, pivot_index, 0, FM_PIVOT_PERIOD_YEARS, FM_PIVOT_CALENDAR_GREGORIAN, 1,
                                   std::numeric_limits<double>::quiet_NaN(), std::numeric_limits<double>::quiet_NaN()),
            static_cast<fm_status_t>(formulon::FormulonErrorCode::kPreconditionFailed));
  ASSERT_EQ(fm_sheet_set_pivot_field_date_group(wb.handle, 0, pivot_index, 0, nullptr), 0);
  ASSERT_EQ(SetPivotFieldNumberFormat(wb.handle, 0, pivot_index, 1, "#,##0.00"), 0);
  const std::uint32_t col_order[] = {1U};
  ASSERT_EQ(fm_sheet_set_pivot_column_field_order(wb.handle, 0, pivot_index, col_order, 1U), 0);

  ASSERT_EQ(fm_sheet_clear_pivot_data_fields(wb.handle, 0, pivot_index), 0);
  std::size_t data_field_count = 99;
  ASSERT_EQ(fm_sheet_get_pivot_data_field_count(wb.handle, 0, pivot_index, &data_field_count), 0);
  EXPECT_EQ(data_field_count, 0U);

  fm_pivot_filter_t filter = FM_STRUCT_INIT(fm_pivot_filter_t);
  filter.field_index = 0;
  filter.kind = FM_PIVOT_FILTER_KIND_LABEL_BEGINS_WITH;
  filter.value_kind = FM_PIVOT_FILTER_OPERAND_KIND_TEXT;
  filter.value_text = "N";
  filter.value_high_kind = FM_PIVOT_FILTER_OPERAND_KIND_ABSENT;
  ASSERT_EQ(fm_sheet_add_pivot_filter(wb.handle, 0, pivot_index, &filter, ignored_index()), 0);
  ASSERT_EQ(fm_sheet_clear_pivot_filters(wb.handle, 0, pivot_index), 0);

  // Clearing moves every field off its axis; the fields, one per cache field, stay.
  ASSERT_EQ(fm_sheet_clear_pivot_fields(wb.handle, 0, pivot_index), 0);
  ASSERT_EQ(fm_sheet_get_pivot_field_count(wb.handle, 0, pivot_index, &field_count), 0);
  EXPECT_EQ(field_count, 2U);
  ASSERT_EQ(fm_workbook_clear_pivot_cache_fields(wb.handle, cache_id), 0);
  ASSERT_EQ(fm_workbook_get_pivot_cache_field_count(wb.handle, cache_id, &field_count), 0);
  EXPECT_EQ(field_count, 0U);
}

namespace {

// A format on Region's first item label, one on the first data field, and a chart format on that data field.
formulon::pivot::PivotTable& FormattedScratchPivot(fm_workbook_t* wb, std::size_t* pivot_index) {
  std::uint32_t cache_id = 0;
  EXPECT_EQ(BuildScratchPivot(wb, &cache_id, pivot_index), 0) << fm_get_last_error_message();
  formulon::pivot::PivotTable& table = *wb->workbook().sheet(0).mutable_pivot_tables()[*pivot_index];
  const auto area = [](std::uint32_t field, std::uint32_t item) {
    formulon::pivot::PivotTableAreaReference reference;
    reference.field = field;
    reference.items.assign(1U, item);
    formulon::pivot::PivotTableArea out;
    out.references = {reference};
    return out;
  };
  constexpr auto kValues = static_cast<std::uint32_t>(formulon::pivot::kValuesFieldPosition);
  formulon::pivot::PivotFormat label;
  label.dxf_id = 1U;
  label.area = area(0U, 0U);
  formulon::pivot::PivotFormat data;
  data.dxf_id = 0U;
  data.area = area(kValues, 0U);
  table.mutable_formats() = {label, data};
  formulon::pivot::PivotChartFormat series;
  series.series = true;
  series.area = area(kValues, 0U);
  table.mutable_chart_formats() = {series};
  return table;
}

}  // namespace

// Emptying the values area removes the data field formats, as removing each data field does; label formats stay.
TEST(FormulonCApiPivot, ClearingDataFieldsRemovesTheirFormats) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::size_t pivot_index = 0;
  const formulon::pivot::PivotTable& table = FormattedScratchPivot(wb.handle, &pivot_index);
  ASSERT_EQ(fm_sheet_clear_pivot_data_fields(wb.handle, 0, pivot_index), 0);
  ASSERT_EQ(table.formats().size(), 1U);
  EXPECT_EQ(table.formats()[0].dxf_id, std::optional<std::uint32_t>(1U));
  EXPECT_TRUE(table.chart_formats().empty());
}

// Clear All removes every format, label formats included; chart formats are left as they are.
TEST(FormulonCApiPivot, ClearAllRemovesEveryFormat) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::size_t pivot_index = 0;
  const formulon::pivot::PivotTable& table = FormattedScratchPivot(wb.handle, &pivot_index);
  ASSERT_EQ(fm_sheet_clear_pivot_fields(wb.handle, 0, pivot_index), 0);
  EXPECT_TRUE(table.formats().empty());
  EXPECT_EQ(table.chart_formats().size(), 1U);
}

// The mark goes with a value filter that names its field by the display name of a data field.
TEST(FormulonCApiPivot, ClearAllDropsTheMeasureFilterOfAFieldNamedByItsDataField) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::uint32_t cache_id = 0;
  std::size_t pivot_index = 0;
  ASSERT_EQ(BuildScratchPivot(wb.handle, &cache_id, &pivot_index), 0) << fm_get_last_error_message();
  formulon::pivot::PivotTable& table = *wb.handle->workbook().sheet(0).mutable_pivot_tables()[pivot_index];
  ASSERT_FALSE(table.data_fields().empty());
  formulon::pivot::PivotField& field = table.mutable_fields()[table.data_fields()[0].field_index];
  field.passthrough_attrs.emplace_back("measureFilter", "1");
  formulon::pivot::PivotFilter filter;
  filter.type = formulon::pivot::FilterType::ValueTop10;
  filter.field_name = table.data_fields()[0].name;
  filter.value = 2;
  table.mutable_active_filters().push_back(filter);
  ASSERT_EQ(fm_sheet_clear_pivot_fields(wb.handle, 0, pivot_index), 0);
  EXPECT_TRUE(table.active_filters().empty());
  for (const auto& attr : table.fields()[1].passthrough_attrs) {
    EXPECT_NE(attr.first, "measureFilter");
  }
}

// A filter kept as read goes with the listed ones.
TEST(FormulonCApiPivot, ClearAllRemovesTheRetainedFilters) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::uint32_t cache_id = 0;
  std::size_t pivot_index = 0;
  ASSERT_EQ(BuildScratchPivot(wb.handle, &cache_id, &pivot_index), 0) << fm_get_last_error_message();
  formulon::pivot::PivotTable& table = *wb.handle->workbook().sheet(0).mutable_pivot_tables()[pivot_index];
  formulon::pivot::RetainedPivotFilter entry;
  entry.xml = "<filter fld=\"0\" type=\"other\" id=\"1\" iMeasureFld=\"0\"/>";
  entry.field_index = 0U;
  table.mutable_retained_filters().push_back(entry);
  ASSERT_EQ(fm_sheet_clear_pivot_fields(wb.handle, 0, pivot_index), 0);
  EXPECT_TRUE(table.retained_filters().empty());
}

namespace {

constexpr fm_status_t kNotFound = FM_STATUS_NOT_FOUND;

std::string FieldNumberFormat(const fm_workbook_t* wb, std::size_t pivot_index, std::size_t field_index) {
  fm_pivot_field_info_t info = FM_STRUCT_INIT(fm_pivot_field_info_t);
  EXPECT_EQ(fm_sheet_get_pivot_field_at(wb, 0, pivot_index, field_index, &info), 0) << fm_get_last_error_message();
  return info.number_format != nullptr ? info.number_format : "<null>";
}

std::string DataFieldNumberFormat(const fm_workbook_t* wb, std::size_t pivot_index, std::size_t data_field_index) {
  fm_pivot_data_field_t spec = FM_STRUCT_INIT(fm_pivot_data_field_t);
  EXPECT_EQ(fm_sheet_get_pivot_data_field_at(wb, 0, pivot_index, data_field_index, &spec), 0)
      << fm_get_last_error_message();
  return spec.number_format != nullptr ? spec.number_format : "<null>";
}

fm_pivot_data_field_t SumOfAmount(const char* number_format) {
  fm_pivot_data_field_t spec = FM_STRUCT_INIT(fm_pivot_data_field_t);
  spec.name = "Sum of Amount";
  spec.field_index = 1U;
  spec.aggregation = FM_PIVOT_AGGREGATION_SUM;
  spec.number_format = number_format;
  spec.show_as = FM_PIVOT_SHOW_VALUES_AS_NORMAL;
  spec.has_show_as_base_field = 0;
  spec.has_show_as_base_item = 0;
  return spec;
}

std::uint32_t PivotRuntimeId(const fm_workbook_t* wb, std::size_t sheet_index, std::size_t pivot_index) {
  std::uint32_t id = 0;
  EXPECT_EQ(fm_sheet_get_pivot_runtime_id(wb, sheet_index, pivot_index, &id), 0) << fm_get_last_error_message();
  return id;
}

std::string PivotName(const fm_workbook_t* wb, std::size_t sheet_index, std::size_t pivot_index) {
  const char* name = nullptr;
  EXPECT_EQ(fm_sheet_get_pivot_name(wb, sheet_index, pivot_index, &name), 0) << fm_get_last_error_message();
  return name != nullptr ? name : "";
}

}  // namespace

TEST(FormulonCApiPivot, NumberFormatCodeRoundTripsThroughEveryInput) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::uint32_t cache_id = 0;
  std::size_t pivot_index = 0;
  ASSERT_EQ(BuildScratchPivot(wb.handle, &cache_id, &pivot_index), 0) << fm_get_last_error_message();
  EXPECT_EQ(FieldNumberFormat(wb.handle, pivot_index, 1), "<null>");
  EXPECT_EQ(DataFieldNumberFormat(wb.handle, pivot_index, 0), "<null>");

  // fm_sheet_update_pivot_field.
  ASSERT_EQ(SetPivotFieldNumberFormat(wb.handle, 0, pivot_index, 1, "0.0%"), 0) << fm_get_last_error_message();
  EXPECT_EQ(FieldNumberFormat(wb.handle, pivot_index, 1), "0.0%");

  // The row field takes the same code.
  ASSERT_EQ(SetPivotFieldNumberFormat(wb.handle, 0, pivot_index, 0, "0.0%"), 0) << fm_get_last_error_message();
  EXPECT_EQ(FieldNumberFormat(wb.handle, pivot_index, 0), "0.0%");

  // fm_sheet_set_pivot_data_field and fm_sheet_add_pivot_data_field.
  const fm_pivot_data_field_t percent = SumOfAmount("0.0%");
  ASSERT_EQ(fm_sheet_set_pivot_data_field(wb.handle, 0, pivot_index, 0, &percent), 0) << fm_get_last_error_message();
  EXPECT_EQ(DataFieldNumberFormat(wb.handle, pivot_index, 0), "0.0%");
  fm_pivot_data_field_t count = SumOfAmount("#,##0");
  count.name = "Count of Amount";
  count.aggregation = FM_PIVOT_AGGREGATION_COUNT;
  std::size_t df_index = 99;
  ASSERT_EQ(fm_sheet_add_pivot_data_field(wb.handle, 0, pivot_index, &count, &df_index), 0)
      << fm_get_last_error_message();
  // "#,##0" is the ECMA-376 code of built-in id 3.
  EXPECT_EQ(DataFieldNumberFormat(wb.handle, pivot_index, df_index), "#,##0");

  // The file stores the id the code was registered under, once per carrier.
  std::uint32_t percent_id = 0;
  ASSERT_EQ(fm_workbook_add_number_format(wb.handle, "0.0%", &percent_id), 0);
  EXPECT_GE(percent_id, 164U);
  const std::string saved = SavedPivotXml(wb.handle);
  EXPECT_NE(saved.find("<pivotField dataField=\"1\" numFmtId=\"" + std::to_string(percent_id) + "\""),
            std::string::npos)
      << saved;
  EXPECT_NE(saved.find("numFmtId=\"3\""), std::string::npos) << saved;

  // A string of digits is a code, not an id; NULL and "" clear.
  ASSERT_EQ(SetPivotFieldNumberFormat(wb.handle, 0, pivot_index, 1, "10"), 0);
  EXPECT_EQ(FieldNumberFormat(wb.handle, pivot_index, 1), "10");
  ASSERT_EQ(SetPivotFieldNumberFormat(wb.handle, 0, pivot_index, 1, ""), 0);
  EXPECT_EQ(FieldNumberFormat(wb.handle, pivot_index, 1), "<null>");
  const fm_pivot_data_field_t cleared = SumOfAmount(nullptr);
  ASSERT_EQ(fm_sheet_set_pivot_data_field(wb.handle, 0, pivot_index, 0, &cleared), 0) << fm_get_last_error_message();
  EXPECT_EQ(DataFieldNumberFormat(wb.handle, pivot_index, 0), "<null>");
}

TEST(FormulonCApiPivot, NumberFormatCodeIsReadAsTypedInTheProfileLocale) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::uint32_t cache_id = 0;
  std::size_t pivot_index = 0;
  ASSERT_EQ(BuildScratchPivot(wb.handle, &cache_id, &pivot_index), 0) << fm_get_last_error_message();
  ASSERT_EQ(fm_workbook_set_profile_id(wb.handle, "mac-365-ja_JP"), 0);
  // 0％ and 0、 as UTF-8: the field patch and the data field narrow them as cell entry does.
  ASSERT_EQ(SetPivotFieldNumberFormat(wb.handle, 0, pivot_index, 1, "0\xEF\xBC\x85"), 0) << fm_get_last_error_message();
  EXPECT_EQ(FieldNumberFormat(wb.handle, pivot_index, 1), "0%");
  const fm_pivot_data_field_t comma = SumOfAmount("0\xE3\x80\x81");
  ASSERT_EQ(fm_sheet_set_pivot_data_field(wb.handle, 0, pivot_index, 0, &comma), 0) << fm_get_last_error_message();
  EXPECT_EQ(DataFieldNumberFormat(wb.handle, pivot_index, 0), "0,");
}

TEST(FormulonCApiPivot, NumberFormatPastTheCustomCapIsRefused) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::uint32_t cache_id = 0;
  std::size_t pivot_index = 0;
  ASSERT_EQ(BuildScratchPivot(wb.handle, &cache_id, &pivot_index), 0) << fm_get_last_error_message();
  const std::size_t base = wb.handle->workbook().styles().num_fmts.size();
  for (std::size_t i = base; i < formulon::kMaxCustomNumFmts; ++i) {
    const std::string code = "0\"c" + std::to_string(i) + "\"";
    std::uint32_t id = 0;
    ASSERT_EQ(fm_workbook_add_number_format(wb.handle, code.c_str(), &id), 0) << code;
  }
  constexpr fm_status_t kPrecondition = FM_STATUS_PRECONDITION_FAILED;
  EXPECT_EQ(SetPivotFieldNumberFormat(wb.handle, 0, pivot_index, 1, "0\"field\""), kPrecondition);
  EXPECT_EQ(FieldNumberFormat(wb.handle, pivot_index, 1), "<null>");
  fm_pivot_data_field_t spec = SumOfAmount("0\"data\"");
  spec.name = "Capped";
  std::size_t df_index = 99;
  EXPECT_EQ(fm_sheet_add_pivot_data_field(wb.handle, 0, pivot_index, &spec, &df_index), kPrecondition);
  EXPECT_EQ(df_index, 99U);
  std::size_t df_count = 0;
  ASSERT_EQ(fm_sheet_get_pivot_data_field_count(wb.handle, 0, pivot_index, &df_count), 0);
  EXPECT_EQ(df_count, 1U);
  EXPECT_EQ(wb.handle->workbook().styles().num_fmts.size(), formulon::kMaxCustomNumFmts);
}

TEST(FormulonCApiPivot, NumberFormatExcelRefusesIsInvalidArgument) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::uint32_t cache_id = 0;
  std::size_t pivot_index = 0;
  ASSERT_EQ(BuildScratchPivot(wb.handle, &cache_id, &pivot_index), 0) << fm_get_last_error_message();
  const std::size_t num_fmts = wb.handle->workbook().styles().num_fmts.size();
  EXPECT_EQ(SetPivotFieldNumberFormat(wb.handle, 0, pivot_index, 1, "0d"), FM_STATUS_INVALID_ARGUMENT);
  EXPECT_EQ(FieldNumberFormat(wb.handle, pivot_index, 1), "<null>");
  fm_pivot_data_field_t spec = SumOfAmount("General0");
  spec.name = "Refused";
  std::size_t df_index = 99;
  EXPECT_EQ(fm_sheet_add_pivot_data_field(wb.handle, 0, pivot_index, &spec, &df_index), FM_STATUS_INVALID_ARGUMENT);
  EXPECT_EQ(df_index, 99U);
  std::size_t df_count = 0;
  ASSERT_EQ(fm_sheet_get_pivot_data_field_count(wb.handle, 0, pivot_index, &df_count), 0);
  EXPECT_EQ(df_count, 1U);
  EXPECT_EQ(wb.handle->workbook().styles().num_fmts.size(), num_fmts);
}

TEST(FormulonCApiPivot, NumberFormatRejectsMalformedUtf8OnEveryInput) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::uint32_t cache_id = 0;
  std::size_t pivot_index = 0;
  ASSERT_EQ(BuildScratchPivot(wb.handle, &cache_id, &pivot_index), 0) << fm_get_last_error_message();
  const char* bad = "0.0\xC3";

  EXPECT_EQ(SetPivotFieldNumberFormat(wb.handle, 0, pivot_index, 1, bad), FM_STATUS_BINDING_UTF8ENCODING_ERROR);
  const fm_pivot_data_field_t df_spec = SumOfAmount(bad);
  std::size_t df_index = 99;
  EXPECT_EQ(fm_sheet_add_pivot_data_field(wb.handle, 0, pivot_index, &df_spec, &df_index),
            FM_STATUS_BINDING_UTF8ENCODING_ERROR);
  EXPECT_EQ(fm_sheet_set_pivot_data_field(wb.handle, 0, pivot_index, 0, &df_spec),
            FM_STATUS_BINDING_UTF8ENCODING_ERROR);
  std::size_t df_count = 0;
  ASSERT_EQ(fm_sheet_get_pivot_data_field_count(wb.handle, 0, pivot_index, &df_count), 0);
  EXPECT_EQ(df_count, 1U);
  EXPECT_EQ(FieldNumberFormat(wb.handle, pivot_index, 1), "<null>");
}

TEST(FormulonCApiPivot, BuiltinIdTakesTheCodeExcelReadsItAs) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  ASSERT_EQ(fm_workbook_set_profile_id(wb.handle, "mac-365-ja_JP"), 0);
  std::uint32_t cache_id = 0;
  std::size_t pivot_index = 0;
  ASSERT_EQ(BuildScratchPivot(wb.handle, &cache_id, &pivot_index), 0) << fm_get_last_error_message();
  FillScratchSource(wb.handle);

  // ja-JP reads id 27 as the Japanese-era date `[$-411]m.d.ge` and renders it in another order.
  constexpr const char* kRead27 = "[$-411]m.d.ge";
  const std::string rendered = "[$-411]ge\\.m\\.d";
  int32_t present = 0;
  const char* code27 = nullptr;
  ASSERT_EQ(fm_workbook_get_number_format(wb.handle, 27U, &present, &code27), 0);
  ASSERT_EQ(present, 1);
  EXPECT_STREQ(code27, kRead27);
  ASSERT_EQ(SetPivotFieldNumberFormat(wb.handle, 0, pivot_index, 1, kRead27), 0) << fm_get_last_error_message();
  EXPECT_NE(SavedPivotXml(wb.handle).find("numFmtId=\"27\""), std::string::npos);
  EXPECT_EQ(FieldNumberFormat(wb.handle, pivot_index, 1), kRead27);

  // Reload (the profile is not saved) and write the read code again: still 27, no custom format registered.
  BufferGuard saved;
  ASSERT_EQ(fm_workbook_save(wb.handle, FM_WORKBOOK_FORMAT_XLSX, &saved.data, &saved.len), 0)
      << fm_get_last_error_message();
  WorkbookGuard reloaded;
  ASSERT_EQ(fm_workbook_load(saved.data, saved.len, nullptr, &reloaded.handle), 0) << fm_get_last_error_message();
  ASSERT_EQ(fm_workbook_set_profile_id(reloaded.handle, "mac-365-ja_JP"), 0);
  ASSERT_EQ(SetPivotFieldNumberFormat(reloaded.handle, 0, 0, 1, kRead27), 0) << fm_get_last_error_message();
  const std::string resaved = SavedPivotXml(reloaded.handle);
  EXPECT_NE(resaved.find("numFmtId=\"27\""), std::string::npos) << resaved;
  const char* custom = nullptr;
  ASSERT_EQ(fm_workbook_get_number_format(reloaded.handle, 164U, &present, &custom), 0);
  EXPECT_EQ(present, 0);

  // The rendering is not the code Excel reads for 27, so it takes a custom id.
  ASSERT_EQ(SetPivotFieldNumberFormat(reloaded.handle, 0, 0, 1, rendered.c_str()), 0) << fm_get_last_error_message();
  EXPECT_EQ(SavedPivotXml(reloaded.handle).find("numFmtId=\"27\""), std::string::npos);
  ASSERT_EQ(fm_workbook_get_number_format(reloaded.handle, 164U, &present, &custom), 0);
  EXPECT_EQ(present, 1);
}

TEST(FormulonCApiPivot, LayoutValueCellsCarryTheDataFieldFormatCode) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::uint32_t cache_id = 0;
  std::size_t pivot_index = 0;
  ASSERT_EQ(BuildScratchPivot(wb.handle, &cache_id, &pivot_index), 0) << fm_get_last_error_message();
  const fm_pivot_data_field_t percent = SumOfAmount("0.0%");
  ASSERT_EQ(fm_sheet_set_pivot_data_field(wb.handle, 0, pivot_index, 0, &percent), 0) << fm_get_last_error_message();

  PivotCellsGuard projected;
  ASSERT_EQ(fm_sheet_get_pivot_layout(wb.handle, 0, pivot_index, &projected.handle), 0) << fm_get_last_error_message();
  std::size_t values = 0;
  for (const fm_pivot_cell_info_t& cell : CollectCells(projected.handle)) {
    if (cell.value.kind != FM_VALUE_KIND_NUMBER ||
        (cell.kind != FM_PIVOT_CELL_KIND_DATA && cell.kind != FM_PIVOT_CELL_KIND_GRAND_TOTAL)) {
      continue;
    }
    ++values;
    ASSERT_NE(cell.number_format, nullptr);
    EXPECT_STREQ(cell.number_format, "0.0%") << "row=" << cell.row << " col=" << cell.col;
  }
  // North, South and the grand total.
  EXPECT_EQ(values, 3U);
}

TEST(FormulonCApiPivot, RuntimeIdFollowsThePivotAcrossEditsAndIsNeverReused) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::uint32_t cache_id = 0;
  std::size_t pivot_index = 0;
  ASSERT_EQ(BuildScratchPivot(wb.handle, &cache_id, &pivot_index), 0) << fm_get_last_error_message();
  std::size_t second = 99;
  ASSERT_EQ(AddPivot(wb.handle, 0, "PT2", cache_id, 0U, 7U, &second), 0) << fm_get_last_error_message();
  ASSERT_EQ(second, 1U);

  const std::uint32_t first_id = PivotRuntimeId(wb.handle, 0, 0);
  const std::uint32_t second_id = PivotRuntimeId(wb.handle, 0, 1);
  EXPECT_NE(first_id, 0U);
  EXPECT_NE(second_id, 0U);
  EXPECT_NE(first_id, second_id);
  EXPECT_EQ(PivotRuntimeId(wb.handle, 0, 0), first_id);

  std::size_t index = 99;
  EXPECT_EQ(fm_sheet_resolve_pivot_runtime_id(wb.handle, 0, 0U, &index), kNotFound);
  EXPECT_EQ(index, 99U);

  // An edit growing the report over a merge blocks it; the id stays.
  ASSERT_EQ(fm_sheet_add_merge(wb.handle, 0U, record_arg(fm_cell_rect_t{0U, 5U, 1U, 5U}), nullptr), 0)
      << fm_get_last_error_message();
  fm_pivot_data_field_t widen = SumOfAmount("");
  widen.name = "Count of Amount";
  widen.aggregation = FM_PIVOT_AGGREGATION_COUNT;
  std::size_t df_index = 99;
  ASSERT_EQ(fm_sheet_add_pivot_data_field(wb.handle, 0U, 0U, &widen, &df_index), 0) << fm_get_last_error_message();
  std::int32_t blocked = 0;
  fm_spill_info_t spill = FM_STRUCT_INIT(fm_spill_info_t);
  ASSERT_EQ(fm_sheet_get_pivot_spill(wb.handle, 0U, 0U, &blocked, &spill), 0) << fm_get_last_error_message();
  EXPECT_EQ(blocked, 1);
  ASSERT_EQ(fm_sheet_resolve_pivot_runtime_id(wb.handle, 0, first_id, &index), 0) << fm_get_last_error_message();
  EXPECT_EQ(index, 0U);
  EXPECT_EQ(PivotRuntimeId(wb.handle, 0, 0), first_id);

  // A copied sheet's pivots are new objects with ids of their own.
  std::size_t copy = 99;
  ASSERT_EQ(fm_workbook_copy_sheet(wb.handle, 0, 1, "Copy", &copy), 0) << fm_get_last_error_message();
  const std::uint32_t copy_first = PivotRuntimeId(wb.handle, copy, 0);
  const std::uint32_t copy_second = PivotRuntimeId(wb.handle, copy, 1);
  for (const std::uint32_t id : {copy_first, copy_second}) {
    EXPECT_NE(id, first_id);
    EXPECT_NE(id, second_id);
  }
  EXPECT_NE(copy_first, copy_second);
  EXPECT_EQ(fm_sheet_resolve_pivot_runtime_id(wb.handle, copy, first_id, &index), kNotFound);

  // Removing the preceding pivot moves the second one down; the id follows it.
  ASSERT_EQ(fm_sheet_remove_pivot(wb.handle, 0, 0), 0) << fm_get_last_error_message();
  ASSERT_EQ(fm_sheet_resolve_pivot_runtime_id(wb.handle, 0, second_id, &index), 0) << fm_get_last_error_message();
  EXPECT_EQ(index, 0U);
  EXPECT_EQ(PivotName(wb.handle, 0, index), "PT2");
  EXPECT_EQ(fm_sheet_resolve_pivot_runtime_id(wb.handle, 0, first_id, &index), kNotFound);

  // Another sheet's row deletion and removal leave it alone.
  std::size_t other = 99;
  ASSERT_EQ(fm_workbook_add_sheet(wb.handle, "Other", append_position(wb.handle), &other), 0)
      << fm_get_last_error_message();
  ASSERT_EQ(fm_sheet_delete_rows(wb.handle, other, 0U, 1U), 0) << fm_get_last_error_message();
  ASSERT_EQ(fm_workbook_remove_sheet(wb.handle, copy), 0) << fm_get_last_error_message();
  ASSERT_EQ(fm_sheet_resolve_pivot_runtime_id(wb.handle, 0, second_id, &index), 0) << fm_get_last_error_message();
  EXPECT_EQ(PivotName(wb.handle, 0, index), "PT2");

  // A pivot added after a removal gets an id never handed out before.
  std::size_t added = 99;
  ASSERT_EQ(AddPivot(wb.handle, 0, "PT3", cache_id, 20U, 0U, &added), 0) << fm_get_last_error_message();
  const std::uint32_t added_id = PivotRuntimeId(wb.handle, 0, added);
  for (const std::uint32_t id : {first_id, second_id, copy_first, copy_second}) {
    EXPECT_NE(added_id, id);
  }

  std::uint32_t out = 0;
  EXPECT_EQ(fm_sheet_get_pivot_runtime_id(wb.handle, 0, 9, &out), FM_STATUS_INDEX_OUT_OF_RANGE);
  EXPECT_EQ(fm_sheet_get_pivot_runtime_id(wb.handle, 0, 0, nullptr), FM_STATUS_BINDING_NULL_POINTER);
  EXPECT_EQ(fm_sheet_resolve_pivot_runtime_id(wb.handle, 0, added_id, nullptr), FM_STATUS_BINDING_NULL_POINTER);
  EXPECT_EQ(fm_sheet_resolve_pivot_runtime_id(wb.handle, 9, added_id, &index), FM_STATUS_SHEET_INDEX_OUT_OF_RANGE);
}

// A label of a short-date field reads date-time (22) for an item with a time of day, and keeps 14 for a whole day.
TEST(FormulonCApiPivot, LayoutDateLabelsWithATimeCarryTheDateTimeFormatCode) {
  constexpr double kWithTime = 45366.375;
  constexpr double kWholeDay = 45367.0;
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  fm_cell_xf_t xf{};
  xf.num_fmt_id = 14U;
  xf.apply_number_format = FM_TRISTATE_TRUE;
  std::uint32_t short_date = 0;
  ASSERT_EQ(fm_workbook_add_cell_xf(wb.handle, &xf, &short_date), 0) << fm_get_last_error_message();
  ASSERT_EQ(fm_sheet_set_text(wb.handle, 0U, 0U, 0U, "Date"), 0);
  ASSERT_EQ(fm_sheet_set_text(wb.handle, 0U, 0U, 1U, "Amount"), 0);
  const double dates[] = {kWithTime, kWholeDay};
  for (std::uint32_t i = 0; i < 2U; ++i) {
    ASSERT_EQ(fm_sheet_set_number(wb.handle, 0U, i + 1U, 0U, dates[i]), 0);
    ASSERT_EQ(fm_sheet_set_cell_xf_index(wb.handle, 0U, i + 1U, 0U, short_date), 0);
    ASSERT_EQ(fm_sheet_set_number(wb.handle, 0U, i + 1U, 1U, 10.0), 0);
  }

  std::uint32_t cache_id = 0;
  ASSERT_EQ(fm_workbook_add_pivot_cache(wb.handle, 0, &cache_id), 0);
  ASSERT_EQ(SetPivotCacheWorksheetSource(wb.handle, cache_id, /*present=*/1, "A1:B3", "Sheet1", nullptr), 0);
  std::size_t date_field = 0;
  std::size_t amount_field = 0;
  ASSERT_EQ(fm_workbook_add_pivot_cache_field(wb.handle, cache_id, "Date", &date_field), 0);
  ASSERT_EQ(fm_workbook_add_pivot_cache_field(wb.handle, cache_id, "Amount", &amount_field), 0);
  ASSERT_EQ(fm_workbook_refresh_pivot_cache(wb.handle, cache_id), 0) << fm_get_last_error_message();
  std::size_t pivot_index = 0;
  ASSERT_EQ(AddPivot(wb.handle, 0, "PT", cache_id, /*anchor_row=*/0U, /*anchor_col=*/3U, &pivot_index), 0);
  ASSERT_EQ(fm_sheet_set_pivot_field_axis(wb.handle, 0, pivot_index, date_field, FM_PIVOT_AXIS_ROW), 0);
  fm_pivot_data_field_t sum = SumOfAmount("");
  sum.field_index = static_cast<std::uint32_t>(amount_field);
  std::size_t data_index = 0;
  ASSERT_EQ(fm_sheet_add_pivot_data_field(wb.handle, 0, pivot_index, &sum, &data_index), 0)
      << fm_get_last_error_message();

  const auto code_of = [&wb](std::uint32_t id) {
    std::int32_t present = 0;
    const char* code = nullptr;
    EXPECT_EQ(fm_workbook_get_number_format(wb.handle, id, &present, &code), 0);
    return std::string(present != 0 ? code : "");
  };
  const std::string date_time = code_of(22U);
  const std::string date_only = code_of(14U);
  ASSERT_NE(date_time, date_only);

  PivotCellsGuard projected;
  ASSERT_EQ(fm_sheet_get_pivot_layout(wb.handle, 0, pivot_index, &projected.handle), 0) << fm_get_last_error_message();
  // Item labels are text drawn with their code; the items sort ascending, so the timed one comes first.
  std::vector<std::string> codes;
  for (const fm_pivot_cell_info_t& cell : CollectCells(projected.handle)) {
    if (cell.kind == FM_PIVOT_CELL_KIND_ROW_LABEL && cell.number_format != nullptr && cell.number_format[0] != '\0') {
      codes.emplace_back(cell.number_format);
    }
  }
  EXPECT_EQ(codes, (std::vector<std::string>{date_time, date_only}));
}

TEST(FormulonCApiPivot, ClearingSharedItemsDropsTheirPerItemFlags) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::uint32_t cache_id = 0;
  ASSERT_EQ(fm_workbook_add_pivot_cache(wb.handle, 0, &cache_id), 0);
  std::size_t field_index = 99;
  ASSERT_EQ(fm_workbook_add_pivot_cache_field(wb.handle, cache_id, "F", &field_index), 0);
  formulon::pivot::PivotCache* cache = nullptr;
  for (const auto& candidate : wb.handle->workbook().mutable_pivot_caches()) {
    if (candidate->cache_id() == cache_id) {
      cache = candidate.get();
    }
  }
  ASSERT_NE(cache, nullptr);
  // A loaded field whose first item is a kept missing item and whose second is a calculated item.
  formulon::pivot::PivotCacheField& field = cache->mutable_fields()[field_index];
  field.shared_items = {formulon::Value::number(1.0), formulon::Value::number(2.0)};
  field.shared_item_is_missing = {true, false};
  field.shared_item_is_calculated = {false, true};

  ASSERT_EQ(fm_workbook_clear_pivot_cache_field_shared_items(wb.handle, cache_id, field_index), 0);
  std::size_t index = 99;
  ASSERT_EQ(fm_workbook_add_pivot_cache_field_shared_item_number(wb.handle, cache_id, field_index, 5.0, &index), 0);
  ASSERT_EQ(fm_workbook_add_pivot_cache_field_shared_item_number(wb.handle, cache_id, field_index, 6.0, &index), 0);
  EXPECT_FALSE(formulon::pivot::flag_at(field.shared_item_is_missing, 0));
  EXPECT_FALSE(formulon::pivot::flag_at(field.shared_item_is_calculated, 1));
}

// The content hints of a loaded cache field describe the values it was saved with; an edited field states its own.
TEST(FormulonCApiPivot, AnEditedLoadedCacheFieldStatesTheHintsOfItsValues) {
  WorkbookGuard wb;
  LoadScratchPivot(wb);
  std::uint32_t cache_id = 0;
  ASSERT_EQ(fm_workbook_get_pivot_cache_id_at(wb.handle, 0, &cache_id), 0);
  const auto types = [&]() {
    fm_pivot_cache_field_types_info_t info = FM_STRUCT_INIT(fm_pivot_cache_field_types_info_t);
    EXPECT_EQ(fm_workbook_get_pivot_cache_field_types(wb.handle, cache_id, 1U, &info), 0)
        << fm_get_last_error_message();
    return info;
  };
  ASSERT_EQ(types().contains_number, 1);
  ASSERT_EQ(types().contains_string, 0);
  ASSERT_EQ(fm_workbook_set_pivot_cache_record_text(wb.handle, cache_id, 0U, 1U, "n/a"), 0)
      << fm_get_last_error_message();
  EXPECT_EQ(types().contains_string, 1);
  EXPECT_EQ(types().contains_mixed_types, 1);
  BufferGuard saved;
  ASSERT_EQ(fm_workbook_save(wb.handle, FM_WORKBOOK_FORMAT_XLSX, &saved.data, &saved.len), 0)
      << fm_get_last_error_message();
  const std::string definition = ExtractZipEntry(std::vector<std::uint8_t>(saved.data, saved.data + saved.len),
                                                 "xl/pivotCache/pivotCacheDefinition1.xml");
  EXPECT_NE(definition.find("containsMixedTypes=\"1\""), std::string::npos) << definition;
}

// A calculated item is a shared item of its field, so its formula goes with the items.
TEST(FormulonCApiPivot, ClearingTheItemsOfACacheFieldDropsItsCalculatedItems) {
  for (const bool whole_cache : {false, true}) {
    SCOPED_TRACE(whole_cache);
    WorkbookGuard wb;
    LoadScratchPivot(wb);
    std::uint32_t cache_id = 0;
    ASSERT_EQ(fm_workbook_get_pivot_cache_id_at(wb.handle, 0, &cache_id), 0);
    ASSERT_EQ(
        fm_workbook_add_pivot_cache_calculated_item(wb.handle, cache_id, 0U, "Extra", "North+South", ignored_index()),
        0)
        << fm_get_last_error_message();
    ASSERT_EQ(whole_cache ? fm_workbook_clear_pivot_cache_fields(wb.handle, cache_id)
                          : fm_workbook_clear_pivot_cache_field_shared_items(wb.handle, cache_id, 0U),
              0)
        << fm_get_last_error_message();
    std::size_t count = 99;
    ASSERT_EQ(fm_workbook_get_pivot_cache_calculated_item_count(wb.handle, cache_id, &count), 0);
    EXPECT_EQ(count, 0U);
    if (!whole_cache) {
      EXPECT_FALSE(wb.handle->workbook().pivot_caches()[0]->fields()[0].shared_items_hints.present);
    }
  }
}

// A pivot carries one field per cache field, also when the cache loses its fields and gets new ones.
TEST(FormulonCApiPivot, ClearingTheCacheFieldsEmptiesItsPivots) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::uint32_t cache_id = 0;
  std::size_t pivot_index = 0;
  ASSERT_EQ(BuildScratchPivot(wb.handle, &cache_id, &pivot_index), 0) << fm_get_last_error_message();
  fm_pivot_filter_t filter = FM_STRUCT_INIT(fm_pivot_filter_t);
  filter.field_index = 0;
  filter.kind = FM_PIVOT_FILTER_KIND_LABEL_BEGINS_WITH;
  filter.value_kind = FM_PIVOT_FILTER_OPERAND_KIND_TEXT;
  filter.value_text = "N";
  ASSERT_EQ(fm_sheet_add_pivot_filter(wb.handle, 0, pivot_index, &filter, ignored_index()), 0)
      << fm_get_last_error_message();

  ASSERT_EQ(fm_workbook_clear_pivot_cache_fields(wb.handle, cache_id), 0) << fm_get_last_error_message();
  const formulon::pivot::PivotTable& table = *wb.handle->workbook().sheet(0).pivot_tables()[pivot_index];
  EXPECT_TRUE(table.fields().empty());
  EXPECT_TRUE(table.data_fields().empty());
  EXPECT_TRUE(table.row_field_order().empty());
  EXPECT_TRUE(table.active_filters().empty());

  ASSERT_EQ(fm_workbook_add_pivot_cache_field(wb.handle, cache_id, "Fresh", ignored_index()), 0)
      << fm_get_last_error_message();
  ASSERT_EQ(table.fields().size(), 1U);
  EXPECT_EQ(table.fields()[0].source_name, "Fresh");
  EXPECT_EQ(table.fields()[0].axis, formulon::pivot::PivotAxis::None);
}

// A formula of one field's item may be for items of another; that field losing its items leaves the formula.
TEST(FormulonCApiPivot, ClearingAnotherFieldsItemsKeepsACalculatedItemsFormula) {
  WorkbookGuard wb;
  LoadScratchPivot(wb);
  std::uint32_t cache_id = 0;
  ASSERT_EQ(fm_workbook_get_pivot_cache_id_at(wb.handle, 0, &cache_id), 0);
  ASSERT_EQ(
      fm_workbook_add_pivot_cache_calculated_item(wb.handle, cache_id, 0U, "Extra", "North+South", ignored_index()), 0)
      << fm_get_last_error_message();
  formulon::pivot::PivotCache& cache = *wb.handle->workbook().mutable_pivot_caches()[0];
  formulon::pivot::PivotAreaReference& amounts = cache.mutable_calculated_items()[0].area.references.emplace_back();
  amounts.field = 1U;
  amounts.items.push_back(0U);
  ASSERT_EQ(fm_workbook_clear_pivot_cache_field_shared_items(wb.handle, cache_id, 1U), 0)
      << fm_get_last_error_message();
  ASSERT_EQ(cache.calculated_items().size(), 1U);
  EXPECT_EQ(cache.calculated_items()[0].area.references.back().field, 1U);
  EXPECT_TRUE(cache.calculated_items()[0].area.references.back().items.empty());
}
