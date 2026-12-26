// A NULL workbook handle is refused by the sheet check every sheet-scoped entry point runs first: the status is
// the null-pointer code and the message names `wb`.

#include <string>

#include "formulon_c_pivot_test_helpers.h"

namespace {

constexpr fm_status_t kNullPointer = static_cast<fm_status_t>(formulon::FormulonErrorCode::kBindingNullPointer);

void ExpectNullWorkbook(fm_status_t status, const char* entry) {
  EXPECT_EQ(status, kNullPointer) << entry;
  const char* message = fm_get_last_error_message();
  EXPECT_EQ(std::string(message != nullptr ? message : ""), "wb must not be NULL") << entry;
}

struct NullWorkbookCase {
  const char* entry;
  fm_status_t (*call)();
};

// Every pivot entry point with a workbook argument, except those that refuse a value before the workbook check.
const NullWorkbookCase kPivotNullWorkbookCases[] = {
    {"sheet_get_pivot_count", [] { return fm_sheet_get_pivot_count(nullptr, 0U, nullptr); }},
    {"workbook_get_pivot_cache_count", [] { return fm_workbook_get_pivot_cache_count(nullptr, nullptr); }},
    {"workbook_get_pivot_cache_id_at", [] { return fm_workbook_get_pivot_cache_id_at(nullptr, 0U, nullptr); }},
    {"workbook_add_pivot_cache", [] { return fm_workbook_add_pivot_cache(nullptr, 0U, nullptr); }},
    {"workbook_remove_pivot_cache", [] { return fm_workbook_remove_pivot_cache(nullptr, 0U); }},
    {"workbook_get_pivot_cache_worksheet_source",
     [] { return fm_workbook_get_pivot_cache_worksheet_source(nullptr, 0U, nullptr, nullptr); }},
    {"workbook_get_pivot_cache_worksheet_source_range",
     [] { return fm_workbook_get_pivot_cache_worksheet_source_range(nullptr, 0U, nullptr, nullptr); }},
    {"workbook_set_pivot_cache_worksheet_source",
     [] { return fm_workbook_set_pivot_cache_worksheet_source(nullptr, 0U, nullptr); }},
    {"workbook_refresh_pivot_cache", [] { return fm_workbook_refresh_pivot_cache(nullptr, 0U); }},
    {"workbook_get_pivot_cache_field_count",
     [] { return fm_workbook_get_pivot_cache_field_count(nullptr, 0U, nullptr); }},
    {"workbook_get_pivot_cache_field_name",
     [] { return fm_workbook_get_pivot_cache_field_name(nullptr, 0U, 0U, nullptr); }},
    {"workbook_get_pivot_cache_field_index",
     [] { return fm_workbook_get_pivot_cache_field_index(nullptr, 0U, nullptr, nullptr, nullptr); }},
    {"workbook_get_pivot_cache_field_types",
     [] { return fm_workbook_get_pivot_cache_field_types(nullptr, 0U, 0U, nullptr); }},
    {"workbook_add_pivot_cache_field", [] { return fm_workbook_add_pivot_cache_field(nullptr, 0U, nullptr, nullptr); }},
    {"workbook_clear_pivot_cache_fields", [] { return fm_workbook_clear_pivot_cache_fields(nullptr, 0U); }},
    {"workbook_get_pivot_cache_record_count",
     [] { return fm_workbook_get_pivot_cache_record_count(nullptr, 0U, nullptr); }},
    {"workbook_get_pivot_cache_record_value",
     [] { return fm_workbook_get_pivot_cache_record_value(nullptr, 0U, 0U, 0U, nullptr); }},
    {"workbook_is_pivot_cache_record_value_date",
     [] { return fm_workbook_is_pivot_cache_record_value_date(nullptr, 0U, 0U, 0U, nullptr); }},
    {"workbook_add_pivot_cache_record", [] { return fm_workbook_add_pivot_cache_record(nullptr, 0U, nullptr); }},
    {"workbook_clear_pivot_cache_records", [] { return fm_workbook_clear_pivot_cache_records(nullptr, 0U); }},
    {"workbook_set_pivot_cache_record_bool",
     [] { return fm_workbook_set_pivot_cache_record_bool(nullptr, 0U, 0U, 0U, {}); }},
    {"workbook_set_pivot_cache_record_blank",
     [] { return fm_workbook_set_pivot_cache_record_blank(nullptr, 0U, 0U, 0U); }},
    {"workbook_get_pivot_cache_options", [] { return fm_workbook_get_pivot_cache_options(nullptr, 0U, nullptr); }},
    {"workbook_update_pivot_cache_options",
     [] { return fm_workbook_update_pivot_cache_options(nullptr, 0U, nullptr); }},
    {"workbook_get_pivot_cache_field_formula",
     [] { return fm_workbook_get_pivot_cache_field_formula(nullptr, 0U, 0U, nullptr, nullptr); }},
    {"workbook_add_pivot_cache_calculated_field",
     [] { return fm_workbook_add_pivot_cache_calculated_field(nullptr, 0U, nullptr, nullptr, nullptr); }},
    {"workbook_set_pivot_cache_calculated_field_formula",
     [] { return fm_workbook_set_pivot_cache_calculated_field_formula(nullptr, 0U, 0U, nullptr); }},
    {"workbook_remove_pivot_cache_calculated_field",
     [] { return fm_workbook_remove_pivot_cache_calculated_field(nullptr, 0U, 0U); }},
    {"workbook_add_pivot_cache_calculated_item",
     [] { return fm_workbook_add_pivot_cache_calculated_item(nullptr, 0U, 0U, nullptr, nullptr, nullptr); }},
    {"workbook_get_pivot_cache_calculated_item_count",
     [] { return fm_workbook_get_pivot_cache_calculated_item_count(nullptr, 0U, nullptr); }},
    {"workbook_get_pivot_cache_calculated_item_at",
     [] { return fm_workbook_get_pivot_cache_calculated_item_at(nullptr, 0U, 0U, nullptr); }},
    {"workbook_set_pivot_cache_calculated_item_formula",
     [] { return fm_workbook_set_pivot_cache_calculated_item_formula(nullptr, 0U, 0U, nullptr); }},
    {"workbook_move_pivot_cache_calculated_item",
     [] { return fm_workbook_move_pivot_cache_calculated_item(nullptr, 0U, 0U, 0U); }},
    {"workbook_remove_pivot_cache_calculated_item",
     [] { return fm_workbook_remove_pivot_cache_calculated_item(nullptr, 0U, 0U); }},
    {"sheet_get_pivot_data_field_count", [] { return fm_sheet_get_pivot_data_field_count(nullptr, 0U, 0U, nullptr); }},
    {"sheet_add_pivot_data_field", [] { return fm_sheet_add_pivot_data_field(nullptr, 0U, 0U, nullptr, nullptr); }},
    {"sheet_clear_pivot_data_fields", [] { return fm_sheet_clear_pivot_data_fields(nullptr, 0U, 0U); }},
    {"sheet_set_pivot_data_field", [] { return fm_sheet_set_pivot_data_field(nullptr, 0U, 0U, 0U, nullptr); }},
    {"sheet_get_pivot_data_field_at", [] { return fm_sheet_get_pivot_data_field_at(nullptr, 0U, 0U, 0U, nullptr); }},
    {"sheet_get_pivot_data_field_default_name",
     [] { return fm_sheet_get_pivot_data_field_default_name(nullptr, 0U, 0U, 0U, {}, 0U, nullptr); }},
    {"sheet_set_pivot_page_field_order",
     [] { return fm_sheet_set_pivot_page_field_order(nullptr, 0U, 0U, nullptr, 1U); }},
    {"sheet_get_pivot_page_field_order",
     [] { return fm_sheet_get_pivot_page_field_order(nullptr, 0U, 0U, nullptr, 1U, nullptr); }},
    {"sheet_get_pivot_field_count", [] { return fm_sheet_get_pivot_field_count(nullptr, 0U, 0U, nullptr); }},
    {"sheet_clear_pivot_fields", [] { return fm_sheet_clear_pivot_fields(nullptr, 0U, 0U); }},
    {"sheet_set_pivot_field_axis", [] { return fm_sheet_set_pivot_field_axis(nullptr, 0U, 0U, 0U, {}); }},
    {"sheet_update_pivot_field", [] { return fm_sheet_update_pivot_field(nullptr, 0U, 0U, 0U, nullptr); }},
    {"sheet_update_pivot_field_item",
     [] { return fm_sheet_update_pivot_field_item(nullptr, 0U, 0U, 0U, 0U, nullptr); }},
    {"sheet_add_pivot_field_item",
     [] { return fm_sheet_add_pivot_field_item(nullptr, 0U, 0U, 0U, nullptr, {}, nullptr); }},
    {"sheet_add_pivot_field_item_by_cache_index",
     [] { return fm_sheet_add_pivot_field_item_by_cache_index(nullptr, 0U, 0U, 0U, 0U, {}, nullptr); }},
    {"sheet_clear_pivot_field_items", [] { return fm_sheet_clear_pivot_field_items(nullptr, 0U, 0U, 0U); }},
    {"sheet_set_pivot_field_subtotal_functions",
     [] { return fm_sheet_set_pivot_field_subtotal_functions(nullptr, 0U, 0U, 0U, nullptr, 1U); }},
    {"sheet_get_pivot_field_at", [] { return fm_sheet_get_pivot_field_at(nullptr, 0U, 0U, 0U, nullptr); }},
    {"sheet_get_pivot_field_item_count",
     [] { return fm_sheet_get_pivot_field_item_count(nullptr, 0U, 0U, 0U, nullptr); }},
    {"sheet_get_pivot_field_item_at",
     [] { return fm_sheet_get_pivot_field_item_at(nullptr, 0U, 0U, 0U, 0U, nullptr); }},
    {"sheet_get_pivot_filter_count", [] { return fm_sheet_get_pivot_filter_count(nullptr, 0U, 0U, nullptr); }},
    {"sheet_get_pivot_filter_at", [] { return fm_sheet_get_pivot_filter_at(nullptr, 0U, 0U, 0U, nullptr); }},
    {"sheet_add_pivot_filter", [] { return fm_sheet_add_pivot_filter(nullptr, 0U, 0U, nullptr, nullptr); }},
    {"sheet_clear_pivot_filters", [] { return fm_sheet_clear_pivot_filters(nullptr, 0U, 0U); }},
    {"sheet_remove_pivot_filter", [] { return fm_sheet_remove_pivot_filter(nullptr, 0U, 0U, 0U); }},
    {"sheet_set_pivot_field_date_group",
     [] { return fm_sheet_set_pivot_field_date_group(nullptr, 0U, 0U, 0U, nullptr); }},
    {"sheet_set_pivot_field_numeric_group",
     [] { return fm_sheet_set_pivot_field_numeric_group(nullptr, 0U, 0U, 0U, nullptr); }},
    {"sheet_get_pivot_field_date_group",
     [] { return fm_sheet_get_pivot_field_date_group(nullptr, 0U, 0U, 0U, nullptr, nullptr); }},
    {"sheet_get_pivot_field_numeric_group",
     [] { return fm_sheet_get_pivot_field_numeric_group(nullptr, 0U, 0U, 0U, nullptr, nullptr); }},
    {"sheet_get_pivot_layout", [] { return fm_sheet_get_pivot_layout(nullptr, 0U, 0U, nullptr); }},
    {"sheet_update_pivot_grand_totals", [] { return fm_sheet_update_pivot_grand_totals(nullptr, 0U, 0U, nullptr); }},
    {"sheet_update_pivot_style_options", [] { return fm_sheet_update_pivot_style_options(nullptr, 0U, 0U, nullptr); }},
    {"sheet_get_pivot_report_layout", [] { return fm_sheet_get_pivot_report_layout(nullptr, 0U, 0U, nullptr); }},
    {"sheet_set_pivot_report_layout", [] { return fm_sheet_set_pivot_report_layout(nullptr, 0U, 0U, {}); }},
    {"sheet_get_pivot_grand_totals", [] { return fm_sheet_get_pivot_grand_totals(nullptr, 0U, 0U, nullptr); }},
    {"sheet_get_pivot_style_options",
     [] { return fm_sheet_get_pivot_style_options(nullptr, 0U, 0U, nullptr, nullptr); }},
    {"sheet_get_pivot_options", [] { return fm_sheet_get_pivot_options(nullptr, 0U, 0U, nullptr); }},
    {"sheet_update_pivot_options", [] { return fm_sheet_update_pivot_options(nullptr, 0U, 0U, nullptr); }},
    {"workbook_get_pivot_cache_field_shared_item_count",
     [] { return fm_workbook_get_pivot_cache_field_shared_item_count(nullptr, 0U, 0U, nullptr); }},
    {"workbook_get_pivot_cache_field_shared_item_value",
     [] { return fm_workbook_get_pivot_cache_field_shared_item_value(nullptr, 0U, 0U, 0U, nullptr); }},
    {"workbook_is_pivot_cache_field_shared_item_date",
     [] { return fm_workbook_is_pivot_cache_field_shared_item_date(nullptr, 0U, 0U, 0U, nullptr); }},
    {"workbook_add_pivot_cache_field_shared_item_bool",
     [] { return fm_workbook_add_pivot_cache_field_shared_item_bool(nullptr, 0U, 0U, {}, nullptr); }},
    {"workbook_add_pivot_cache_field_shared_item_blank",
     [] { return fm_workbook_add_pivot_cache_field_shared_item_blank(nullptr, 0U, 0U, nullptr); }},
    {"workbook_clear_pivot_cache_field_shared_items",
     [] { return fm_workbook_clear_pivot_cache_field_shared_items(nullptr, 0U, 0U); }},
    {"sheet_add_pivot", [] { return fm_sheet_add_pivot(nullptr, 0U, nullptr, nullptr); }},
    {"sheet_remove_pivot", [] { return fm_sheet_remove_pivot(nullptr, 0U, 0U); }},
    {"sheet_rename_pivot", [] { return fm_sheet_rename_pivot(nullptr, 0U, 0U, nullptr); }},
    {"sheet_set_pivot_anchor", [] { return fm_sheet_set_pivot_anchor(nullptr, 0U, 0U, 0U, 0U); }},
    {"sheet_show_pivot_details", [] { return fm_sheet_show_pivot_details(nullptr, 0U, 0U, 0U, 0U, nullptr); }},
    {"sheet_set_pivot_row_field_order",
     [] { return fm_sheet_set_pivot_row_field_order(nullptr, 0U, 0U, nullptr, 1U); }},
    {"sheet_set_pivot_column_field_order",
     [] { return fm_sheet_set_pivot_column_field_order(nullptr, 0U, 0U, nullptr, 1U); }},
    {"sheet_get_pivot_cache_id", [] { return fm_sheet_get_pivot_cache_id(nullptr, 0U, 0U, nullptr); }},
    {"sheet_get_pivot_name", [] { return fm_sheet_get_pivot_name(nullptr, 0U, 0U, nullptr); }},
    {"sheet_get_pivot_index", [] { return fm_sheet_get_pivot_index(nullptr, 0U, nullptr, nullptr, nullptr); }},
    {"sheet_get_pivot_runtime_id", [] { return fm_sheet_get_pivot_runtime_id(nullptr, 0U, 0U, nullptr); }},
    {"sheet_resolve_pivot_runtime_id", [] { return fm_sheet_resolve_pivot_runtime_id(nullptr, 0U, 0U, nullptr); }},
    {"sheet_get_pivot_row_field_order",
     [] { return fm_sheet_get_pivot_row_field_order(nullptr, 0U, 0U, nullptr, 1U, nullptr); }},
    {"sheet_get_pivot_column_field_order",
     [] { return fm_sheet_get_pivot_column_field_order(nullptr, 0U, 0U, nullptr, 1U, nullptr); }},
    {"sheet_project_pivot", [] { return fm_sheet_project_pivot(nullptr, 0U, 0U); }},
    {"sheet_is_pivot_projection_pending",
     [] { return fm_sheet_is_pivot_projection_pending(nullptr, 0U, 0U, nullptr); }},
    {"sheet_get_pivot_spill", [] { return fm_sheet_get_pivot_spill(nullptr, 0U, 0U, nullptr, nullptr); }},
};

}  // namespace

TEST(FormulonCApiNullWorkbook, SheetScopedEntriesReportTheWorkbookArgument) {
  ExpectNullWorkbook(fm_sheet_set_cell_phonetic(nullptr, 0U, 0U, 0U, "x"), "set_cell_phonetic");
  ExpectNullWorkbook(fm_sheet_update_picture(nullptr, 0U, 1U, nullptr, nullptr), "update_picture");
  ExpectNullWorkbook(fm_sheet_set_cell_picture(nullptr, 0U, 0U, 0U, nullptr), "set_cell_picture");
  ExpectNullWorkbook(fm_sheet_set_pivot_field_axis(nullptr, 0U, 0U, 0U, FM_PIVOT_AXIS_ABSENT), "set_pivot_field_axis");
  ExpectNullWorkbook(fm_sheet_remove_pivot_filter(nullptr, 0U, 0U, 0U), "remove_pivot_filter");
  ExpectNullWorkbook(fm_sheet_set_pivot_field_date_group(nullptr, 0U, 0U, 0U, nullptr), "set_pivot_field_date_group");
  ExpectNullWorkbook(fm_sheet_set_pivot_field_numeric_group(nullptr, 0U, 0U, 0U, nullptr),
                     "set_pivot_field_numeric_group");
  ExpectNullWorkbook(fm_sheet_set_pivot_report_layout(nullptr, 0U, 0U, FM_PIVOT_REPORT_LAYOUT_COMPACT),
                     "set_pivot_report_layout");
  ExpectNullWorkbook(fm_sheet_update_shape(nullptr, 0U, 1U, nullptr, nullptr), "update_shape");
  ExpectNullWorkbook(fm_sheet_update_slicer(nullptr, 0U, 1U, nullptr, nullptr), "update_slicer");
  ExpectNullWorkbook(fm_sheet_set_cell_xf_index(nullptr, 0U, 0U, 0U, 0U), "set_cell_xf_index");
  ExpectNullWorkbook(fm_sheet_reset_cell_xf_index(nullptr, 0U, 0U, 0U), "reset_cell_xf_index");
  ExpectNullWorkbook(fm_workbook_set_active_sheet(nullptr, 0U), "workbook_set_active_sheet");
}

TEST(FormulonCApiNullWorkbook, PivotEntriesNameTheWorkbookBeforeAnyOtherPointer) {
  // Every other pointer is NULL too: the workbook is checked first, so its name is the answer.
  for (const NullWorkbookCase& c : kPivotNullWorkbookCases) {
    ExpectNullWorkbook(c.call(), c.entry);
  }
}

TEST(FormulonCApiNullWorkbook, PivotEntriesKeepTheGeneralTextForOtherPointers) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  const auto expect_general = [](fm_status_t status, const char* entry) {
    EXPECT_EQ(status, kNullPointer) << entry;
    const char* message = fm_get_last_error_message();
    EXPECT_EQ(std::string(message != nullptr ? message : ""), "a required argument must not be NULL") << entry;
  };
  expect_general(fm_sheet_add_pivot(wb.handle, 0U, nullptr, nullptr), "add_pivot");
  expect_general(fm_sheet_rename_pivot(wb.handle, 0U, 0U, nullptr), "rename_pivot");
  expect_general(fm_sheet_show_pivot_details(wb.handle, 0U, 0U, 0U, 0U, nullptr), "show_pivot_details");
  int32_t present = 0;
  expect_general(fm_sheet_get_pivot_index(wb.handle, 0U, "p", &present, nullptr), "get_pivot_index");
  expect_general(fm_sheet_get_pivot_cache_id(wb.handle, 0U, 0U, nullptr), "get_pivot_cache_id");
  expect_general(fm_sheet_get_pivot_row_field_order(wb.handle, 0U, 0U, nullptr, 0U, nullptr),
                 "get_pivot_row_field_order");
  expect_general(fm_sheet_get_pivot_page_field_order(wb.handle, 0U, 0U, nullptr, 0U, nullptr),
                 "get_pivot_page_field_order");
  expect_general(fm_sheet_get_pivot_field_count(wb.handle, 0U, 0U, nullptr), "get_pivot_field_count");
  expect_general(fm_sheet_get_pivot_layout(wb.handle, 0U, 0U, nullptr), "get_pivot_layout");
  expect_general(fm_sheet_add_pivot_filter(wb.handle, 0U, 0U, nullptr, nullptr), "add_pivot_filter");
  expect_general(fm_sheet_get_pivot_style_options(wb.handle, 0U, 0U, &present, nullptr), "get_pivot_style_options");
  // An out array with a capacity and a NULL count are both NULL: the general text answers either way.
  expect_general(fm_sheet_get_pivot_page_field_order(wb.handle, 0U, 0U, nullptr, 1U, nullptr),
                 "get_pivot_page_field_order with capacity");
  expect_general(fm_sheet_get_pivot_row_field_order(wb.handle, 0U, 0U, nullptr, 1U, nullptr),
                 "get_pivot_row_field_order with capacity");
  std::size_t count = 0U;
  expect_general(fm_sheet_get_pivot_column_field_order(wb.handle, 0U, 0U, nullptr, 1U, &count),
                 "get_pivot_column_field_order with capacity");
  expect_general(fm_sheet_set_pivot_field_subtotal_functions(wb.handle, 0U, 0U, 0U, nullptr, 1U),
                 "set_pivot_field_subtotal_functions");
  expect_general(fm_sheet_update_pivot_field(wb.handle, 0U, 0U, 0U, nullptr), "update_pivot_field");
}

TEST(FormulonCApiNullWorkbook, GeneratedCountGettersNameTheWorkbookBeforeTheCount) {
  ExpectNullWorkbook(fm_sheet_get_cell_count(nullptr, 0U, nullptr), "sheet_get_cell_count");
  ExpectNullWorkbook(fm_sheet_get_pivot_count(nullptr, 0U, nullptr), "sheet_get_pivot_count");
  ExpectNullWorkbook(fm_workbook_get_sheet_count(nullptr, nullptr), "workbook_get_sheet_count");
  ExpectNullWorkbook(fm_workbook_get_border_count(nullptr, nullptr), "workbook_get_border_count");
  ExpectNullWorkbook(fm_workbook_get_cell_xf_count(nullptr, nullptr), "workbook_get_cell_xf_count");
  ExpectNullWorkbook(fm_workbook_get_fill_count(nullptr, nullptr), "workbook_get_fill_count");
  ExpectNullWorkbook(fm_workbook_get_font_count(nullptr, nullptr), "workbook_get_font_count");

  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  const auto expect_general = [](fm_status_t status, const char* entry) {
    EXPECT_EQ(status, kNullPointer) << entry;
    const char* message = fm_get_last_error_message();
    EXPECT_EQ(std::string(message != nullptr ? message : ""), "a required argument must not be NULL") << entry;
  };
  expect_general(fm_sheet_get_cell_count(wb.handle, 0U, nullptr), "sheet_get_cell_count");
  expect_general(fm_sheet_get_pivot_count(wb.handle, 0U, nullptr), "sheet_get_pivot_count");
  expect_general(fm_workbook_get_sheet_count(wb.handle, nullptr), "workbook_get_sheet_count");
  expect_general(fm_workbook_get_border_count(wb.handle, nullptr), "workbook_get_border_count");
  expect_general(fm_workbook_get_cell_xf_count(wb.handle, nullptr), "workbook_get_cell_xf_count");
  expect_general(fm_workbook_get_fill_count(wb.handle, nullptr), "workbook_get_fill_count");
  expect_general(fm_workbook_get_font_count(wb.handle, nullptr), "workbook_get_font_count");
}
