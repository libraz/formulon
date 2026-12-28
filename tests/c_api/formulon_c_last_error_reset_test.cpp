// A successful call resets the thread-local last error: one call per C API
// family, each run right after a failed call left a message behind.

#include <functional>
#include <string>
#include <vector>

#include "formulon_c_pivot_test_helpers.h"

namespace {

struct ResetCase {
  const char* name;
  std::function<fm_status_t()> call;
};

void ProvokeError(fm_workbook_t* wb) {
  std::size_t count = 0U;
  ASSERT_EQ(fm_sheet_get_row_break_count(wb, 99U, &count), FM_STATUS_SHEET_INDEX_OUT_OF_RANGE);
  ASSERT_STRNE(fm_get_last_error_message(), "");
}

TEST(FormulonCApiLastError, EachFamilyCallClearsThePreviousError) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::uint32_t cache_id = 0U;
  std::size_t pivot = 0U;
  ASSERT_EQ(BuildScratchPivot(wb.handle, &cache_id, &pivot), 0) << fm_get_last_error_message();
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 0U, 0U, 1.0), 0);
  fm_workbook_t* h = wb.handle;

  std::size_t count = 0U;
  const char* text = nullptr;
  double pt = 0.0;
  fm_value_t value{};
  std::int32_t present = 0;
  fm_auto_filter_t filter = FM_STRUCT_INIT(fm_auto_filter_t);
  fm_xf_cell_t xfs[1]{};
  const fm_cell_rect_t a1{0U, 0U, 0U, 0U};
  const fm_cell_rect_t array_area{20U, 5U, 20U, 5U};
  const std::vector<ResetCase> cases = {
      {"auto_filter", [&] { return fm_sheet_get_auto_filter(h, 0, &present, &filter); }},
      {"cell_phonetic", [&] { return fm_sheet_get_cell_phonetic_run_count(h, 0, 0U, 0U, &count); }},
      {"cell_reads", [&] { return fm_sheet_get_value(h, 0, 0U, 0U, &value); }},
      {"cells", [&] { return fm_sheet_set_array_formula(h, 0, &array_area, "=1"); }},
      {"data_validations", [&] { return fm_sheet_get_validation_count(h, 0, &count); }},
      {"drawing", [&] { return fm_sheet_get_drawing_object_count(h, 0, &count); }},
      {"eval_adhoc",
       [&] {
         fm_value_array_t* array = nullptr;
         const fm_status_t rc = fm_sheet_evaluate_formula_array(h, 0, 0U, 0U, "=1+1", &array);
         fm_value_array_destroy(array);
         return rc;
       }},
      {"hyperlinks", [&] { return fm_sheet_get_hyperlink_count(h, 0, &count); }},
      {"merges", [&] { return fm_sheet_get_merge_count(h, 0, &count); }},
      {"notes", [&] { return fm_sheet_get_comment_count(h, 0, &count); }},
      {"pivot_data_field", [&] { return fm_sheet_get_pivot_data_field_count(h, 0, pivot, &count); }},
      {"pivot_filter", [&] { return fm_sheet_get_pivot_filter_count(h, 0, pivot, &count); }},
      {"pivot_table", [&] { return fm_sheet_get_pivot_name(h, 0, pivot, &text); }},
      {"print_breaks", [&] { return fm_sheet_get_row_break_count(h, 0, &count); }},
      {"print_settings", [&] { return fm_sheet_get_page_setup_xml(h, 0, &text); }},
      {"recalc", [&] { return fm_sheet_get_circular_reference_count(h, 0, &count); }},
      {"sheet_geometry", [&] { return fm_sheet_get_row_height_pt(h, 0, 0U, &pt); }},
      {"sheet_layout", [&] { return fm_sheet_get_cell_xf_indices(h, 0, &a1, xfs, 1U, &count); }},
      {"sparklines", [&] { return fm_sheet_get_sparkline_group_count(h, 0, &count); }},
  };
  for (const ResetCase& c : cases) {
    SCOPED_TRACE(c.name);
    ProvokeError(h);
    EXPECT_EQ(c.call(), 0) << fm_get_last_error_message();
    EXPECT_STREQ(fm_get_last_error_message(), "");
    EXPECT_STREQ(fm_get_last_error_context(), "");
  }
}

}  // namespace
