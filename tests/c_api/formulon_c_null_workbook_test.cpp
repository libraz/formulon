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
