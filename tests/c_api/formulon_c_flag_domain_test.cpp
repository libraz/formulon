// A 0/1 flag of a setter record outside its domain is refused with INVALID_ARGUMENT before anything changes, as
// every sibling flag is.

#include <cstddef>
#include <cstdint>

#include "c_api/formulon_c.h"
#include "formulon_c_test_helpers.h"
#include "gtest/gtest.h"

namespace {

TEST(FormulonCApiFlagDomain, WorkbookProtectionLockFlags) {
  for (int which = 0; which < 3; ++which) {
    WorkbookGuard wb;
    ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
    fm_workbook_protection_t in = FM_STRUCT_INIT(fm_workbook_protection_t);
    (which == 0 ? in.lock_structure : which == 1 ? in.lock_windows : in.lock_revision) = 7;
    EXPECT_EQ(fm_workbook_set_workbook_protection(wb.handle, &in), FM_STATUS_INVALID_ARGUMENT) << which;
    int32_t present = 1;
    fm_workbook_protection_t out = FM_STRUCT_INIT(fm_workbook_protection_t);
    ASSERT_EQ(fm_workbook_get_workbook_protection(wb.handle, &present, &out), FM_STATUS_OK);
    EXPECT_EQ(present, 0) << which;
  }
}

TEST(FormulonCApiFlagDomain, DefinedNameHidden) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  fm_defined_name_t name = FM_STRUCT_INIT(fm_defined_name_t);
  name.name = "Rate";
  name.formula = "=Sheet1!$A$1";
  name.local_sheet_id = FM_DEFINED_NAME_SCOPE_WORKBOOK;
  name.hidden = 7;
  EXPECT_EQ(fm_workbook_set_defined_name(wb.handle, &name), FM_STATUS_INVALID_ARGUMENT);
  size_t count = 1;
  ASSERT_EQ(fm_workbook_get_defined_name_count(wb.handle, &count), FM_STATUS_OK);
  EXPECT_EQ(count, 0U);
  name.hidden = 1;
  EXPECT_EQ(fm_workbook_set_defined_name(wb.handle, &name), FM_STATUS_OK) << fm_get_last_error_message();
}

TEST(FormulonCApiFlagDomain, ThreadedCommentDoneOnAdd) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  fm_person_t person = FM_STRUCT_INIT(fm_person_t);
  person.id = "{0A1B2C3D-0000-4000-8000-000000000001}";
  person.display_name = "Alice";
  const char* person_id = nullptr;
  ASSERT_EQ(fm_workbook_add_person(wb.handle, &person, &person_id), FM_STATUS_OK) << fm_get_last_error_message();
  fm_threaded_comment_t comment = FM_STRUCT_INIT(fm_threaded_comment_t);
  comment.id = "{6F1E0D2C-1111-4111-8111-000000000001}";
  comment.row = 1;
  comment.col = 1;
  comment.person_id = person.id;
  comment.created = "2026-01-02T03:04:05.67";
  comment.text = "check";
  comment.done = 5;
  const char* id = nullptr;
  EXPECT_EQ(fm_sheet_add_threaded_comment(wb.handle, 0, FM_TEXT_OFFSET_UNIT_UTF16, &comment, &id),
            FM_STATUS_INVALID_ARGUMENT);
  size_t count = 1;
  ASSERT_EQ(fm_sheet_get_threaded_comment_count(wb.handle, 0, &count), FM_STATUS_OK);
  EXPECT_EQ(count, 0U);
  comment.done = 1;
  EXPECT_EQ(fm_sheet_add_threaded_comment(wb.handle, 0, FM_TEXT_OFFSET_UNIT_UTF16, &comment, &id), FM_STATUS_OK)
      << fm_get_last_error_message();
}

TEST(FormulonCApiFlagDomain, CellStyleHiddenAndCustomBuiltin) {
  for (int which = 0; which < 2; ++which) {
    WorkbookGuard wb;
    ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
    size_t before = 0;
    ASSERT_EQ(fm_workbook_get_cell_style_count(wb.handle, &before), FM_STATUS_OK);
    fm_cell_style_t record{};
    record.name = "Mine";
    record.style_xf_index = 0;
    (which == 0 ? record.hidden : record.custom_builtin) = 2;
    EXPECT_EQ(fm_workbook_set_cell_style(wb.handle, &record), FM_STATUS_INVALID_ARGUMENT) << which;
    size_t after = 0;
    ASSERT_EQ(fm_workbook_get_cell_style_count(wb.handle, &after), FM_STATUS_OK);
    EXPECT_EQ(after, before) << which;
  }
}

}  // namespace
