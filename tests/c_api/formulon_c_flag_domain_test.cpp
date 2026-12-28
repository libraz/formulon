// A 0/1 flag outside its domain, as a parameter or a record member, is refused with INVALID_ARGUMENT before
// anything changes, as every sibling flag is.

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

TEST(FormulonCApiFlagDomain, CellBoolValue) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  for (const std::int32_t bad : {2, -1}) {
    EXPECT_EQ(fm_sheet_set_bool(wb.handle, 0, 0, 0, bad), FM_STATUS_INVALID_ARGUMENT) << bad;
    fm_value_t out{};
    ASSERT_EQ(fm_sheet_get_value(wb.handle, 0, 0, 0, &out), FM_STATUS_OK);
    EXPECT_EQ(out.kind, FM_VALUE_KIND_BLANK) << bad;
  }
  for (const std::int32_t good : {1, 0}) {
    ASSERT_EQ(fm_sheet_set_bool(wb.handle, 0, 0, 0, good), FM_STATUS_OK) << fm_get_last_error_message();
    fm_value_t out{};
    ASSERT_EQ(fm_sheet_get_value(wb.handle, 0, 0, 0, &out), FM_STATUS_OK);
    EXPECT_EQ(out.kind, FM_VALUE_KIND_BOOL);
    EXPECT_EQ(out.u.boolean, good);
  }
}

TEST(FormulonCApiFlagDomain, CellShowPhonetic) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  for (const std::int32_t bad : {2, -1}) {
    EXPECT_EQ(fm_sheet_set_cell_show_phonetic(wb.handle, 0, 0, 0, bad), FM_STATUS_INVALID_ARGUMENT) << bad;
    int32_t show = 1;
    ASSERT_EQ(fm_sheet_get_cell_show_phonetic(wb.handle, 0, 0, 0, &show), FM_STATUS_OK);
    EXPECT_EQ(show, 0) << bad;
  }
  for (const std::int32_t good : {1, 0}) {
    ASSERT_EQ(fm_sheet_set_cell_show_phonetic(wb.handle, 0, 0, 0, good), FM_STATUS_OK) << fm_get_last_error_message();
    int32_t show = -1;
    ASSERT_EQ(fm_sheet_get_cell_show_phonetic(wb.handle, 0, 0, 0, &show), FM_STATUS_OK);
    EXPECT_EQ(show, good);
  }
}

TEST(FormulonCApiFlagDomain, CommentVisible) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  fm_comment_t note = FM_STRUCT_INIT(fm_comment_t);
  note.author = "Alice";
  note.text = "check";
  ASSERT_EQ(fm_sheet_set_comment(wb.handle, 0, 1, 1, &note), FM_STATUS_OK) << fm_get_last_error_message();
  int32_t present = 0;
  int32_t before = -1;
  ASSERT_EQ(fm_sheet_get_comment_visible(wb.handle, 0, 1, 1, &present, &before), FM_STATUS_OK);
  for (const std::int32_t bad : {2, -1}) {
    EXPECT_EQ(fm_sheet_set_comment_visible(wb.handle, 0, 1, 1, bad), FM_STATUS_INVALID_ARGUMENT) << bad;
    int32_t visible = -1;
    ASSERT_EQ(fm_sheet_get_comment_visible(wb.handle, 0, 1, 1, &present, &visible), FM_STATUS_OK);
    EXPECT_EQ(visible, before) << bad;
  }
  for (const std::int32_t good : {1, 0}) {
    ASSERT_EQ(fm_sheet_set_comment_visible(wb.handle, 0, 1, 1, good), FM_STATUS_OK) << fm_get_last_error_message();
    int32_t visible = -1;
    ASSERT_EQ(fm_sheet_get_comment_visible(wb.handle, 0, 1, 1, &present, &visible), FM_STATUS_OK);
    EXPECT_EQ(visible, good);
  }
}

TEST(FormulonCApiFlagDomain, WorkbookCalcAndDateFlags) {
  using Setter = fm_status_t (*)(fm_workbook_t*, int32_t);
  using Getter = fm_status_t (*)(const fm_workbook_t*, int32_t*);
  const struct {
    const char* name;
    Setter set;
    Getter get;
  } flags[] = {{"full_precision", &fm_workbook_set_full_precision, &fm_workbook_get_full_precision},
               {"calc_on_save", &fm_workbook_set_calc_on_save, &fm_workbook_get_calc_on_save},
               {"date1904", &fm_workbook_set_date1904, &fm_workbook_get_date1904}};
  for (const auto& flag : flags) {
    SCOPED_TRACE(flag.name);
    WorkbookGuard wb;
    ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
    int32_t before = -1;
    ASSERT_EQ(flag.get(wb.handle, &before), FM_STATUS_OK);
    for (const std::int32_t bad : {2, -1}) {
      EXPECT_EQ(flag.set(wb.handle, bad), FM_STATUS_INVALID_ARGUMENT) << bad;
      int32_t out = -1;
      ASSERT_EQ(flag.get(wb.handle, &out), FM_STATUS_OK);
      EXPECT_EQ(out, before) << bad;
    }
    for (const std::int32_t good : {1, 0}) {
      ASSERT_EQ(flag.set(wb.handle, good), FM_STATUS_OK) << fm_get_last_error_message();
      int32_t out = -1;
      ASSERT_EQ(flag.get(wb.handle, &out), FM_STATUS_OK);
      EXPECT_EQ(out, good);
    }
  }
}

TEST(FormulonCApiFlagDomain, IterativePatchEnabled) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  fm_iterative_settings_patch_t patch = FM_STRUCT_INIT(fm_iterative_settings_patch_t);
  patch.enabled_op = FM_PATCH_OP_SET;
  for (const std::int32_t bad : {2, -1}) {
    patch.enabled = bad;
    EXPECT_EQ(fm_workbook_update_iterative(wb.handle, &patch), FM_STATUS_INVALID_ARGUMENT) << bad;
    fm_iterative_settings_info_t info = FM_STRUCT_INIT(fm_iterative_settings_info_t);
    ASSERT_EQ(fm_workbook_get_iterative(wb.handle, &info), FM_STATUS_OK);
    EXPECT_EQ(info.enabled, 0) << bad;
  }
  for (const std::int32_t good : {1, 0}) {
    patch.enabled = good;
    ASSERT_EQ(fm_workbook_update_iterative(wb.handle, &patch), FM_STATUS_OK) << fm_get_last_error_message();
    fm_iterative_settings_info_t info = FM_STRUCT_INIT(fm_iterative_settings_info_t);
    ASSERT_EQ(fm_workbook_get_iterative(wb.handle, &info), FM_STATUS_OK);
    EXPECT_EQ(info.enabled, good);
  }
  patch.enabled_op = FM_PATCH_OP_KEEP;
  patch.enabled = 7;
  EXPECT_EQ(fm_workbook_update_iterative(wb.handle, &patch), FM_STATUS_OK) << fm_get_last_error_message();
}

TEST(FormulonCApiFlagDomain, DateSerialConversionSystem) {
  const fm_civil_time_t civil{2000, 1, 1, 0, 0, 0};
  for (const std::int32_t bad : {2, -1}) {
    double serial = -1.0;
    EXPECT_EQ(fm_convert_civil_to_serial(&civil, bad, &serial), FM_STATUS_INVALID_ARGUMENT) << bad;
    EXPECT_EQ(serial, -1.0) << bad;
    fm_civil_time_t out{};
    EXPECT_EQ(fm_convert_serial_to_civil(1000.0, bad, &out), FM_STATUS_INVALID_ARGUMENT) << bad;
    EXPECT_EQ(out.year, 0) << bad;
  }
  for (const std::int32_t good : {1, 0}) {
    double serial = -1.0;
    ASSERT_EQ(fm_convert_civil_to_serial(&civil, good, &serial), FM_STATUS_OK) << fm_get_last_error_message();
    fm_civil_time_t out{};
    ASSERT_EQ(fm_convert_serial_to_civil(serial, good, &out), FM_STATUS_OK) << fm_get_last_error_message();
    EXPECT_EQ(out.year, 2000);
  }
}

}  // namespace
