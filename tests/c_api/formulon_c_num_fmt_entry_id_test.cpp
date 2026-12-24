// The built-in number-format id a code typed into a cell selects, checked against the id Excel saves the cell on.

#include <cstdint>
#include <string>

#include "formulon_c_styles_test_helpers.h"

namespace {

struct EntryIdRow {
  const char* locale;
  const char* code;
  // The id Excel saves the cell on in .xlsx and .xlsb; -1 for a custom id.
  int saved_id;
};

constexpr EntryIdRow kEntryIdRows[] = {
#include "num_fmt_entry_id_rows.inc"
};

// The number-format id A1 of `wb` is saved on in `format`, read from the saved book.
std::uint32_t SavedA1NumFmtId(fm_workbook_t* wb, fm_workbook_format_t format) {
  BufferGuard saved;
  EXPECT_EQ(fm_workbook_save(wb, format, &saved.data, &saved.len), 0);
  WorkbookGuard reloaded;
  EXPECT_EQ(fm_workbook_load(saved.data, saved.len, nullptr, &reloaded.handle), 0);
  std::uint32_t xf = 0;
  EXPECT_EQ(GetCellXfIndex(reloaded.handle, 0, 0, 0, &xf), 0);
  const formulon::StylesTable& styles = reloaded.handle->workbook().styles();
  return xf < styles.cell_xfs.size() ? styles.cell_xfs[xf].num_fmt_id : 0xFFFFFFFFU;
}

}  // namespace

// A typed code selects the lowest built-in id whose code Excel reads it as, never the locale's rendering of an id;
// a save then writes the id the locale writes for it.
TEST(FormulonCApiNumFmtEntryId, TypedCodeSavesOnTheIdExcelSaves) {
  for (const EntryIdRow& row : kEntryIdRows) {
    SCOPED_TRACE(std::string(row.locale) + " " + row.code);
    WorkbookGuard wb;
    ASSERT_EQ(fm_workbook_create_for_profile((std::string("mac-365-") + row.locale).c_str(), &wb.handle), 0);
    ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 0, 0, 5.0), 0);
    fm_cell_rect_t rect{0, 0, 0, 0};
    fm_cell_format_patch_t patch = FM_STRUCT_INIT(fm_cell_format_patch_t);
    patch.number_format_op = FM_PATCH_OP_SET;
    patch.number_format = row.code;
    ASSERT_EQ(fm_sheet_update_cell_format(wb.handle, 0, &rect, &patch), 0) << fm_get_last_error_message();
    for (const fm_workbook_format_t format : {FM_WORKBOOK_FORMAT_XLSX, FM_WORKBOOK_FORMAT_XLSB}) {
      const std::uint32_t id = SavedA1NumFmtId(wb.handle, format);
      if (row.saved_id < 0) {
        EXPECT_GE(id, 164U) << format;
      } else {
        EXPECT_EQ(id, static_cast<std::uint32_t>(row.saved_id)) << format;
      }
    }
  }
}

namespace {

struct ReadingRow {
  const char* locale;
  std::uint32_t id;
  // Range.NumberFormat of a cell on `id` in a book that declares no record for it.
  const char* reading;
};

constexpr ReadingRow kReadingRows[] = {
#include "num_fmt_reading_rows.inc"
};

}  // namespace

// A built-in id with no record reads back as Excel's NumberFormat reads it; that code selects an id reading the same,
// so get(add(get(id))) == get(id), and formatValue renders it as that cell shows.
TEST(FormulonCApiNumFmtEntryId, BuiltinIdReadsBackAsExcelReadsIt) {
  for (const ReadingRow& row : kReadingRows) {
    SCOPED_TRACE(std::string(row.locale) + " " + std::to_string(row.id));
    WorkbookGuard wb;
    ASSERT_EQ(fm_workbook_create_for_profile((std::string("mac-365-") + row.locale).c_str(), &wb.handle), 0);
    int32_t present = 0;
    const char* code = nullptr;
    ASSERT_EQ(fm_workbook_get_number_format(wb.handle, row.id, &present, &code), 0);
    ASSERT_EQ(present, 1);
    EXPECT_STREQ(code, row.reading);
    const std::string read(code);
    fm_cell_rect_t rect{0, 0, 0, 0};
    fm_cell_format_patch_t patch = FM_STRUCT_INIT(fm_cell_format_patch_t);
    patch.number_format_op = FM_PATCH_OP_SET;
    patch.number_format = read.c_str();
    ASSERT_EQ(fm_sheet_update_cell_format(wb.handle, 0, &rect, &patch), 0) << fm_get_last_error_message();
    std::uint32_t xf = 0;
    ASSERT_EQ(GetCellXfIndex(wb.handle, 0, 0, 0, &xf), 0);
    const std::uint32_t entered = wb.handle->workbook().styles().cell_xfs[xf].num_fmt_id;
    ASSERT_EQ(fm_workbook_get_number_format(wb.handle, entered, &present, &code), 0);
    ASSERT_EQ(present, 1);
    EXPECT_EQ(std::string(code), read) << entered;
    // formatValue renders the code as the cell on the id it selects shows.
    for (const double number : {45356.25, -1234.5}) {
      ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 0, 0, number), 0);
      const char* text = nullptr;
      int32_t status = 0;
      ASSERT_EQ(fm_sheet_get_display_text(wb.handle, 0, 0, 0, &text, &status), 0);
      const std::string shown(text);
      fm_value_t value{};
      value.kind = FM_VALUE_KIND_NUMBER;
      value.u.number = number;
      ASSERT_EQ(fm_workbook_format_value(wb.handle, &value, read.c_str(), &text, &status), 0);
      EXPECT_EQ(std::string(text), shown) << number;
    }
  }
}

// formatValue draws a code that is a built-in id's reading as that id shows; TEXT() keeps drawing the code as written.
TEST(FormulonCApiNumFmtEntryId, FormatValueDrawsAReadingAsItsIdWhileTextKeepsTheCode) {
  struct Row {
    const char* profile;
    const char* format_value;
    const char* text;  // null where TEXT reads the code under the locale's own date letters
  };
  for (const Row& row : {Row{"mac-365-ja_JP", "2024/3/5", "3/5/24"}, Row{"mac-365-de_DE", "05.03.24", nullptr},
                         Row{"mac-365-en_US", "3/5/24", "3/5/24"}}) {
    SCOPED_TRACE(row.profile);
    WorkbookGuard wb;
    ASSERT_EQ(fm_workbook_create_for_profile(row.profile, &wb.handle), 0);
    fm_value_t value{};
    value.kind = FM_VALUE_KIND_NUMBER;
    value.u.number = 45356.25;
    const char* text = nullptr;
    int32_t status = 0;
    ASSERT_EQ(fm_workbook_format_value(wb.handle, &value, "m/d/yy", &text, &status), 0);
    EXPECT_STREQ(text, row.format_value);
    if (row.text == nullptr) {
      continue;
    }
    ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 0, 0, "=TEXT(45356.25,\"m/d/yy\")"), 0);
    ASSERT_EQ(fm_sheet_get_display_text(wb.handle, 0, 0, 0, &text, &status), 0);
    EXPECT_STREQ(text, row.text);
  }
}
