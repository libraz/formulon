//
// C ABI tests for row, column and cell edits on a sheet with a table that an
// .xlsb file holds in a form the reader keeps as its original part.

#include <cstddef>
#include <cstdint>
#include <functional>
#include <string>
#include <vector>

#include "c_api/formulon_c.h"
#include "formulon_c_out_index.h"
#include "formulon_c_test_helpers.h"
#include "gtest/gtest.h"
#include "io/xlsb/record.h"
#include "io/xlsb/record_writer.h"
#include "support/roundtrip_symmetry.h"

namespace {

using formulon::io::ByteSpan;

constexpr const char* kTablePart = "xl/tables/table1.bin";
constexpr std::uint16_t kBrtEndList = 344U;

// `part` with an unknown future record in its list, which keeps it from being modelled.
std::string WithUnknownFutureRecord(const std::string& part) {
  const std::vector<std::uint8_t> bytes(part.begin(), part.end());
  std::vector<std::uint8_t> patched;
  for (const formulon::io::xlsb::FramedRecord& rec : formulon::io::xlsb::split_records(bytes)) {
    if (rec.type == kBrtEndList) {
      formulon::io::xlsb::emit_record(patched, 35, std::vector<std::uint8_t>{0x02, 0x0E, 0x00, 0x00});
      formulon::io::xlsb::emit_record(patched, 5000, std::vector<std::uint8_t>{0x01, 0x01, 0x00});
      formulon::io::xlsb::emit_record(patched, 36, ByteSpan{});
    }
    formulon::io::xlsb::append_record(patched, bytes, rec);
  }
  return std::string(patched.begin(), patched.end());
}

// Two sheets, the first with a table over B2:C4 kept as its part.
void LoadKeptTableBook(WorkbookGuard* out) {
  WorkbookGuard source;
  ASSERT_EQ(fm_workbook_create_default(&source.handle), 0);
  ASSERT_EQ(fm_workbook_add_sheet(source.handle, "Other", append_position(source.handle), ignored_index()), 0);
  ASSERT_EQ(fm_sheet_set_text(source.handle, 0, 1, 1, "x"), 0);
  ASSERT_EQ(fm_sheet_set_text(source.handle, 0, 1, 2, "y"), 0);
  ASSERT_EQ(fm_sheet_set_number(source.handle, 0, 3, 2, 7.0), 0);
  fm_table_spec_t spec = FM_STRUCT_INIT(fm_table_spec_t);
  spec.range = fm_cell_rect_t{1U, 1U, 3U, 2U};
  spec.name = "Kept";
  std::size_t table = 0;
  ASSERT_EQ(fm_sheet_add_table(source.handle, 0, &spec, &table), 0) << fm_get_last_error_message();
  BufferGuard saved;
  ASSERT_EQ(fm_workbook_save(source.handle, FM_WORKBOOK_FORMAT_XLSB, &saved.data, &saved.len), 0);
  const ByteSpan package{saved.data, saved.len};
  std::string part;
  ASSERT_TRUE(formulon::test::extract_part(package, kTablePart, &part));
  const std::vector<std::uint8_t> patched =
      formulon::test::replace_part(package, kTablePart, WithUnknownFutureRecord(part));
  ASSERT_EQ(fm_workbook_load(patched.data(), patched.size(), nullptr, &out->handle), 0) << fm_get_last_error_message();
  std::size_t count = 1;
  ASSERT_EQ(fm_sheet_get_table_count(out->handle, 0, &count), 0);
  ASSERT_EQ(count, 0U) << "the table is modelled";
}

double Number(const fm_workbook_t* wb, std::uint32_t row, std::uint32_t col) {
  fm_value_t v{};
  EXPECT_EQ(fm_sheet_get_value(wb, 0, row, col, &v), 0);
  return v.kind == FM_VALUE_KIND_NUMBER ? v.u.number : -1.0;
}

struct EditCase {
  const char* label;
  std::function<fm_status_t(fm_workbook_t*)> run;
};

fm_status_t InsertCells(fm_workbook_t* wb, fm_cell_rect_t range, std::int32_t shift) {
  return fm_sheet_insert_cells(wb, 0, &range, shift);
}

fm_status_t DeleteCells(fm_workbook_t* wb, fm_cell_rect_t range, std::int32_t shift) {
  return fm_sheet_delete_cells(wb, 0, &range, shift);
}

TEST(FormulonCApiKeptTableEdit, AnEditMovingOrResizingAKeptTableIsRefused) {
  WorkbookGuard wb;
  LoadKeptTableBook(&wb);
  ASSERT_NE(wb.handle, nullptr);
  const std::vector<EditCase> cases = {
      {"insert a row above", [](fm_workbook_t* b) { return fm_sheet_insert_rows(b, 0, 0, 0); }},
      {"insert a row at the header", [](fm_workbook_t* b) { return fm_sheet_insert_rows(b, 0, 1, 1); }},
      {"insert a row at the last row", [](fm_workbook_t* b) { return fm_sheet_insert_rows(b, 0, 3, 3); }},
      {"delete a row above", [](fm_workbook_t* b) { return fm_sheet_delete_rows(b, 0, 0, 0); }},
      {"delete the last row", [](fm_workbook_t* b) { return fm_sheet_delete_rows(b, 0, 3, 5); }},
      {"delete every row", [](fm_workbook_t* b) { return fm_sheet_delete_rows(b, 0, 1, 3); }},
      {"insert a column before", [](fm_workbook_t* b) { return fm_sheet_insert_columns(b, 0, 0, 0); }},
      {"insert a column at the last column", [](fm_workbook_t* b) { return fm_sheet_insert_columns(b, 0, 2, 2); }},
      {"delete a column before", [](fm_workbook_t* b) { return fm_sheet_delete_columns(b, 0, 0, 0); }},
      {"delete the last column", [](fm_workbook_t* b) { return fm_sheet_delete_columns(b, 0, 2, 2); }},
      {"insert cells above, full width",
       [](fm_workbook_t* b) { return InsertCells(b, {0U, 1U, 0U, 2U}, FM_CELL_SHIFT_DOWN); }},
      {"insert cells above one column",
       [](fm_workbook_t* b) { return InsertCells(b, {0U, 2U, 0U, 5U}, FM_CELL_SHIFT_DOWN); }},
      {"insert cells to the left",
       [](fm_workbook_t* b) { return InsertCells(b, {1U, 0U, 3U, 0U}, FM_CELL_SHIFT_RIGHT); }},
      {"delete cells above", [](fm_workbook_t* b) { return DeleteCells(b, {0U, 1U, 0U, 2U}, FM_CELL_SHIFT_UP); }},
      {"delete cells to the left",
       [](fm_workbook_t* b) { return DeleteCells(b, {1U, 0U, 3U, 0U}, FM_CELL_SHIFT_LEFT); }},
  };
  for (const EditCase& c : cases) {
    EXPECT_EQ(c.run(wb.handle), FM_STATUS_PRECONDITION_FAILED) << c.label;
    EXPECT_STREQ(fm_get_last_error_message(), "Cannot change part of a table") << c.label;
    EXPECT_EQ(Number(wb.handle, 3, 2), 7.0) << c.label;
  }
}

TEST(FormulonCApiKeptTableEdit, AnEditPastOrBesideAKeptTableIsAllowed) {
  WorkbookGuard wb;
  LoadKeptTableBook(&wb);
  ASSERT_NE(wb.handle, nullptr);
  const std::vector<EditCase> cases = {
      {"insert the row below", [](fm_workbook_t* b) { return fm_sheet_insert_rows(b, 0, 4, 4); }},
      {"delete the row below", [](fm_workbook_t* b) { return fm_sheet_delete_rows(b, 0, 4, 4); }},
      {"insert the column after", [](fm_workbook_t* b) { return fm_sheet_insert_columns(b, 0, 3, 3); }},
      {"delete the column after", [](fm_workbook_t* b) { return fm_sheet_delete_columns(b, 0, 3, 3); }},
      {"insert cells beside", [](fm_workbook_t* b) { return InsertCells(b, {0U, 3U, 0U, 4U}, FM_CELL_SHIFT_DOWN); }},
      {"delete cells below", [](fm_workbook_t* b) { return DeleteCells(b, {4U, 1U, 4U, 2U}, FM_CELL_SHIFT_UP); }},
      {"insert a row on another sheet", [](fm_workbook_t* b) { return fm_sheet_insert_rows(b, 1, 0, 0); }},
  };
  for (const EditCase& c : cases) {
    EXPECT_EQ(c.run(wb.handle), 0) << c.label << ": " << fm_get_last_error_message();
    EXPECT_EQ(Number(wb.handle, 3, 2), 7.0) << c.label;
  }
}

}  // namespace
