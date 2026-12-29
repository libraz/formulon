//
// C ABI tests for row, column and cell edits on a sheet with a table that an
// .xlsb file holds in a form the reader keeps as its original part.

#include <cstddef>
#include <cstdint>
#include <functional>
#include <string>
#include <utility>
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
constexpr std::uint16_t kBrtBeginListCol = 347U;
constexpr std::uint16_t kBrtListCCFmla = 351U;
constexpr std::uint16_t kBrtListTrFmla = 352U;
constexpr std::uint32_t kLastRow = 1048575U;

using Bytes = std::vector<std::uint8_t>;

// A formula of the kept table's first column: its record and its tokens.
struct KeptFormula {
  std::uint16_t record = kBrtListCCFmla;
  Bytes rgce;
};

void AppendU32(Bytes& out, std::uint32_t v) {
  for (int shift = 0; shift < 32; shift += 8) {
    out.push_back(static_cast<std::uint8_t>(v >> shift));
  }
}

// A column with both relative bits set.
void AppendColumn(Bytes& out, std::uint32_t col) {
  out.push_back(static_cast<std::uint8_t>(col));
  out.push_back(static_cast<std::uint8_t>((col >> 8) | 0xC0U));
}

Bytes RefToken(std::uint32_t row, std::uint32_t col) {
  Bytes out{0x44};
  AppendU32(out, row);
  AppendColumn(out, col);
  return out;
}

Bytes AreaToken(fm_cell_rect_t rect) {
  Bytes out{0x25};
  AppendU32(out, rect.first_row);
  AppendU32(out, rect.last_row);
  AppendColumn(out, rect.first_col);
  AppendColumn(out, rect.last_col);
  return out;
}

// `head` followed by `tail`.
Bytes Join(Bytes head, const Bytes& tail) {
  head.insert(head.end(), tail.begin(), tail.end());
  return head;
}

// `part` with an unknown future record in its list, which keeps it from being modelled, and `formula` when it has
// tokens.
std::string WithUnknownFutureRecord(const std::string& part, const KeptFormula& formula) {
  const std::vector<std::uint8_t> bytes(part.begin(), part.end());
  std::vector<std::uint8_t> patched;
  bool placed = false;
  for (const formulon::io::xlsb::FramedRecord& rec : formulon::io::xlsb::split_records(bytes)) {
    if (rec.type == kBrtEndList) {
      formulon::io::xlsb::emit_record(patched, 35, std::vector<std::uint8_t>{0x02, 0x0E, 0x00, 0x00});
      formulon::io::xlsb::emit_record(patched, 5000, std::vector<std::uint8_t>{0x01, 0x01, 0x00});
      formulon::io::xlsb::emit_record(patched, 36, ByteSpan{});
    }
    formulon::io::xlsb::append_record(patched, bytes, rec);
    if (rec.type == kBrtBeginListCol && !placed && !formula.rgce.empty()) {
      Bytes payload{0x00};
      AppendU32(payload, static_cast<std::uint32_t>(formula.rgce.size()));
      payload = Join(std::move(payload), formula.rgce);
      AppendU32(payload, 0U);
      formulon::io::xlsb::emit_record(patched, formula.record, payload);
      placed = true;
    }
  }
  return std::string(patched.begin(), patched.end());
}

// Two sheets, the first with a table over B2:C4 kept as its part. A cell formula names Other, the file's only sheet
// reference (`ixti` 0).
void LoadKeptTableBook(WorkbookGuard* out, const KeptFormula& formula = {}) {
  WorkbookGuard source;
  ASSERT_EQ(fm_workbook_create_default(&source.handle), 0);
  ASSERT_EQ(fm_workbook_add_sheet(source.handle, "Other", append_position(source.handle), ignored_index()), 0);
  ASSERT_EQ(fm_sheet_set_text(source.handle, 0, 1, 1, "x"), 0);
  ASSERT_EQ(fm_sheet_set_text(source.handle, 0, 1, 2, "y"), 0);
  ASSERT_EQ(fm_sheet_set_number(source.handle, 0, 3, 2, 7.0), 0);
  ASSERT_EQ(fm_sheet_set_formula(source.handle, 0, 0, 7, "=Other!A1"), 0);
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
      formulon::test::replace_part(package, kTablePart, WithUnknownFutureRecord(part, formula));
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

struct FormulaCase {
  const char* label;
  KeptFormula formula;
  std::vector<EditCase> refused;
  std::vector<EditCase> allowed;
};

EditCase InsertRow(std::size_t sheet, std::uint32_t row) {
  return {"insert row", [=](fm_workbook_t* b) { return fm_sheet_insert_rows(b, sheet, row, row); }};
}

EditCase DeleteRow(std::size_t sheet, std::uint32_t row) {
  return {"delete row", [=](fm_workbook_t* b) { return fm_sheet_delete_rows(b, sheet, row, row); }};
}

EditCase InsertColumn(std::size_t sheet, std::uint32_t col) {
  return {"insert column", [=](fm_workbook_t* b) { return fm_sheet_insert_columns(b, sheet, col, col); }};
}

EditCase ShiftCellsDown(std::uint32_t row, std::uint32_t col) {
  return {"insert cells", [=](fm_workbook_t* b) { return InsertCells(b, {row, col, row, col}, FM_CELL_SHIFT_DOWN); }};
}

EditCase ShiftCellsUp(std::uint32_t row, std::uint32_t col) {
  return {"delete cells", [=](fm_workbook_t* b) { return DeleteCells(b, {row, col, row, col}, FM_CELL_SHIFT_UP); }};
}

// The refused edits come first, on the book as loaded; no allowed one moves a cell the formula names.
void ExpectEdits(const FormulaCase& c, fm_workbook_t* wb) {
  for (std::size_t i = 0; i < c.refused.size(); ++i) {
    SCOPED_TRACE(std::string(c.label) + ", refused " + std::to_string(i) + ": " + c.refused[i].label);
    EXPECT_EQ(c.refused[i].run(wb), FM_STATUS_PRECONDITION_FAILED);
    EXPECT_STREQ(fm_get_last_error_message(), "Cannot move cells that a table's formulas name");
  }
  for (std::size_t i = 0; i < c.allowed.size(); ++i) {
    SCOPED_TRACE(std::string(c.label) + ", allowed " + std::to_string(i) + ": " + c.allowed[i].label);
    EXPECT_EQ(c.allowed[i].run(wb), 0) << fm_get_last_error_message();
  }
}

TEST(FormulonCApiKeptTableEdit, AnEditMovingCellsAKeptTableFormulaNamesIsRefused) {
  const Bytes e10 = RefToken(9U, 4U);
  const std::vector<EditCase> moves_e10 = {InsertRow(0, 5U), DeleteRow(0, 9U), InsertColumn(0, 3U),
                                           ShiftCellsDown(5U, 4U), ShiftCellsUp(9U, 4U)};
  const std::vector<EditCase> keeps_e10 = {InsertRow(0, 10U), DeleteRow(0, 10U), InsertColumn(0, 5U),
                                           ShiftCellsDown(5U, 5U), InsertRow(1, 0U)};
  Bytes other_a5{0x5A, 0x00, 0x00};
  AppendU32(other_a5, 4U);
  AppendColumn(other_a5, 0U);
  Bytes table_ref{0x18, 0x19};
  table_ref.resize(14U);
  Bytes array_constant{0x60};
  array_constant.resize(15U);
  Bytes mem_area{0x26, 0x00, 0x00, 0x00, 0x00, 0x07, 0x00};
  const std::vector<FormulaCase> cases = {
      {"a cell", {kBrtListCCFmla, e10}, moves_e10, keeps_e10},
      {"a cell in the totals row formula", {kBrtListTrFmla, e10}, moves_e10, keeps_e10},
      {"a range",
       {kBrtListCCFmla, AreaToken({9U, 4U, 11U, 4U})},
       {InsertRow(0, 11U), DeleteRow(0, 10U), ShiftCellsUp(11U, 4U)},
       {InsertRow(0, 12U), ShiftCellsDown(12U, 4U)}},
      {"a whole column",
       {kBrtListCCFmla, AreaToken({0U, 5U, kLastRow, 5U})},
       {InsertColumn(0, 4U)},
       {InsertRow(0, 8U), DeleteRow(0, 8U), ShiftCellsDown(5U, 5U), InsertColumn(0, 6U)}},
      {"a cell of another sheet",
       {kBrtListCCFmla, other_a5},
       {InsertRow(1, 0U), DeleteRow(1, 4U), InsertColumn(1, 0U)},
       {InsertRow(1, 5U), InsertColumn(1, 1U), InsertRow(0, 5U)}},
      {"a cell after a table reference", {kBrtListCCFmla, Join(table_ref, e10)}, moves_e10, keeps_e10},
      {"a cell after an array constant", {kBrtListCCFmla, Join(array_constant, e10)}, moves_e10, keeps_e10},
      {"a cell in a mem area", {kBrtListCCFmla, Join(mem_area, e10)}, moves_e10, keeps_e10},
      {"no cell", {kBrtListCCFmla, table_ref}, {}, {InsertRow(0, 5U), InsertColumn(0, 3U), InsertRow(1, 0U)}},
      {"a token the walk cannot step over",
       {kBrtListCCFmla, Bytes{0x02, 0x00, 0x00, 0x00, 0x00}},
       {InsertRow(0, 100U), InsertColumn(0, 100U), InsertRow(1, 100U)},
       {}},
  };
  for (const FormulaCase& c : cases) {
    WorkbookGuard wb;
    LoadKeptTableBook(&wb, c.formula);
    ASSERT_NE(wb.handle, nullptr) << c.label;
    ExpectEdits(c, wb.handle);
  }
}

TEST(FormulonCApiKeptTableEdit, AKeptTableFormulaNamesItsSheetAfterARename) {
  Bytes other_a5{0x5A, 0x00, 0x00};
  AppendU32(other_a5, 4U);
  AppendColumn(other_a5, 0U);
  WorkbookGuard wb;
  LoadKeptTableBook(&wb, {kBrtListCCFmla, other_a5});
  ASSERT_NE(wb.handle, nullptr);
  ASSERT_EQ(fm_workbook_rename_sheet(wb.handle, 1, "Renamed"), 0) << fm_get_last_error_message();
  ExpectEdits({"renamed", {}, {InsertRow(1, 0U)}, {InsertRow(1, 5U), InsertRow(0, 5U)}}, wb.handle);
}

}  // namespace
