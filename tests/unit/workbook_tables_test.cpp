#include <cstdint>
#include <functional>
#include <memory>
#include <string>
#include <utility>
#include <vector>

#include "auto_filter.h"
#include "data_table.h"
#include "defined_name.h"
#include "eval/function_registry.h"
#include "eval/recalc_engine.h"
#include "excel_profile.h"
#include "gtest/gtest.h"
#include "io/auto_filter_xml.h"
#include "merge_range.h"
#include "pivot/pivot_table.h"
#include "table.h"
#include "utils/error.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace {

TableMetadata make_table(std::string name, std::string ref, std::size_t columns, std::size_t sheet_index = 0) {
  TableMetadata table;
  table.sheet_index = sheet_index;
  table.name = name;
  table.display_name = std::move(name);
  table.ref = std::move(ref);
  for (std::size_t i = 0; i < columns; ++i) {
    TableColumn column;
    column.name = "C" + std::to_string(i + 1);
    table.columns.push_back(std::move(column));
  }
  return table;
}

TEST(WorkbookTables, AddTableAssignsIdsAndReturnsIndex) {
  Workbook wb = Workbook::create();
  auto first = wb.add_table(make_table("Sales", "A1:B5", 2));
  ASSERT_TRUE(first.has_value());
  EXPECT_EQ(first.value(), 0U);
  auto second = wb.add_table(make_table("Costs", "D1:D5", 1));
  ASSERT_TRUE(second.has_value());
  EXPECT_EQ(second.value(), 1U);
  ASSERT_EQ(wb.tables().size(), 2U);
  EXPECT_EQ(wb.tables()[0].id, 1U);
  EXPECT_EQ(wb.tables()[1].id, 2U);
  EXPECT_EQ(wb.tables()[0].columns[1].id, 2U);
  EXPECT_FALSE(wb.tables()[0].auto_filter_xml.empty());
}

TEST(WorkbookTables, AddTableRejectsNameClashCaseInsensitively) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(wb.add_table(make_table("Sales", "A1:B5", 2)).has_value());
  auto clash = wb.add_table(make_table("SALES", "D1:E5", 2));
  ASSERT_FALSE(clash.has_value());
  EXPECT_EQ(clash.error().code, FormulonErrorCode::kAlreadyExists);
  EXPECT_EQ(clash.error().message(), "table name already exists");
  EXPECT_EQ(wb.tables().size(), 1U);
}

// A table name or display name holding a control character makes Excel fail to open the file.
TEST(WorkbookTables, AddAndRenameRefuseAControlCharacterInEitherName) {
  Workbook wb = Workbook::create();
  TableMetadata in_name = make_table("Sales", "A1:B5", 2);
  in_name.name = "Sa\tles";
  auto added = wb.add_table(in_name);
  ASSERT_FALSE(added.has_value());
  EXPECT_EQ(added.error().code, FormulonErrorCode::kInvalidArgument);
  auto in_display = wb.add_table(make_table("Sa\nles", "A1:B5", 2));
  ASSERT_FALSE(in_display.has_value());
  EXPECT_EQ(in_display.error().code, FormulonErrorCode::kInvalidArgument);
  ASSERT_TRUE(wb.add_table(make_table("Sales", "A1:B5", 2)).has_value());
  const auto renamed = wb.rename_table(0U, "Sa\x01les", "Sales2");
  ASSERT_FALSE(static_cast<bool>(renamed));
  EXPECT_EQ(renamed.error().code, FormulonErrorCode::kInvalidArgument);
  EXPECT_EQ(wb.tables()[0].name, "Sales");
}

TEST(WorkbookTables, AddTableRejectsRangeColumnMismatch) {
  Workbook wb = Workbook::create();
  auto bad = wb.add_table(make_table("Sales", "A1:C5", 2));
  ASSERT_FALSE(bad.has_value());
  EXPECT_EQ(bad.error().code, FormulonErrorCode::kInvalidArgument);
  EXPECT_TRUE(wb.tables().empty());
}

TEST(WorkbookTables, AddTableRejectsBadSheet) {
  Workbook wb = Workbook::create();
  auto bad = wb.add_table(make_table("Sales", "A1:B5", 2, 99));
  ASSERT_FALSE(bad.has_value());
  EXPECT_EQ(bad.error().code, FormulonErrorCode::kSheetIndexOutOfRange);
}

TableMetadata table_with_columns(std::string ref, const std::vector<std::string>& names) {
  TableMetadata table = make_table("Sales", std::move(ref), names.size());
  for (std::size_t i = 0; i < names.size(); ++i) {
    table.columns[i].name = names[i];
  }
  return table;
}

std::string text_at(const Workbook& wb, std::uint32_t row, std::uint32_t col) {
  const Value value = wb.sheet(0).resolve_cell_value(row, col);
  return value.is_text() ? std::string(value.as_text()) : std::string();
}

std::vector<std::string> column_names(const TableMetadata& table) {
  std::vector<std::string> names;
  for (const TableColumn& column : table.columns) {
    names.push_back(column.name);
  }
  return names;
}

TEST(WorkbookTables, AddTableNumbersDuplicateColumnsPastNamesLaterInTheRow) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(wb.add_table(table_with_columns("A1:D5", {"Qty", "qty", "QTY", "Qty2"})).has_value());
  EXPECT_EQ(column_names(wb.tables()[0]), (std::vector<std::string>{"Qty", "qty3", "QTY4", "Qty2"}));
  EXPECT_EQ(wb.tables()[0].columns[3].id, 4U);
}

TEST(WorkbookTables, AddTableNumbersRepeatedColumnsFromTwo) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(wb.add_table(table_with_columns("A1:C5", {"Qty", "Qty", "Qty"})).has_value());
  EXPECT_EQ(column_names(wb.tables()[0]), (std::vector<std::string>{"Qty", "Qty2", "Qty3"}));
}

TEST(WorkbookTables, AddTableFoldsWidthKanaAndDakutenAndKeepsTheRepeatSpelling) {
  const std::vector<std::pair<std::vector<std::string>, std::string>> cases = {
      {{"QTY", "\xEF\xBC\xB1\xEF\xBC\xB4\xEF\xBC\xB9"},
       "\xEF\xBC\xB1\xEF\xBC\xB4\xEF\xBC\xB9"
       "2"},  // ＱＴＹ
      {{"\xE3\x81\x8B\xE3\x81\xAA", "\xE3\x82\xAB\xE3\x83\x8A"},
       "\xE3\x82\xAB\xE3\x83\x8A"
       "2"},  // かな / カナ
      {{"\xE3\x82\xAC", "\xEF\xBD\xB6\xEF\xBE\x9E"},
       "\xEF\xBD\xB6\xEF\xBE\x9E"
       "2"},  // ガ / ｶﾞ
  };
  for (const auto& [given, second] : cases) {
    SCOPED_TRACE(given[0] + " / " + given[1]);
    Workbook wb = Workbook::create();
    ASSERT_TRUE(wb.add_table(table_with_columns("A1:B5", given)).has_value());
    EXPECT_EQ(wb.tables()[0].columns[0].name, given[0]);
    EXPECT_EQ(wb.tables()[0].columns[1].name, second);
  }
}

TEST(WorkbookTables, AddTableNamesBlankColumnsWithTheProfileColumnWord) {
  ExcelProfile profile;
  ASSERT_TRUE(parse_excel_profile_id("mac-365-ja_JP", &profile));
  Workbook wb = Workbook::create_for_profile(profile);
  ASSERT_TRUE(wb.add_table(table_with_columns("A1:C5", {"", "列1", ""})).has_value());
  EXPECT_EQ(column_names(wb.tables()[0]), (std::vector<std::string>{"列2", "列1", "列3"}));
}

TEST(WorkbookTables, AddTableWritesRenamedColumnsIntoTheHeaderRow) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(wb.set_cell_text(0, 0, 0, "Qty").has_value());
  ASSERT_TRUE(wb.set_cell_text(0, 0, 1, "qty").has_value());
  ASSERT_TRUE(wb.add_table(table_with_columns("A1:C5", {"Qty", "qty", ""})).has_value());
  EXPECT_EQ(text_at(wb, 0, 0), "Qty");
  EXPECT_EQ(text_at(wb, 0, 1), "qty2");
  EXPECT_EQ(text_at(wb, 0, 2), "Column1");
}

TEST(WorkbookTables, AddTableWithoutHeaderRowWritesNoHeaderCell) {
  Workbook wb = Workbook::create();
  TableMetadata table = table_with_columns("A1:B5", {"", ""});
  table.header_row = false;
  ASSERT_TRUE(wb.add_table(std::move(table)).has_value());
  EXPECT_EQ(column_names(wb.tables()[0]), (std::vector<std::string>{"Column1", "Column2"}));
  EXPECT_TRUE(text_at(wb, 0, 0).empty());
}

TEST(WorkbookTables, AddTableWithoutHeaderRowHasNoAutoFilter) {
  Workbook wb = Workbook::create();
  TableMetadata table = make_table("Sales", "A1:B5", 2);
  table.header_row = false;
  ASSERT_TRUE(wb.add_table(std::move(table)).has_value());
  EXPECT_TRUE(wb.tables()[0].auto_filter_xml.empty());
}

TEST(WorkbookTables, AddTableAutoFilterStopsAboveTheTotalsRow) {
  Workbook wb = Workbook::create();
  TableMetadata table = make_table("Sales", "A1:B5", 2);
  table.totals_row = true;
  ASSERT_TRUE(wb.add_table(std::move(table)).has_value());
  const AutoFilter* filter = wb.tables()[0].auto_filter_xml.get();
  ASSERT_NE(filter, nullptr);
  EXPECT_EQ(filter->range.first_row, 0U);
  EXPECT_EQ(filter->range.last_row, 3U);
}

TEST(WorkbookTables, AnOpaqueAutoFilterRefFollowsAnInsertedTableRow) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(wb.add_table(make_table("Sales", "A1:B5", 2)).has_value());
  wb.mutable_tables()[0].auto_filter_xml.set(
      io::auto_filter_from_xml("<autoFilter ref=\"A1:B5\"><filterColumn colId=\"x\"/></autoFilter>"));
  ASSERT_TRUE(wb.tables()[0].auto_filter_xml.get()->is_opaque());
  ASSERT_TRUE(wb.insert_table_rows(0, 0, 0U, 0U).has_value());
  EXPECT_EQ(wb.tables()[0].ref, "A1:B6");
  const AutoFilter* filter = wb.tables()[0].auto_filter_xml.get();
  ASSERT_NE(filter, nullptr);
  EXPECT_EQ(filter->opaque_xml, "<autoFilter ref=\"A1:B6\"><filterColumn colId=\"x\"/></autoFilter>");
}

TEST(WorkbookTables, NextDefaultTableNameFillsGaps) {
  Workbook wb = Workbook::create();
  EXPECT_EQ(wb.next_default_table_name("Table"), "Table1");
  ASSERT_TRUE(wb.add_table(make_table("Table1", "A1:A3", 1)).has_value());
  ASSERT_TRUE(wb.add_table(make_table("Table3", "C1:C3", 1)).has_value());
  EXPECT_EQ(wb.next_default_table_name("Table"), "Table2");
  ASSERT_TRUE(wb.add_table(make_table("Table2", "E1:E3", 1)).has_value());
  EXPECT_EQ(wb.next_default_table_name("Table"), "Table4");
}

TEST(WorkbookTables, NextDefaultTableNameIsCaseInsensitive) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(wb.add_table(make_table("TABLE1", "A1:A3", 1)).has_value());
  EXPECT_EQ(wb.next_default_table_name("table"), "table2");
}

TEST(WorkbookTables, AddTableRejectsADisplayNameExcelRefuses) {
  Workbook wb = Workbook::create();
  for (const char* name : {"T1", "R1C1", "R2D2", "TRUE", "a b", "1a"}) {
    auto bad = wb.add_table(make_table(name, "A1:B5", 2));
    ASSERT_FALSE(bad.has_value()) << name;
    EXPECT_EQ(bad.error().code, FormulonErrorCode::kInvalidArgument);
    EXPECT_EQ(bad.error().message(), "name is not a valid table name");
  }
  // Excel keeps an off-grid `name` and repairs only the display name.
  TableMetadata table = make_table("T1", "A1:B5", 2);
  table.display_name = "T1_";
  EXPECT_TRUE(wb.add_table(std::move(table)).has_value());
}

TEST(WorkbookTables, AddTableRejectsTheNameOfADefinedName) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(wb.set_defined_name_scoped("Local", "Sheet1!$D$1", 0).has_value());
  ASSERT_TRUE(wb.set_defined_name("Global", "Sheet1!$D$1").has_value());
  EXPECT_FALSE(wb.add_table(make_table("local", "A1:B5", 2)).has_value());
  EXPECT_FALSE(wb.add_table(make_table("GLOBAL", "A1:B5", 2)).has_value());
  EXPECT_EQ(wb.next_default_table_name("Glob"), "Glob1");
  ASSERT_TRUE(wb.set_defined_name("Table1", "Sheet1!$D$1").has_value());
  EXPECT_EQ(wb.next_default_table_name("Table"), "Table2");
}

TEST(WorkbookTables, AddTableRejectsAnOverlappingRange) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(wb.add_table(make_table("One", "A1:B4", 2)).has_value());
  auto overlap = wb.add_table(make_table("Two", "B3:C6", 2));
  ASSERT_FALSE(overlap.has_value());
  EXPECT_EQ(overlap.error().code, FormulonErrorCode::kPreconditionFailed);
  EXPECT_EQ(overlap.error().message(), "table range overlaps another table");
  EXPECT_TRUE(wb.add_table(make_table("Two", "C1:D4", 2)).has_value());
  wb.add_sheet("Sheet2");
  EXPECT_TRUE(wb.add_table(make_table("Three", "A1:B4", 2, 1)).has_value());
}

TEST(WorkbookTables, AddTableRefusesWhatExcelKeepsATableOffAndUnmergesTheRest) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(wb.set_array_formula(0, 9U, 1U, 1U, 2U, "=1").has_value());   // B10:C10
  ASSERT_TRUE(wb.set_array_formula(0, 12U, 1U, 1U, 1U, "=1").has_value());  // B13
  ASSERT_TRUE(wb.add_merge(0, MergeRange{20U, 1U, 20U, 2U}).has_value());   // B21:C21
  ASSERT_TRUE(wb.add_merge(0, MergeRange{30U, 0U, 30U, 1U}).has_value());   // A31:B31
  DataTableInput input;
  input.present = true;
  ASSERT_TRUE(wb.add_data_table(0, MergeRange{41U, 1U, 43U, 1U}, DataTableInput{}, input).has_value());  // B42:B44
  auto pivot = std::make_unique<pivot::PivotTable>();
  pivot->set_anchor(/*row=*/50U, /*col=*/0U, /*rows=*/3U, /*cols=*/2U);  // A51:B53
  wb.sheet(0).add_pivot_table(std::move(pivot));

  const auto refused = [&](const char* ref) {
    auto r = wb.add_table(make_table("T_x", ref, 2));
    return r.has_value() ? std::string("accepted") : r.error().message();
  };
  EXPECT_EQ(refused("A9:B11"), "range must not hold a multi-cell array formula");
  EXPECT_EQ(refused("A20:B22"), "table range cuts through merged cells");
  EXPECT_EQ(refused("B43:C44"), "table range overlaps a data table");
  EXPECT_EQ(refused("B52:C53"), "table range overlaps a PivotTable");
  for (const char* ref : {"A9:B11", "A20:B22", "B43:C44", "B52:C53"}) {
    auto r = wb.add_table(make_table("T_x", ref, 2));
    ASSERT_FALSE(r.has_value()) << ref;
    EXPECT_EQ(r.error().code, FormulonErrorCode::kPreconditionFailed) << ref;
  }
  EXPECT_EQ(wb.sheet(0).merges().size(), 2U);

  EXPECT_TRUE(wb.add_table(make_table("Single", "A12:B14", 2)).has_value());
  EXPECT_TRUE(wb.add_table(make_table("Merged", "A30:B32", 2)).has_value());
  ASSERT_EQ(wb.sheet(0).merges().size(), 1U);
  EXPECT_EQ(wb.sheet(0).merges()[0].first_row, 20U);
}

TEST(WorkbookTables, AddTableSkipsOneCellArraysAndRefusesALaterMultiCellBlock) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(wb.set_array_formula(0, 1U, 0U, 1U, 1U, "=1").has_value());  // A2
  ASSERT_TRUE(wb.set_array_formula(0, 2U, 2U, 2U, 1U, "=1").has_value());  // C3:C4
  const auto refused = wb.add_table(make_table("Wide", "A1:C5", 3));
  ASSERT_FALSE(refused.has_value());
  EXPECT_EQ(refused.error().message(), "range must not hold a multi-cell array formula");
  EXPECT_TRUE(wb.add_table(make_table("Narrow", "A1:B5", 2)).has_value());
}

TEST(WorkbookTables, ResizeChecksWhatExcelsResizeRefuses) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(wb.add_table(make_table("One", "A1:B4", 2)).has_value());
  ASSERT_TRUE(wb.add_table(make_table("Two", "D1:E4", 2)).has_value());
  ASSERT_TRUE(wb.add_merge(0, MergeRange{5U, 0U, 5U, 1U}).has_value());    // A6:B6
  ASSERT_TRUE(wb.set_array_formula(0, 9U, 0U, 1U, 1U, "=1").has_value());  // A10
  const auto resized = [&](std::uint32_t first_row, std::uint32_t last_row, std::uint32_t last_col) {
    auto r = wb.check_table_resize(0, MergeRange{first_row, 0U, last_row, last_col});
    return r.has_value() ? std::string("accepted") : r.error().message();
  };
  EXPECT_EQ(resized(0U, 3U, 1U), "accepted");
  EXPECT_EQ(resized(1U, 4U, 1U), "table range must keep its first row");
  EXPECT_EQ(resized(0U, 0U, 1U), "table range has no data row");
  EXPECT_EQ(resized(0U, 3U, 3U), "table range overlaps another table");
  EXPECT_EQ(resized(0U, 6U, 1U), "table range overlaps merged cells");
  EXPECT_EQ(wb.check_table_resize(0, MergeRange{0U, 0U, 3U, 3U}).error().code, FormulonErrorCode::kPreconditionFailed);
  EXPECT_EQ(wb.check_table_resize(0, MergeRange{1U, 0U, 4U, 1U}).error().code, FormulonErrorCode::kInvalidArgument);
  EXPECT_EQ(resized(0U, 4U, 1U), "accepted");
  ASSERT_TRUE(wb.remove_merges_intersecting(0, MergeRange{5U, 0U, 5U, 1U}).has_value());
  EXPECT_EQ(resized(0U, 11U, 1U), "accepted");
  EXPECT_FALSE(wb.check_table_resize(2, MergeRange{0U, 0U, 3U, 1U}).has_value());
  // A totals row counts against the data rows, with or without a header row.
  const MergeRange two_rows{0U, 0U, 1U, 1U};
  const auto with_totals = wb.check_table_resize(0, two_rows, TableShape{MergeRange{0U, 0U, 3U, 1U}, true, true}, {});
  ASSERT_FALSE(with_totals.has_value());
  EXPECT_EQ(with_totals.error().message(), "table range has no data row");
  EXPECT_TRUE(wb.check_table_resize(0, two_rows, TableShape{MergeRange{0U, 0U, 3U, 1U}, false, true}, {}).has_value());
  const MergeRange one_row{0U, 0U, 0U, 1U};
  EXPECT_FALSE(wb.check_table_resize(0, one_row, TableShape{MergeRange{0U, 0U, 3U, 1U}, false, true}, {}).has_value());
}

TEST(WorkbookTables, RenameTableChecksTheNewNames) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(wb.add_table(make_table("One", "A1:B4", 2)).has_value());
  ASSERT_TRUE(wb.add_table(make_table("Two", "D1:E4", 2)).has_value());
  ASSERT_TRUE(wb.set_defined_name("Taken", "Sheet1!$D$1").has_value());
  EXPECT_FALSE(wb.rename_table(0, "A1", "A1").has_value());
  EXPECT_EQ(wb.rename_table(0, "two", "two").error().code, FormulonErrorCode::kAlreadyExists);
  EXPECT_EQ(wb.rename_table(0, "Fresh", "taken").error().code, FormulonErrorCode::kAlreadyExists);
  EXPECT_FALSE(wb.rename_table(0, "", "Fresh").has_value());
  EXPECT_TRUE(wb.rename_table(0, "ONE", "ONE").has_value());
  EXPECT_EQ(wb.tables()[0].display_name, "ONE");
}

TEST(WorkbookTables, NewDefinedNameFollowsNameSyntaxAndAvoidsTables) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(wb.add_table(make_table("Sales", "A1:B4", 2)).has_value());
  for (const char* name : {"A1", "R1C1", "\\a"}) {
    auto bad = wb.set_defined_name(name, "Sheet1!$D$1");
    ASSERT_FALSE(bad.has_value()) << name;
    EXPECT_EQ(bad.error().code, FormulonErrorCode::kInvalidArgument);
  }
  auto taken = wb.set_defined_name("sales", "Sheet1!$D$1");
  ASSERT_FALSE(taken.has_value());
  EXPECT_EQ(taken.error().code, FormulonErrorCode::kAlreadyExists);
  EXPECT_TRUE(wb.defined_names().empty());
  // A loaded entry Excel would refuse to create still updates and removes.
  wb.set_defined_names({DefinedName("A1", "Sheet1!$D$1", -1, false, "")});
  EXPECT_TRUE(wb.set_defined_name("A1", "Sheet1!$D$2").has_value());
  EXPECT_EQ(wb.defined_names()[0].formula, "Sheet1!$D$2");
  EXPECT_TRUE(wb.set_defined_name("A1", "").has_value());
  EXPECT_TRUE(wb.defined_names().empty());
}

void Recalc(Workbook& wb) {
  ASSERT_TRUE(wb.recalc(eval::default_registry()));
}

Value At(const Workbook& wb, std::uint32_t row, std::uint32_t col) {
  return wb.sheet(0).resolve_cell_value(row, col);
}

// Sales on A1:B5: header row, data rows 2-4 (B = 1, 2, 3), totals row 5.
void FillSales(Workbook& wb) {
  for (std::uint32_t r = 1; r <= 3; ++r) {
    ASSERT_TRUE(wb.set_cell_value(0, r, 1, Value::number(static_cast<double>(r))));
  }
}

TableMetadata sales_with_totals() {
  TableMetadata table = make_table("Sales", "A1:B5", 2);
  table.id = 1;
  table.columns[0].id = 1;
  table.columns[1].id = 2;
  table.totals_row = true;
  return table;
}

TEST(WorkbookTables, SetTablesRegistersFormulasReadBeforeTheirTable) {
  // A reader stores cell formulas before the table list, as a file load does.
  Workbook wb = Workbook::create();
  FillSales(wb);
  ASSERT_TRUE(wb.set_cell_formula(0, 4, 1, "=SUBTOTAL(109,Sales[C2])"));
  ASSERT_TRUE(wb.set_cell_formula(0, 0, 3, "=SUM(Sales[C2])"));
  ASSERT_TRUE(wb.set_cell_formula(0, 1, 3, "=Sales[[#Totals],[C2]]"));
  ASSERT_TRUE(wb.set_cell_formula(0, 2, 3, "=Sales[[#Headers],[C1]]"));
  ASSERT_TRUE(wb.set_cell_value(0, 0, 0, Value::text("C1")));
  std::vector<TableMetadata> tables;
  tables.push_back(sales_with_totals());
  wb.set_tables(std::move(tables));
  Recalc(wb);
  EXPECT_EQ(At(wb, 4, 1), Value::number(6.0));
  EXPECT_EQ(At(wb, 0, 3), Value::number(6.0));
  EXPECT_EQ(At(wb, 1, 3), Value::number(6.0));

  ASSERT_TRUE(wb.set_cell_value(0, 2, 1, Value::number(100.0)));
  ASSERT_TRUE(wb.set_cell_value(0, 0, 0, Value::text("Region")));
  Recalc(wb);
  EXPECT_EQ(At(wb, 4, 1), Value::number(104.0));
  EXPECT_EQ(At(wb, 0, 3), Value::number(104.0));
  EXPECT_EQ(At(wb, 1, 3), Value::number(104.0));
  EXPECT_EQ(At(wb, 2, 3), Value::text("Region"));
}

// Mac Excel opens a lone surrogate in a column name as U+0020 and leaves the header cell alone.
TEST(WorkbookTables, SetTablesSpellsALoneSurrogateInAColumnNameAsASpace) {
  Workbook wb = Workbook::create();
  const std::string header = "a\xED\xA0\xBD";
  ASSERT_TRUE(wb.set_cell_value(0, 0, 0, Value::text(header)));
  TableMetadata table = make_table("T", "A1:B3", 2);
  table.columns[0].name = header;
  table.columns[1].name = "b\xF0\x9F\x98\x80";
  std::vector<TableMetadata> tables;
  tables.push_back(std::move(table));
  wb.set_tables(std::move(tables));
  EXPECT_EQ(wb.tables()[0].columns[0].name, "a ");
  EXPECT_EQ(wb.tables()[0].columns[1].name, "b\xF0\x9F\x98\x80");
  EXPECT_EQ(At(wb, 0, 0), Value::text(header));
}

TEST(WorkbookTables, ThisRowReferenceFollowsItsOwnRow) {
  Workbook wb = Workbook::create();
  FillSales(wb);
  ASSERT_TRUE(wb.add_table(make_table("Sales", "A1:B4", 2)).has_value());
  ASSERT_TRUE(wb.set_cell_formula(0, 1, 2, "=Sales[[#This Row],[C2]]*10"));
  ASSERT_TRUE(wb.set_cell_formula(0, 2, 2, "=Sales[@C2]*10"));
  Recalc(wb);
  EXPECT_EQ(At(wb, 1, 2), Value::number(10.0));
  EXPECT_EQ(At(wb, 2, 2), Value::number(20.0));

  ASSERT_TRUE(wb.set_cell_value(0, 1, 1, Value::number(7.0)));
  ASSERT_TRUE(wb.set_cell_value(0, 2, 1, Value::number(8.0)));
  Recalc(wb);
  EXPECT_EQ(At(wb, 1, 2), Value::number(70.0));
  EXPECT_EQ(At(wb, 2, 2), Value::number(80.0));
}

// A table reference passed to OFFSET is the area it denotes: the shifted area reads past the table, and an edit
// there recalculates the formula.
TEST(WorkbookTables, OffsetOverATableReferenceFollowsTheShiftedArea) {
  Workbook wb = Workbook::create();
  FillSales(wb);
  ASSERT_TRUE(wb.add_table(make_table("Sales", "A1:B4", 2)).has_value());
  ASSERT_TRUE(wb.set_cell_formula(0, 0, 4, "=SUM(OFFSET(Sales[C2],1,0))"));
  ASSERT_TRUE(wb.set_cell_formula(0, 1, 4, "=ROWS(Sales[C2]:B9)"));
  Recalc(wb);
  EXPECT_EQ(At(wb, 0, 4), Value::number(5.0));
  EXPECT_EQ(At(wb, 1, 4), Value::number(8.0));

  ASSERT_TRUE(wb.set_cell_value(0, 4, 1, Value::number(40.0)));
  Recalc(wb);
  EXPECT_EQ(At(wb, 0, 4), Value::number(45.0));
}

// `@` over a table reference intersects it like the area it denotes, from beside the table (G3, A3), below it (C7)
// and inside its body (E3), where `#Data` includes the formula cell itself.
TEST(WorkbookTables, AtOverATableReferenceIntersectsByPosition) {
  Workbook wb = Workbook::create();
  for (std::uint32_t r = 1; r <= 3; ++r) {
    ASSERT_TRUE(wb.set_cell_value(0, r, 2, Value::number(static_cast<double>(r))));
    ASSERT_TRUE(wb.set_cell_value(0, r, 3, Value::number(static_cast<double>(r * 10))));
  }
  ASSERT_TRUE(wb.set_cell_value(0, 0, 2, Value::text("C1")));
  ASSERT_TRUE(wb.add_table(make_table("Table1", "C1:E4", 3)).has_value());
  struct Position {
    std::uint32_t row;
    std::uint32_t col;
  };
  const Position beside_right{2, 6};
  const Position beside_left{2, 0};
  const Position below{6, 2};
  const Position inside{2, 4};
  struct Case {
    const char* formula;
    Value right, left, under, body;
  };
  const Case cases[] = {
      {"=@Table1[C1]", Value::number(2.0), Value::number(2.0), Value::error(ErrorCode::Value), Value::number(2.0)},
      {"=@Table1[[#Data],[C1]]", Value::number(2.0), Value::number(2.0), Value::error(ErrorCode::Value),
       Value::number(2.0)},
      {"=@Table1[#Data]", Value::error(ErrorCode::Value), Value::error(ErrorCode::Value),
       Value::error(ErrorCode::Value), Value::number(0.0)},
      {"=@Table1[[#Headers],[C1]]", Value::text("C1"), Value::text("C1"), Value::text("C1"), Value::text("C1")},
  };
  for (const Case& c : cases) {
    for (const Position p : {beside_right, beside_left, below, inside}) {
      ASSERT_TRUE(wb.set_cell_formula(0, p.row, p.col, c.formula)) << c.formula;
    }
    Recalc(wb);
    EXPECT_EQ(At(wb, beside_right.row, beside_right.col), c.right) << c.formula;
    EXPECT_EQ(At(wb, beside_left.row, beside_left.col), c.left) << c.formula;
    EXPECT_EQ(At(wb, below.row, below.col), c.under) << c.formula;
    EXPECT_EQ(At(wb, inside.row, inside.col), c.body) << c.formula;
  }
}

// Excel refuses a spill of more than one cell that touches a table, anchor
// included, and lets it through again once the table is gone.
TEST(WorkbookTables, ASpillTouchingATableIsRefused) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(wb.set_cell_formula(0, 9U, 0U, "=SEQUENCE(3)").has_value());     // A10:A12
  ASSERT_TRUE(wb.set_cell_formula(0, 1U, 0U, "=SEQUENCE(1,4)").has_value());   // A2:D2
  ASSERT_TRUE(wb.set_cell_formula(0, 1U, 6U, "=SEQUENCE(1)").has_value());     // G2
  ASSERT_TRUE(wb.set_cell_formula(0, 2U, 6U, "=SEQUENCE(2)").has_value());     // G3:G4
  ASSERT_TRUE(wb.set_cell_formula(0, 20U, 0U, "=SEQUENCE(1,2)").has_value());  // A21:B21
  Recalc(wb);
  EXPECT_EQ(At(wb, 10U, 0U), Value::number(2.0));

  ASSERT_TRUE(wb.add_table(make_table("Below", "A11:B13", 2)).has_value());
  ASSERT_TRUE(wb.add_table(make_table("Right", "C1:D4", 2)).has_value());
  ASSERT_TRUE(wb.add_table(make_table("Inner", "G1:G5", 1)).has_value());
  ASSERT_TRUE(wb.add_table(make_table("Next", "A23:B24", 2)).has_value());
  Recalc(wb);
  EXPECT_EQ(At(wb, 9U, 0U), Value::error(ErrorCode::Spill));
  EXPECT_EQ(At(wb, 1U, 0U), Value::error(ErrorCode::Spill));
  EXPECT_EQ(At(wb, 1U, 6U), Value::number(1.0));
  EXPECT_EQ(At(wb, 2U, 6U), Value::error(ErrorCode::Spill));
  EXPECT_EQ(At(wb, 20U, 0U), Value::number(1.0));

  // Rows inserted above both move them together: the table's old rectangle
  // must not stay behind on the spill's new rows.
  ASSERT_TRUE(wb.insert_rows(0, 14U, 3U).has_value());
  Recalc(wb);
  EXPECT_EQ(At(wb, 23U, 0U), Value::number(1.0));
  EXPECT_EQ(At(wb, 23U, 1U), Value::number(2.0));

  std::vector<TableMetadata> kept(wb.tables().begin() + 1, wb.tables().end());
  wb.set_tables(std::move(kept));
  Recalc(wb);
  EXPECT_EQ(At(wb, 9U, 0U), Value::number(1.0));
  EXPECT_EQ(At(wb, 11U, 0U), Value::number(3.0));
  EXPECT_EQ(At(wb, 1U, 0U), Value::error(ErrorCode::Spill));
}

// East / West on A1:B3 under a header row; Amount totals with SUM, Region with a label.
void AddRegions(Workbook& wb) {
  TableMetadata table = make_table("Regions", "A1:B3", 2);
  table.columns[0].name = "Region";
  table.columns[0].totals_label = "Total";
  table.columns[1].name = "Amount";
  table.columns[1].totals_function = "sum";
  ASSERT_TRUE(wb.set_cell_text(0, 1U, 0U, "East").has_value());
  ASSERT_TRUE(wb.set_cell_value(0, 1U, 1U, Value::number(10.0)).has_value());
  ASSERT_TRUE(wb.set_cell_text(0, 2U, 0U, "West").has_value());
  ASSERT_TRUE(wb.set_cell_value(0, 2U, 1U, Value::number(30.0)).has_value());
  ASSERT_TRUE(wb.add_table(std::move(table)).has_value());
}

void ExpectTotalsRowRefused(Workbook& wb, const std::string& ref) {
  const auto shown = wb.set_table_totals_row(0, true);
  ASSERT_FALSE(shown.has_value());
  EXPECT_EQ(shown.error().code, FormulonErrorCode::kPreconditionFailed);
  EXPECT_EQ(wb.tables()[0].ref, ref);
  EXPECT_FALSE(wb.tables()[0].totals_row);
}

TEST(WorkbookTableTotalsRow, ShowingGrowsTheTableByTheRowBelowAndKeepsTheData) {
  Workbook wb = Workbook::create();
  AddRegions(wb);
  ASSERT_TRUE(wb.set_table_totals_row(0, true).has_value());
  EXPECT_EQ(wb.tables()[0].ref, "A1:B4");
  EXPECT_TRUE(wb.tables()[0].totals_row);
  Recalc(wb);
  EXPECT_EQ(At(wb, 2U, 1U), Value::number(30.0));
  EXPECT_EQ(At(wb, 3U, 1U), Value::number(40.0));
  EXPECT_EQ(At(wb, 3U, 0U).as_text(), "Total");
  ASSERT_NE(wb.sheet(0).cell_at(3U, 1U), nullptr);
  EXPECT_NE(wb.sheet(0).cell_at(3U, 1U)->formula_text.find("SUBTOTAL(109,"), std::string::npos);
  // Showing it again changes nothing.
  ASSERT_TRUE(wb.set_table_totals_row(0, true).has_value());
  EXPECT_EQ(wb.tables()[0].ref, "A1:B4");
}

TEST(WorkbookTableTotalsRow, AnOccupiedRowBelowShiftsDownWithinTheTableColumns) {
  {
    Workbook wb = Workbook::create();
    AddRegions(wb);
    ASSERT_TRUE(wb.set_cell_text(0, 3U, 1U, "x").has_value());  // B4
    ASSERT_TRUE(wb.set_table_totals_row(0, true).has_value());
    EXPECT_EQ(wb.tables()[0].ref, "A1:B4");
    EXPECT_EQ(At(wb, 4U, 1U).as_text(), "x");
    EXPECT_EQ(At(wb, 3U, 0U).as_text(), "Total");
    EXPECT_EQ(At(wb, 2U, 1U), Value::number(30.0));
  }
  {
    Workbook wb = Workbook::create();
    AddRegions(wb);
    ASSERT_TRUE(wb.set_cell_formula(0, 3U, 0U, "=1+1").has_value());  // A4
    ASSERT_TRUE(wb.set_table_totals_row(0, true).has_value());
    EXPECT_EQ(wb.tables()[0].ref, "A1:B4");
    ASSERT_NE(wb.sheet(0).cell_at(4U, 0U), nullptr);
    EXPECT_EQ(wb.sheet(0).cell_at(4U, 0U)->formula_text, "=1+1");
  }
}

TEST(WorkbookTableTotalsRow, AStraddlingObjectOnTheRowBelowIsRefusedAndNothingChanges) {
  {
    // B4:C5 straddles the table's columns, so nothing shifts, and the row
    // below is part of the merge.
    Workbook wb = Workbook::create();
    AddRegions(wb);
    ASSERT_TRUE(wb.add_merge(0, MergeRange{3U, 1U, 4U, 2U}).has_value());  // B4:C5
    ExpectTotalsRowRefused(wb, "A1:B3");
    ASSERT_EQ(wb.sheet(0).merges().size(), 1U);
    EXPECT_EQ(wb.sheet(0).merges()[0], (MergeRange{3U, 1U, 4U, 2U}));
  }
  {
    Workbook wb = Workbook::create();
    AddRegions(wb);
    ASSERT_TRUE(wb.add_table(make_table("Below", "B4:C6", 2)).has_value());
    ExpectTotalsRowRefused(wb, "A1:B3");
    EXPECT_EQ(wb.tables()[1].ref, "B4:C6");
  }
}

TEST(WorkbookTableTotalsRow, AStraddlingArrayBelowKeepsTheRowsFromShiftingInBothDirections) {
  Workbook wb = Workbook::create();
  AddRegions(wb);
  ASSERT_TRUE(wb.set_array_formula(0, 4U, 1U, 2U, 2U, "=1").has_value());  // B5:C6 straddles A:B; row 4 is free
  ASSERT_TRUE(wb.set_table_totals_row(0, true).has_value());
  EXPECT_EQ(wb.tables()[0].ref, "A1:B4");
  const auto shown = wb.array_formula_at(0, 4U, 1U);
  ASSERT_TRUE(shown.has_value());
  EXPECT_EQ(shown->anchor_row, 4U);
  ASSERT_TRUE(wb.set_table_totals_row(0, false).has_value());
  EXPECT_EQ(wb.tables()[0].ref, "A1:B3");
  const auto hidden = wb.array_formula_at(0, 4U, 1U);
  ASSERT_TRUE(hidden.has_value());
  EXPECT_EQ(hidden->anchor_row, 4U);
}

TEST(WorkbookTableTotalsRow, ASpillCrossingTheNewTotalsRowIsBlocked) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(wb.add_table(make_table("Right", "C1:D3", 2)).has_value());
  ASSERT_TRUE(wb.set_cell_formula(0, 3U, 0U, "=SEQUENCE(1,4)").has_value());  // A4 spills to D4
  Recalc(wb);
  ASSERT_TRUE(wb.set_table_totals_row(0, true).has_value());
  EXPECT_EQ(wb.tables()[0].ref, "C1:D4");
  Recalc(wb);
  EXPECT_EQ(At(wb, 3U, 0U), Value::error(ErrorCode::Spill));
}

TEST(WorkbookTableTotalsRow, ATableOnTheLastGridRowCannotShowIt) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(wb.add_table(make_table("Bottom", "A1048574:B1048576", 2)).has_value());
  ExpectTotalsRowRefused(wb, "A1048574:B1048576");
}

TEST(WorkbookTableTotalsRow, HidingShrinksTheTableAndClearsTheRow) {
  Workbook wb = Workbook::create();
  AddRegions(wb);
  ASSERT_TRUE(wb.set_table_totals_row(0, true).has_value());
  ASSERT_TRUE(wb.set_table_totals_row(0, false).has_value());
  EXPECT_EQ(wb.tables()[0].ref, "A1:B3");
  EXPECT_FALSE(wb.tables()[0].totals_row);
  Recalc(wb);
  EXPECT_EQ(At(wb, 2U, 1U), Value::number(30.0));
  EXPECT_TRUE(At(wb, 3U, 0U).is_blank());
  EXPECT_TRUE(At(wb, 3U, 1U).is_blank());
  // Hiding it again changes nothing.
  ASSERT_TRUE(wb.set_table_totals_row(0, false).has_value());
  EXPECT_EQ(wb.tables()[0].ref, "A1:B3");
}

TEST(WorkbookTableTotalsRow, HidingKeepsADataRowUnderTheHeader) {
  Workbook wb = Workbook::create();
  // An add keeps a data row, so the table shows its header over a lone totals row.
  TableMetadata table = make_table("Thin", "A2:B2", 2);
  table.header_row = false;
  table.totals_row = true;
  ASSERT_TRUE(wb.add_table(std::move(table)).has_value());
  ASSERT_TRUE(wb.set_table_header_row(0, true).has_value());
  ASSERT_EQ(wb.tables()[0].ref, "A1:B2");
  const auto hidden = wb.set_table_totals_row(0, false);
  ASSERT_FALSE(hidden.has_value());
  EXPECT_EQ(hidden.error().code, FormulonErrorCode::kPreconditionFailed);
  EXPECT_EQ(wb.tables()[0].ref, "A1:B2");
  EXPECT_TRUE(wb.tables()[0].totals_row);
}

Expected<std::size_t, Error> AddWithTotals(Workbook& wb, const std::string& ref) {
  TableMetadata table = make_table("Sales", ref, 2);
  table.totals_row = true;
  return wb.add_table(std::move(table));
}

TEST(WorkbookTableTotalsAdd, AHeaderAndATotalsRowTakeABlankDataRowBetweenThem) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(AddWithTotals(wb, "A1:B2").has_value());
  const TableMetadata& table = wb.tables()[0];
  EXPECT_EQ(table.ref, "A1:B3");
  EXPECT_FALSE(table.insert_row);
  EXPECT_FALSE(table.insert_row_shift);
  EXPECT_TRUE(At(wb, 1U, 0U).is_blank());
  EXPECT_TRUE(At(wb, 1U, 1U).is_blank());
  EXPECT_FALSE(table.columns[0].totals_label.empty());
  EXPECT_EQ(table.columns[1].totals_function, "count");
}

TEST(WorkbookTableTotalsAdd, ContentOnTheSecondRowEndsOnTheTotalsRow) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(wb.set_cell_value(0, 1U, 1U, Value::number(7.0)).has_value());
  ASSERT_TRUE(wb.set_cell_value(0, 2U, 1U, Value::number(9.0)).has_value());
  ASSERT_TRUE(AddWithTotals(wb, "A1:B2").has_value());
  EXPECT_EQ(wb.tables()[0].ref, "A1:B3");
  EXPECT_TRUE(At(wb, 1U, 1U).is_blank());
  EXPECT_EQ(At(wb, 2U, 1U), Value::text("7"));
  EXPECT_EQ(wb.tables()[0].columns[1].totals_label, "7");
  EXPECT_EQ(At(wb, 3U, 1U), Value::number(9.0));
}

TEST(WorkbookTableTotalsAdd, ContentOnTheRowBelowMovesDown) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(wb.set_cell_value(0, 2U, 1U, Value::number(9.0)).has_value());
  ASSERT_TRUE(AddWithTotals(wb, "A1:B2").has_value());
  EXPECT_EQ(wb.tables()[0].ref, "A1:B3");
  EXPECT_TRUE(At(wb, 1U, 1U).is_blank());
  EXPECT_EQ(wb.tables()[0].columns[1].totals_function, "count");
  EXPECT_EQ(At(wb, 3U, 1U), Value::number(9.0));
}

TEST(WorkbookTableTotalsAdd, ContentFurtherBelowStays) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(wb.set_cell_value(0, 4U, 0U, Value::number(9.0)).has_value());
  ASSERT_TRUE(AddWithTotals(wb, "A1:B2").has_value());
  EXPECT_EQ(wb.tables()[0].ref, "A1:B3");
  EXPECT_EQ(At(wb, 4U, 0U), Value::number(9.0));
}

TEST(WorkbookTableTotalsAdd, AMergeAcrossTheColumnEdgeBelowIsRefused) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(wb.add_merge(0, MergeRange{2U, 1U, 2U, 2U}).has_value());  // B3:C3
  const auto added = AddWithTotals(wb, "A1:B2");
  ASSERT_FALSE(added.has_value());
  EXPECT_EQ(added.error().code, FormulonErrorCode::kPreconditionFailed);
  EXPECT_EQ(added.error().message(), "table range cuts through merged cells");
  EXPECT_TRUE(wb.tables().empty());
  ASSERT_EQ(wb.sheet(0).merges().size(), 1U);
  EXPECT_EQ(wb.sheet(0).merges()[0], (MergeRange{2U, 1U, 2U, 2U}));
}

TEST(WorkbookTableTotalsAdd, AShiftThatWouldSplitATableIsRefused) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(wb.add_table(make_table("Other", "B5:C7", 2)).has_value());
  ASSERT_TRUE(wb.set_cell_value(0, 1U, 0U, Value::number(1.0)).has_value());
  const auto added = AddWithTotals(wb, "A1:B2");
  ASSERT_FALSE(added.has_value());
  EXPECT_EQ(added.error().code, FormulonErrorCode::kPreconditionFailed);
  EXPECT_EQ(added.error().message(), "Cannot change part of a table");
  ASSERT_EQ(wb.tables().size(), 1U);
  EXPECT_EQ(wb.tables()[0].ref, "B5:C7");
  EXPECT_EQ(At(wb, 1U, 0U), Value::number(1.0));
}

TEST(WorkbookTableTotalsAdd, ARangeEndingOnTheLastGridRowHasNoRoom) {
  Workbook wb = Workbook::create();
  const auto added = AddWithTotals(wb, "A1048575:B1048576");
  ASSERT_FALSE(added.has_value());
  EXPECT_EQ(added.error().code, FormulonErrorCode::kPreconditionFailed);
  EXPECT_EQ(added.error().message(), "table range has no room for a data row on the last row of the grid");
  EXPECT_TRUE(wb.tables().empty());
}

TEST(WorkbookTableTotalsRow, AnOutOfRangeIndexIsAnInvalidArgument) {
  Workbook wb = Workbook::create();
  const auto shown = wb.set_table_totals_row(0, true);
  ASSERT_FALSE(shown.has_value());
  EXPECT_EQ(shown.error().code, FormulonErrorCode::kInvalidArgument);
}

TEST(WorkbookMerges, AMergeIntersectingAnotherIsAlreadyExists) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(wb.add_merge(0, MergeRange{0U, 0U, 1U, 1U}).has_value());                      // A1:B2
  for (const MergeRange merge : {MergeRange{1U, 1U, 2U, 2U}, MergeRange{0U, 0U, 1U, 1U}}) {  // B2:C3, A1:B2
    const auto added = wb.add_merge(0, merge);
    ASSERT_FALSE(added.has_value());
    EXPECT_EQ(added.error().code, FormulonErrorCode::kAlreadyExists);
  }
  EXPECT_TRUE(wb.add_merge(0, MergeRange{0U, 2U, 1U, 3U}).has_value());  // C1:D2, adjacent
  EXPECT_EQ(wb.sheet(0).merges().size(), 2U);
}

TEST(WorkbookMerges, AMergeOverATablePivotArrayFormulaOrDataTableIsPreconditionFailed) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(wb.add_table(make_table("Sales", "A1:B4", 2)).has_value());
  ASSERT_TRUE(wb.set_array_formula(0, 9U, 1U, 1U, 1U, "=1").has_value());  // B10
  DataTableInput input;
  input.present = true;
  ASSERT_TRUE(wb.add_data_table(0, MergeRange{41U, 1U, 43U, 1U}, DataTableInput{}, input).has_value());  // B42:B44
  auto pivot = std::make_unique<pivot::PivotTable>();
  pivot->set_anchor(/*row=*/50U, /*col=*/0U, /*rows=*/3U, /*cols=*/2U);  // A51:B53
  wb.sheet(0).add_pivot_table(std::move(pivot));

  for (const MergeRange merge : {MergeRange{3U, 1U, 4U, 2U}, MergeRange{9U, 0U, 9U, 1U}, MergeRange{43U, 1U, 44U, 1U},
                                 MergeRange{52U, 1U, 53U, 2U}}) {
    const auto added = wb.add_merge(0, merge);
    ASSERT_FALSE(added.has_value());
    EXPECT_EQ(added.error().code, FormulonErrorCode::kPreconditionFailed);
  }
  EXPECT_TRUE(wb.sheet(0).merges().empty());
  EXPECT_TRUE(wb.add_merge(0, MergeRange{4U, 0U, 5U, 1U}).has_value());  // A5:B6, below the table
}

constexpr const char* kRotationHeldMessage =
    "table range cannot change while the cells it moves hold merged cells, a PivotTable, or part of a multi-cell "
    "array formula or data table";

// T over A1:B6 with a header row and, when `totals_row`, its totals on row 6; `place` then puts content on the sheet
// as a loaded file can, past the checks a setter makes.
template <typename Place>
Workbook TableWithContent(bool totals_row, const Place& place) {
  Workbook wb = Workbook::create();
  TableMetadata table = make_table("T", "A1:B6", 2);
  table.totals_row = totals_row;
  EXPECT_TRUE(wb.add_table(std::move(table)).has_value());
  place(wb);
  return wb;
}

TEST(WorkbookTables, AShrinkMovingTheTotalsRowRefusesWhatTheMovedCellsHold) {
  const auto merge = [](Workbook& wb) { wb.sheet(0).add_merge(MergeRange{5U, 0U, 5U, 1U}); };  // A6:B6
  const auto pivot = [](Workbook& wb) {
    auto table = std::make_unique<pivot::PivotTable>();
    table->set_anchor(/*row=*/4U, /*col=*/0U, /*rows=*/2U, /*cols=*/2U);  // A5:B6
    wb.sheet(0).add_pivot_table(std::move(table));
  };
  const auto data_table = [](Workbook& wb) {
    DataTable table;
    table.ref = MergeRange{4U, 1U, 5U, 1U};  // B5:B6
    wb.sheet(0).mutable_data_tables().push_back(table);
  };
  const auto array = [](Workbook& wb) {
    ASSERT_TRUE(wb.set_cell_formula(0, 4U, 0U, "=1"));
    wb.sheet(0).set_cell_array_block(4U, 0U, 1U, 2U);  // A5:B5
  };
  const std::vector<std::pair<const char*, std::function<void(Workbook&)>>> cases = {
      {"merge", merge}, {"PivotTable", pivot}, {"data table", data_table}, {"array", array}};
  for (const auto& [label, place] : cases) {
    SCOPED_TRACE(label);
    Workbook wb = TableWithContent(/*totals_row=*/true, place);
    const auto resized = wb.resize_table(0, MergeRange{0U, 0U, 4U, 1U});
    ASSERT_FALSE(resized.has_value());
    EXPECT_EQ(resized.error().code, FormulonErrorCode::kPreconditionFailed);
    EXPECT_EQ(resized.error().message(), kRotationHeldMessage);
    EXPECT_EQ(wb.tables()[0].ref, "A1:B6");
  }
}

// A grow that drops the left column rotates that column's cells below the old totals row too, outside the new range.
TEST(WorkbookTables, AGrowDroppingTheLeftColumnRefusesWhatItsMovedCellsHold) {
  const auto merge = [](Workbook& wb) { wb.sheet(0).add_merge(MergeRange{6U, 0U, 7U, 0U}); };  // A7:A8
  const auto pivot = [](Workbook& wb) {
    auto table = std::make_unique<pivot::PivotTable>();
    table->set_anchor(/*row=*/6U, /*col=*/0U, /*rows=*/2U, /*cols=*/1U);  // A7:A8
    wb.sheet(0).add_pivot_table(std::move(table));
  };
  const auto data_table = [](Workbook& wb) {
    DataTable table;
    table.ref = MergeRange{6U, 0U, 7U, 0U};  // A7:A8
    wb.sheet(0).mutable_data_tables().push_back(table);
  };
  const auto array = [](Workbook& wb) {
    ASSERT_TRUE(wb.set_cell_formula(0, 6U, 0U, "=1"));
    wb.sheet(0).set_cell_array_block(6U, 0U, 2U, 1U);  // A7:A8
  };
  const std::vector<std::pair<const char*, std::function<void(Workbook&)>>> cases = {
      {"merge", merge}, {"PivotTable", pivot}, {"data table", data_table}, {"array", array}};
  for (const auto& [label, place] : cases) {
    SCOPED_TRACE(label);
    Workbook wb = TableWithContent(/*totals_row=*/true, place);
    const auto resized = wb.resize_table(0, MergeRange{0U, 1U, 7U, 1U});  // B1:B8
    ASSERT_FALSE(resized.has_value());
    EXPECT_EQ(resized.error().code, FormulonErrorCode::kPreconditionFailed);
    EXPECT_EQ(resized.error().message(), kRotationHeldMessage);
    EXPECT_EQ(wb.tables()[0].ref, "A1:B6");
  }
}

// The cells of that column below the old totals row can belong to another table, whose range the move would not follow.
TEST(WorkbookTables, AGrowDroppingTheLeftColumnRefusesAnotherTableBelowIt) {
  const auto place = [](Workbook& wb) {
    ASSERT_TRUE(wb.set_cell_value(0, 7U, 0U, Value::number(8.0)));
    ASSERT_TRUE(wb.add_table(make_table("Below", "A7:A9", 1)).has_value());
  };
  Workbook wb = TableWithContent(/*totals_row=*/true, place);
  const auto resized = wb.resize_table(0, MergeRange{0U, 1U, 7U, 1U});  // B1:B8
  ASSERT_FALSE(resized.has_value());
  EXPECT_EQ(resized.error().code, FormulonErrorCode::kPreconditionFailed);
  EXPECT_EQ(resized.error().message(), "table range cannot change while the cells it moves hold another table");
  EXPECT_EQ(wb.tables()[0].ref, "A1:B6");
  EXPECT_EQ(wb.tables()[1].ref, "A7:A9");
  ASSERT_NE(wb.sheet(0).cell_at(7U, 0U), nullptr);
  EXPECT_EQ(wb.sheet(0).cell_at(7U, 0U)->cached_value.as_number(), 8.0);

  // Below the rows the grow takes in, the other table is out of the move.
  Workbook clear = TableWithContent(
      /*totals_row=*/true, [](Workbook& w) { ASSERT_TRUE(w.add_table(make_table("Below", "A9:A11", 1)).has_value()); });
  ASSERT_TRUE(clear.resize_table(0, MergeRange{0U, 1U, 7U, 1U}).has_value());
  EXPECT_EQ(clear.tables()[0].ref, "B1:B8");
  EXPECT_EQ(clear.tables()[1].ref, "A9:A11");
}

TEST(WorkbookTables, AShrinkWithoutATotalsRowOverAMergeStaysAccepted) {
  Workbook wb =
      TableWithContent(/*totals_row=*/false, [](Workbook& w) { w.sheet(0).add_merge(MergeRange{5U, 0U, 5U, 1U}); });
  ASSERT_TRUE(wb.resize_table(0, MergeRange{0U, 0U, 4U, 1U}).has_value());
  EXPECT_EQ(wb.tables()[0].ref, "A1:B5");
  EXPECT_EQ(wb.sheet(0).merges().size(), 1U);
}

// A rename that gives a waiting name its table binds the cells that read the name as well as those that spell the
// table.
TEST(WorkbookTables, RenameBindsReadersOfANameThatWaitedForTheTable) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(wb.set_cell_value(0, 1, 0, Value::number(2.0)));
  ASSERT_TRUE(wb.set_cell_value(0, 2, 0, Value::number(3.0)));
  ASSERT_TRUE(wb.add_table(make_table("Sales", "A1:A3", 1)).has_value());
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("Total", "SUM(Later[C1])")));
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("Twice", "Total*2")));
  ASSERT_TRUE(wb.set_cell_formula(0, 0, 3, "=Total"));
  ASSERT_TRUE(wb.set_cell_formula(0, 0, 4, "=Twice"));
  ASSERT_TRUE(wb.recalc(eval::default_registry()));
  ASSERT_TRUE(wb.sheet(0).cell_at(0, 3)->cached_value.is_error());

  ASSERT_TRUE(static_cast<bool>(wb.rename_table(0, "Later", "Later")));
  ASSERT_TRUE(wb.recalc(eval::default_registry()));
  ASSERT_TRUE(wb.sheet(0).cell_at(0, 3)->cached_value.is_number());
  EXPECT_EQ(wb.sheet(0).cell_at(0, 3)->cached_value.as_number(), 5.0);
  ASSERT_TRUE(wb.sheet(0).cell_at(0, 4)->cached_value.is_number());
  EXPECT_EQ(wb.sheet(0).cell_at(0, 4)->cached_value.as_number(), 10.0);

  ASSERT_TRUE(wb.set_cell_value(0, 2, 0, Value::number(7.0)));
  ASSERT_TRUE(wb.recalc(eval::default_registry()));
  EXPECT_EQ(wb.sheet(0).cell_at(0, 3)->cached_value.as_number(), 9.0);
}

}  // namespace
}  // namespace formulon
