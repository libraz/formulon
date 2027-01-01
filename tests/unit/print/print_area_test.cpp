//
// Unit tests for Print_Area / Print_Titles resolution
// (`src/print/print_area`).

#include "print/print_area.h"

#include <cstdint>
#include <optional>
#include <string>
#include <utility>
#include <vector>

#include "defined_name.h"
#include "gtest/gtest.h"
#include "sheet.h"
#include "utils/error.h"
#include "workbook.h"

namespace formulon {
namespace print {
namespace {

// Builds a workbook with a single sheet and the given sheet-scoped
// defined names installed.
Workbook MakeWorkbook(std::vector<DefinedName> names, std::string sheet_name = "Sheet1") {
  Workbook wb = Workbook::create();
  if (sheet_name != "Sheet1") {
    EXPECT_TRUE(static_cast<bool>(wb.rename_sheet(0, sheet_name)));
  }
  wb.set_defined_names(std::move(names));
  return wb;
}

// A two-sheet workbook (`A` host, `B` other) with `names` installed, for bodies naming another sheet.
Workbook MakeTwoSheetWorkbook(std::vector<DefinedName> names) {
  Workbook wb = Workbook::create();
  EXPECT_TRUE(static_cast<bool>(wb.rename_sheet(0, "A")));
  wb.add_sheet("B");
  wb.set_defined_names(std::move(names));
  return wb;
}

void ExpectNoPrintArea(const Workbook& wb) {
  auto result = resolve_print_area(wb, 0);
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message();
  EXPECT_TRUE(result.value().empty());
}

DefinedName SheetScoped(std::string name, std::string formula, std::int32_t sheet_id) {
  DefinedName dn;
  dn.name = std::move(name);
  dn.formula = std::move(formula);
  dn.local_sheet_id = sheet_id;
  return dn;
}

TEST(PrintAreaTest, AbsentDefinedNameYieldsEmptyVector) {
  Workbook wb = Workbook::create();
  auto result = resolve_print_area(wb, 0);
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message();
  EXPECT_TRUE(result.value().empty());
}

TEST(PrintAreaTest, SingleRangeResolution) {
  Workbook wb = MakeWorkbook({SheetScoped("_xlnm.Print_Area", "Sheet1!$A$1:$H$80", 0)});
  auto result = resolve_print_area(wb, 0);
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message();
  ASSERT_EQ(result.value().size(), 1U);
  const CellRange& r = result.value().front();
  EXPECT_EQ(r.first_row, 0U);
  EXPECT_EQ(r.first_col, 0U);
  EXPECT_EQ(r.last_row, 79U);
  EXPECT_EQ(r.last_col, 7U);
}

TEST(PrintAreaTest, BuiltInNameLookupIgnoresCase) {
  Workbook wb = MakeWorkbook({SheetScoped("_xlnm.print_area", "Sheet1!$A$1:$H$80", 0)});
  auto result = resolve_print_area(wb, 0);
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message();
  ASSERT_EQ(result.value().size(), 1U);
  EXPECT_EQ(result.value().front().last_col, 7U);
}

TEST(PrintAreaTest, CaseDuplicateNamesPreferTheExactSpelling) {
  Workbook wb = MakeWorkbook({SheetScoped("_xlnm.print_area", "Sheet1!$A$1:$B$2", 0),
                              SheetScoped("_xlnm.Print_Area", "Sheet1!$A$1:$H$80", 0)});
  auto result = resolve_print_area(wb, 0);
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message();
  ASSERT_EQ(result.value().size(), 1U);
  EXPECT_EQ(result.value().front().last_col, 7U);
}

TEST(PrintAreaTest, MultiAreaCommaSeparated) {
  Workbook wb = MakeWorkbook({SheetScoped("_xlnm.Print_Area", "Sheet1!$A$1:$D$20,Sheet1!$F$1:$H$20", 0)});
  auto result = resolve_print_area(wb, 0);
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message();
  ASSERT_EQ(result.value().size(), 2U);
  EXPECT_EQ(result.value()[0].last_col, 3U);
  EXPECT_EQ(result.value()[1].first_col, 5U);
  EXPECT_EQ(result.value()[1].last_col, 7U);
}

TEST(PrintAreaTest, QuotedSheetNameWithEmbeddedCommaSplitsCorrectly) {
  // The sheet name itself contains a comma (`'Sheet,1'`); a naive
  // top-level `,` split would cut this into 4 pieces instead of the 2
  // actual print areas.
  Workbook wb =
      MakeWorkbook({SheetScoped("_xlnm.Print_Area", "'Sheet,1'!$A$1:$B$2,'Sheet,1'!$C$3:$D$4", 0)}, "Sheet,1");
  auto result = resolve_print_area(wb, 0);
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message();
  ASSERT_EQ(result.value().size(), 2U);
  EXPECT_EQ(result.value()[0].first_col, 0U);
  EXPECT_EQ(result.value()[0].last_col, 1U);
  EXPECT_EQ(result.value()[1].first_col, 2U);
  EXPECT_EQ(result.value()[1].last_col, 3U);
}

TEST(PrintAreaTest, AnchorFreeAndUnqualifiedRangeAccepted) {
  Workbook wb = MakeWorkbook({SheetScoped("_xlnm.Print_Area", "A1:C3", 0)});
  auto result = resolve_print_area(wb, 0);
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message();
  ASSERT_EQ(result.value().size(), 1U);
  EXPECT_EQ(result.value().front().last_row, 2U);
  EXPECT_EQ(result.value().front().last_col, 2U);
}

TEST(PrintAreaTest, WorkbookScopedNameIsIgnored) {
  // local_sheet_id == -1 means workbook scope; it must not match a
  // sheet-scoped print-area lookup.
  Workbook wb = MakeWorkbook({SheetScoped("_xlnm.Print_Area", "Sheet1!$A$1:$B$2", -1)});
  auto result = resolve_print_area(wb, 0);
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message();
  EXPECT_TRUE(result.value().empty());
}

TEST(PrintAreaTest, WholeColumnSpanResolvesToFullRowExtent) {
  // A whole-column print area ($A:$C) is valid: it covers every column in
  // [A, C] across the entire row extent. It must not be rejected as
  // malformed.
  Workbook wb = MakeWorkbook({SheetScoped("_xlnm.Print_Area", "Sheet1!$A:$C", 0)});
  auto result = resolve_print_area(wb, 0);
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message();
  ASSERT_EQ(result.value().size(), 1U);
  const CellRange& r = result.value().front();
  EXPECT_EQ(r.first_col, 0U);
  EXPECT_EQ(r.last_col, 2U);
  EXPECT_EQ(r.first_row, 0U);
  EXPECT_EQ(r.last_row, Sheet::kMaxRows - 1U);
}

TEST(PrintAreaTest, WholeRowSpanResolvesToFullColumnExtent) {
  Workbook wb = MakeWorkbook({SheetScoped("_xlnm.Print_Area", "Sheet1!$1:$50", 0)});
  auto result = resolve_print_area(wb, 0);
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message();
  ASSERT_EQ(result.value().size(), 1U);
  const CellRange& r = result.value().front();
  EXPECT_EQ(r.first_row, 0U);
  EXPECT_EQ(r.last_row, 49U);
  EXPECT_EQ(r.first_col, 0U);
  EXPECT_EQ(r.last_col, Sheet::kMaxCols - 1U);
}

// Excel 16.118 (cfpa18b) refuses to open a file whose print body does not parse, is empty or spans past the grid;
// such a body is no print area, like any other body that yields no areas on the sheet.
TEST(PrintAreaTest, BodyExcelRefusesIsNoPrintArea) {
  for (const char* body :
       {"A!$A$1:not-a-cell", "", "A!$A$1:", "A!$A$1 $B", "A!$1:$99999999", "A!$A$1:$B$1048577", "A!$A$1:$XFE$2"}) {
    SCOPED_TRACE(body);
    ExpectNoPrintArea(MakeTwoSheetWorkbook({SheetScoped("_xlnm.Print_Area", body, 0)}));
  }
}

TEST(PrintTitlesTest, AbsentDefinedNameYieldsEmptyTitles) {
  Workbook wb = Workbook::create();
  auto result = resolve_print_titles(wb, 0);
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message();
  EXPECT_FALSE(result.value().repeat_rows.has_value());
  EXPECT_FALSE(result.value().repeat_cols.has_value());
}

TEST(PrintTitlesTest, RepeatRowsResolution) {
  Workbook wb = MakeWorkbook({SheetScoped("_xlnm.Print_Titles", "Sheet1!$1:$2", 0)});
  auto result = resolve_print_titles(wb, 0);
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message();
  ASSERT_TRUE(result.value().repeat_rows.has_value());
  EXPECT_EQ(result.value().repeat_rows->first, 0U);
  EXPECT_EQ(result.value().repeat_rows->second, 1U);
  EXPECT_FALSE(result.value().repeat_cols.has_value());
}

TEST(PrintTitlesTest, RepeatColsResolution) {
  Workbook wb = MakeWorkbook({SheetScoped("_xlnm.Print_Titles", "Sheet1!$A:$A", 0)});
  auto result = resolve_print_titles(wb, 0);
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message();
  ASSERT_TRUE(result.value().repeat_cols.has_value());
  EXPECT_EQ(result.value().repeat_cols->first, 0U);
  EXPECT_EQ(result.value().repeat_cols->second, 0U);
  EXPECT_FALSE(result.value().repeat_rows.has_value());
}

TEST(PrintTitlesTest, BothRowsAndColsResolution) {
  Workbook wb = MakeWorkbook({SheetScoped("_xlnm.Print_Titles", "Sheet1!$A:$B,Sheet1!$1:$1", 0)});
  auto result = resolve_print_titles(wb, 0);
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message();
  ASSERT_TRUE(result.value().repeat_cols.has_value());
  ASSERT_TRUE(result.value().repeat_rows.has_value());
  EXPECT_EQ(result.value().repeat_cols->second, 1U);
  EXPECT_EQ(result.value().repeat_rows->first, 0U);
}

TEST(PrintTitlesTest, QuotedSheetNameWithEmbeddedCommaSplitsCorrectly) {
  Workbook wb = MakeWorkbook({SheetScoped("_xlnm.Print_Titles", "'Sheet,1'!$A:$B,'Sheet,1'!$1:$1", 0)}, "Sheet,1");
  auto result = resolve_print_titles(wb, 0);
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message();
  ASSERT_TRUE(result.value().repeat_cols.has_value());
  ASSERT_TRUE(result.value().repeat_rows.has_value());
  EXPECT_EQ(result.value().repeat_cols->second, 1U);
  EXPECT_EQ(result.value().repeat_rows->first, 0U);
}

// Excel 16.118 (cfpa18b) refuses such files; the body is no titles.
TEST(PrintTitlesTest, BodyExcelRefusesIsNoTitles) {
  for (const char* body : {"A!$1$1", "", "A!$1:$4294967295", "A!$1:$1048577", "A!$A:$XFE"}) {
    SCOPED_TRACE(body);
    auto result = resolve_print_titles(MakeTwoSheetWorkbook({SheetScoped("_xlnm.Print_Titles", body, 0)}), 0);
    ASSERT_TRUE(static_cast<bool>(result)) << result.error().message();
    EXPECT_FALSE(result.value().repeat_rows.has_value());
    EXPECT_FALSE(result.value().repeat_cols.has_value());
  }
}

// Excel 16.118 (cfpa18): a body is evaluated as a reference in the sheet's scope; names, OFFSET, INDEX ranges and
// unions all yield areas.
TEST(PrintAreaTest, ReferenceValuedBodiesResolve) {
  Workbook wb = MakeWorkbook({SheetScoped("_xlnm.Print_Area", "OFFSET(Sheet1!$A$1,1,1,2,3)", 0)});
  auto offset = resolve_print_area(wb, 0);
  ASSERT_TRUE(static_cast<bool>(offset)) << offset.error().message();
  ASSERT_EQ(offset.value().size(), 1U);
  EXPECT_EQ(offset.value()[0].first_row, 1U);
  EXPECT_EQ(offset.value()[0].first_col, 1U);
  EXPECT_EQ(offset.value()[0].last_row, 2U);
  EXPECT_EQ(offset.value()[0].last_col, 3U);

  DefinedName book_name;
  book_name.name = "PAsrc";
  book_name.formula = "Sheet1!$A$1:$C$3";
  Workbook named = MakeWorkbook({SheetScoped("_xlnm.Print_Area", "PAsrc", 0), book_name});
  auto via_name = resolve_print_area(named, 0);
  ASSERT_TRUE(static_cast<bool>(via_name)) << via_name.error().message();
  ASSERT_EQ(via_name.value().size(), 1U);
  EXPECT_EQ(via_name.value()[0].last_col, 2U);

  Workbook index = MakeWorkbook({SheetScoped("_xlnm.Print_Area", "Sheet1!$A$1:INDEX(Sheet1!$A$1:$F$10,3,2)", 0)});
  auto via_index = resolve_print_area(index, 0);
  ASSERT_TRUE(static_cast<bool>(via_index)) << via_index.error().message();
  ASSERT_EQ(via_index.value().size(), 1U);
  EXPECT_EQ(via_index.value()[0].last_row, 2U);
  EXPECT_EQ(via_index.value()[0].last_col, 1U);
}

// Excel 16.118 (cfpa18): a body that does not yield areas all on the host sheet is no print area, not an error.
TEST(PrintAreaTest, BodyNotYieldingHostAreasIsNoPrintArea) {
  for (const char* body : {"B!$A$1:$B$2", "A!$A$1:$B$2,B!$C$3:$D$4", "A:B!$A$1:$B$2", "#REF!", "A!#REF!", "NoSuchName",
                           "OFFSET(A!$A$1,0,0,0,0)"}) {
    SCOPED_TRACE(body);
    ExpectNoPrintArea(MakeTwoSheetWorkbook({SheetScoped("_xlnm.Print_Area", body, 0)}));
  }
}

// Excel 16.118 (cfpa18b): a repeated span keeps the later one; a cell area or more than two areas sets no titles;
// one row span and one column span set both in either order.
TEST(PrintTitlesTest, MeasuredAreaShapes) {
  struct Case {
    const char* body;
    std::optional<std::pair<std::uint32_t, std::uint32_t>> rows;
    std::optional<std::pair<std::uint32_t, std::uint32_t>> cols;
  };
  const Case cases[] = {
      {"A!$A$1:$B$2", std::nullopt, std::nullopt},
      {"A!$1:$1,A!$3:$3", std::make_pair(2U, 2U), std::nullopt},
      {"A!$A:$A,A!$C:$C", std::nullopt, std::make_pair(2U, 2U)},
      {"A!$1:$1,A!$3:$3,A!$A:$A", std::nullopt, std::nullopt},
      {"A!$1:$2,A!$B:$B", std::make_pair(0U, 1U), std::make_pair(1U, 1U)},
  };
  for (const Case& c : cases) {
    SCOPED_TRACE(c.body);
    auto result = resolve_print_titles(MakeTwoSheetWorkbook({SheetScoped("_xlnm.Print_Titles", c.body, 0)}), 0);
    ASSERT_TRUE(static_cast<bool>(result)) << result.error().message();
    EXPECT_EQ(result.value().repeat_rows, c.rows);
    EXPECT_EQ(result.value().repeat_cols, c.cols);
  }
}

TEST(PrintTitlesTest, BodyOnAnotherSheetIsNoTitles) {
  Workbook wb = MakeTwoSheetWorkbook({SheetScoped("_xlnm.Print_Titles", "B!$1:$1", 0)});
  auto result = resolve_print_titles(wb, 0);
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message();
  EXPECT_FALSE(result.value().repeat_rows.has_value());
  EXPECT_FALSE(result.value().repeat_cols.has_value());
}

}  // namespace
}  // namespace print
}  // namespace formulon
