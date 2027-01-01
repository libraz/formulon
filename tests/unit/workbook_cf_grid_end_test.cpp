// Conditional format and validation ranges at the sheet's last row or column through deletes and table resizes.
// Expected values are Excel measurements.

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "cf/cf_types.h"
#include "gtest/gtest.h"
#include "merge_range.h"
#include "sheet.h"
#include "sheet_metadata.h"
#include "table.h"
#include "utils/a1_ref.h"
#include "workbook.h"

namespace formulon {
namespace {

MergeRange Rect(std::string_view a1) {
  const std::size_t colon = a1.find(':');
  CellAddress first{0U, 0U};
  EXPECT_TRUE(a1::parse_a1_ref(a1.substr(0, colon), &first.row, &first.col)) << a1;
  CellAddress last = first;
  if (colon != std::string_view::npos) {
    EXPECT_TRUE(a1::parse_a1_ref(a1.substr(colon + 1U), &last.row, &last.col)) << a1;
  }
  return MergeRange{first.row, first.col, last.row, last.col};
}

void AddCf(Workbook& wb, std::string_view range) {
  const MergeRange r = Rect(range);
  cf::ConditionalFormat format;
  cf::CFCellRange cell_range;
  cell_range.first = CellAddress{r.first_row, r.first_col};
  cell_range.last = CellAddress{r.last_row, r.last_col};
  format.sqref.push_back(cell_range);
  cf::CFRule rule;
  rule.type = cf::RuleType::Expression;
  rule.priority = 1;
  rule.formula1 = "1=1";
  format.rules.push_back(rule);
  wb.sheet(0).mutable_conditional_formats().push_back(std::move(format));
}

void AddDv(Workbook& wb, std::string_view range, std::string source = "\"a,b\"") {
  DataValidation dv;
  dv.type = 3;  // list
  dv.ranges = {Rect(range)};
  dv.formula1 = std::move(source);
  wb.sheet(0).mutable_validations().push_back(std::move(dv));
}

// `ranges` as A1 text, sorted and space-separated.
std::string Joined(const std::vector<MergeRange>& ranges) {
  std::vector<std::string> parts;
  for (const MergeRange& r : ranges) {
    std::string part = a1::encode_a1(r.first_row, r.first_col);
    if (r.first_row != r.last_row || r.first_col != r.last_col) {
      part += ":" + a1::encode_a1(r.last_row, r.last_col);
    }
    parts.push_back(std::move(part));
  }
  std::sort(parts.begin(), parts.end());
  std::string out;
  for (const std::string& part : parts) {
    out += out.empty() ? part : " " + part;
  }
  return out;
}

// The sheet's one conditional format's ranges, sorted and space-separated.
std::string CfSqref(const Workbook& wb) {
  const std::vector<cf::ConditionalFormat>& formats = wb.sheet(0).conditional_formats();
  if (formats.size() != 1U) {
    return "<" + std::to_string(formats.size()) + " formats>";
  }
  return Joined(cf::merge_ranges_of(formats.front().sqref));
}

// The sheet's one validation's ranges, sorted and space-separated.
std::string DvSqref(const Workbook& wb) {
  const std::vector<DataValidation>& validations = wb.sheet(0).validations();
  if (validations.size() != 1U) {
    return "<" + std::to_string(validations.size()) + " validations>";
  }
  return Joined(validations.front().ranges);
}

// Table1 over columns A:B with its header on row `header` (1-based), four data rows and a totals row, and a second
// sheet after the first.
void AddTotalsTable(Workbook& wb, std::uint32_t header) {
  const std::string top = std::to_string(header);
  ASSERT_TRUE(wb.set_cell_text(0, header - 1U, 0, "h1").has_value());
  ASSERT_TRUE(wb.set_cell_text(0, header - 1U, 1, "h2").has_value());
  for (std::uint32_t i = 1; i <= 4U; ++i) {
    ASSERT_TRUE(wb.set_cell_value(0, header - 1U + i, 0, Value::number(static_cast<double>(i))).has_value());
    ASSERT_TRUE(wb.set_cell_value(0, header - 1U + i, 1, Value::number(10.0 * i)).has_value());
  }
  wb.add_sheet("Sheet2");
  TableMetadata table;
  table.name = "Table1";
  table.display_name = "Table1";
  table.ref = "A" + top + ":B" + std::to_string(header + 5U);
  table.header_row = true;
  table.totals_row = true;
  for (const char* name : {"h1", "h2"}) {
    TableColumn column;
    column.name = name;
    table.columns.push_back(std::move(column));
  }
  const Expected<std::size_t, Error> added = wb.add_table(std::move(table));
  ASSERT_TRUE(added.has_value()) << added.error().message();
}

struct DeleteCase {
  const char* sqref;
  const char* deleted;
  const char* excel;
};

// A rule over the last row keeps covering it after the rows close up, and also covers the row that moved up.
TEST(WorkbookCfGridEnd, ARowDeleteKeepsARuleOverTheLastRowThere) {
  const DeleteCase cases[] = {
      {"B1048576", "B1048574", "B1048575:B1048576"},
      {"B1048575:B1048576", "B1048570", "B1048574:B1048576"},
      {"B1048576", "A1048570:XFD1048570", "B1048575:B1048576"},
  };
  for (const DeleteCase& c : cases) {
    SCOPED_TRACE(std::string(c.sqref) + " / " + c.deleted);
    Workbook wb = Workbook::create();
    AddCf(wb, c.sqref);
    ASSERT_TRUE(wb.delete_cells(0U, Rect(c.deleted), CellShift::kUp).has_value());
    EXPECT_EQ(CfSqref(wb), c.excel);
  }
}

// Deleting the only row a rule covers drops it; a rule reaching the last row from above is refilled to it, and a
// rule ending above the deleted cells stays.
TEST(WorkbookCfGridEnd, DeletesThroughTheLastRow) {
  struct Case {
    const char* sqref;
    const char* deleted;
    bool whole_rows;
    const char* excel;
  };
  const Case cases[] = {
      {"B1048576", "A1048576:XFD1048576", true, "<0 formats>"},
      {"B1048575:B1048576", "A1048576:XFD1048576", true, "B1048575:B1048576"},
      {"A1048575:C1048576", "B1048574", false, "A1048575:A1048576 B1048574:B1048576 C1048575:C1048576"},
      {"A2:A1048576", "A1048571:A1048576", false, "A2:A1048576"},
      {"A2:A1048576", "A1048571:XFD1048576", true, "A2:A1048576"},
      {"A2:C1048576", "A1048571:A1048576", false, "A2:C1048576"},
  };
  for (const Case& c : cases) {
    SCOPED_TRACE(std::string(c.sqref) + " / " + c.deleted);
    Workbook wb = Workbook::create();
    AddCf(wb, c.sqref);
    const MergeRange r = Rect(c.deleted);
    ASSERT_TRUE((c.whole_rows ? wb.delete_rows(0U, r.first_row, r.last_row - r.first_row + 1U)
                              : wb.delete_cells(0U, r, CellShift::kUp))
                    .has_value());
    EXPECT_EQ(CfSqref(wb), c.excel);
  }
}

// A rule over the last column is refilled to it when the cells or columns to its left close up.
TEST(WorkbookCfGridEnd, DeletesLeftOfTheLastColumn) {
  struct Case {
    const char* sqref;
    const char* deleted;
    bool whole_columns;
    const char* excel;
  };
  const Case cases[] = {
      {"XFD2", "XFB2", false, "XFC2:XFD2"},
      {"XFC2:XFD2", "XEZ2", false, "XFB2:XFD2"},
      {"XFD5", "XFA1:XFA1048576", true, "XFC5:XFD5"},
  };
  for (const Case& c : cases) {
    SCOPED_TRACE(std::string(c.sqref) + " / " + c.deleted);
    Workbook wb = Workbook::create();
    AddCf(wb, c.sqref);
    const MergeRange r = Rect(c.deleted);
    ASSERT_TRUE((c.whole_columns ? wb.delete_cols(0U, r.first_col, r.last_col - r.first_col + 1U)
                                 : wb.delete_cells(0U, r, CellShift::kLeft))
                    .has_value());
    EXPECT_EQ(CfSqref(wb), c.excel);
  }
}

// A validation over the last row is refilled to it as a rule is.
TEST(WorkbookCfGridEnd, ValidationDeletesThroughTheLastRow) {
  struct Case {
    const char* sqref;
    const char* deleted;
    bool whole_rows;
    const char* excel;
  };
  const Case cases[] = {
      {"B1048576", "B1048574", false, "B1048575:B1048576"},
      {"B1048575:B1048576", "A1048570:XFD1048570", true, "B1048574:B1048576"},
  };
  for (const Case& c : cases) {
    SCOPED_TRACE(std::string(c.sqref) + " / " + c.deleted);
    Workbook wb = Workbook::create();
    AddDv(wb, c.sqref);
    const MergeRange r = Rect(c.deleted);
    ASSERT_TRUE((c.whole_rows ? wb.delete_rows(0U, r.first_row, r.last_row - r.first_row + 1U)
                              : wb.delete_cells(0U, r, CellShift::kUp))
                    .has_value());
    EXPECT_EQ(DvSqref(wb), c.excel);
  }
}

// A range that a delete through the last row leaves as it is keeps its place in a list of several.
TEST(WorkbookCfGridEnd, ADeleteThroughTheLastRowKeepsTheOrderOfSeveralRanges) {
  const std::vector<MergeRange> list = {Rect("A2:A1048576"), Rect("C5:C6")};
  for (const cf::RuleType type : {cf::RuleType::Expression, cf::RuleType::Top10}) {
    SCOPED_TRACE(static_cast<int>(type));
    Workbook wb = Workbook::create();
    AddCf(wb, "A2:A1048576");
    cf::ConditionalFormat& format = wb.sheet(0).mutable_conditional_formats().front();
    format.sqref.push_back(cf::CFCellRange{CellAddress{4U, 2U}, CellAddress{5U, 2U}});
    format.rules.front().type = type;
    format.rules.front().formula1 = "A2>0";
    if (type == cf::RuleType::Top10) {
      format.rules.front().formula1.reset();
      format.rules.front().rank = 10;
    }
    ASSERT_TRUE(wb.delete_cells(0U, Rect("A1048571:A1048576"), CellShift::kUp).has_value());
    ASSERT_EQ(wb.sheet(0).conditional_formats().size(), 1U);
    EXPECT_TRUE(cf::merge_ranges_of(wb.sheet(0).conditional_formats().front().sqref) == list) << CfSqref(wb);
    ASSERT_EQ(wb.sheet(0).conditional_formats().front().rules.size(), 1U);
    if (type == cf::RuleType::Expression) {
      EXPECT_EQ(wb.sheet(0).conditional_formats().front().rules.front().formula1, "A2>0");
    }
  }
  Workbook wb = Workbook::create();
  AddDv(wb, "A2:A1048576");
  wb.sheet(0).mutable_validations().front().ranges = list;
  ASSERT_TRUE(wb.delete_cells(0U, Rect("A1048571:A1048576"), CellShift::kUp).has_value());
  ASSERT_EQ(wb.sheet(0).validations().size(), 1U);
  EXPECT_TRUE(wb.sheet(0).validations().front().ranges == list) << DvSqref(wb);
}

// A validation whose list is read from another sheet keeps the last line as one with a literal list does.
TEST(WorkbookCfGridEnd, AValidationOverAnotherSheetKeepsTheLastLine) {
  for (const bool rows : {true, false}) {
    SCOPED_TRACE(rows ? "rows" : "columns");
    Workbook wb = Workbook::create();
    wb.add_sheet("Sheet2");
    AddDv(wb, rows ? "B1048575:B1048576" : "XFC2:XFD2", "Sheet2!$A$1:$A$5");
    ASSERT_TRUE((rows ? wb.delete_rows(0U, 1048569U, 1U) : wb.delete_cols(0U, 16379U, 1U)).has_value());
    EXPECT_EQ(DvSqref(wb), rows ? "B1048574:B1048576" : "XFB2:XFD2");
  }
}

// A totals-row table shrunk at the bottom of the sheet: the dropped rows move below the totals row, and a range they
// carry to the last row is refilled to it.
TEST(WorkbookCfGridEnd, TableShrinksAtTheBottomOfTheSheet) {
  struct Case {
    std::uint32_t header;
    const char* range;
    bool validation;
    const char* resized;
    const char* excel_ref;
    const char* excel;
  };
  const Case cases[] = {
      {1048569U, "B1048570:B1048573", false, "A1048569:B1048572", "A1048569:B1048572",
       "B1048570:B1048571 B1048573:B1048576"},
      {1048568U, "B1048569:B1048572", false, "A1048568:B1048571", "A1048568:B1048571",
       "B1048569:B1048570 B1048572:B1048573"},
      {1048570U, "B1048571:B1048574", true, "A1048570:B1048574", "A1048570:B1048574",
       "B1048571:B1048573 B1048575:B1048576"},
  };
  for (const Case& c : cases) {
    SCOPED_TRACE(std::string(c.range) + " / " + c.resized);
    Workbook wb = Workbook::create();
    AddTotalsTable(wb, c.header);
    if (c.validation) {
      AddDv(wb, c.range);
    } else {
      AddCf(wb, c.range);
    }
    const Expected<void, Error> resized = wb.resize_table(0, Rect(c.resized));
    ASSERT_TRUE(resized.has_value()) << resized.error().message();
    EXPECT_EQ(wb.tables()[0].ref, c.excel_ref);
    EXPECT_EQ(c.validation ? DvSqref(wb) : CfSqref(wb), c.excel);
  }
}

// A validation kept in the extension list takes the grid's last rows on a table shrink as a modelled one does.
TEST(WorkbookCfGridEnd, ARetainedValidationKeepsTheGridEndRows) {
  Workbook wb = Workbook::create();
  AddTotalsTable(wb, 1048570U);
  wb.sheet(0).set_ext_lst_xml(
      "<extLst><ext uri=\"{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}\" "
      "xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\" "
      "xmlns:xm=\"http://schemas.microsoft.com/office/excel/2006/main\">"
      "<x14:dataValidations count=\"1\"><x14:dataValidation type=\"list\" allowBlank=\"1\">"
      "<x14:formula1><xm:f>Sheet2!$A$1:$A$2</xm:f></x14:formula1>"
      "<xm:sqref>B1048571:B1048574</xm:sqref></x14:dataValidation></x14:dataValidations></ext></extLst>");
  const Expected<void, Error> resized = wb.resize_table(0, Rect("A1048570:B1048574"));
  ASSERT_TRUE(resized.has_value()) << resized.error().message();
  EXPECT_NE(wb.sheet(0).ext_lst_xml().find("<xm:sqref>B1048571:B1048573 B1048575:B1048576</xm:sqref>"),
            std::string::npos)
      << wb.sheet(0).ext_lst_xml();
}

}  // namespace
}  // namespace formulon
