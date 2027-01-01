// Unit tests for the totals-row move of `Workbook::resize_table`: references, conditional format and validation
// rules, and the engine state follow the rows that rotate inside the table's columns. Most cases use Table1 over
// A1:B6 (header h1/h2, data 1/10 .. 4/40, totals on row 6) shrunk to A1:B5, which sends row 6 to row 5 and row 5 to
// row 6.

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <limits>
#include <optional>
#include <set>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "cell.h"
#include "cf/cf_types.h"
#include "defined_name.h"
#include "eval/function_registry.h"
#include "eval/recalc_engine.h"
#include "gtest/gtest.h"
#include "io/cf_overlay.h"
#include "merge_range.h"
#include "parser/ast_shift.h"
#include "parser/ref_transforms.h"
#include "sheet.h"
#include "sheet_metadata.h"
#include "table.h"
#include "utils/a1_ref.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace {

using CellSet = std::set<std::string>;

CellAddress Addr(std::string_view a1) {
  CellAddress out{0U, 0U};
  EXPECT_TRUE(a1::parse_a1_ref(a1, &out.row, &out.col)) << a1;
  return out;
}

// "B3" or "B3:C4" as a rectangle.
MergeRange Rect(std::string_view a1) {
  const std::size_t colon = a1.find(':');
  const CellAddress first = Addr(a1.substr(0, colon));
  const CellAddress last = colon == std::string_view::npos ? first : Addr(a1.substr(colon + 1U));
  return MergeRange{first.row, first.col, last.row, last.col};
}

std::vector<MergeRange> Rects(const std::vector<std::string_view>& texts) {
  std::vector<MergeRange> out;
  for (const std::string_view text : texts) {
    out.push_back(Rect(text));
  }
  return out;
}

// Every cell of `ranges`, as A1 text.
CellSet Cells(const std::vector<MergeRange>& ranges) {
  CellSet out;
  for (const MergeRange& r : ranges) {
    for (std::uint32_t row = r.first_row; row <= r.last_row; ++row) {
      for (std::uint32_t col = r.first_col; col <= r.last_col; ++col) {
        out.insert(a1::encode_a1(row, col));
      }
    }
  }
  return out;
}

bool Covers(const std::vector<MergeRange>& ranges, CellAddress at) {
  return std::any_of(ranges.begin(), ranges.end(), [at](const MergeRange& r) {
    return r.first_row <= at.row && at.row <= r.last_row && r.first_col <= at.col && at.col <= r.last_col;
  });
}

std::size_t SheetIndex(Workbook& wb, std::string_view name) {
  for (std::size_t i = 0; i < wb.sheet_count(); ++i) {
    if (wb.sheet(i).name() == name) {
      return i;
    }
  }
  return wb.add_sheet(std::string(name));
}

void PutNumber(Workbook& wb, std::size_t sheet, std::string_view a1, double number) {
  const CellAddress at = Addr(a1);
  ASSERT_TRUE(wb.set_cell_value(sheet, at.row, at.col, Value::number(number)).has_value()) << a1;
}

void PutText(Workbook& wb, std::size_t sheet, std::string_view a1, std::string_view text) {
  const CellAddress at = Addr(a1);
  ASSERT_TRUE(wb.set_cell_text(sheet, at.row, at.col, text).has_value()) << a1;
}

void PutFormula(Workbook& wb, std::size_t sheet, std::string_view a1, const std::string& formula) {
  const CellAddress at = Addr(a1);
  ASSERT_TRUE(wb.set_cell_formula(sheet, at.row, at.col, formula).has_value()) << a1;
}

std::string FormulaAt(const Workbook& wb, std::size_t sheet, std::string_view a1) {
  const CellAddress at = Addr(a1);
  const Cell* cell = wb.sheet(sheet).cell_at(at.row, at.col);
  return cell == nullptr ? std::string() : cell->formula_text;
}

Value ValueAt(const Workbook& wb, std::size_t sheet, std::string_view a1) {
  const CellAddress at = Addr(a1);
  return wb.sheet(sheet).resolve_cell_value(at.row, at.col);
}

double NumberAt(const Workbook& wb, std::size_t sheet, std::string_view a1) {
  const Value v = ValueAt(wb, sheet, a1);
  EXPECT_TRUE(v.is_number()) << a1;
  return v.is_number() ? v.as_number() : -1.0;
}

void Recalc(Workbook& wb) {
  ASSERT_TRUE(wb.recalc(eval::default_registry()).has_value());
}

// Table1 on Sheet1 over columns A:B with its header on row `header` (1-based): h1/h2, then `rows` data rows holding
// i and 10 * i, then a totals row filled with the defaults.
void AddTotalsTable(Workbook& wb, std::uint32_t header, std::uint32_t rows) {
  const std::string top = std::to_string(header);
  PutText(wb, 0, "A" + top, "h1");
  PutText(wb, 0, "B" + top, "h2");
  for (std::uint32_t i = 1; i <= rows; ++i) {
    const std::string row = std::to_string(header + i);
    PutNumber(wb, 0, "A" + row, static_cast<double>(i));
    PutNumber(wb, 0, "B" + row, static_cast<double>(10U * i));
  }
  TableMetadata table;
  table.name = "Table1";
  table.display_name = "Table1";
  table.ref = "A" + top + ":B" + std::to_string(header + rows + 1U);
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

// Table1 over A1:B6, totals on row 6.
void AddRsTable(Workbook& wb) {
  AddTotalsTable(wb, 1U, 4U);
}

void Resize(Workbook& wb, std::string_view a1) {
  const Expected<void, Error> resized = wb.resize_table(0, Rect(a1));
  ASSERT_TRUE(resized.has_value()) << a1 << ": " << resized.error().message();
}

cf::CFRule ExpressionRule(std::string formula, std::uint32_t dxf, std::int32_t priority) {
  cf::CFRule rule;
  rule.type = cf::RuleType::Expression;
  rule.priority = priority;
  rule.dxf_id = dxf;
  rule.formula1 = std::move(formula);
  return rule;
}

void AddCf(Workbook& wb, std::size_t sheet, const std::vector<std::string_view>& ranges,
           std::vector<cf::CFRule> rules) {
  cf::ConditionalFormat format;
  format.sqref = cf::sqref_of(Rects(ranges));
  format.rules = std::move(rules);
  wb.sheet(sheet).mutable_conditional_formats().push_back(std::move(format));
}

void AddCustomDv(Workbook& wb, std::size_t sheet, const std::vector<std::string_view>& ranges, std::string formula1,
                 std::string formula2 = {}) {
  DataValidation dv;
  dv.type = 7;  // custom
  dv.ranges = Rects(ranges);
  dv.formula1 = std::move(formula1);
  dv.formula2 = std::move(formula2);
  wb.sheet(sheet).mutable_validations().push_back(std::move(dv));
}

// `formula`, written for the cell `anchor`, as it reads at `at`.
std::string Instance(const std::string& formula, CellAddress anchor, CellAddress at) {
  const parser::CopyTransform shift(static_cast<std::int32_t>(at.row) - static_cast<std::int32_t>(anchor.row),
                                    static_cast<std::int32_t>(at.col) - static_cast<std::int32_t>(anchor.col),
                                    parser::CopyTransform::GridEdge::kWrap);
  const parser::FormulaRewriteResult rewritten = parser::rewrite_formula(formula, shift);
  EXPECT_FALSE(rewritten.error) << formula;
  return rewritten.text;
}

// The formulas the conditional formats covering `a1` apply there, one entry per rule ("f1" or "f1,f2"), sorted;
// only rules with format `dxf` when one is given.
std::vector<std::string> CfAt(const Workbook& wb, std::size_t sheet, std::string_view a1,
                              std::optional<std::uint32_t> dxf = std::nullopt) {
  const CellAddress at = Addr(a1);
  std::vector<std::string> out;
  for (const cf::ConditionalFormat& format : wb.sheet(sheet).conditional_formats()) {
    if (!Covers(cf::merge_ranges_of(format.sqref), at)) {
      continue;
    }
    const CellAddress anchor = cf::sqref_anchor(format.sqref);
    for (const cf::CFRule& rule : format.rules) {
      if (dxf.has_value() && rule.dxf_id != dxf) {
        continue;
      }
      std::string text = Instance(rule.formula1.value_or(""), anchor, at);
      if (rule.formula2.has_value()) {
        text += "," + Instance(*rule.formula2, anchor, at);
      }
      out.push_back(std::move(text));
    }
  }
  std::sort(out.begin(), out.end());
  return out;
}

// The number of conditional-format elements covering `a1`.
std::size_t CfElementsAt(const Workbook& wb, std::size_t sheet, std::string_view a1) {
  const CellAddress at = Addr(a1);
  const std::vector<cf::ConditionalFormat>& formats = wb.sheet(sheet).conditional_formats();
  return static_cast<std::size_t>(std::count_if(formats.begin(), formats.end(), [at](const cf::ConditionalFormat& f) {
    return Covers(cf::merge_ranges_of(f.sqref), at);
  }));
}

// The cells of every conditional format on `sheet`.
CellSet CfCells(const Workbook& wb, std::size_t sheet) {
  CellSet out;
  for (const cf::ConditionalFormat& format : wb.sheet(sheet).conditional_formats()) {
    const CellSet cells = Cells(cf::merge_ranges_of(format.sqref));
    out.insert(cells.begin(), cells.end());
  }
  return out;
}

// The validation formulas covering `a1` as they read there ("f1" or "f1,f2"), sorted.
std::vector<std::string> DvAt(const Workbook& wb, std::size_t sheet, std::string_view a1) {
  const CellAddress at = Addr(a1);
  std::vector<std::string> out;
  for (const DataValidation& dv : wb.sheet(sheet).validations()) {
    if (!Covers(dv.ranges, at)) {
      continue;
    }
    const CellAddress anchor = cf::sqref_anchor(cf::sqref_of(dv.ranges));
    std::string text = Instance(dv.formula1, anchor, at);
    if (!dv.formula2.empty()) {
      text += "," + Instance(dv.formula2, anchor, at);
    }
    out.push_back(std::move(text));
  }
  std::sort(out.begin(), out.end());
  return out;
}

using Texts = std::vector<std::string>;

// --- References -----------------------------------------------------------------------------------------------------

TEST(WorkbookRowRotate, CellReferencesAndNamesFollowTheRotatedRows) {
  Workbook wb = Workbook::create();
  AddRsTable(wb);
  const std::size_t sheet2 = SheetIndex(wb, "Sheet2");
  PutFormula(wb, 0, "D1", "=SUM(B5:B20)");
  PutFormula(wb, 0, "D2", "=SUM(B4:B5)");
  PutFormula(wb, 0, "D3", "=SUM(B5:INDEX(B:B,9))");
  PutFormula(wb, 0, "D4", "=B7");
  PutFormula(wb, 0, "D5", "=SUM(B7:B9)");
  PutFormula(wb, sheet2, "A1", "=Sheet1!B5");
  ASSERT_TRUE(wb.set_defined_name("Moved", "=Sheet1!B5").has_value());
  const auto n1 = [&wb]() {
    for (const DefinedName& name : wb.defined_names()) {
      if (name.name == "Moved") {
        return name.formula;
      }
    }
    return std::string();
  };
  const std::string n1_before = n1();
  ASSERT_FALSE(n1_before.empty());

  Resize(wb, "A1:B5");

  EXPECT_EQ(FormulaAt(wb, 0, "D1"), "=SUM(B5:B20)");
  EXPECT_EQ(FormulaAt(wb, 0, "D2"), "=SUM(B4:B6)");
  EXPECT_EQ(FormulaAt(wb, 0, "D3"), "=SUM(B6:INDEX(B:B,9))");
  EXPECT_EQ(FormulaAt(wb, 0, "D4"), "=B7");
  EXPECT_EQ(FormulaAt(wb, 0, "D5"), "=SUM(B7:B9)");
  EXPECT_EQ(FormulaAt(wb, sheet2, "A1"), "=Sheet1!B6");
  EXPECT_EQ(n1(), n1_before);
}

TEST(WorkbookRowRotate, ATwoRowShrinkMovesCellsAndReferences) {
  Workbook wb = Workbook::create();
  AddRsTable(wb);
  ASSERT_TRUE(ValueAt(wb, 0, "A6").is_text());
  const std::string label(ValueAt(wb, 0, "A6").as_text());
  const std::string total = FormulaAt(wb, 0, "B6");
  ASSERT_FALSE(total.empty());
  PutNumber(wb, 0, "C6", 9.0);
  PutFormula(wb, 0, "D1", "=B6");
  PutFormula(wb, 0, "D2", "=B5");
  PutFormula(wb, 0, "D3", "=SUM(B2:B6)");
  PutFormula(wb, 0, "D4", "=SUM(B4:B6)");

  Resize(wb, "A1:B4");

  ASSERT_TRUE(ValueAt(wb, 0, "A4").is_text());
  EXPECT_EQ(ValueAt(wb, 0, "A4").as_text(), label);
  EXPECT_EQ(FormulaAt(wb, 0, "B4"), total);
  EXPECT_EQ(NumberAt(wb, 0, "A5"), 3.0);
  EXPECT_EQ(NumberAt(wb, 0, "B5"), 30.0);
  EXPECT_EQ(NumberAt(wb, 0, "A6"), 4.0);
  EXPECT_EQ(NumberAt(wb, 0, "B6"), 40.0);
  EXPECT_EQ(NumberAt(wb, 0, "C6"), 9.0);
  EXPECT_EQ(FormulaAt(wb, 0, "D1"), "=B4");
  EXPECT_EQ(FormulaAt(wb, 0, "D2"), "=B6");
  EXPECT_EQ(FormulaAt(wb, 0, "D3"), "=SUM(B2:B4)");
  EXPECT_EQ(FormulaAt(wb, 0, "D4"), "=SUM(B4:B4)");
}

TEST(WorkbookRowRotate, AGrowMovesTheTotalsRowDownAndKeepsDataRangesAndOtherSheetRules) {
  Workbook wb = Workbook::create();
  AddRsTable(wb);
  const std::string total = FormulaAt(wb, 0, "B6");
  ASSERT_FALSE(total.empty());
  PutNumber(wb, 0, "A7", 5.0);
  PutNumber(wb, 0, "B7", 50.0);
  PutNumber(wb, 0, "A8", 6.0);
  PutNumber(wb, 0, "B8", 60.0);
  PutFormula(wb, 0, "D1", "=SUM(B2:B5)");
  PutFormula(wb, 0, "D2", "=SUM(B2:B4)");
  PutFormula(wb, 0, "D3", "=SUM(B3:B5)");
  PutFormula(wb, 0, "D4", "=SUM(A2:B5)");
  PutFormula(wb, 0, "D5", "=ROWS(B2:B5)");
  PutFormula(wb, 0, "D6", "=SUM(B5:B7)");
  const std::size_t sheet2 = SheetIndex(wb, "Sheet2");
  AddCf(wb, sheet2, {"C2:C5"}, {ExpressionRule("Sheet1!B2>15", 0U, 1)});

  Resize(wb, "A1:B8");

  EXPECT_EQ(NumberAt(wb, 0, "A6"), 5.0);
  EXPECT_EQ(NumberAt(wb, 0, "B6"), 50.0);
  EXPECT_EQ(NumberAt(wb, 0, "A7"), 6.0);
  EXPECT_EQ(NumberAt(wb, 0, "B7"), 60.0);
  EXPECT_EQ(FormulaAt(wb, 0, "B8"), total);
  EXPECT_EQ(FormulaAt(wb, 0, "D1"), "=SUM(B2:B7)");
  EXPECT_EQ(FormulaAt(wb, 0, "D2"), "=SUM(B2:B4)");
  EXPECT_EQ(FormulaAt(wb, 0, "D3"), "=SUM(B3:B5)");
  EXPECT_EQ(FormulaAt(wb, 0, "D4"), "=SUM(A2:B7)");
  EXPECT_EQ(FormulaAt(wb, 0, "D5"), "=ROWS(B2:B7)");
  EXPECT_EQ(FormulaAt(wb, 0, "D6"), "=SUM(B5:B6)");
  const std::vector<cf::ConditionalFormat>& other = wb.sheet(sheet2).conditional_formats();
  ASSERT_EQ(other.size(), 1U);
  EXPECT_EQ(Cells(cf::merge_ranges_of(other[0].sqref)), Cells(Rects({"C2:C5"})));
  ASSERT_EQ(other[0].rules.size(), 1U);
  EXPECT_EQ(other[0].rules[0].formula1, std::optional<std::string>("Sheet1!B2>15"));
}

// --- Rule formulas, cell by cell ------------------------------------------------------------------------------------

// Table1 with `rows` data rows and the hyperlinks `links` on Sheet1, resized to `to`; the links' ranges after.
std::vector<std::string> LinksAfterResize(std::uint32_t rows, const std::vector<std::string_view>& links,
                                          std::string_view to) {
  Workbook wb = Workbook::create();
  AddTotalsTable(wb, 1U, rows);
  for (const std::string_view range : links) {
    const MergeRange r = Rect(range);
    Hyperlink link;
    link.row = r.first_row;
    link.col = r.first_col;
    link.last_row = r.last_row;
    link.last_col = r.last_col;
    link.target = "https://example.com/" + std::string(range);
    wb.sheet(0).mutable_hyperlinks().push_back(std::move(link));
  }
  Resize(wb, to);
  std::vector<std::string> out;
  for (const Hyperlink& link : wb.sheet(0).hyperlinks()) {
    std::string text = a1::encode_a1(link.row, link.col);
    if (link.last_row != link.row || link.last_col != link.col) {
      text += ":" + a1::encode_a1(link.last_row, link.last_col);
    }
    out.push_back(std::move(text));
  }
  return out;
}

TEST(WorkbookRowRotate, HyperlinksMapByTheRangeRule) {
  // A1:B6 shrinks to end on row 5: a link in the moved rows follows its cell; one across the band edge stays.
  EXPECT_EQ(LinksAfterResize(4U, {"A5", "B5:C5", "B4:C6", "C5"}, "A1:B5"),
            (std::vector<std::string>{"A6", "B5:C5", "B4:C6", "C5"}));
  // A1:B7 shrinks to end on row 5: a link from row 5 to the totals row would invert, and lands on the new totals row.
  EXPECT_EQ(LinksAfterResize(5U, {"A5:B7"}, "A1:B5"), (std::vector<std::string>{"A5:B5"}));
  // A1:B9 shrinks to end on row 5.
  EXPECT_EQ(LinksAfterResize(7U, {"B4:B5", "B6:B8", "B2:B3"}, "A1:B5"),
            (std::vector<std::string>{"B4:B6", "B7:B9", "B2:B3"}));
  // A1:B4 grows to end on row 6: row 4 goes to row 6 and rows 5..6 move up one.
  EXPECT_EQ(LinksAfterResize(2U, {"A4", "A5"}, "A1:B6"), (std::vector<std::string>{"A6", "A4"}));
}

TEST(WorkbookRowRotate, RuleRangesFollowTheirCells) {
  Workbook wb = Workbook::create();
  AddRsTable(wb);
  cf::CFRule positive;
  positive.type = cf::RuleType::CellIs;
  positive.op = cf::CellIsOperator::GreaterThan;
  positive.formula1 = "0";
  positive.dxf_id = 0U;
  AddCf(wb, 0, {"A2:Z5"}, {positive});
  DataValidation whole;
  whole.type = 1;
  whole.op = 4;
  whole.formula1 = "0";
  whole.ranges = Rects({"A2:Z5"});
  wb.sheet(0).mutable_validations().push_back(std::move(whole));

  Resize(wb, "A1:B5");

  ASSERT_EQ(wb.sheet(0).conditional_formats().size(), 1U);
  ASSERT_EQ(wb.sheet(0).validations().size(), 1U);
  const CellSet expected = Cells(Rects({"A2:Z4", "C5:Z5", "A6:B6"}));
  EXPECT_EQ(Cells(cf::merge_ranges_of(wb.sheet(0).conditional_formats()[0].sqref)), expected);
  EXPECT_EQ(Cells(wb.sheet(0).validations()[0].ranges), expected);
}

TEST(WorkbookRowRotate, RuleFormulasRegroupCellByCell) {
  {
    Workbook wb = Workbook::create();
    AddRsTable(wb);
    AddCf(wb, 0, {"B4:B6"}, {ExpressionRule("B4>0", 0U, 1)});
    Resize(wb, "A1:B5");
    EXPECT_EQ(CfCells(wb, 0), Cells(Rects({"B4:B6"})));
    for (const char* cell : {"B4", "B5", "B6"}) {
      EXPECT_EQ(CfAt(wb, 0, cell), Texts{std::string(cell) + ">0"}) << cell;
    }
  }
  {
    Workbook wb = Workbook::create();
    AddRsTable(wb);
    AddCf(wb, 0, {"B5:B6"}, {ExpressionRule("B5>3", 0U, 1)});
    Resize(wb, "A1:B5");
    EXPECT_EQ(CfCells(wb, 0), Cells(Rects({"B5:B6"})));
    EXPECT_EQ(CfAt(wb, 0, "B5"), Texts{"B5>3"});
    EXPECT_EQ(CfAt(wb, 0, "B6"), Texts{"B6>3"});
  }
  {
    Workbook wb = Workbook::create();
    AddRsTable(wb);
    AddCf(wb, 0, {"B2:B5"}, {ExpressionRule("B4>0", 0U, 1)});
    AddCustomDv(wb, 0, {"B2:B5"}, "B4>0");
    Resize(wb, "A1:B5");
    EXPECT_EQ(CfCells(wb, 0), Cells(Rects({"B2:B4", "B6"})));
    EXPECT_EQ(CfAt(wb, 0, "B2"), Texts{"B4>0"});
    EXPECT_EQ(CfAt(wb, 0, "B3"), Texts{"B6>0"});
    EXPECT_EQ(CfAt(wb, 0, "B4"), Texts{"B5>0"});
    EXPECT_EQ(CfAt(wb, 0, "B5"), Texts{});
    EXPECT_EQ(CfAt(wb, 0, "B6"), Texts{"B7>0"});
    EXPECT_EQ(DvAt(wb, 0, "B2"), Texts{"B4>0"});
    EXPECT_EQ(DvAt(wb, 0, "B3"), Texts{"B6>0"});
    EXPECT_EQ(DvAt(wb, 0, "B4"), Texts{"B5>0"});
    EXPECT_EQ(DvAt(wb, 0, "B5"), Texts{});
    EXPECT_EQ(DvAt(wb, 0, "B6"), Texts{"B7>0"});
  }
}

TEST(WorkbookRowRotate, RuleFormulasRegroupOnAGrow) {
  {
    Workbook wb = Workbook::create();
    AddTotalsTable(wb, 1U, 2U);
    PutNumber(wb, 0, "B5", 99.0);
    PutNumber(wb, 0, "B6", 98.0);
    PutNumber(wb, 0, "B7", 97.0);
    AddCf(wb, 0, {"B2:B4"}, {ExpressionRule("B3>5", 0U, 1)});
    Resize(wb, "A1:B6");
    EXPECT_EQ(CfCells(wb, 0), Cells(Rects({"B2:B3", "B6"})));
    EXPECT_EQ(CfAt(wb, 0, "B2"), Texts{"B3>5"});
    EXPECT_EQ(CfAt(wb, 0, "B3"), Texts{"B6>5"});
    EXPECT_EQ(CfAt(wb, 0, "B6"), Texts{"B4>5"});
  }
  {
    Workbook wb = Workbook::create();
    AddTotalsTable(wb, 1U, 3U);
    PutNumber(wb, 0, "B6", 99.0);
    AddCf(wb, 0, {"B2:B3"}, {ExpressionRule("B2>0", 0U, 1)});
    Resize(wb, "A1:B6");
    EXPECT_EQ(CfAt(wb, 0, "B2"), Texts{"B2>0"});
    EXPECT_EQ(CfAt(wb, 0, "B3"), Texts{"B3>0"});
    for (const char* cell : {"B4", "B5", "B6", "B7"}) {
      EXPECT_EQ(CfAt(wb, 0, cell), Texts{}) << cell;
    }
  }
  {
    Workbook wb = Workbook::create();
    AddTotalsTable(wb, 1U, 2U);
    PutNumber(wb, 0, "B5", 99.0);
    AddCf(wb, 0, {"B2:B3"}, {ExpressionRule("B4>0", 0U, 1)});
    Resize(wb, "A1:B5");
    EXPECT_EQ(CfAt(wb, 0, "B2"), Texts{"B5>0"});
    EXPECT_EQ(CfAt(wb, 0, "B3"), Texts{"B4>0"});
    for (const char* cell : {"B4", "B5", "B6"}) {
      EXPECT_EQ(CfAt(wb, 0, cell), Texts{}) << cell;
    }
  }
}

TEST(WorkbookRowRotate, AbsoluteAndRowAbsoluteRuleReferencesMapOnce) {
  Workbook wb = Workbook::create();
  AddRsTable(wb);
  AddCf(wb, 0, {"B2:B5"}, {ExpressionRule("$B$5>0", 0U, 1)});
  AddCf(wb, 0, {"B2:B5"}, {ExpressionRule("B$5>0", 1U, 2)});

  Resize(wb, "A1:B5");

  const std::vector<cf::ConditionalFormat>& formats = wb.sheet(0).conditional_formats();
  ASSERT_EQ(formats.size(), 2U);
  for (const cf::ConditionalFormat& format : formats) {
    EXPECT_EQ(Cells(cf::merge_ranges_of(format.sqref)), Cells(Rects({"B2:B4", "B6"})));
  }
  for (const char* cell : {"B2", "B3", "B4", "B6"}) {
    EXPECT_EQ(CfAt(wb, 0, cell, 0U), Texts{"$B$6>0"}) << cell;
    EXPECT_EQ(CfAt(wb, 0, cell, 1U), Texts{"B$6>0"}) << cell;
  }
}

TEST(WorkbookRowRotate, RulesOfOneElementSplitTogether) {
  Workbook wb = Workbook::create();
  AddRsTable(wb);
  AddCf(wb, 0, {"B2:B5"}, {ExpressionRule("B4>0", 0U, 1), ExpressionRule("B5>0", 1U, 2)});

  Resize(wb, "A1:B5");

  EXPECT_EQ(CfAt(wb, 0, "B2", 0U), Texts{"B4>0"});
  EXPECT_EQ(CfAt(wb, 0, "B3", 0U), Texts{"B6>0"});
  EXPECT_EQ(CfAt(wb, 0, "B4", 0U), Texts{"B5>0"});
  EXPECT_EQ(CfAt(wb, 0, "B6", 0U), Texts{"B7>0"});
  EXPECT_EQ(CfAt(wb, 0, "B2", 1U), Texts{"B6>0"});
  EXPECT_EQ(CfAt(wb, 0, "B3", 1U), Texts{"B5>0"});
  EXPECT_EQ(CfAt(wb, 0, "B4", 1U), Texts{"B7>0"});
  EXPECT_EQ(CfAt(wb, 0, "B6", 1U), Texts{"B8>0"});
  for (const char* cell : {"B2", "B3", "B4", "B6"}) {
    EXPECT_EQ(CfElementsAt(wb, 0, cell), 1U) << cell;
  }
  for (const cf::ConditionalFormat& format : wb.sheet(0).conditional_formats()) {
    EXPECT_EQ(format.rules.size(), 2U);
  }
}

TEST(WorkbookRowRotate, ElementsOfDifferentRulesStayApart) {
  Workbook wb = Workbook::create();
  AddRsTable(wb);
  AddCf(wb, 0, {"B2:B5"}, {ExpressionRule("B4>0", 0U, 1)});
  AddCf(wb, 0, {"B3:B5"}, {ExpressionRule("B5>0", 1U, 2)});

  Resize(wb, "A1:B5");

  EXPECT_EQ(CfAt(wb, 0, "B2", 0U), Texts{"B4>0"});
  EXPECT_EQ(CfAt(wb, 0, "B3", 0U), Texts{"B6>0"});
  EXPECT_EQ(CfAt(wb, 0, "B4", 0U), Texts{"B5>0"});
  EXPECT_EQ(CfAt(wb, 0, "B6", 0U), Texts{"B7>0"});
  EXPECT_EQ(CfAt(wb, 0, "B3", 1U), Texts{"B6>0"});
  EXPECT_EQ(CfAt(wb, 0, "B4", 1U), Texts{"B5>0"});
  EXPECT_EQ(CfAt(wb, 0, "B6", 1U), Texts{"B7>0"});
  EXPECT_EQ(CfAt(wb, 0, "B2", 1U), Texts{});
  EXPECT_EQ(CfElementsAt(wb, 0, "B3"), 2U);
  std::set<std::int32_t> priorities;
  std::size_t rules = 0U;
  for (const cf::ConditionalFormat& format : wb.sheet(0).conditional_formats()) {
    for (const cf::CFRule& rule : format.rules) {
      priorities.insert(rule.priority);
      ++rules;
    }
  }
  EXPECT_EQ(priorities.size(), rules);
}

// The sheet's rules in evaluation order: each rule's format and cells, by priority.
std::vector<std::pair<std::uint32_t, CellSet>> RulesByPriority(const Workbook& wb,
                                                               std::vector<std::int32_t>* priorities) {
  std::vector<std::pair<std::int32_t, std::pair<std::uint32_t, CellSet>>> rules;
  for (const cf::ConditionalFormat& format : wb.sheet(0).conditional_formats()) {
    for (const cf::CFRule& rule : format.rules) {
      rules.push_back({rule.priority, {rule.dxf_id.value_or(0U), Cells(cf::merge_ranges_of(format.sqref))}});
    }
  }
  std::sort(rules.begin(), rules.end());
  std::vector<std::pair<std::uint32_t, CellSet>> out;
  for (auto& [priority, rule] : rules) {
    priorities->push_back(priority);
    out.push_back(std::move(rule));
  }
  return out;
}

// Split copies that would number past the int32 maximum renumber the sheet densely in the same order instead.
TEST(WorkbookRowRotate, SplitPrioritiesPastTheMaximumRenumberDenselyInTheSameOrder) {
  const auto resized = [](std::int32_t first, std::int32_t step, std::vector<std::int32_t>* priorities) {
    Workbook wb = Workbook::create();
    AddRsTable(wb);
    AddCf(wb, 0, {"B2:B5"}, {ExpressionRule("B4>0", 0U, first)});
    AddCf(wb, 0, {"B3:B5"}, {ExpressionRule("B5>0", 1U, first + step)});
    AddCf(wb, 0, {"D1"}, {ExpressionRule("1=1", 2U, first + 2 * step)});
    Resize(wb, "A1:B5");
    return RulesByPriority(wb, priorities);
  };
  std::vector<std::int32_t> far;
  const auto far_order = resized(10, 10, &far);
  std::vector<std::int32_t> near;
  const auto near_order = resized(std::numeric_limits<std::int32_t>::max() - 20, 10, &near);

  ASSERT_GT(far.size(), 3U);
  EXPECT_EQ(near_order, far_order);
  // Away from the limit a rule keeps its number, moved down by the copies added before it.
  EXPECT_EQ(far.back(), 30 + static_cast<std::int32_t>(far.size()) - 3);
  std::vector<std::int32_t> dense(near.size());
  for (std::size_t i = 0; i < dense.size(); ++i) {
    dense[i] = static_cast<std::int32_t>(i) + 1;
  }
  EXPECT_EQ(near, dense);
}

// An extension list holding two rules the model does not hold, on D1 at priority `first` and on D2 at `second`.
std::string RetainedIconSets(std::int32_t first, std::int32_t second) {
  std::string xml =
      "<extLst><ext uri=\"{78C0D931-6437-407d-A8EE-F0AAD7539E65}\" "
      "xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\" "
      "xmlns:xm=\"http://schemas.microsoft.com/office/excel/2006/main\"><x14:conditionalFormattings>";
  const std::pair<std::int32_t, std::string_view> rules[] = {{first, "D1"}, {second, "D2"}};
  for (const auto& [priority, sqref] : rules) {
    xml += "<x14:conditionalFormatting><x14:cfRule type=\"iconSet\" priority=\"" + std::to_string(priority) +
           "\" id=\"{00000000-0000-0000-0000-00000000000" + std::string(sqref.substr(1)) +
           "}\"><x14:iconSet iconSet=\"3Arrows\"><x14:cfvo type=\"percent\"><xm:f>0</xm:f></x14:cfvo>"
           "<x14:cfvo type=\"percent\"><xm:f>33</xm:f></x14:cfvo><x14:cfvo type=\"percent\"><xm:f>67</xm:f>"
           "</x14:cfvo></x14:iconSet></x14:cfRule><xm:sqref>" +
           std::string(sqref) + "</xm:sqref></x14:conditionalFormatting>";
  }
  return xml + "</x14:conditionalFormattings></ext></extLst>";
}

// A rule split between two rules the model does not hold keeps its place between them, near the maximum and below 1.
TEST(WorkbookRowRotate, ASplitRuleKeepsItsPlaceBetweenRetainedRules) {
  for (const std::int32_t first : {1, std::numeric_limits<std::int32_t>::max() - 2, -5}) {
    Workbook wb = Workbook::create();
    AddRsTable(wb);
    AddCf(wb, 0, {"B2:B5"}, {ExpressionRule("B4>0", 0U, first + 1)});
    wb.sheet(0).set_ext_lst_xml(RetainedIconSets(first, first + 2));

    Resize(wb, "A1:B5");

    std::vector<std::int32_t> modelled;
    RulesByPriority(wb, &modelled);
    ASSERT_GT(modelled.size(), 1U) << first;
    const std::optional<std::vector<std::int64_t>> retained = io::x14_cf_priorities(wb.sheet(0).ext_lst_xml());
    ASSERT_TRUE(retained.has_value()) << first;
    ASSERT_EQ(retained->size(), 2U) << first;
    EXPECT_LT((*retained)[0], modelled.front()) << first;
    EXPECT_GT((*retained)[1], modelled.back()) << first;
  }
}

TEST(WorkbookRowRotate, PrioritiesOnOtherSheetsStay) {
  Workbook wb = Workbook::create();
  AddRsTable(wb);
  AddCf(wb, 0, {"B2:B5"}, {ExpressionRule("B4>0", 0U, 1)});
  AddCf(wb, 0, {"B3:B5"}, {ExpressionRule("B5>0", 1U, 2)});
  const std::size_t sheet2 = SheetIndex(wb, "Sheet2");
  AddCf(wb, sheet2, {"A1:A3"}, {ExpressionRule("A1>0", 0U, 1)});

  Resize(wb, "A1:B5");

  const std::vector<cf::ConditionalFormat>& other = wb.sheet(sheet2).conditional_formats();
  ASSERT_EQ(other.size(), 1U);
  ASSERT_EQ(other[0].rules.size(), 1U);
  EXPECT_EQ(other[0].rules[0].priority, 1);
  EXPECT_EQ(Cells(cf::merge_ranges_of(other[0].sqref)), Cells(Rects({"A1:A3"})));
}

TEST(WorkbookRowRotate, AnExtensionOnlyRuleWithEqualInstancesStaysOneElement) {
  Workbook wb = Workbook::create();
  AddRsTable(wb);
  const std::size_t sheet2 = SheetIndex(wb, "Sheet2");
  PutNumber(wb, sheet2, "A1", 1.0);
  cf::CFRule rule = ExpressionRule("Sheet2!$A$1>0", 0U, 1);
  rule.id = "{00000000-0000-0000-0000-000000000001}";
  AddCf(wb, 0, {"B2:B5"}, {rule});

  Resize(wb, "A1:B5");

  const std::vector<cf::ConditionalFormat>& formats = wb.sheet(0).conditional_formats();
  ASSERT_EQ(formats.size(), 1U);
  EXPECT_EQ(Cells(cf::merge_ranges_of(formats[0].sqref)), Cells(Rects({"B2:B4", "B6"})));
  ASSERT_EQ(formats[0].rules.size(), 1U);
  EXPECT_EQ(formats[0].rules[0].formula1, std::optional<std::string>("Sheet2!$A$1>0"));
}

TEST(WorkbookRowRotate, AnExtensionOnlyRuleSplitsCellByCellAndKeepsItsId) {
  Workbook wb = Workbook::create();
  AddRsTable(wb);
  SheetIndex(wb, "Sheet2");
  const std::string id = "{00000000-0000-0000-0000-000000000002}";
  cf::CFRule rule = ExpressionRule("Sheet2!$A2>0", 0U, 1);
  rule.id = id;
  AddCf(wb, 0, {"B2:B6"}, {rule});

  Resize(wb, "A1:B5");

  const std::vector<cf::ConditionalFormat>& formats = wb.sheet(0).conditional_formats();
  ASSERT_EQ(formats.size(), 3U);
  std::vector<std::pair<CellSet, std::string>> elements;
  for (const cf::ConditionalFormat& format : formats) {
    ASSERT_EQ(format.rules.size(), 1U);
    EXPECT_EQ(format.rules[0].id, id);
    elements.emplace_back(Cells(cf::merge_ranges_of(format.sqref)), format.rules[0].formula1.value_or(""));
  }
  std::sort(elements.begin(), elements.end());
  std::vector<std::pair<CellSet, std::string>> expected = {{Cells(Rects({"B5"})), "Sheet2!$A6>0"},
                                                           {Cells(Rects({"B6"})), "Sheet2!$A5>0"},
                                                           {Cells(Rects({"B2:B4"})), "Sheet2!$A2>0"}};
  std::sort(expected.begin(), expected.end());
  EXPECT_EQ(elements, expected);
}

TEST(WorkbookRowRotate, OtherSheetRulesOverTheTableStay) {
  Workbook wb = Workbook::create();
  AddRsTable(wb);
  const std::size_t sheet2 = SheetIndex(wb, "Sheet2");
  AddCf(wb, sheet2, {"C2:C5"}, {ExpressionRule("Sheet1!B2>15", 0U, 1)});
  DataValidation between;
  between.type = 1;
  between.op = 0;
  between.ranges = Rects({"C2:C5"});
  between.formula1 = "Sheet1!B2";
  between.formula2 = "Sheet1!B2+5";
  wb.sheet(sheet2).mutable_validations().push_back(std::move(between));

  Resize(wb, "A1:B5");

  const std::vector<cf::ConditionalFormat>& formats = wb.sheet(sheet2).conditional_formats();
  ASSERT_EQ(formats.size(), 1U);
  EXPECT_EQ(Cells(cf::merge_ranges_of(formats[0].sqref)), Cells(Rects({"C2:C5"})));
  ASSERT_EQ(formats[0].rules.size(), 1U);
  EXPECT_EQ(formats[0].rules[0].formula1, std::optional<std::string>("Sheet1!B2>15"));
  const std::vector<DataValidation>& validations = wb.sheet(sheet2).validations();
  ASSERT_EQ(validations.size(), 1U);
  EXPECT_EQ(Cells(validations[0].ranges), Cells(Rects({"C2:C5"})));
  EXPECT_EQ(validations[0].formula1, "Sheet1!B2");
  EXPECT_EQ(validations[0].formula2, "Sheet1!B2+5");
}

TEST(WorkbookRowRotate, RuleInstancesAtTheGridEndWrapOrBecomeRefErrors) {
  Workbook wb = Workbook::create();
  AddTotalsTable(wb, 1048570U, 4U);
  AddCf(wb, 0, {"B1048571:B1048574"}, {ExpressionRule("B1048574>0", 0U, 1)});

  Resize(wb, "A1048570:B1048574");

  EXPECT_EQ(CfAt(wb, 0, "B1048571"), Texts{"B1048575>0"});
  EXPECT_EQ(CfAt(wb, 0, "B1048572"), Texts{"B1048574>0"});
  EXPECT_EQ(CfAt(wb, 0, "B1048573"), Texts{"#REF!>0"});
  EXPECT_EQ(CfAt(wb, 0, "B1048575"), Texts{"B1>0"});
  EXPECT_EQ(CfAt(wb, 0, "B1048576"), Texts{"B2>0"});
}

struct GridEndCase {
  std::vector<std::string_view> sqref;
  std::vector<std::string_view> excel;
};

// The last dropped row is cut into the grid's last row before the rows close up, so its rule keeps that row too.
TEST(WorkbookRowRotate, ARuleOnTheLastDroppedRowKeepsTheGridEndRows) {
  const GridEndCase cases[] = {
      {{"B1048571:B1048574"}, {"B1048571:B1048573", "B1048575:B1048576"}},
      {{"B1048574"}, {"B1048575:B1048576"}},
  };
  for (const GridEndCase& c : cases) {
    SCOPED_TRACE(std::string(c.sqref.front()));
    Workbook wb = Workbook::create();
    AddTotalsTable(wb, 1048570U, 4U);
    AddCf(wb, 0, c.sqref, {ExpressionRule("1=1", 0U, 1)});

    Resize(wb, "A1048570:B1048574");

    const std::vector<cf::ConditionalFormat>& formats = wb.sheet(0).conditional_formats();
    ASSERT_EQ(formats.size(), 1U);
    EXPECT_EQ(Cells(cf::merge_ranges_of(formats[0].sqref)), Cells(Rects(c.excel)));
  }
}

TEST(WorkbookRowRotate, AShrinkWhoseDroppedRowsPassTheGridEndIsRefused) {
  Workbook wb = Workbook::create();
  AddTotalsTable(wb, 1048570U, 4U);
  AddCf(wb, 0, {"B1048571:B1048574"}, {ExpressionRule("1=1", 0U, 1)});

  const Expected<void, Error> resized = wb.resize_table(0, Rect("A1048570:B1048573"));

  ASSERT_FALSE(resized.has_value());
  EXPECT_EQ(resized.error().code, FormulonErrorCode::kPreconditionFailed);
  EXPECT_EQ(resized.error().message(), "table range cannot drop more rows than fit below its totals row");
  EXPECT_EQ(wb.tables()[0].ref, "A1048570:B1048575");
  EXPECT_EQ(Cells(cf::merge_ranges_of(wb.sheet(0).conditional_formats()[0].sqref)),
            Cells(Rects({"B1048571:B1048574"})));
}

// --- Engine state ---------------------------------------------------------------------------------------------------

TEST(WorkbookRowRotate, AnUnparsableRuleKeepsItsElementWhole) {
  Workbook wb = Workbook::create();
  AddRsTable(wb);
  AddCf(wb, 0, {"B2:B5"}, {ExpressionRule("B4>", 0U, 1)});

  Resize(wb, "A1:B5");

  const std::vector<cf::ConditionalFormat>& formats = wb.sheet(0).conditional_formats();
  ASSERT_EQ(formats.size(), 1U);
  EXPECT_EQ(Cells(cf::merge_ranges_of(formats[0].sqref)), Cells(Rects({"B2:B4", "B6"})));
  EXPECT_EQ(formats[0].rules[0].formula1, std::optional<std::string>("B4>"));
}

TEST(WorkbookRowRotate, ASplitElementKeepsItsSessionIdOnTheGroupHoldingItsFirstCell) {
  Workbook wb = Workbook::create();
  AddRsTable(wb);
  AddCf(wb, 0, {"B2:B5"}, {ExpressionRule("B4>0", 0U, 1)});
  const std::uint32_t before = wb.cf_rule_runtime_id(0, 0, 0);

  Resize(wb, "A1:B5");

  const std::vector<cf::ConditionalFormat>& formats = wb.sheet(0).conditional_formats();
  ASSERT_GT(formats.size(), 1U);
  for (std::size_t block = 0; block < formats.size(); ++block) {
    const bool first = Covers(cf::merge_ranges_of(formats[block].sqref), Addr("B2"));
    EXPECT_EQ(wb.cf_rule_runtime_id(0, block, 0) == before, first) << block;
  }
}

TEST(WorkbookRowRotate, ASplitValidationKeepsItsSavedIdOnTheGroupHoldingItsFirstCell) {
  Workbook wb = Workbook::create();
  AddRsTable(wb);
  AddCustomDv(wb, 0, {"B2:B5"}, "B4>0");
  wb.sheet(0).mutable_validations()[0].extra_attrs = " xr:uid=\"{6B4D1F2A-0C3E-4A5B-9D8E-7F6A5B4C3D2E}\"";

  Resize(wb, "A1:B5");

  const std::vector<DataValidation>& validations = wb.sheet(0).validations();
  ASSERT_GT(validations.size(), 1U);
  for (const DataValidation& dv : validations) {
    EXPECT_EQ(dv.extra_attrs.empty(), !Covers(dv.ranges, Addr("B2")));
  }
}

TEST(WorkbookRowRotate, MovedPrecedentsRecalculateTheirReaders) {
  Workbook wb = Workbook::create();
  AddRsTable(wb);
  PutFormula(wb, 0, "D1", "=B5*2");
  PutFormula(wb, 0, "D2", "=B6");
  Recalc(wb);
  ASSERT_EQ(NumberAt(wb, 0, "D1"), 80.0);

  Resize(wb, "A1:B5");
  Recalc(wb);

  EXPECT_EQ(FormulaAt(wb, 0, "D1"), "=B6*2");
  EXPECT_EQ(FormulaAt(wb, 0, "D2"), "=B5");
  EXPECT_EQ(NumberAt(wb, 0, "D1"), 80.0);
  EXPECT_EQ(NumberAt(wb, 0, "D2"), 60.0);
  PutNumber(wb, 0, "B6", 100.0);
  Recalc(wb);
  EXPECT_EQ(NumberAt(wb, 0, "D1"), 200.0);
}

TEST(WorkbookRowRotate, SharedFormulaGroupsAreCutAboveTheWindow) {
  Workbook wb = Workbook::create();
  AddRsTable(wb);
  for (std::uint32_t row = 2; row <= 6U; ++row) {
    PutFormula(wb, 0, "C" + std::to_string(row), "=A" + std::to_string(row) + "*2");
  }
  for (std::uint32_t row = 5; row <= 6U; ++row) {
    PutFormula(wb, 0, "D" + std::to_string(row), "=A" + std::to_string(row) + "*3");
  }
  std::vector<SharedFormulaGroup>& groups = wb.sheet(0).mutable_shared_formula_groups();
  groups.push_back(SharedFormulaGroup{Rect("C2:C6")});
  groups.push_back(SharedFormulaGroup{Rect("D5:D6")});

  Resize(wb, "A1:B5");

  const std::vector<SharedFormulaGroup>& kept = wb.sheet(0).shared_formula_groups();
  ASSERT_EQ(kept.size(), 1U);
  EXPECT_EQ(kept[0].ref, Rect("C2:C4"));
}

}  // namespace
}  // namespace formulon
