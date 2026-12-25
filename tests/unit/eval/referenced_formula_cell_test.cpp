// A formula cell read by another formula evaluates its own formula on its own sheet, in its own scope: the
// reading formula's sheet, LET names, name expansions, name scope and legacy mark do not reach it. Each case checks a
// recalculated reading cell first, then ad-hoc evaluation, which evaluates the read cell's formula on the spot.

#include <cstdint>

#include "cell.h"
#include "eval/adhoc_eval.h"
#include "eval/function_registry.h"
#include "eval/recalc_engine.h"
#include "gtest/gtest.h"
#include "sheet.h"
#include "utils/arena.h"
#include "utils/error.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace eval {
namespace {

Value Evaluate(const Workbook& wb, std::uint32_t sheet, const char* formula, Arena& arena) {
  return evaluate_formula_text(wb, wb.sheet(sheet), 0, 5, formula, arena, default_registry());
}

// Enters `formula` at F1 of `sheet`, recalculates the whole workbook and returns the cached value.
Value Recalculated(Workbook& wb, std::uint32_t sheet, const char* formula) {
  EXPECT_TRUE(static_cast<bool>(wb.set_cell_formula(sheet, 0, 5, formula)));
  EXPECT_TRUE(static_cast<bool>(wb.recalc_full(default_registry())));
  const Cell* cell = wb.sheet(sheet).cell_at(0, 5);
  return cell == nullptr ? Value::blank() : cell->cached_value;
}

TEST(ReferencedFormulaCell, UnqualifiedReferenceReadsTheFormulasOwnSheet) {
  Workbook wb = Workbook::create();
  wb.add_sheet("Sheet2");
  wb.sheet(0).set_cell_value(0, 1, Value::number(9.0));
  wb.sheet(1).set_cell_formula(0, 0, "=B1");
  wb.sheet(1).set_cell_value(0, 1, Value::number(5.0));
  Arena arena;
  const Value recalculated = Recalculated(wb, 0, "=SUM(Sheet2!A1:A1)+Sheet2!A1");
  ASSERT_TRUE(recalculated.is_number()) << recalculated.debug_to_string();
  EXPECT_EQ(recalculated.as_number(), 10.0);
  const Value direct = Evaluate(wb, 0, "=Sheet2!A1", arena);
  ASSERT_TRUE(direct.is_number()) << direct.debug_to_string();
  EXPECT_EQ(direct.as_number(), 5.0);
  const Value summed = Evaluate(wb, 0, "=SUM(Sheet2!A1:A1)+Sheet2!A1", arena);
  ASSERT_TRUE(summed.is_number()) << summed.debug_to_string();
  EXPECT_EQ(summed.as_number(), 10.0);
}

TEST(ReferencedFormulaCell, RowOfTheFormulaOnAnotherSheetIsItsOwn) {
  Workbook wb = Workbook::create();
  wb.add_sheet("Sheet2");
  wb.sheet(1).set_cell_formula(3, 0, "=ROW()&\"/\"&SHEET()");
  Arena arena;
  const Value recalculated = Recalculated(wb, 0, "=Sheet2!A4");
  ASSERT_TRUE(recalculated.is_text()) << recalculated.debug_to_string();
  EXPECT_EQ(recalculated.as_text(), "4/2");
  const Value v = Evaluate(wb, 0, "=Sheet2!A4", arena);
  ASSERT_TRUE(v.is_text()) << v.debug_to_string();
  EXPECT_EQ(v.as_text(), "4/2");
}

TEST(ReferencedFormulaCell, LetNamesOfTheReadingFormulaDoNotReachIt) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_formula(1, 0, "=x");
  Arena arena;
  const Value recalculated = Recalculated(wb, 0, "=LET(x,1,A2)");
  ASSERT_TRUE(recalculated.is_error()) << recalculated.debug_to_string();
  EXPECT_EQ(recalculated.as_error(), ErrorCode::Name);
  const Value v = Evaluate(wb, 0, "=LET(x,1,A2)", arena);
  ASSERT_TRUE(v.is_error()) << v.debug_to_string();
  EXPECT_EQ(v.as_error(), ErrorCode::Name);
}

// A reference passed in through a LET name or a lambda parameter is resolved to its cell before the read; the name
// it was bound to is not in scope inside the read cell's formula.
TEST(ReferencedFormulaCell, ReferenceBoundToANameDoesNotBringTheName) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_formula(1, 0, "=x");
  for (const char* formula : {"=LET(x,A2,x)", "=LAMBDA(x,x)(A2)", "=LET(x,A2,y,1,x+y)"}) {
    const Value recalculated = Recalculated(wb, 0, formula);
    ASSERT_TRUE(recalculated.is_error()) << formula << " -> " << recalculated.debug_to_string();
    EXPECT_EQ(recalculated.as_error(), ErrorCode::Name) << formula;
    Arena arena;
    const Value v = Evaluate(wb, 0, formula, arena);
    ASSERT_TRUE(v.is_error()) << formula << " -> " << v.debug_to_string();
    EXPECT_EQ(v.as_error(), ErrorCode::Name) << formula;
  }
}

TEST(ReferencedFormulaCell, SheetLocalNameResolvesInTheFormulasOwnSheet) {
  Workbook wb = Workbook::create();
  wb.add_sheet("Sheet2");
  ASSERT_TRUE(wb.set_defined_name_scoped("Loc", "=7", 0).has_value());
  ASSERT_TRUE(wb.set_defined_name_scoped("Loc", "=3", 1).has_value());
  ASSERT_TRUE(wb.set_defined_name_scoped("Via", "=Sheet1!$A$1", 1).has_value());
  wb.sheet(0).set_cell_formula(0, 0, "=Loc");
  Arena arena;
  const Value recalculated = Recalculated(wb, 1, "=Via");
  ASSERT_TRUE(recalculated.is_number()) << recalculated.debug_to_string();
  EXPECT_EQ(recalculated.as_number(), 7.0);
  const Value v = Evaluate(wb, 1, "=Via", arena);
  ASSERT_TRUE(v.is_number()) << v.debug_to_string();
  EXPECT_EQ(v.as_number(), 7.0);
}

// A sheet-local name in the read cell's formula resolves in that cell's sheet even after the reading formula has
// resolved the same name in its own sheet.
TEST(ReferencedFormulaCell, SheetLocalNameResolvedByTheReaderIsResolvedAgainInTheCellsSheet) {
  Workbook wb = Workbook::create();
  wb.add_sheet("Sheet2");
  ASSERT_TRUE(wb.set_defined_name_scoped("K", "=1", 0).has_value());
  ASSERT_TRUE(wb.set_defined_name_scoped("K", "=2", 1).has_value());
  wb.sheet(1).set_cell_formula(0, 1, "=K");
  Arena arena;
  const Value recalculated = Recalculated(wb, 0, "=K+Sheet2!B1");
  ASSERT_TRUE(recalculated.is_number()) << recalculated.debug_to_string();
  EXPECT_EQ(recalculated.as_number(), 3.0);
  const Value v = Evaluate(wb, 0, "=K+Sheet2!B1", arena);
  ASSERT_TRUE(v.is_number()) << v.debug_to_string();
  EXPECT_EQ(v.as_number(), 3.0);
}

// A name the reading formula is expanding may be expanded again inside the read cell's formula: that is no cycle.
TEST(ReferencedFormulaCell, NameExpandedByTheReaderExpandsAgainInTheCell) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(wb.set_defined_name("N", "=INDEX(Sheet1!$A:$A,ROW()-1)").has_value());
  wb.sheet(0).set_cell_value(0, 0, Value::number(5.0));
  wb.sheet(0).set_cell_formula(1, 0, "=N+1");
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 2, 2, "=N")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc_full(default_registry())));
  const Cell* cell = wb.sheet(0).cell_at(2, 2);
  ASSERT_NE(cell, nullptr);
  ASSERT_TRUE(cell->cached_value.is_number()) << cell->cached_value.debug_to_string();
  EXPECT_EQ(cell->cached_value.as_number(), 6.0);
  Arena arena;
  const Value v = evaluate_formula_text(wb, wb.sheet(0), 2, 2, "=N", arena, default_registry());
  ASSERT_TRUE(v.is_number()) << v.debug_to_string();
  EXPECT_EQ(v.as_number(), 6.0);
}

// A cycle that runs from the read cell through another cell and a name back into it is still a cycle.
TEST(ReferencedFormulaCell, CycleThroughANameIntoTheCellIsACycle) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(wb.set_defined_name("M", "=Sheet1!$B$1").has_value());
  wb.sheet(0).set_cell_formula(0, 1, "=C1");
  wb.sheet(0).set_cell_formula(0, 2, "=M");
  Arena arena;
  const Value v = Evaluate(wb, 0, "=M", arena);
  ASSERT_TRUE(v.is_error()) << v.debug_to_string();
  EXPECT_EQ(v.as_error(), ErrorCode::Ref);
}

// The read cell's legacy mark is its own: a legacy cell intersects a kept grid's first area with its own row.
TEST(ReferencedFormulaCell, LegacyMarkIsTheCellsOwn) {
  Workbook wb = Workbook::create();
  for (std::uint32_t row = 0; row < 3U; ++row) {
    wb.sheet(0).set_cell_value(row, 0, Value::number(static_cast<double>(row + 1U)));
  }
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 1, 1, "=@OFFSET(A1:A3,{0;1;2},0)")));
  wb.sheet(0).set_cell_dynamic_array(1, 1, false);
  Arena arena;
  const Value recalculated = Recalculated(wb, 0, "=B2");
  ASSERT_TRUE(recalculated.is_number()) << recalculated.debug_to_string();
  EXPECT_EQ(recalculated.as_number(), 2.0);
  const Value v = Evaluate(wb, 0, "=B2", arena);
  ASSERT_TRUE(v.is_number()) << v.debug_to_string();
  EXPECT_EQ(v.as_number(), 2.0);
}

}  // namespace
}  // namespace eval
}  // namespace formulon
