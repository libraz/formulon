//
// Readers whose text does not name every cell they read: an edit of one of
// those cells has to reach them through what their last run read.

#include <cstdint>
#include <initializer_list>

#include "eval/function_registry.h"
#include "eval/recalc_engine.h"
#include "gtest/gtest.h"
#include "sheet.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace {

struct Write {
  std::size_t sheet;
  std::uint32_t row;
  std::uint32_t col;
  double number;
};

constexpr std::uint32_t kReaderRow = 9U;
constexpr std::uint32_t kReaderCol = 9U;

double ReaderValue(const Workbook& wb) {
  const Value v = wb.sheet(0).resolve_cell_value(kReaderRow, kReaderCol);
  return v.is_number() ? v.as_number() : -1.0;
}

// The reader is J10 of the first of three sheets. It shows `before` over `cells`, and `after` once `edit` is made,
// after an incremental calculation as after a full one.
void ExpectFollows(const char* formula, std::initializer_list<Write> cells, double before, Write edit, double after) {
  SCOPED_TRACE(formula);
  Workbook wb = Workbook::create();
  wb.add_sheet("Sheet2");
  wb.add_sheet("Sheet3");
  for (const Write& w : cells) {
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(w.sheet, w.row, w.col, Value::number(w.number))));
  }
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, kReaderRow, kReaderCol, formula)));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  EXPECT_EQ(ReaderValue(wb), before);
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(edit.sheet, edit.row, edit.col, Value::number(edit.number))));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  EXPECT_EQ(ReaderValue(wb), after);
}

// D1 = 1 picks the first branch.
TEST(RecalcComputedReads, ABoxFromBranchesOnDifferentSheets) {
  const std::initializer_list<Write> cells = {{0, 0, 2, 1}, {0, 1, 2, 1}, {0, 2, 2, 1}, {0, 0, 3, 1},
                                              {1, 0, 1, 1}, {1, 1, 1, 2}, {1, 2, 1, 3}};
  ExpectFollows("=SUMIF(C1:C3,\">0\",CHOOSE(D1,Sheet2!B1,Sheet3!B1))", cells, 6.0, {1, 1, 1, 20}, 24.0);
  ExpectFollows("=SUM(CHOOSE(D1,Sheet2!B1,Sheet3!B1):CHOOSE(D1,Sheet2!B3,Sheet3!B3))", cells, 6.0, {1, 1, 1, 20}, 24.0);
  const std::initializer_list<Write> own = {{0, 0, 3, 1}, {0, 0, 1, 1}, {0, 1, 1, 2}, {0, 2, 1, 3}};
  ExpectFollows("=SUM(IF(D1>0,B1,Sheet2!B1):B3)", own, 6.0, {0, 1, 1, 20}, 24.0);
  ExpectFollows("=SUM(LAMBDA(x,IF(D1>0,x,Sheet2!B1))(B1):B3)", own, 6.0, {0, 1, 1, 20}, 24.0);
}

TEST(RecalcComputedReads, ABoxOverAFoldSeedOrARecursiveCallsReference) {
  const std::initializer_list<Write> cells = {{0, 0, 0, 1}, {0, 1, 0, 2}, {0, 2, 0, 3}};
  ExpectFollows("=REDUCE(A1,A3:A3,LAMBDA(x,y,SUM(x:y)))", cells, 6.0, {0, 1, 0, 20}, 24.0);
  ExpectFollows("=SUM(SCAN(A1,A3:A3,LAMBDA(x,y,SUM(x:y))))", cells, 6.0, {0, 1, 0, 20}, 24.0);
  ExpectFollows("=LET(f,LAMBDA(g,x,n,IF(n=0,SUM(x:A3),g(g,A1,n-1))),f(f,A3,1))", cells, 6.0, {0, 1, 0, 20}, 24.0);
}

TEST(RecalcComputedReads, AFunctionCalledByAnotherName) {
  const std::initializer_list<Write> cells = {{0, 0, 0, 1}, {0, 1, 0, 2}, {0, 2, 0, 3}, {0, 0, 3, 1},
                                              {0, 0, 1, 1}, {0, 1, 1, 2}, {0, 2, 1, 3}};
  ExpectFollows("=LET(f,IF(D1>0,SUM,LAMBDA(x,0)),f(A1:A3))", cells, 6.0, {0, 1, 0, 20}, 24.0);
  ExpectFollows("=LET(f,SUMIF,f(A1:A3,\">0\",B1))", cells, 6.0, {0, 1, 1, 20}, 24.0);
  ExpectFollows("=LET(f,MAP,SUM(f(A1:A3,LAMBDA(x,x*D1))))", cells, 6.0, {0, 0, 3, 2}, 12.0);
}

// The criterion `=B3>B2` tests the last record against the cell below the database.
TEST(RecalcComputedReads, AComputedDatabaseCriterionReadsBelowTheDatabase) {
  Workbook wb = Workbook::create();
  const auto text = [&wb](std::uint32_t row, std::uint32_t col, const char* s) {
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_text(0U, row, col, s)));
  };
  text(0U, 0U, "n");
  text(0U, 1U, "v");
  text(0U, 5U, "x");
  for (std::uint32_t row = 1U; row < 4U; ++row) {
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, row, 1U, Value::number(row))));
  }
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 1U, 5U, "=B3>B2")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, kReaderRow, kReaderCol, "=DSUM(A1:B4,\"v\",F1:F2)")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  EXPECT_EQ(ReaderValue(wb), 3.0);
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 4U, 1U, Value::number(10.0))));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  EXPECT_EQ(ReaderValue(wb), 6.0);
}

}  // namespace
}  // namespace formulon
