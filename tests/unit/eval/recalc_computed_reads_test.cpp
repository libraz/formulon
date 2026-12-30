//
// Readers whose text does not name every cell they read: an edit of one of
// those cells has to reach them through what their last run read.

#include <array>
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

// Six formulas in H11, H21, ... H61 over a database of one record in A1:B2 with the field name k in D1.
void ExpectDatabaseValues(bool on_own_sheet, const char* criterion, const std::array<const char*, 6>& formulas,
                          const std::array<double, 6>& want) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(wb.add_sheet("Sheet2"));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_text(0U, 0U, 0U, "k")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_text(0U, 0U, 1U, "v")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_text(0U, 1U, 0U, "a")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 1U, 1U, Value::number(5.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_text(0U, 0U, 3U, "k")));
  if (criterion != nullptr) {
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_text(0U, 1U, 3U, criterion)));
  }
  const std::size_t home = on_own_sheet ? 0U : 1U;
  if (!on_own_sheet) {
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 19U, 25U, Value::number(1.0))));  // Z20
  }
  for (std::uint32_t i = 0; i < 6U; ++i) {
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(home, 10U + 10U * i, 7U, formulas[i])));
  }
  ASSERT_TRUE(static_cast<bool>(wb.recalc_full(eval::default_registry())));
  for (std::uint32_t i = 0; i < 6U; ++i) {
    const Value v = wb.sheet(home).resolve_cell_value(10U + 10U * i, 7U);
    ASSERT_TRUE(v.is_number()) << formulas[i] << " " << v.debug_to_string();
    EXPECT_EQ(v.as_number(), want[i]) << formulas[i];
  }
}

TEST(RecalcComputedReads, ADatabaseEndsAtTheLastUsedRowOfItsSheet) {
  ExpectDatabaseValues(true, "<>x",
                       {"=DGET(A1:B2,2,D1:D2)", "=DGET(A1:B5,2,D1:D2)", "=DCOUNTA(A1:B5,1,D1:D2)",
                        "=DCOUNT(A1:B5,,D1:D2)", "=DCOUNT(A:B,,D1:D2)", "=DCOUNT(A1:B1048576,,D1:D2)"},
                       {5.0, 5.0, 1.0, 4.0, 60.0, 60.0});
  ExpectDatabaseValues(true, nullptr,
                       {"=DGET(A1:B5,2,D1:D2)", "=DCOUNT(A1:B5,,D1:D2)", "=DCOUNTA(A1:B5,,D1:D2)",
                        "=DCOUNT(A:B,,D1:D2)", "=DCOUNTA(A:B,,D1:D2)", "=DCOUNT(A1:B1048576,,D1:D2)"},
                       {5.0, 4.0, 4.0, 60.0, 60.0, 60.0});
  ExpectDatabaseValues(false, nullptr,
                       {"=DGET(Sheet1!A1:B5,2,Sheet1!D1:D2)", "=DCOUNT(Sheet1!A1:B5,,Sheet1!D1:D2)",
                        "=DCOUNTA(Sheet1!A1:B5,,Sheet1!D1:D2)", "=DCOUNT(Sheet1!A:B,,Sheet1!D1:D2)",
                        "=DCOUNTA(Sheet1!A:B,,Sheet1!D1:D2)", "=DCOUNT(Sheet1!A1:B1048576,,Sheet1!D1:D2)"},
                       {5.0, 4.0, 4.0, 19.0, 19.0, 19.0});
}

}  // namespace
}  // namespace formulon
