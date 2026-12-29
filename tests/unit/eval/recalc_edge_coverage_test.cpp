//
// One serial recalc after an edit equals the converged value when a formula
// reaches a cell through a shape whose extent is computed: a SUMIF /
// AVERAGEIF value range resized to the criteria range, a `:` endpoint that
// is a LET, a LAMBDA parameter or inline call, TRIMRANGE or `@`, and a LET
// name bound to a named LAMBDA. Z1 goes 1 -> 2 and D2 = Z1*10 is
// read only through the shape; `+Z1*0` puts the reader in D2's layer.

#include <string>
#include <tuple>
#include <utility>
#include <vector>

#include "eval/function_registry.h"
#include "eval/recalc_engine.h"
#include "eval/scheduler.h"
#include "eval/volatile_tracker.h"
#include "gtest/gtest.h"
#include "io/ooxml_reader.h"
#include "io/ooxml_writer.h"
#include "merge_range.h"
#include "sheet.h"
#include "table.h"
#include "utils/error.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace {

struct Cell {
  std::uint32_t row;
  std::uint32_t col;
  const char* formula;
};

constexpr std::uint32_t kA = 0U;
constexpr std::uint32_t kC = 2U;
constexpr std::uint32_t kD = 3U;
constexpr std::uint32_t kZ = 25U;

// The kind of `v`, with the error code for an error, for a failure message.
std::string Describe(const Value& v) {
  std::string out = "kind " + std::to_string(static_cast<int>(v.kind()));
  if (v.is_error()) {
    out += " error " + std::to_string(static_cast<int>(v.as_error()));
  }
  return out;
}

// Builds C1:C2 = "x", D1 = 1, D2 = Z1*10 and the reader in A1 under `names`,
// recalculates fully at Z1 = 1, sets Z1 = 2 and runs one serial recalc.
Value SerialAfterEdit(const char* reader, std::vector<std::pair<const char*, const char*>> names = {}) {
  Workbook wb = Workbook::create();
  for (const auto& [name, body] : names) {
    EXPECT_TRUE(static_cast<bool>(wb.set_defined_name(name, body))) << name;
  }
  EXPECT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, kZ, Value::number(1.0))));
  const std::vector<Cell> setup = {
      {0U, kC, "=\"x\""}, {1U, kC, "=\"x\""}, {0U, kD, "=1"}, {1U, kD, "=Z1*10"}, {0U, kA, reader}};
  for (const Cell& c : setup) {
    EXPECT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, c.row, c.col, c.formula))) << c.formula;
  }
  EXPECT_TRUE(static_cast<bool>(wb.recalc_full(eval::default_registry())));
  const Value before = wb.sheet(0).resolve_cell_value(0U, kA);
  EXPECT_TRUE(before.is_number()) << reader << " before the edit: " << Describe(before);
  EXPECT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, kZ, Value::number(2.0))));
  EXPECT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  return wb.sheet(0).resolve_cell_value(0U, kA);
}

void ExpectNumber(const char* reader, double want, std::vector<std::pair<const char*, const char*>> names = {}) {
  const Value got = SerialAfterEdit(reader, std::move(names));
  ASSERT_TRUE(got.is_number()) << reader << ": " << Describe(got);
  EXPECT_EQ(got.as_number(), want) << reader;
}

TEST(RecalcEdgeCoverage, SumifValueRangeResizedToTheCriteria) {
  ExpectNumber("=SUMIF(C1:C2,\"x\",D1)", 21.0);
  ExpectNumber("=SUMIF(C1:C2,\"x\",D1)+Z1*0", 21.0);
  ExpectNumber("=LET(b,D1,SUMIF(C1:C2,\"x\",b))", 21.0);
  ExpectNumber("=SUMIF(C1:C2,\"x\",INDEX(D1:D1,1))", 21.0);
}

TEST(RecalcEdgeCoverage, AverageifValueRangeResizedToTheCriteria) {
  ExpectNumber("=AVERAGEIF(C1:C2,\"x\",D1)", 10.5);
  ExpectNumber("=AVERAGEIF(C1:C2,\"x\",D1)+Z1*0", 10.5);
}

TEST(RecalcEdgeCoverage, LetEndpoint) {
  ExpectNumber("=SUM(LET(r,D1,r):D3)", 21.0);
  ExpectNumber("=SUM(LET(r,D1,r):D3)+Z1*0", 21.0);
}

TEST(RecalcEdgeCoverage, LambdaParameterEndpoint) {
  ExpectNumber("=LAMBDA(x,SUM(x:D3))(D1)", 21.0);
  ExpectNumber("=LAMBDA(x,SUM(x:D3))(D1)+Z1*0", 21.0);
  ExpectNumber("=LAMBDA(x,SUM(x:D3))(INDEX(D1:D1,1))+Z1*0", 21.0);
  ExpectNumber("=LET(f,LAMBDA(x,SUM(x:D3)),f(D1))+Z1*0", 21.0);
  ExpectNumber("=SumTo(D1,D3)+Z1*0", 21.0, {{"SumTo", "=LAMBDA(x,y,SUM(x:y))"}});
}

TEST(RecalcEdgeCoverage, LambdaCallEndpoint) {
  ExpectNumber("=SUM(LAMBDA(x,x)(D1):D3)+Z1*0", 21.0);
}

TEST(RecalcEdgeCoverage, TrimrangeEndpoint) {
  ExpectNumber("=SUM(TRIMRANGE(D1:D1):D3)", 21.0);
  ExpectNumber("=SUM(TRIMRANGE(D1:D1):D3)+Z1*0", 21.0);
}

TEST(RecalcEdgeCoverage, ImplicitIntersectionEndpoint) {
  ExpectNumber("=SUM((@D1:D1):D3)+Z1*0", 21.0);
}

TEST(RecalcEdgeCoverage, ReferenceReturningEndpoints) {
  ExpectNumber("=SUM(D1:INDEX(D3:D4,1))+Z1*0", 21.0);
  ExpectNumber("=SUM(D1:CHOOSE(1,D3,D4))+Z1*0", 21.0);
  ExpectNumber("=SUM(D1:IF(TRUE,D3,D4))+Z1*0", 21.0);
  ExpectNumber("=SUM(D1:XLOOKUP(1,{1;2},D3:D4))+Z1*0", 21.0);
  ExpectNumber("=SUM(D1:TAKE(D3:D4,1))+Z1*0", 21.0);
  ExpectNumber("=SUM(D1:DROP(D3:D4,1))+Z1*0", 21.0);
}

TEST(RecalcEdgeCoverage, LetNameBoundToANamedLambda) {
  const std::vector<std::pair<const char*, const char*>> names = {{"MyFn", "=LAMBDA(x,x+Sheet1!$D$2)"}};
  ExpectNumber("=LET(f,MyFn,f(1))", 21.0, names);
  ExpectNumber("=LET(f,MyFn,f(1))+Z1*0", 21.0, names);
  ExpectNumber("=LET(f,MyFn,g,f,g(1))+Z1*0", 21.0, names);
  ExpectNumber("=LET(f,MyFn,SUM(MAP({1},f)))+Z1*0", 21.0, names);
}

// A value range wider than the criteria range is read only in the criteria's
// shape, so a formula below that part is no circular reference.
TEST(RecalcEdgeCoverage, ResizedValueRangeAddsNoCycleBelowTheReadPart) {
  Workbook wb = Workbook::create();
  for (std::uint32_t r = 0; r < 10U; ++r) {
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, r, kA, Value::text("x"))));
  }
  for (std::uint32_t r = 0; r < 5U; ++r) {
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, r, 1U, Value::number(1.0))));
  }
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 11U, 1U, "=SUMIF(A1:A10,\"x\",B1:B5)")));
  const auto stats = wb.recalc_full(eval::default_registry());
  ASSERT_TRUE(static_cast<bool>(stats));
  EXPECT_EQ(stats.value().cycle_cells, 0U);
  const Value got = wb.sheet(0).resolve_cell_value(11U, 1U);
  ASSERT_TRUE(got.is_number());
  EXPECT_EQ(got.as_number(), 5.0);
}

TEST(RecalcEdgeCoverage, WholeAxisCriteriaResizesTheValueRange) {
  ExpectNumber("=SUMIF(C:C,\"x\",D1)", 21.0);
  ExpectNumber("=SUMIF(C:C,\"x\",D1)+Z1*0", 21.0);
  ExpectNumber("=AVERAGEIF(C:C,\"x\",D1)+Z1*0", 10.5);
}

// Column A holds "x" in A1:A10 and column B holds 1 in B1:B10 apart from the
// SUMIF at `row`, which reads B1:B10 through the resize.
struct ColumnReaderResult {
  std::uint32_t cycle_cells;
  Value value;
};

ColumnReaderResult WholeAxisCriteriaReaderAt(std::uint32_t row) {
  Workbook wb = Workbook::create();
  for (std::uint32_t r = 0; r < 10U; ++r) {
    EXPECT_TRUE(static_cast<bool>(wb.set_cell_value(0U, r, kA, Value::text("x"))));
    if (r != row) {
      EXPECT_TRUE(static_cast<bool>(wb.set_cell_value(0U, r, 1U, Value::number(1.0))));
    }
  }
  EXPECT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, row, 1U, "=SUMIF(A:A,\"x\",B1)")));
  const auto stats = wb.recalc_full(eval::default_registry());
  EXPECT_TRUE(static_cast<bool>(stats));
  return ColumnReaderResult{stats ? stats.value().cycle_cells : 0U, wb.sheet(0).resolve_cell_value(row, 1U)};
}

TEST(RecalcEdgeCoverage, WholeAxisCriteriaReaderBelowTheReadPartIsNoCycle) {
  const ColumnReaderResult got = WholeAxisCriteriaReaderAt(11U);
  EXPECT_EQ(got.cycle_cells, 0U);
  ASSERT_TRUE(got.value.is_number()) << Describe(got.value);
  EXPECT_EQ(got.value.as_number(), 10.0);
}

// A reader inside the part it reads, on a row whose criteria cell matches, is a
// circular reference and shows 0, as Excel reports it.
TEST(RecalcEdgeCoverage, WholeAxisCriteriaReaderInsideTheReadPartIsACycle) {
  const ColumnReaderResult got = WholeAxisCriteriaReaderAt(4U);
  EXPECT_EQ(got.cycle_cells, 1U);
  ASSERT_TRUE(got.value.is_number()) << Describe(got.value);
  EXPECT_EQ(got.value.as_number(), 0.0);
}

// The criteria data stop at A3, so the reader in B5 sits beside an empty
// criteria cell: Excel reports no circular reference and sums B1:B3.
TEST(RecalcEdgeCoverage, WholeAxisCriteriaReaderBesideAnUnmatchedCriteriaCellIsNoCycle) {
  Workbook wb = Workbook::create();
  for (std::uint32_t r = 0; r < 10U; ++r) {
    if (r < 3U) {
      ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, r, kA, Value::text("x"))));
    }
    if (r != 4U) {
      ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, r, 1U, Value::number(1.0))));
    }
  }
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 4U, 1U, "=SUMIF(A:A,\"x\",B1)")));
  const auto stats = wb.recalc_full(eval::default_registry());
  ASSERT_TRUE(static_cast<bool>(stats));
  EXPECT_EQ(stats.value().cycle_cells, 0U);
  const Value got = wb.sheet(0).resolve_cell_value(4U, 1U);
  ASSERT_TRUE(got.is_number()) << Describe(got);
  EXPECT_EQ(got.as_number(), 3.0);
}

// A reader inside the part it reads keeps its entry value across full recalcs with no input changed.
TEST(RecalcEdgeCoverage, WholeAxisCriteriaReaderInsideIsStableAcrossFullRecalcs) {
  for (const char* formula : {"=SUMIF(A:A,\"x\",B1)", "=AVERAGEIF(A:A,\"x\",B1)"}) {
    Workbook wb = Workbook::create();
    for (std::uint32_t r = 0; r < 10U; ++r) {
      ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, r, kA, Value::text("x"))));
      if (r != 4U) {
        ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, r, 1U, Value::number(1.0))));
      }
    }
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 4U, 1U, formula)));
    ASSERT_TRUE(static_cast<bool>(wb.ensure_calculated(eval::default_registry())));
    const Value first = wb.sheet(0).resolve_cell_value(4U, 1U);
    for (int pass = 1; pass <= 2; ++pass) {
      ASSERT_TRUE(static_cast<bool>(wb.recalc_full(eval::default_registry())));
      const Value got = wb.sheet(0).resolve_cell_value(4U, 1U);
      ASSERT_TRUE(first.is_number() && got.is_number()) << Describe(first) << " / " << Describe(got);
      EXPECT_EQ(got.as_number(), first.as_number()) << formula << " pass " << pass;
    }
  }
}

// The same reader inside its part stays put across incremental recalcs: its own result does not wake it.
TEST(RecalcEdgeCoverage, WholeAxisCriteriaReaderInsideIsStableAcrossIncrementalRecalcs) {
  for (const char* formula : {"=SUMIF(A:A,\"x\",B1)", "=AVERAGEIF(A:A,\"x\",B1)"}) {
    Workbook wb = Workbook::create();
    for (std::uint32_t r = 0; r < 10U; ++r) {
      ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, r, kA, Value::text("x"))));
      if (r != 4U) {
        ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, r, 1U, Value::number(1.0))));
      }
    }
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 4U, 1U, formula)));
    ASSERT_TRUE(static_cast<bool>(wb.ensure_calculated(eval::default_registry())));
    const Value first = wb.sheet(0).resolve_cell_value(4U, 1U);
    for (int pass = 1; pass <= 2; ++pass) {
      ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
      const Value got = wb.sheet(0).resolve_cell_value(4U, 1U);
      ASSERT_TRUE(first.is_number() && got.is_number()) << Describe(first) << " / " << Describe(got);
      EXPECT_EQ(got.as_number(), first.as_number()) << formula << " pass " << pass;
    }
  }
}

// A1:A10 = "x", B1:B10 = 1 and a reader in C1 whose value range B1 resizes to the whole-column criteria: a write
// inside the resized part reaches the reader through one incremental recalc.
TEST(RecalcEdgeCoverage, WholeAxisCriteriaResizedPartFollowsAValueWrite) {
  const struct {
    const char* formula;
    double after;
  } rows[] = {{"=SUMIF(A:A,\"x\",B1)", 14.0}, {"=AVERAGEIF(A:A,\"x\",B1)", 1.4}};
  for (const auto& row : rows) {
    Workbook wb = Workbook::create();
    for (std::uint32_t r = 0; r < 10U; ++r) {
      ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, r, kA, Value::text("x"))));
      ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, r, 1U, Value::number(1.0))));
    }
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, kC, row.formula)));
    ASSERT_TRUE(static_cast<bool>(wb.ensure_calculated(eval::default_registry())));
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 2U, 1U, Value::number(5.0))));
    ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
    const Value got = wb.sheet(0).resolve_cell_value(0U, kC);
    ASSERT_TRUE(got.is_number()) << row.formula << ": " << Describe(got);
    EXPECT_DOUBLE_EQ(got.as_number(), row.after) << row.formula;
  }
}

// A1:A10 = "x", B1:B10 = 1 except the reader's own cell, and the reader `formula` in B(row + 1), recalculated fully.
ColumnReaderResult FixedCriteriaWholeColumnReaderAt(std::uint32_t row, const char* formula) {
  Workbook wb = Workbook::create();
  for (std::uint32_t r = 0; r < 10U; ++r) {
    EXPECT_TRUE(static_cast<bool>(wb.set_cell_value(0U, r, kA, Value::text("x"))));
    if (r != row) {
      EXPECT_TRUE(static_cast<bool>(wb.set_cell_value(0U, r, 1U, Value::number(1.0))));
    }
  }
  EXPECT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, row, 1U, formula)));
  const auto stats = wb.recalc_full(eval::default_registry());
  EXPECT_TRUE(static_cast<bool>(stats));
  return ColumnReaderResult{stats ? stats.value().cycle_cells : 0U, wb.sheet(0).resolve_cell_value(row, 1U)};
}

// A whole-column value range against a fixed criteria range reads only as many
// leading cells as the criteria range holds: a reader below them is no cycle.
TEST(RecalcEdgeCoverage, FixedCriteriaWholeColumnValueReaderBelowIsNoCycle) {
  for (const auto& [formula, want] :
       {std::pair{"=SUMIF(A1:A10,\"x\",B:B)", 10.0}, std::pair{"=AVERAGEIF(A1:A10,\"x\",B:B)", 1.0}}) {
    const ColumnReaderResult got = FixedCriteriaWholeColumnReaderAt(11U, formula);
    EXPECT_EQ(got.cycle_cells, 0U) << formula;
    ASSERT_TRUE(got.value.is_number()) << formula << " " << Describe(got.value);
    EXPECT_EQ(got.value.as_number(), want) << formula;
  }
}

TEST(RecalcEdgeCoverage, FixedCriteriaWholeColumnValueReaderInsideIsACycle) {
  const ColumnReaderResult got = FixedCriteriaWholeColumnReaderAt(4U, "=SUMIF(A1:A10,\"x\",B:B)");
  EXPECT_GT(got.cycle_cells, 0U);
  ASSERT_TRUE(got.value.is_number()) << Describe(got.value);
  EXPECT_EQ(got.value.as_number(), 0.0);
}

// The same for a whole-row value range: A1:J1 = "x", A2:J2 = 1, L2 = SUMIF(A1:J1,"x",2:2).
TEST(RecalcEdgeCoverage, FixedCriteriaWholeRowValueReaderBesideIsNoCycle) {
  Workbook wb = Workbook::create();
  for (std::uint32_t c = 0; c < 10U; ++c) {
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, c, Value::text("x"))));
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 1U, c, Value::number(1.0))));
  }
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 1U, 11U, "=SUMIF(A1:J1,\"x\",2:2)")));
  const auto stats = wb.recalc_full(eval::default_registry());
  ASSERT_TRUE(static_cast<bool>(stats));
  EXPECT_EQ(stats.value().cycle_cells, 0U);
  const Value got = wb.sheet(0).resolve_cell_value(1U, 11U);
  ASSERT_TRUE(got.is_number()) << Describe(got);
  EXPECT_EQ(got.as_number(), 10.0);
}

// A two-dimensional criteria range pairs its cells, in row order, with the
// column's leading cells; an edit to the last of them reaches the reader.
TEST(RecalcEdgeCoverage, FixedCriteriaWholeColumnValuePairsInRowOrder) {
  Workbook wb = Workbook::create();
  const char* crit[] = {"x", "y", "y", "x"};
  for (std::uint32_t i = 0; i < 4U; ++i) {
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, i / 2U, i % 2U, Value::text(crit[i]))));
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, i, 2U, Value::number(static_cast<double>(1U << i)))));
  }
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 5U, 2U, "=SUMIF(A1:B2,\"x\",C:C)")));
  const auto stats = wb.recalc_full(eval::default_registry());
  ASSERT_TRUE(static_cast<bool>(stats));
  EXPECT_EQ(stats.value().cycle_cells, 0U);
  Value got = wb.sheet(0).resolve_cell_value(5U, 2U);
  ASSERT_TRUE(got.is_number()) << Describe(got);
  EXPECT_EQ(got.as_number(), 9.0);
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 3U, 2U, Value::number(16.0))));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  got = wb.sheet(0).resolve_cell_value(5U, 2U);
  ASSERT_TRUE(got.is_number()) << Describe(got);
  EXPECT_EQ(got.as_number(), 17.0);
}

// C1:C2 = "x", D1 = 1, D2:D3 = Z1*10 and A1 = SUMIF(C:C,"x",D1)+Z1*0, recalculated fully at Z1 = 1.
Workbook WholeAxisCriteriaBook() {
  Workbook wb = Workbook::create();
  EXPECT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, kZ, Value::number(1.0))));
  const std::vector<Cell> setup = {{0U, kC, "=\"x\""}, {1U, kC, "=\"x\""}, {0U, kD, "=1"},
                                   {1U, kD, "=Z1*10"}, {2U, kD, "=Z1*10"}, {0U, kA, "=SUMIF(C:C,\"x\",D1)+Z1*0"}};
  for (const Cell& c : setup) {
    EXPECT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, c.row, c.col, c.formula))) << c.formula;
  }
  EXPECT_TRUE(static_cast<bool>(wb.recalc_full(eval::default_registry())));
  return wb;
}

double NumberAt(const Workbook& wb, std::uint32_t row, std::uint32_t col) {
  const Value v = wb.sheet(0).resolve_cell_value(row, col);
  EXPECT_TRUE(v.is_number()) << Describe(v);
  return v.is_number() ? v.as_number() : 0.0;
}

// The criteria grows into C3 while D3, which the reader then reaches and which sorts after it, changes in the
// same pass: no edge leads to D3 yet.
TEST(RecalcEdgeCoverage, WholeAxisCriteriaGrowthInTheSamePass) {
  Workbook wb = WholeAxisCriteriaBook();
  ASSERT_EQ(NumberAt(wb, 0U, kA), 11.0);
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 2U, kC, "=\"x\"")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, kZ, Value::number(2.0))));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  EXPECT_EQ(NumberAt(wb, 0U, kA), 41.0);
}

TEST(RecalcEdgeCoverage, WholeAxisCriteriaReaderIsNotVolatile) {
  Workbook wb = WholeAxisCriteriaBook();
  const eval::CellNodeId reader{0U, 0U, kA};
  EXPECT_FALSE(wb.recalc_engine().volatiles().contains(reader));
  EXPECT_TRUE(wb.recalc_engine().volatiles().contains_dynamic_reference(reader));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 8U, kZ, Value::number(5.0))));
  const auto stats = wb.recalc(eval::default_registry());
  ASSERT_TRUE(static_cast<bool>(stats));
  EXPECT_EQ(stats.value().volatile_cells, 0U);
  EXPECT_EQ(stats.value().cells_evaluated, 0U);
}

TEST(RecalcEdgeCoverage, ReplacingTheReaderUnregistersIt) {
  Workbook wb = WholeAxisCriteriaBook();
  const eval::CellNodeId reader{0U, 0U, kA};
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, kA, Value::number(7.0))));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  EXPECT_FALSE(wb.recalc_engine().volatiles().contains_dynamic_reference(reader));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 1U, kD, "=Z1*100")));
  const auto stats = wb.recalc(eval::default_registry());
  ASSERT_TRUE(static_cast<bool>(stats));
  EXPECT_EQ(stats.value().cells_evaluated, 1U);
  EXPECT_EQ(NumberAt(wb, 0U, kA), 7.0);
}

TEST(RecalcEdgeCoverage, WholeAxisCriteriaParallelMatchesSerial) {
  for (int run = 0; run < 8; ++run) {
    Workbook wb = WholeAxisCriteriaBook();
    eval::SchedulerConfig cfg;
    cfg.num_threads = 2U;
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 2U, kC, "=\"x\"")));
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, kZ, Value::number(2.0))));
    ASSERT_TRUE(static_cast<bool>(wb.recalc_parallel(eval::default_registry(), cfg, nullptr)));
    EXPECT_EQ(NumberAt(wb, 0U, kA), 41.0) << "run " << run;
  }
}

constexpr std::uint32_t kE = 4U;
constexpr std::uint32_t kF = 5U;
constexpr std::uint32_t kG = 6U;
constexpr std::uint32_t kY = 24U;

// F1 = SEQUENCE(Z1) and G2 = Y3*10 behind a three-step chain on Z1, so G2 sorts after any reader of F1: the spill
// grows into F2 and the box F1#:H1 reaches G2 in the same pass as G2 changes. The reader sits in A1.
Workbook SpillRangeBook(const char* reader) {
  Workbook wb = Workbook::create();
  EXPECT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, kZ, Value::number(1.0))));
  const std::vector<Cell> setup = {{0U, kY, "=Z1+1"},  {1U, kY, "=Y1+1"},         {2U, kY, "=Y2+1"},
                                   {1U, kG, "=Y3*10"}, {0U, kF, "=SEQUENCE(Z1)"}, {0U, kA, reader}};
  for (const Cell& c : setup) {
    EXPECT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, c.row, c.col, c.formula))) << c.formula;
  }
  EXPECT_TRUE(static_cast<bool>(wb.set_defined_name("sp", "Sheet1!$F$1#")));
  EXPECT_TRUE(static_cast<bool>(wb.recalc_full(eval::default_registry())));
  return wb;
}

TEST(RecalcEdgeCoverage, SpillRangeGrowthInTheSamePass) {
  for (const char* reader : {"=SUM(F1#:H1)+Z1*0", "=SUM(H1:(F1#))+Z1*0", "=SUM(F1# F1:H9)+Z1*0", "=SUM(sp:H1)+Z1*0",
                             "=SUM(sp F1:H9)+Z1*0"}) {
    Workbook wb = SpillRangeBook(reader);
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, kZ, Value::number(2.0)))) << reader;
    ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry()))) << reader;
    const double serial = NumberAt(wb, 0U, kA);
    ASSERT_TRUE(static_cast<bool>(wb.recalc_full(eval::default_registry()))) << reader;
    EXPECT_EQ(NumberAt(wb, 0U, kA), serial) << reader;
  }
  for (const char* reader : {"=SUM(F1#:H1)+Z1*0", "=SUM(sp:H1)+Z1*0"}) {
    Workbook wb = SpillRangeBook(reader);
    ASSERT_EQ(NumberAt(wb, 0U, kA), 1.0) << reader;
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, kZ, Value::number(2.0)))) << reader;
    ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry()))) << reader;
    EXPECT_EQ(NumberAt(wb, 0U, kA), 53.0) << reader;
  }
}

TEST(RecalcEdgeCoverage, SpillRangeReaderIsDynamicNotVolatile) {
  for (const char* reader : {"=SUM(F1#:H1)", "=SUM(F1# F1:H9)", "=SUM(sp:H1)", "=SUM(sp F1:H9)"}) {
    Workbook wb = SpillRangeBook(reader);
    const eval::CellNodeId id{0U, 0U, kA};
    EXPECT_FALSE(wb.recalc_engine().volatiles().contains(id)) << reader;
    EXPECT_TRUE(wb.recalc_engine().volatiles().contains_dynamic_reference(id)) << reader;
  }
}

// A `:` box bounded by a spill reached through a LET binding, a LAMBDA parameter or a call's result follows the
// spill's current shape, so its reader resolves it at evaluation time without being volatile.
TEST(RecalcEdgeCoverage, SpillBoxThroughABindingOrACallIsDynamicNotVolatile) {
  constexpr std::uint32_t kH = 7U;
  for (const char* reader :
       {"=LET(s,F1#,SUM(s:D3))", "=LAMBDA(s,SUM(s:D3))(F1#)", "=SUM(INDEX(F1#,1,1):D3)", "=LET(s,F1#,SUM(s D1:F2))"}) {
    Workbook wb = Workbook::create();
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, kF, "=SEQUENCE(3)")));
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, kH, reader))) << reader;
    ASSERT_TRUE(static_cast<bool>(wb.recalc_full(eval::default_registry()))) << reader;
    const eval::CellNodeId id{0U, 0U, kH};
    EXPECT_FALSE(wb.recalc_engine().volatiles().contains(id)) << reader;
    EXPECT_TRUE(wb.recalc_engine().volatiles().contains_dynamic_reference(id)) << reader;
  }
}

// A reader inside the box it reads settles as the plain range of that extent does, circular or not. The first
// recalc is not compared: there the plain range also counts the spill's anchor while the spill is first placed.
TEST(RecalcEdgeCoverage, SpillRangeReaderInsideTheBoxMatchesThePlainRange) {
  const struct {
    const char* spill;
    const char* plain;
  } rows[] = {{"=SUM(F1#:H1)", "=SUM(F1:H2)"}, {"=SUM(F1# F1:H2)", "=SUM(F1:F2 F1:H2)"}};
  for (const auto& row : rows) {
    std::uint32_t cycles[2] = {0U, 0U};
    double values[2] = {0.0, 0.0};
    const char* formulas[2] = {row.spill, row.plain};
    for (int i = 0; i < 2; ++i) {
      Workbook wb = Workbook::create();
      ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, kF, "=SEQUENCE(2)")));
      ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, kG, formulas[i])));
      ASSERT_TRUE(static_cast<bool>(wb.recalc_full(eval::default_registry()))) << formulas[i];
      const auto stats = wb.recalc_full(eval::default_registry());
      ASSERT_TRUE(static_cast<bool>(stats)) << formulas[i];
      cycles[i] = stats.value().cycle_cells;
      values[i] = NumberAt(wb, 0U, kG);
    }
    EXPECT_EQ(cycles[0], cycles[1]) << row.spill;
    EXPECT_EQ(values[0], values[1]) << row.spill;
  }
}

// J5 = SEQUENCE(2) and the reader in K5: the intersection with J5:L6 is the spill and no cycle, while the box J5:L5
// holds the reader and settles circular at 0.
TEST(RecalcEdgeCoverage, SpillOperandReaderBesideItsSpill) {
  const struct {
    const char* reader;
    double want;
    bool circular;
  } rows[] = {{"=SUM(J5# J5:L6)", 3.0, false}, {"=SUM(J5#:L5)", 0.0, true}};
  constexpr std::uint32_t kJ = 9U;
  constexpr std::uint32_t kK = 10U;
  for (const auto& row : rows) {
    Workbook wb = Workbook::create();
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 4U, kJ, "=SEQUENCE(2)")));
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 4U, kK, row.reader)));
    ASSERT_TRUE(static_cast<bool>(wb.recalc_full(eval::default_registry()))) << row.reader;
    const auto stats = wb.recalc_full(eval::default_registry());
    ASSERT_TRUE(static_cast<bool>(stats)) << row.reader;
    EXPECT_EQ(stats.value().cycle_cells > 0U, row.circular) << row.reader;
    EXPECT_EQ(NumberAt(wb, 4U, kK), row.want) << row.reader;
  }
}

// F1 = SEQUENCE(3) and a reader in H1 whose `:` box D1:F3 is bounded by a spill, written directly, reached through a
// LET binding, a LAMBDA parameter or a call's result, or intersected with D2:F2. A write inside the box but off the
// spill reaches the reader without a full recalc, serial and parallel.
TEST(RecalcEdgeCoverage, SpillBoxFollowsAWriteInsideTheBox) {
  constexpr std::uint32_t kH = 7U;
  const struct {
    const char* reader;
    double before;
    double after;
  } rows[] = {{"=SUM(F1#:D3)", 6.0, 106.0},
              {"=LET(s,F1#,SUM(s:D3))", 6.0, 106.0},
              {"=LAMBDA(s,SUM(s:D3))(F1#)", 6.0, 106.0},
              {"=SUM(INDEX(F1#,1,1):D3)", 6.0, 106.0},
              {"=SUM(F1#:D3 D2:F2)", 2.0, 102.0}};
  for (const bool parallel : {false, true}) {
    for (const auto& row : rows) {
      Workbook wb = Workbook::create();
      ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, kF, "=SEQUENCE(3)")));
      ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, kH, row.reader))) << row.reader;
      ASSERT_TRUE(static_cast<bool>(wb.recalc_full(eval::default_registry()))) << row.reader;
      ASSERT_EQ(NumberAt(wb, 0U, kH), row.before) << row.reader;
      ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 1U, kD, Value::number(100.0)))) << row.reader;
      if (parallel) {
        eval::SchedulerConfig cfg;
        cfg.num_threads = 2U;
        ASSERT_TRUE(static_cast<bool>(wb.recalc_parallel(eval::default_registry(), cfg, nullptr))) << row.reader;
      } else {
        ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry()))) << row.reader;
      }
      EXPECT_EQ(NumberAt(wb, 0U, kH), row.after) << row.reader << (parallel ? " parallel" : " serial");
    }
  }
}

// One recalc, serial or on two threads; the number of cells it evaluated.
std::uint32_t RecalcOnce(Workbook& wb, bool parallel) {
  if (parallel) {
    eval::SchedulerConfig cfg;
    cfg.num_threads = 2U;
    eval::SchedulerStats stats;
    EXPECT_TRUE(static_cast<bool>(wb.recalc_parallel(eval::default_registry(), cfg, &stats)));
    return static_cast<std::uint32_t>(stats.cells_evaluated);
  }
  const auto stats = wb.recalc(eval::default_registry());
  EXPECT_TRUE(static_cast<bool>(stats));
  return stats ? stats.value().cells_evaluated : 0U;
}

// H1 = SUM(F1#:D3) over F1 = SEQUENCE(3): a value already in the box changes and is then cleared.
TEST(RecalcEdgeCoverage, SpillBoxFollowsAChangeAndAClearInsideTheBox) {
  constexpr std::uint32_t kH = 7U;
  for (const bool parallel : {false, true}) {
    Workbook wb = Workbook::create();
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 2U, kD, Value::number(100.0))));
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, kF, "=SEQUENCE(3)")));
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, kH, "=SUM(F1#:D3)")));
    ASSERT_TRUE(static_cast<bool>(wb.recalc_full(eval::default_registry())));
    ASSERT_EQ(NumberAt(wb, 0U, kH), 106.0);
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 2U, kD, Value::number(5.0))));
    (void)RecalcOnce(wb, parallel);
    EXPECT_EQ(NumberAt(wb, 0U, kH), 11.0) << (parallel ? "parallel" : "serial");
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 2U, kD, Value::blank())));
    (void)RecalcOnce(wb, parallel);
    EXPECT_EQ(NumberAt(wb, 0U, kH), 6.0) << (parallel ? "parallel" : "serial");
  }
}

// H1 = SUM(F1#:D3) over F1 = SEQUENCE(3): a write just left of or just below the box D1:F3 evaluates nothing.
TEST(RecalcEdgeCoverage, SpillBoxIgnoresAWriteOutsideTheBox) {
  constexpr std::uint32_t kH = 7U;
  for (const bool parallel : {false, true}) {
    Workbook wb = Workbook::create();
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, kF, "=SEQUENCE(3)")));
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, kH, "=SUM(F1#:D3)")));
    ASSERT_TRUE(static_cast<bool>(wb.recalc_full(eval::default_registry())));
    ASSERT_EQ(NumberAt(wb, 0U, kH), 6.0);
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 1U, kC, Value::number(100.0))));
    EXPECT_EQ(RecalcOnce(wb, parallel), 0U) << (parallel ? "parallel" : "serial");
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 3U, kD, Value::number(100.0))));
    EXPECT_EQ(RecalcOnce(wb, parallel), 0U) << (parallel ? "parallel" : "serial");
    EXPECT_EQ(NumberAt(wb, 0U, kH), 6.0) << (parallel ? "parallel" : "serial");
  }
}

// H1 = SUM(F1#) over F1 = SEQUENCE(3): a write beside the spill evaluates nothing.
TEST(RecalcEdgeCoverage, SpillReaderIgnoresAWriteBesideTheSpill) {
  constexpr std::uint32_t kH = 7U;
  for (const bool parallel : {false, true}) {
    Workbook wb = Workbook::create();
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, kF, "=SEQUENCE(3)")));
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, kH, "=SUM(F1#)")));
    ASSERT_TRUE(static_cast<bool>(wb.recalc_full(eval::default_registry())));
    ASSERT_EQ(NumberAt(wb, 0U, kH), 6.0);
    for (int pass = 0; pass < 2; ++pass) {
      ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 1U, kG, Value::number(100.0 + pass))));
      EXPECT_EQ(RecalcOnce(wb, parallel), 0U) << (parallel ? "parallel" : "serial") << " pass " << pass;
    }
    EXPECT_EQ(NumberAt(wb, 0U, kH), 6.0) << (parallel ? "parallel" : "serial");
  }
}

// H1 = SUM(F1#:G1) over F1 = SEQUENCE(Z1): the box shrinks from F1:G3 to F1:G1, so a write to G3 evaluates
// nothing and a write to G1 reaches the reader; growing back takes G3 in again.
TEST(RecalcEdgeCoverage, SpillBoxFollowsTheSpillShrinkingAndGrowing) {
  constexpr std::uint32_t kH = 7U;
  for (const bool parallel : {false, true}) {
    const char* mode = parallel ? "parallel" : "serial";
    Workbook wb = Workbook::create();
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, kZ, Value::number(3.0))));
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, kF, "=SEQUENCE(Z1)")));
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, kH, "=SUM(F1#:G1)")));
    ASSERT_TRUE(static_cast<bool>(wb.recalc_full(eval::default_registry())));
    ASSERT_EQ(NumberAt(wb, 0U, kH), 6.0);
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, kZ, Value::number(1.0))));
    (void)RecalcOnce(wb, parallel);
    ASSERT_EQ(NumberAt(wb, 0U, kH), 1.0) << mode;
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 2U, kG, Value::number(100.0))));
    EXPECT_EQ(RecalcOnce(wb, parallel), 0U) << mode;
    EXPECT_EQ(NumberAt(wb, 0U, kH), 1.0) << mode;
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, kG, Value::number(100.0))));
    (void)RecalcOnce(wb, parallel);
    EXPECT_EQ(NumberAt(wb, 0U, kH), 101.0) << mode;
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, kZ, Value::number(3.0))));
    (void)RecalcOnce(wb, parallel);
    EXPECT_EQ(NumberAt(wb, 0U, kH), 206.0) << mode;
  }
}

// A row or column edit through a spill stretches or shrinks the run-time box of a reader whose own text it leaves
// alone. Each reader then follows a write of 100 to each `writes` cell (after-edit addresses) through one incremental
// recalc, and every reader matches a full recalc. Readers sit beside, below or behind the edit, so some move.
struct StretchedBoxCase {
  const char* name;
  std::vector<std::tuple<std::uint32_t, std::uint32_t, const char*>> formulas;  // row, col, text
  bool rows;
  bool is_delete;
  std::uint32_t index;
  std::uint32_t count;
  std::vector<std::pair<std::uint32_t, std::uint32_t>> readers;  // after-edit addresses
  std::vector<std::pair<std::uint32_t, std::uint32_t>> writes;   // after-edit addresses
  double rise;                                                   // per reader, from all writes
};

TEST(RecalcEdgeCoverage, SpillBoxesAnEditReshapesFollowLaterWrites) {
  constexpr std::uint32_t kH = 7U;
  constexpr std::uint32_t kI = 8U;
  constexpr std::uint32_t kJ = 9U;
  constexpr std::uint32_t kK = 10U;
  constexpr std::uint32_t kL = 11U;
  const std::vector<StretchedBoxCase> cases = {
      // Two boxes on one sheet both stretch, so neither may land on the other's old extent.
      {"insert rows, two readers",
       {{0U, kF, "=SEQUENCE(3)"}, {0U, kH, "=SUM(F1#:G1)"}, {0U, kI, "=SUM(F1#:E1)"}},
       true,
       false,
       1U,
       2U,
       {{0U, kH}, {0U, kI}},
       {{2U, kG}, {2U, kE}},
       100.0},
      {"insert rows, reader moves too",
       {{0U, kF, "=SEQUENCE(3)"}, {5U, kH, "=SUM(F1#:G1)"}},
       true,
       false,
       1U,
       2U,
       {{7U, kH}},
       {{2U, kG}},
       100.0},
      {"delete rows",
       {{0U, kF, "=SEQUENCE(5)"}, {0U, kH, "=SUM(F1#:G1)"}, {7U, kH, "=SUM(F1#:E1)"}},
       true,
       true,
       2U,
       2U,
       {{0U, kH}, {5U, kH}},
       {{4U, kG}, {4U, kE}},
       100.0},
      {"insert columns",
       {{0U, kF, "=SEQUENCE(1,5)"}, {4U, kA, "=SUM(F1#:F2)"}, {4U, kL, "=SUM(F1#:F2)*1"}},
       false,
       false,
       7U,
       2U,
       {{4U, kA}, {4U, kL + 2U}},
       {{1U, kJ}},
       100.0},
      {"delete columns",
       {{0U, kF, "=SEQUENCE(1,5)"}, {4U, kA, "=SUM(F1#:F2)"}, {4U, kL, "=SUM(F1#:F2)*1"}},
       false,
       true,
       6U,
       2U,
       {{4U, kA}, {4U, kL - 2U}},
       {{1U, kI}},
       100.0},
      // One reader owns a box the edit stretches and one it leaves alone; both stay live.
      {"one of two boxes of one reader",
       {{0U, kF, "=SEQUENCE(5)"}, {0U, kK, "=SEQUENCE(1,2)"}, {0U, kH, "=SUM(F1#:G1)+SUM(K1#:L2)"}},
       true,
       false,
       3U,
       1U,
       {{0U, kH}},
       {{4U, kG}, {1U, kL}},
       200.0},
      // The edit removes the spill anchor itself; the reader's text takes the #REF! and nothing is written after.
      {"delete the anchor row",
       {{0U, kF, "=SEQUENCE(3)"}, {9U, kH, "=SUM(F1#:G1)"}, {9U, kI, "=SUM(F2:G3)"}},
       true,
       true,
       0U,
       1U,
       {{8U, kH}, {8U, kI}},
       {},
       0.0},
  };
  for (const bool parallel : {false, true}) {
    for (const StretchedBoxCase& c : cases) {
      const std::string label = std::string(c.name) + (parallel ? " parallel" : " serial");
      Workbook wb = Workbook::create();
      for (const auto& [row, col, text] : c.formulas) {
        ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, row, col, text))) << label << ' ' << text;
      }
      ASSERT_TRUE(static_cast<bool>(wb.recalc_full(eval::default_registry()))) << label;
      const auto edited =
          c.rows ? (c.is_delete ? wb.delete_rows(0U, c.index, c.count) : wb.insert_rows(0U, c.index, c.count))
                 : (c.is_delete ? wb.delete_cols(0U, c.index, c.count) : wb.insert_cols(0U, c.index, c.count));
      ASSERT_TRUE(static_cast<bool>(edited)) << label;
      (void)RecalcOnce(wb, parallel);
      std::vector<Value> before;
      for (const auto& [row, col] : c.readers) {
        before.push_back(wb.sheet(0).resolve_cell_value(row, col));
      }
      for (const auto& [row, col] : c.writes) {
        ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, row, col, Value::number(100.0)))) << label;
      }
      (void)RecalcOnce(wb, parallel);
      std::vector<std::string> incremental;
      for (std::size_t i = 0; i < c.readers.size(); ++i) {
        const Value got = wb.sheet(0).resolve_cell_value(c.readers[i].first, c.readers[i].second);
        incremental.push_back(Describe(got));
        if (!c.writes.empty()) {
          ASSERT_TRUE(before[i].is_number() && got.is_number()) << label << " reader " << i << ": " << Describe(got);
          EXPECT_EQ(got.as_number() - before[i].as_number(), c.rise) << label << " reader " << i;
        }
      }
      ASSERT_TRUE(static_cast<bool>(wb.recalc_full(eval::default_registry()))) << label;
      for (std::size_t i = 0; i < c.readers.size(); ++i) {
        EXPECT_EQ(incremental[i], Describe(wb.sheet(0).resolve_cell_value(c.readers[i].first, c.readers[i].second)))
            << label << " reader " << i;
      }
    }
  }
}

// Whether the formula at (`row`, `col`) of the first sheet is marked entered and not calculated since.
bool Uncalculated(const Workbook& wb, std::uint32_t row, std::uint32_t col) {
  const formulon::Cell* cell = wb.sheet(0U).cell_at(row, col);
  return cell != nullptr && cell->uncalculated_since_entry;
}

// Entry marks a formula uncalculated, and every way the evaluator commits a result clears the mark: a plain
// formula, a legacy array anchor, a spill anchor, a cycle, and a cycle closing through a dynamic read.
TEST(RecalcEdgeCoverage, EnteredFormulasStayUncalculatedUntilTheirResultIsCommitted) {
  struct Entry {
    std::uint32_t row;
    std::uint32_t col;
    const char* formula;
    std::uint32_t array_cols;
  };
  const std::vector<Entry> entries = {
      {0U, kD, "=A1+1", 0U}, {1U, kD, "=A1*{1,2}", 2U},         {2U, kD, "=SEQUENCE(2)", 0U}, {5U, kD, "=E6", 0U},
      {5U, kE, "=D6", 0U},   {7U, kD, "=INDIRECT(\"E8\")", 0U}, {7U, kE, "=D8", 0U}};
  for (const bool parallel : {false, true}) {
    SCOPED_TRACE(parallel ? "parallel" : "serial");
    Workbook wb = Workbook::create();
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, kA, Value::number(1.0))));
    for (const Entry& e : entries) {
      if (e.array_cols != 0U) {
        ASSERT_TRUE(static_cast<bool>(wb.set_array_formula(0U, e.row, e.col, 1U, e.array_cols, e.formula)));
      } else {
        ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, e.row, e.col, e.formula))) << e.formula;
      }
      EXPECT_TRUE(Uncalculated(wb, e.row, e.col)) << e.formula;
    }
    if (parallel) {
      eval::SchedulerConfig cfg;
      cfg.num_threads = 2U;
      EXPECT_TRUE(static_cast<bool>(wb.recalc_parallel(eval::default_registry(), cfg, nullptr)));
    } else {
      EXPECT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
    }
    for (const Entry& e : entries) {
      EXPECT_FALSE(Uncalculated(wb, e.row, e.col)) << e.formula;
    }
    // A precedent edit dirties a formula without making it uncalculated; entering it again does.
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, kA, Value::number(2.0))));
    EXPECT_FALSE(Uncalculated(wb, 0U, kD));
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, kD, "=A1+1")));
    EXPECT_TRUE(Uncalculated(wb, 0U, kD));
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, kD, Value::number(5.0))));
    EXPECT_FALSE(Uncalculated(wb, 0U, kD));
  }
}

// A move carries the mark with the formula, a paste enters the formula afresh, and a loaded formula is calculated.
TEST(RecalcEdgeCoverage, UncalculatedMarkFollowsMovesAndCopies) {
  Workbook wb = Workbook::create();
  // A move takes only formulas whose references stay inside the moved cells.
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, kC, "=1+1")));
  ASSERT_TRUE(static_cast<bool>(wb.move_cells(0U, MergeRange{0U, kC, 0U, kC}, 2U, kC)));
  EXPECT_TRUE(Uncalculated(wb, 2U, kC));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  ASSERT_TRUE(static_cast<bool>(wb.move_cells(0U, MergeRange{2U, kC, 2U, kC}, 3U, kC)));
  EXPECT_FALSE(Uncalculated(wb, 3U, kC));
  ASSERT_TRUE(static_cast<bool>(wb.copy_cells(0U, MergeRange{3U, kC, 3U, kC}, 4U, kC)));
  EXPECT_TRUE(Uncalculated(wb, 4U, kC));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  auto bytes = io::write_ooxml(wb);
  ASSERT_TRUE(static_cast<bool>(bytes));
  auto loaded = io::read_ooxml(io::ByteSpan{bytes.value().data(), bytes.value().size()});
  ASSERT_TRUE(static_cast<bool>(loaded));
  for (const std::uint32_t row : {3U, 4U}) {
    EXPECT_FALSE(Uncalculated(loaded.value().workbook, row, kC)) << row;
  }
}

enum class Pass { kSerial, kParallel, kPartial };

void Recalculate(Workbook& wb, Pass pass) {
  if (pass == Pass::kParallel) {
    eval::SchedulerConfig cfg;
    cfg.num_threads = 2U;
    ASSERT_TRUE(static_cast<bool>(wb.recalc_parallel(eval::default_registry(), cfg, nullptr)));
    return;
  }
  if (pass == Pass::kPartial) {
    eval::SheetCellRange viewport;
    viewport.sheet_id = 0U;
    viewport.last_row = 9U;
    viewport.last_col = 9U;
    ASSERT_TRUE(static_cast<bool>(wb.partial_recalc(eval::default_registry(), viewport)));
    return;
  }
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
}

double SpilledNumber(const Workbook& wb, std::uint32_t row, std::uint32_t col) {
  const Value v = wb.sheet(0).resolve_cell_value(row, col);
  return v.is_number() ? v.as_number() : -1.0;
}

// E1 reads C1:C3, the criteria range's shape from C1, and B2 grows into C2 only after E1 last read it.
TEST(RecalcEdgeCoverage, AResizedReadFollowsASpillGrowingIntoIt) {
  for (const Pass pass : {Pass::kSerial, Pass::kParallel, Pass::kPartial}) {
    SCOPED_TRACE(static_cast<int>(pass));
    Workbook wb = Workbook::create();
    for (std::uint32_t row = 0; row < 3U; ++row) {
      ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, row, kA, Value::text("x"))));
    }
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, kD, Value::number(1.0))));
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 1U, 1U, "=SEQUENCE(1,D1)")));
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 4U, "=SUMIF(A:A,\"x\",C1)")));
    ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
    ASSERT_EQ(SpilledNumber(wb, 0U, 4U), 0.0);

    ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, kD, Value::number(2.0))));
    Recalculate(wb, pass);
    ASSERT_EQ(SpilledNumber(wb, 1U, kC), 2.0);
    EXPECT_EQ(SpilledNumber(wb, 0U, 4U), 2.0);
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, kD, Value::number(1.0))));
    Recalculate(wb, pass);
    EXPECT_EQ(SpilledNumber(wb, 0U, 4U), 0.0);
  }
}

// The reader's old rectangle meets a spill sized by the reader, which has since moved its read elsewhere: no cycle.
TEST(RecalcEdgeCoverage, ASpillGrowingIntoAnAbandonedReadIsNoCycle) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, kD, Value::number(2.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 9U, Value::number(3.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 4U, "=1+SUM(OFFSET(A1,0,D1,1,1))")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 1U, "=IF(D1=2,0,SEQUENCE(1,E1-2))")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  ASSERT_EQ(SpilledNumber(wb, 0U, 4U), 1.0);
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, kD, Value::number(9.0))));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  EXPECT_EQ(SpilledNumber(wb, 0U, 4U), 4.0);
  EXPECT_EQ(SpilledNumber(wb, 0U, kC), 2.0);
  EXPECT_TRUE(wb.recalc_engine().unresolved_cycle_cells(0U).empty());
}

// A renamed table keeps its readers: a row put inside it is theirs, and so is a second rename.
TEST(RecalcEdgeCoverage, AReaderOfARenamedTableFollowsARowInsertedIntoIt) {
  Workbook wb = Workbook::create();
  const std::size_t other = wb.add_sheet("Other");
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, kA, Value::text("Qty"))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 1U, kA, Value::number(1.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 2U, kA, Value::number(2.0))));
  TableMetadata table;
  table.sheet_index = 0U;
  table.name = "Sales";
  table.display_name = "Sales";
  table.ref = "A1:A3";
  TableColumn column;
  column.id = 1U;
  column.name = "Qty";
  table.columns.push_back(column);
  ASSERT_TRUE(static_cast<bool>(wb.add_table(table)));
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("Total", "=SUM(Sales[Qty])")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(other, 0U, kA, "=SUM(Sales[Qty])")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(other, 0U, kC, "=Total*1")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  double want = 3.0;
  for (const char* name : {"Rev", "Turnover"}) {
    SCOPED_TRACE(name);
    ASSERT_TRUE(static_cast<bool>(wb.rename_table(0U, name, name)));
    ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
    ASSERT_TRUE(static_cast<bool>(wb.insert_rows(0U, 2U, 1U)));
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 2U, kA, Value::number(100.0))));
    ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
    want += 100.0;
    for (const std::uint32_t col : {kA, kC}) {
      const Value got = wb.sheet(other).resolve_cell_value(0U, col);
      ASSERT_TRUE(got.is_number()) << Describe(got);
      EXPECT_EQ(got.as_number(), want) << col;
    }
  }
}

// Of two spills that collide, the same one is refused by both routes when an iterated cycle feeds the other.
TEST(RecalcEdgeCoverage, ASpillBehindAnIteratedCycleCollidesAlikeOnBothRoutes) {
  std::vector<bool> refused;
  for (const bool parallel : {false, true}) {
    SCOPED_TRACE(parallel);
    Workbook wb = Workbook::create();
    wb.set_calc_mode(CalcMode::kManual);
    IterativeOptions options;
    options.enabled = true;
    wb.set_iterative_options(options);
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, kA, "=A1*0+1")));
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 1U, "=1+1")));
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, kD, "=SEQUENCE(1+B1,1,A1)")));
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 2U, kA, "=SEQUENCE(1,5)")));
    if (parallel) {
      ASSERT_TRUE(static_cast<bool>(wb.recalc_parallel(eval::default_registry(), eval::SchedulerConfig{}, nullptr)));
    } else {
      ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
    }
    EXPECT_NE(wb.sheet(0).resolve_cell_value(0U, kD).is_error(), wb.sheet(0).resolve_cell_value(2U, kA).is_error());
    refused.push_back(wb.sheet(0).resolve_cell_value(0U, kD).is_error());
  }
  EXPECT_EQ(refused.front(), refused.back());
}

// A calculation that runs out of memory after a spill shrank still releases the producer that spill blocked.
TEST(RecalcEdgeCoverage, AFailedPassKeepsTheProducerAShrunkSpillReleased) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 10U, Value::number(3.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 9U, Value::number(1.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, kC, "=SEQUENCE(K1)")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, kZ, "=SUM(SEQUENCE(J1,1000))")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 2U, kA, "=SEQUENCE(1,5)")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  ASSERT_TRUE(wb.sheet(0).resolve_cell_value(2U, kA).is_error());

  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 10U, Value::number(2.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 9U, Value::number(1000.0))));
  eval::SchedulerConfig small;
  small.num_threads = 1U;
  small.max_arena_bytes = 65536U;
  const auto failed = wb.recalc_parallel(eval::default_registry(), small, nullptr);
  ASSERT_FALSE(static_cast<bool>(failed));
  ASSERT_EQ(failed.error().code, FormulonErrorCode::kOutOfMemory);
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  const Value got = wb.sheet(0).resolve_cell_value(2U, 4U);
  ASSERT_TRUE(got.is_number()) << Describe(got);
  EXPECT_EQ(got.as_number(), 5.0);
}

TEST(RecalcEdgeCoverage, ACycleThatRunsOutOfMemoryKeepsItsValues) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 9U, Value::number(1.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, kA, Value::number(7.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 1U, "=A1+1")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  ASSERT_EQ(SpilledNumber(wb, 0U, 1U), 8.0);
  // A1 and B1 now read each other, and B1 also needs an array of J1 rows.
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, kA, "=B1+1")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 1U, "=A1+1+0*SUM(SEQUENCE(J1,1000))")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  const double a1 = SpilledNumber(wb, 0U, kA);
  const double b1 = SpilledNumber(wb, 0U, 1U);

  eval::SchedulerConfig small;
  small.num_threads = 1U;
  small.max_arena_bytes = 65536U;
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 9U, Value::number(1000.0))));
  for (int pass = 0; pass < 2; ++pass) {
    const auto failed = wb.recalc_parallel(eval::default_registry(), small, nullptr);
    ASSERT_FALSE(static_cast<bool>(failed));
    ASSERT_EQ(failed.error().code, FormulonErrorCode::kOutOfMemory);
    EXPECT_EQ(SpilledNumber(wb, 0U, kA), a1) << pass;
    EXPECT_EQ(SpilledNumber(wb, 0U, 1U), b1) << pass;
  }
}

// A3 spills over C3 and blocks C1; a name its size reads shrinks it.
TEST(RecalcEdgeCoverage, ASpillANameShrinksReleasesTheProducerItBlocked) {
  for (const Pass pass : {Pass::kSerial, Pass::kParallel, Pass::kPartial}) {
    SCOPED_TRACE(static_cast<int>(pass));
    Workbook wb = Workbook::create();
    ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("Width", "=3")));
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 2U, kA, "=SEQUENCE(1,Width)")));
    ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, kC, "=SEQUENCE(3)")));
    ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
    const Value blocked = wb.sheet(0).resolve_cell_value(0U, kC);
    ASSERT_TRUE(blocked.is_error() && blocked.as_error() == ErrorCode::Spill) << Describe(blocked);

    ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("Width", "=1")));
    Recalculate(wb, pass);
    EXPECT_EQ(SpilledNumber(wb, 2U, kA), 1.0);
    EXPECT_TRUE(wb.sheet(0).resolve_cell_value(2U, 1U).is_blank());
    EXPECT_EQ(SpilledNumber(wb, 0U, kC), 1.0);
    EXPECT_EQ(SpilledNumber(wb, 2U, kC), 3.0);
  }
}

// A retargeted name that keeps the size leaves the blocked producer blocked.
TEST(RecalcEdgeCoverage, ASpillANameKeepsStaysAheadOfTheProducerItBlocks) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("Start", "=1")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 2U, kA, "=SEQUENCE(1,3,Start)")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, kC, "=SEQUENCE(3)")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("Start", "=5")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  EXPECT_EQ(SpilledNumber(wb, 2U, kC), 7.0);
  EXPECT_TRUE(wb.sheet(0).resolve_cell_value(0U, kC).is_error());
}

// In manual mode a changed name leaves the spill and its readers as they were until the calculation.
TEST(RecalcEdgeCoverage, ASpillReadingAChangedNameKeepsItsCellsUntilTheCalculation) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("Width", "=3")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, kA, "=SEQUENCE(1,Width)")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 2U, kC, "=SUM(A1:C1)")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  wb.set_calc_mode(CalcMode::kManual);
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("Width", "=2")));
  EXPECT_EQ(SpilledNumber(wb, 0U, kA), 1.0);
  EXPECT_EQ(SpilledNumber(wb, 0U, 1U), 2.0);
  EXPECT_EQ(SpilledNumber(wb, 0U, kC), 3.0);
  EXPECT_EQ(SpilledNumber(wb, 2U, kC), 6.0);
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  EXPECT_EQ(SpilledNumber(wb, 0U, 1U), 2.0);
  EXPECT_TRUE(wb.sheet(0).resolve_cell_value(0U, kC).is_blank());
  EXPECT_EQ(SpilledNumber(wb, 2U, kC), 3.0);
}

}  // namespace
}  // namespace formulon
