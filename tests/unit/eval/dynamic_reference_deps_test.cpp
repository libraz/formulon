//
// Recalculation through references OFFSET and INDIRECT resolve while the
// formula runs. The circularity rules hold on Mac Excel 365
// (16.113.2): ROW / ROWS / ISREF / AREAS on their own cell are not
// circular, OFFSET / INDIRECT resolving onto their own cell are, and the
// verdict follows the resolved target; a circular cell keeps its last value.

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "calc_settings.h"
#include "cell.h"
#include "data_table.h"
#include "eval/dynamic_read_log.h"
#include "eval/function_registry.h"
#include "eval/host_call.h"
#include "eval/host_functions.h"
#include "eval/recalc_engine.h"
#include "eval/scheduler.h"
#include "eval/volatile_tracker.h"
#include "gtest/gtest.h"
#include "merge_range.h"
#include "sheet.h"
#include "table.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace {

constexpr std::uint32_t kA = 0U;
constexpr std::uint32_t kB = 1U;
constexpr std::uint32_t kC = 2U;
constexpr std::uint32_t kD = 3U;
constexpr std::uint32_t kE = 4U;
constexpr std::uint32_t kF = 5U;

// Row / column of an A1 cell as 0-based coordinates.
struct At {
  std::uint32_t row;
  std::uint32_t col;
};

void Formula(Workbook& wb, At at, const char* text) {
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, at.row, at.col, text))) << text;
}

void Number(Workbook& wb, At at, double v) {
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, at.row, at.col, Value::number(v))));
}

eval::RecalcStats Recalc(Workbook& wb) {
  auto stats = wb.recalc(eval::default_registry());
  EXPECT_TRUE(static_cast<bool>(stats)) << stats.error().message();
  return stats ? stats.value() : eval::RecalcStats{};
}

Value At_(const Workbook& wb, At at) {
  return wb.sheet(0).resolve_cell_value(at.row, at.col);
}

std::vector<eval::CellNodeId> CycleMarks(const Workbook& wb) {
  std::vector<eval::CellNodeId> cells;
  wb.recalc_engine().cycle_mark_cells(0U, &cells);
  return cells;
}

bool HasCycleMark(const std::vector<eval::CellNodeId>& cells, eval::CellNodeId cell) {
  return std::find(cells.begin(), cells.end(), cell) != cells.end();
}

void ExpectNumberAt(const Workbook& wb, At at, double want, const char* what) {
  const Value v = At_(wb, at);
  ASSERT_TRUE(v.is_number()) << what << " -> " << v.debug_to_string();
  EXPECT_EQ(v.as_number(), want) << what;
}

TEST(DynamicReferenceRecalc, ReferenceOnlyFunctionsOnTheirOwnCellAreNotCircular) {
  const char* formulas[] = {"=ROW(A1)",
                            "=ROWS(A1)",
                            "=AREAS(A1)",
                            "=SHEETS(A1)",
                            "=SHEET(A1)",
                            "=ROWS(OFFSET(A1,0,0))",
                            "=SHEETS(OFFSET(A1,0,0))"};
  for (const char* f : formulas) {
    Workbook wb = Workbook::create();
    Formula(wb, {0U, kA}, f);
    const eval::RecalcStats stats = Recalc(wb);
    EXPECT_EQ(stats.cycle_cells, 0U) << f;
    ExpectNumberAt(wb, {0U, kA}, 1.0, f);
  }
  Workbook wb = Workbook::create();
  Formula(wb, {0U, kA}, "=ISREF(A1)");
  EXPECT_EQ(Recalc(wb).cycle_cells, 0U);
  ASSERT_TRUE(At_(wb, {0U, kA}).is_boolean());
  EXPECT_TRUE(At_(wb, {0U, kA}).as_boolean());
}

// A reference bound to a LET name, a LAMBDA parameter or a helper callback
// parameter reads its cell only where the name is used as a value, so a
// position-only use of the formula's own cell is not circular. On
// Mac Excel 365 with each formula in A1 and A2 = 5.
Workbook OwnCellBook(const char* formula) {
  Workbook wb = Workbook::create();
  EXPECT_TRUE(static_cast<bool>(wb.set_defined_name("RowOf", "=LAMBDA(r,ROW(r))")));
  EXPECT_TRUE(static_cast<bool>(wb.set_defined_name("ValOf", "=LAMBDA(r,r+1)")));
  Number(wb, {1U, kA}, 5.0);
  Formula(wb, {0U, kA}, formula);
  return wb;
}

TEST(DynamicReferenceRecalc, PositionOnlyUseOfBoundOwnCellIsNotCircular) {
  struct Case {
    const char* formula;
    double want;
  };
  const Case cases[] = {
      {"=LET(r,A1,ROW(r))", 1.0},
      {"=LET(r,A1,ROW(OFFSET(r,1,0)))", 2.0},
      {"=LET(r,A1,OFFSET(r,1,0))", 5.0},
      {"=LET(r,A1,ROWS(r)+COLUMNS(r)+AREAS(r))", 3.0},
      {"=LET(r,A1,s,r,ROW(s))", 1.0},
      {"=LET(r,A1,SUM(ROW(r),1))", 2.0},
      {"=LET(r,A1,LAMBDA(q,ROW(q))(r))", 1.0},
      {"=LET(f,LAMBDA(r,ROW(r)),f(A1))", 1.0},
      {"=LAMBDA(r,ROW(r))(A1)", 1.0},
      {"=RowOf(A1)", 1.0},
      {"=MAP(A1,LAMBDA(x,ROW(x)))", 1.0},
      {"=BYROW(A1,LAMBDA(x,ROW(x)))", 1.0},
      {"=REDUCE(0,A1,LAMBDA(a,v,ROW(v)))", 1.0},
      {"=SCAN(0,A1,LAMBDA(a,v,ROW(v)))", 1.0},
  };
  for (const Case& c : cases) {
    Workbook wb = OwnCellBook(c.formula);
    EXPECT_EQ(Recalc(wb).cycle_cells, 0U) << c.formula;
    ExpectNumberAt(wb, {0U, kA}, c.want, c.formula);
  }
  Workbook wb = OwnCellBook("=LET(r,A1,ISREF(r))");
  EXPECT_EQ(Recalc(wb).cycle_cells, 0U);
  ASSERT_TRUE(At_(wb, {0U, kA}).is_boolean());
  EXPECT_TRUE(At_(wb, {0U, kA}).as_boolean());
}

TEST(DynamicReferenceRecalc, ValueUseOfBoundOwnCellIsCircular) {
  const char* formulas[] = {
      "=LET(r,A1,r+1)",           "=LET(r,A1,ROW(r)+r)",
      "=LET(r,A1,OFFSET(r,0,0))", "=LET(r,A1,CELL(\"contents\",r))",
      "=LET(r,A1,INDEX(r,1,1))",  "=LET(r,A1,s,r,s+1)",
      "=LAMBDA(r,ROW(r)+r)(A1)",  "=ValOf(A1)",
      "=MAP(A1,LAMBDA(x,x+1))",   "=REDUCE(0,A1,LAMBDA(a,v,a+v))",
  };
  for (const char* f : formulas) {
    Workbook wb = OwnCellBook(f);
    EXPECT_GT(Recalc(wb).cycle_cells, 0U) << f;
  }
}

// A reference bound unwalked still reaches the graph through a value use.
TEST(DynamicReferenceRecalc, ValueUseOfBoundReferenceRecalcs) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("ValOf", "=LAMBDA(r,r+1)")));
  Number(wb, {0U, kB}, 3.0);
  const char* formulas[] = {"=LET(r,B1,s,r,s+1)", "=LAMBDA(r,r+1)(B1)", "=ValOf(B1)", "=MAP(B1,LAMBDA(x,x+1))",
                            "=LET(f,LAMBDA(r,r+1),LET(q,B1,f(q)))"};
  for (std::uint32_t row = 0U; row < 5U; ++row) {
    Formula(wb, {row, kD}, formulas[row]);
  }
  Recalc(wb);
  Number(wb, {0U, kB}, 9.0);
  Recalc(wb);
  for (std::uint32_t row = 0U; row < 5U; ++row) {
    ExpectNumberAt(wb, {row, kD}, 10.0, formulas[row]);
  }
}

// OFFSET over a spill base takes its extent from the spill, so it follows a re-spill of the producer.
TEST(DynamicReferenceRecalc, SpillBaseFollowsARespill) {
  Workbook wb = Workbook::create();
  Number(wb, {0U, kA}, 4.0);
  Formula(wb, {0U, kC}, "=SEQUENCE(A1)");
  Formula(wb, {0U, kE}, "=ROWS(OFFSET(C1#,1,0))");
  Formula(wb, {1U, kE}, "=SUM(OFFSET(C1#,1,0))");
  Recalc(wb);
  ExpectNumberAt(wb, {0U, kE}, 4.0, "ROWS before");
  ExpectNumberAt(wb, {1U, kE}, 9.0, "SUM before");
  Number(wb, {0U, kA}, 6.0);
  Recalc(wb);
  ExpectNumberAt(wb, {0U, kE}, 6.0, "ROWS after");
  ExpectNumberAt(wb, {1U, kE}, 20.0, "SUM after");
}

// The same through INDIRECT, and the filled cells TRIMRANGE finds, where the result only places another reference.
TEST(DynamicReferenceRecalc, ComputedSpillAndTrimBasesFollowARespill) {
  for (const char* formula : {"=SUM(OFFSET(INDIRECT(\"B1\")#,0,1))", "=SUM(OFFSET(TRIMRANGE(INDIRECT(\"B1:B9\")),0,1))",
                              "=ROWS(TRIMRANGE(INDIRECT(\"B1:B9\")))"}) {
    Workbook wb = Workbook::create();
    Formula(wb, {0U, kA}, formula);
    Formula(wb, {0U, kB}, "=SEQUENCE(D1)");
    for (std::uint32_t r = 0; r < 9U; ++r) {
      Number(wb, {r, kC}, 1.0);
    }
    Number(wb, {0U, kD}, 3.0);
    Recalc(wb);
    ExpectNumberAt(wb, {0U, kA}, 3.0, formula);
    Number(wb, {0U, kD}, 5.0);
    Recalc(wb);
    ExpectNumberAt(wb, {0U, kA}, 5.0, formula);
  }
}

// CELL reads its reference's value only for "contents" and "type", and a
// reference-returning call in a position-only slot only positions the
// arguments it can return; its other arguments are value reads. On
// Mac Excel 365 with each formula in A1 and B1 = 1.
TEST(DynamicReferenceRecalc, PositionOnlyCellInfoAndReferenceCallsOnOwnCell) {
  const char* not_circular[] = {
      "=CELL(\"address\",A1)",
      "=CELL(\"col\",A1)",
      "=CELL(\"Row\",A1)",
      "=CELL(\"filename\",A1)",
      "=CELL(\"format\",A1)",
      "=CELL(\"color\",A1)",
      "=CELL(\"prefix\",A1)",
      "=CELL(\"protect\",A1)",
      "=CELL(\"width\",A1)",
      "=CELL(\"protect\",OFFSET(A1,0,0))",
      "=CELL(\"parentheses\",A1)",
      "=LET(r,A1,CELL(\"row\",r))",
      "=ROW(INDEX(A1,1,1))",
      "=ROW(IF(TRUE,A1,B1))",
      "=ROW(CHOOSE(1,A1,B1))",
      "=CELL(\"row\",INDEX(A1:A2,1))",
      "=ISREF(INDEX(A1:A2,1))",
      "=ROW(INDEX((A1,B1),1,1,2))",
      "=LET(r,A1,ROW(INDEX(r,1,1)))",
  };
  for (const char* f : not_circular) {
    Workbook wb = Workbook::create();
    Number(wb, {0U, kB}, 1.0);
    Formula(wb, {0U, kA}, f);
    EXPECT_EQ(Recalc(wb).cycle_cells, 0U) << f;
  }
  const char* circular[] = {
      "=CELL(\"contents\",A1)",        "=CELL(\"CONTENTS\",A1)", "=CELL(\"Type\",A1)",
      "=ROW(INDEX(A1:A3,A1+1))",       "=ROW(OFFSET(A1,A1,0))",  "=ROW(IF(A1=0,A1,B1))",
      "=ROWS(XLOOKUP(1,A1:A3,B1:B3))",
  };
  for (const char* f : circular) {
    Workbook wb = Workbook::create();
    Number(wb, {0U, kB}, 1.0);
    Formula(wb, {0U, kA}, f);
    EXPECT_GT(Recalc(wb).cycle_cells, 0U) << f;
  }
}

// A computed CELL info_type leaves the reference unread by the formula text:
// a position key on the formula's own cell is not circular (on Mac
// Excel 365), and a value key's read is learned as the formula runs.
TEST(DynamicReferenceRecalc, ComputedCellInfoTypeReadsAtRunTime) {
  for (const char* info : {"row", "address", "prefix"}) {
    Workbook wb = Workbook::create();
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 1U, kB, Value::text(info))));
    Formula(wb, {0U, kA}, "=CELL(B2,A1)");
    EXPECT_EQ(Recalc(wb).cycle_cells, 0U) << info;
  }
  for (const char* info : {"contents", "type"}) {
    Workbook wb = Workbook::create();
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 1U, kB, Value::text(info))));
    Formula(wb, {0U, kA}, "=LEN(CELL(B2,A1)&\"\")+100");
    EXPECT_GT(Recalc(wb).cycle_cells, 0U) << info;
    ExpectNumberAt(wb, {0U, kA}, 0.0, info);
  }
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 1U, kB, Value::text("contents"))));
  Number(wb, {4U, kD}, 3.0);
  Formula(wb, {0U, kA}, "=CELL(B2,C5)");
  Formula(wb, {4U, kC}, "=D5*2");
  Recalc(wb);
  ExpectNumberAt(wb, {0U, kA}, 6.0, "CELL(B2,C5)");
  Number(wb, {4U, kD}, 4.0);
  Recalc(wb);
  ExpectNumberAt(wb, {0U, kA}, 8.0, "CELL(B2,C5)");
}

TEST(DynamicReferenceRecalc, SumOverItsOwnCellIsCircular) {
  Workbook wb = Workbook::create();
  Formula(wb, {0U, kA}, "=SUM(A1:A2)");
  EXPECT_GT(Recalc(wb).cycle_cells, 0U);
}

TEST(DynamicReferenceRecalc, OffsetOntoAnotherCellIsNotCircular) {
  // D1 = 7, D2 = OFFSET(D2,-1,0): 7, no circular reference.
  Workbook wb = Workbook::create();
  Number(wb, {0U, kD}, 7.0);
  Formula(wb, {1U, kD}, "=OFFSET(D2,-1,0)");
  EXPECT_EQ(Recalc(wb).cycle_cells, 0U);
  ExpectNumberAt(wb, {1U, kD}, 7.0, "D2");
  // A nested base only positions the outer OFFSET.
  Formula(wb, {2U, kD}, "=OFFSET(OFFSET(D3,0,0),-2,0)");
  EXPECT_EQ(Recalc(wb).cycle_cells, 0U);
  ExpectNumberAt(wb, {2U, kD}, 7.0, "D3");
}

// The circular verdict follows the resolved target, and a circular cell
// keeps the value it showed before it became circular.
void ExpectCircularityFollowsTarget(const char* formula, At switch_cell, const Value& self, const Value& other) {
  Workbook wb = Workbook::create();
  Number(wb, {0U, kD}, 7.0);
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, switch_cell.row, switch_cell.col, other)));
  Formula(wb, {1U, kD}, formula);
  EXPECT_EQ(Recalc(wb).cycle_cells, 0U) << formula;
  ExpectNumberAt(wb, {1U, kD}, 7.0, formula);

  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, switch_cell.row, switch_cell.col, self)));
  EXPECT_GT(Recalc(wb).cycle_cells, 0U) << formula;
  ExpectNumberAt(wb, {1U, kD}, 7.0, formula);
  // Still circular on the next pass, still at its last value.
  EXPECT_GT(Recalc(wb).cycle_cells, 0U) << formula;
  ExpectNumberAt(wb, {1U, kD}, 7.0, formula);

  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, switch_cell.row, switch_cell.col, other)));
  Number(wb, {0U, kD}, 5.0);
  EXPECT_EQ(Recalc(wb).cycle_cells, 0U) << formula;
  ExpectNumberAt(wb, {1U, kD}, 5.0, formula);
}

TEST(DynamicReferenceRecalc, OffsetCircularityFollowsItsTarget) {
  ExpectCircularityFollowsTarget("=OFFSET(D2,E1,0)", {0U, kE}, Value::number(0.0), Value::number(-1.0));
}

TEST(DynamicReferenceRecalc, IndirectCircularityFollowsItsTarget) {
  ExpectCircularityFollowsTarget("=INDIRECT(E1)", {0U, kE}, Value::text("D2"), Value::text("D1"));
}

TEST(DynamicReferenceRecalc, CircularCellKeepsItsLastValueEvenWhenItWouldChangeIt) {
  // OFFSET(D2,E1,0)+1 onto itself must not step once per recalc.
  Workbook wb = Workbook::create();
  Number(wb, {0U, kD}, 7.0);
  Number(wb, {0U, kE}, -1.0);
  Formula(wb, {1U, kD}, "=OFFSET(D2,E1,0)+1");
  Recalc(wb);
  ExpectNumberAt(wb, {1U, kD}, 8.0, "D2");
  Number(wb, {0U, kE}, 0.0);
  for (int pass = 0; pass < 3; ++pass) {
    EXPECT_GT(Recalc(wb).cycle_cells, 0U);
    ExpectNumberAt(wb, {1U, kD}, 8.0, "D2 circular");
  }
}

TEST(DynamicReferenceRecalc, IterativeOffsetOntoItselfMatchesADirectReference) {
  IterativeOptions opts;
  opts.enabled = true;
  Workbook direct = Workbook::create();
  // Manual mode: the explicit recalc is the only solve.
  direct.set_calc_mode(CalcMode::kManual);
  direct.set_iterative_options(opts);
  Formula(direct, {0U, kA}, "=A1+1");
  Workbook through_offset = Workbook::create();
  // Manual mode: the explicit recalc is the only solve.
  through_offset.set_calc_mode(CalcMode::kManual);
  through_offset.set_iterative_options(opts);
  Formula(through_offset, {0U, kA}, "=OFFSET(A1,0,0)+1");
  // Only the entry pass is compared: OFFSET is volatile, so later passes
  // iterate it again where the non-volatile A1+1 is left alone.
  Recalc(direct);
  Recalc(through_offset);
  const Value want = At_(direct, {0U, kA});
  ASSERT_TRUE(want.is_number()) << want.debug_to_string();
  ExpectNumberAt(through_offset, {0U, kA}, want.as_number(), "OFFSET(A1,0,0)+1");
}

// Formulas that read, through OFFSET / INDIRECT, a formula whose value
// changes see the new value after one recalc, including when the OFFSET
// arguments move the target.
Workbook FreshReadBook() {
  Workbook wb = Workbook::create();
  Number(wb, {0U, kB}, 3.0);
  Number(wb, {0U, kF}, 5.0);
  // The readers sit above and left of their targets so evaluation order
  // alone would reach them first.
  Formula(wb, {0U, kC}, "=OFFSET(A1,5,0)");
  Formula(wb, {1U, kC}, "=INDIRECT(\"A6\")");
  Formula(wb, {2U, kC}, "=OFFSET(A1,F1,0)");
  Formula(wb, {3U, kC}, "=LET(r,A1,OFFSET(r,5,0))");
  Formula(wb, {4U, kC}, "=SUM(A1:OFFSET(A1,5,0))");
  Formula(wb, {5U, kA}, "=B1*2");
  Formula(wb, {6U, kA}, "=B1*3");
  return wb;
}

void ExpectFreshReads(const Workbook& wb, double b1) {
  ExpectNumberAt(wb, {0U, kC}, b1 * 2.0, "OFFSET(A1,5,0)");
  ExpectNumberAt(wb, {1U, kC}, b1 * 2.0, "INDIRECT(\"A6\")");
  ExpectNumberAt(wb, {3U, kC}, b1 * 2.0, "LET(r,A1,OFFSET(r,5,0))");
  ExpectNumberAt(wb, {4U, kC}, b1 * 2.0, "SUM(A1:OFFSET(A1,5,0))");
}

TEST(DynamicReferenceRecalc, ReadersSeeTheNewValueAfterOneRecalc) {
  Workbook wb = FreshReadBook();
  Recalc(wb);
  ExpectFreshReads(wb, 3.0);
  ExpectNumberAt(wb, {2U, kC}, 6.0, "OFFSET(A1,F1,0) -> A6");
  Number(wb, {0U, kB}, 4.0);
  Recalc(wb);
  ExpectFreshReads(wb, 4.0);
  ExpectNumberAt(wb, {2U, kC}, 8.0, "OFFSET(A1,F1,0) -> A6");
  Number(wb, {0U, kF}, 6.0);
  Number(wb, {0U, kB}, 5.0);
  Recalc(wb);
  ExpectFreshReads(wb, 5.0);
  ExpectNumberAt(wb, {2U, kC}, 15.0, "OFFSET(A1,F1,0) -> A7");
}

// A cell whose value places or sizes a reference is a read even where only that reference's shape is used.
TEST(DynamicReferenceRecalc, ValuesReadInsideAPositionOnlyArgumentRecalc) {
  for (const char* formula : {
           "=ROWS(OFFSET(C1,0,0,INDIRECT(\"B1\")))",
           "=COLUMNS(OFFSET(C1,0,0,1,INDIRECT(\"B1\")))",
           "=ROWS(INDIRECT(\"C1:C\"&INDIRECT(\"B1\")))",
           "=ROW(OFFSET(C1,INDIRECT(\"B1\")-1,0))",
           "=ROW(OFFSET(OFFSET(C1,INDIRECT(\"B1\")-1,0),0,0))",
       }) {
    Workbook wb = Workbook::create();
    Number(wb, {0U, kF}, 2.0);
    Formula(wb, {0U, kA}, formula);
    Formula(wb, {0U, kB}, "=F1+0");
    Recalc(wb);
    ExpectNumberAt(wb, {0U, kA}, 2.0, formula);
    Number(wb, {0U, kF}, 4.0);
    EXPECT_EQ(Recalc(wb).cycle_cells, 0U) << formula;
    ExpectNumberAt(wb, {0U, kA}, 4.0, formula);
  }
}

TEST(DynamicReferenceRecalc, ParallelRecalcMatchesSerial) {
  for (int run = 0; run < 8; ++run) {
    Workbook wb = FreshReadBook();
    eval::SchedulerConfig cfg;
    cfg.num_threads = 2U;
    ASSERT_TRUE(static_cast<bool>(wb.recalc_parallel(eval::default_registry(), cfg, nullptr)));
    ExpectFreshReads(wb, 3.0);
    Number(wb, {0U, kB}, 4.0);
    ASSERT_TRUE(static_cast<bool>(wb.recalc_parallel(eval::default_registry(), cfg, nullptr)));
    ExpectFreshReads(wb, 4.0);
  }
}

TEST(DynamicReferenceRecalc, PartialRecalcReadsATargetOutsideTheStaticClosure) {
  Workbook wb = FreshReadBook();
  Recalc(wb);
  Number(wb, {0U, kB}, 9.0);
  auto stats = wb.partial_recalc(eval::default_registry(), eval::SheetCellRange{0U, 0U, 0U, kC, kC});
  ASSERT_TRUE(static_cast<bool>(stats)) << stats.error().message();
  ExpectNumberAt(wb, {0U, kC}, 18.0, "C1 in viewport");
}

// The formula a moved reference lands on can be out of date only through a cell it reads.
TEST(DynamicReferenceRecalc, PartialRecalcReadsATargetWhosePrecedentsChanged) {
  Workbook wb = Workbook::create();
  Number(wb, {0U, kA}, 1.0);
  Formula(wb, {0U, kF}, "=A1");
  Formula(wb, {0U, kB}, "=F1+1");
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_text(0U, 0U, kC, "E9")));
  Formula(wb, {0U, kD}, "=INDIRECT(C1)");
  Recalc(wb);
  Number(wb, {0U, kA}, 10.0);
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_text(0U, 0U, kC, "B1")));
  auto stats = wb.partial_recalc(eval::default_registry(), eval::SheetCellRange{0U, 0U, 0U, kD, kD});
  ASSERT_TRUE(static_cast<bool>(stats)) << stats.error().message();
  ExpectNumberAt(wb, {0U, kD}, 11.0, "D1 in viewport");
}

// A reference a lookup derives from OFFSET's result is read where the formula
// uses its cells, so a cell only that slice names recalcs its readers.
TEST(DynamicReferenceRecalc, ReferencesDerivedFromOffsetRecalcTheirReaders) {
  Workbook wb = Workbook::create();
  Number(wb, {0U, kA}, 10.0);
  Number(wb, {1U, kA}, 20.0);
  Number(wb, {2U, kA}, 30.0);
  Number(wb, {0U, kD}, 1.0);
  Number(wb, {1U, kD}, 2.0);
  Number(wb, {2U, kD}, 3.0);
  Formula(wb, {0U, kB}, "=SUM(XLOOKUP(2,D1:D3,OFFSET(A1,0,0,3,1)))");
  Formula(wb, {1U, kB}, "=SUM(INDEX(OFFSET(A1,0,0,3,1),2))");
  Formula(wb, {2U, kB}, "=SUM(TAKE(DROP(OFFSET(A1,0,0,3,1),1),1))");
  Recalc(wb);
  ExpectNumberAt(wb, {0U, kB}, 20.0, "XLOOKUP over OFFSET");
  ExpectNumberAt(wb, {1U, kB}, 20.0, "INDEX over OFFSET");
  ExpectNumberAt(wb, {2U, kB}, 20.0, "TAKE / DROP over OFFSET");
  Number(wb, {1U, kA}, 25.0);
  Recalc(wb);
  ExpectNumberAt(wb, {0U, kB}, 25.0, "XLOOKUP over OFFSET");
  ExpectNumberAt(wb, {1U, kB}, 25.0, "INDEX over OFFSET");
  ExpectNumberAt(wb, {2U, kB}, 25.0, "TAKE / DROP over OFFSET");
}

// After OFFSET's target moves past the static precedents, a cell only the
// derived slice of the new target names still recalcs its readers, in a
// viewport-bounded recalc and in a full one.
TEST(DynamicReferenceRecalc, ReferencesDerivedFromAMovedOffsetRecalcTheirReaders) {
  Workbook wb = Workbook::create();
  for (std::uint32_t r = 0; r < 6U; ++r) {
    Number(wb, {r, kA}, 10.0 * (r + 1U));
  }
  Number(wb, {0U, kD}, 1.0);
  Number(wb, {1U, kD}, 2.0);
  Number(wb, {2U, kD}, 3.0);
  Number(wb, {0U, kE}, 0.0);
  Formula(wb, {0U, kB}, "=SUM(XLOOKUP(2,D1:D3,OFFSET(A1,E1,0,3,1)))");
  Formula(wb, {1U, kB}, "=SUM(INDEX(OFFSET(A1,E1,0,3,1),2))");
  Formula(wb, {2U, kB}, "=SUM(TAKE(DROP(OFFSET(A1,E1,0,3,1),1),1))");
  Recalc(wb);
  Number(wb, {0U, kE}, 3.0);
  Recalc(wb);
  ExpectNumberAt(wb, {0U, kB}, 50.0, "XLOOKUP over moved OFFSET");
  ExpectNumberAt(wb, {1U, kB}, 50.0, "INDEX over moved OFFSET");
  ExpectNumberAt(wb, {2U, kB}, 50.0, "TAKE / DROP over moved OFFSET");
  Number(wb, {4U, kA}, 55.0);
  auto stats = wb.partial_recalc(eval::default_registry(), eval::SheetCellRange{0U, 0U, 2U, kB, kB});
  ASSERT_TRUE(static_cast<bool>(stats)) << stats.error().message();
  ExpectNumberAt(wb, {0U, kB}, 55.0, "XLOOKUP, viewport recalc");
  ExpectNumberAt(wb, {1U, kB}, 55.0, "INDEX, viewport recalc");
  ExpectNumberAt(wb, {2U, kB}, 55.0, "TAKE / DROP, viewport recalc");
  Number(wb, {4U, kA}, 56.0);
  Recalc(wb);
  ExpectNumberAt(wb, {0U, kB}, 56.0, "XLOOKUP, full recalc");
  ExpectNumberAt(wb, {1U, kB}, 56.0, "INDEX, full recalc");
  ExpectNumberAt(wb, {2U, kB}, 56.0, "TAKE / DROP, full recalc");
}

TEST(DynamicReferenceRecalc, OffsetChainSettlesInOneRecalc) {
  Workbook wb = Workbook::create();
  Number(wb, {0U, kA}, 1.0);
  for (std::uint32_t row = 1U; row < 100U; ++row) {
    const std::string f = "=OFFSET(A" + std::to_string(row + 1U) + ",-1,0)+1";
    Formula(wb, {row, kA}, f.c_str());
  }
  Recalc(wb);
  ExpectNumberAt(wb, {99U, kA}, 100.0, "A100");
  Number(wb, {0U, kA}, 11.0);
  Recalc(wb);
  ExpectNumberAt(wb, {99U, kA}, 110.0, "A100");
}

TEST(DynamicReferenceRecalc, ReplacingAReaderDropsItsLearnedEdges) {
  Workbook wb = FreshReadBook();
  Recalc(wb);
  const eval::CellNodeId c1{0U, 0U, kC};
  const eval::CellNodeId a6{0U, 5U, kA};
  auto engine_graph = [&]() -> const eval::DepGraph& { return wb.recalc_engine().dep_graph(); };
  EXPECT_TRUE(engine_graph().has_dependency_source(c1, a6, eval::DepGraph::DependencySource::kDynamicReference));
  Number(wb, {0U, kC}, 1.0);
  EXPECT_FALSE(engine_graph().has_dynamic_dependencies(c1));
}

// A LET name bound to OFFSET's reference is read where the formula uses its
// cells, not where it is bound: only the branch that sums them learns edges.
TEST(DynamicReferenceRecalc, LetCarriedOffsetLearnsReadsOnlyInTheTakenBranch) {
  constexpr std::uint32_t kG = 6U;
  Workbook wb = Workbook::create();
  Number(wb, {0U, kB}, 3.0);
  Number(wb, {0U, kD}, 3.0);
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, kG, Value::boolean(false))));
  Formula(wb, {0U, kA}, "=B1*1");
  Formula(wb, {1U, kA}, "=B1*2");
  Formula(wb, {2U, kA}, "=B1*3");
  Formula(wb, {0U, kF}, "=LET(r,OFFSET(A1,0,0,3),IF(G1,SUM(r),ROWS(r)))");
  Recalc(wb);
  const eval::CellNodeId f1{0U, 0U, kF};
  const eval::CellNodeId a2{0U, 1U, kA};
  auto engine_graph = [&]() -> const eval::DepGraph& { return wb.recalc_engine().dep_graph(); };
  ExpectNumberAt(wb, {0U, kF}, 3.0, "F1 ROWS branch");
  EXPECT_FALSE(engine_graph().has_dynamic_dependencies(f1));

  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, kG, Value::boolean(true))));
  Number(wb, {0U, kB}, 4.0);
  auto sum_pass = wb.partial_recalc(eval::default_registry(), eval::SheetCellRange{0U, 0U, 0U, kF, kF});
  ASSERT_TRUE(static_cast<bool>(sum_pass)) << sum_pass.error().message();
  ExpectNumberAt(wb, {0U, kF}, 24.0, "F1 SUM branch");
  EXPECT_TRUE(engine_graph().has_dependency_source(f1, a2, eval::DepGraph::DependencySource::kDynamicReference));

  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, kG, Value::boolean(false))));
  auto rows_pass = wb.partial_recalc(eval::default_registry(), eval::SheetCellRange{0U, 0U, 0U, kF, kF});
  ASSERT_TRUE(static_cast<bool>(rows_pass)) << rows_pass.error().message();
  ExpectNumberAt(wb, {0U, kF}, 3.0, "F1 ROWS branch again");
  EXPECT_FALSE(engine_graph().has_dynamic_dependencies(f1));
}

// `@` over a LET-carried OFFSET reads the one cell it projects to, so recalc
// learns that cell and none of the rest of the rectangle.
TEST(DynamicReferenceRecalc, ImplicitIntersectionOverACarriedOffsetLearnsTheProjectedCell) {
  Workbook wb = Workbook::create();
  Number(wb, {0U, kB}, 3.0);
  Formula(wb, {0U, kA}, "=B1*1");
  Formula(wb, {1U, kA}, "=B1*2");
  Formula(wb, {2U, kA}, "=B1*3");
  Formula(wb, {1U, kF}, "=@LET(r,OFFSET(A1,0,0,3),r)");
  Recalc(wb);
  ExpectNumberAt(wb, {1U, kF}, 6.0, "F2 projects onto A2");
  const eval::CellNodeId f2{0U, 1U, kF};
  const eval::DepGraph& graph = wb.recalc_engine().dep_graph();
  const auto source = eval::DepGraph::DependencySource::kDynamicReference;
  EXPECT_TRUE(graph.has_dependency_source(f2, eval::CellNodeId{0U, 1U, kA}, source));
  EXPECT_FALSE(graph.has_dependency_source(f2, eval::CellNodeId{0U, 0U, kA}, source));
  EXPECT_FALSE(graph.has_dependency_source(f2, eval::CellNodeId{0U, 2U, kA}, source));
}

// A reference bound to a LAMBDA parameter, a helper callback argument or a
// named LAMBDA's parameter stays a reference, so OFFSET inside the body reads
// through it and recalc learns the read; a plain reference argument remains
// a static precedent.
TEST(DynamicReferenceRecalc, ReferenceBoundLambdaParametersRecalc) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("Below5", "=LAMBDA(r,OFFSET(r,5,0))")));
  Number(wb, {0U, kB}, 3.0);
  Formula(wb, {0U, kD}, "=LAMBDA(r,OFFSET(r,5,0))(A1)");
  Formula(wb, {1U, kD}, "=MAP(A1,LAMBDA(r,OFFSET(r,5,0)))");
  Formula(wb, {2U, kD}, "=Below5(A1)");
  Formula(wb, {3U, kD}, "=REDUCE(0,A1,LAMBDA(a,v,OFFSET(v,5,0)))");
  Formula(wb, {4U, kD}, "=LAMBDA(r,LAMBDA(s,OFFSET(s,5,0))(r))(A1)");
  Formula(wb, {5U, kD}, "=LAMBDA(r,r*10)(B1)");
  Formula(wb, {5U, kA}, "=B1*2");
  const char* readers[] = {"LAMBDA(r,OFFSET(r,5,0))(A1)", "MAP(A1,...)", "Below5(A1)", "REDUCE(0,A1,...)",
                           "nested LAMBDA"};
  Recalc(wb);
  for (std::uint32_t row = 0U; row < 5U; ++row) {
    ExpectNumberAt(wb, {row, kD}, 6.0, readers[row]);
  }
  ExpectNumberAt(wb, {5U, kD}, 30.0, "LAMBDA(r,r*10)(B1)");
  const eval::DepGraph& graph = wb.recalc_engine().dep_graph();
  EXPECT_TRUE(graph.has_dependency_source(eval::CellNodeId{0U, 0U, kD}, eval::CellNodeId{0U, 5U, kA},
                                          eval::DepGraph::DependencySource::kDynamicReference));
  EXPECT_TRUE(graph.has_dependency_source(eval::CellNodeId{0U, 5U, kD}, eval::CellNodeId{0U, 0U, kB},
                                          eval::DepGraph::DependencySource::kAuthored));
  Number(wb, {0U, kB}, 4.0);
  Recalc(wb);
  for (std::uint32_t row = 0U; row < 5U; ++row) {
    ExpectNumberAt(wb, {row, kD}, 8.0, readers[row]);
  }
  ExpectNumberAt(wb, {5U, kD}, 40.0, "LAMBDA(r,r*10)(B1)");
}

// A helper's callback is invoked, so the cells its body reads are
// precedents whether the lambda is written inline, bound by LET or named.
TEST(DynamicReferenceRecalc, HelperCallbackBodyReadsRecalc) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("TimesB1", "=LAMBDA(x,x*$B$1)")));
  Number(wb, {0U, kA}, 1.0);
  Number(wb, {0U, kB}, 3.0);
  Formula(wb, {0U, kD}, "=MAP(A1,LAMBDA(x,x*B1))");
  Formula(wb, {1U, kD}, "=LET(f,LAMBDA(x,x*B1),MAP(A1,f))");
  Formula(wb, {2U, kD}, "=MAP(A1,TimesB1)");
  Formula(wb, {3U, kD}, "=REDUCE(0,A1,LAMBDA(a,v,v*B1))");
  Recalc(wb);
  for (std::uint32_t row = 0U; row < 4U; ++row) {
    ExpectNumberAt(wb, {row, kD}, 3.0, "callback reads B1");
  }
  Number(wb, {0U, kB}, 5.0);
  Recalc(wb);
  for (std::uint32_t row = 0U; row < 4U; ++row) {
    ExpectNumberAt(wb, {row, kD}, 5.0, "callback reads B1");
  }
}

// A helper invokes its callback however the lambda is reached, so the cells
// the callback's body reads are precedents when a LET body or a call yields it.
TEST(DynamicReferenceRecalc, ComputedHelperCallbackBodyReadsRecalc) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("Curry", "=LAMBDA(z,LAMBDA(x,x*$B$1))")));
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("LetB1", "=LET(f,LAMBDA(x,x*$B$1),f)")));
  Number(wb, {0U, kA}, 1.0);
  Number(wb, {0U, kB}, 3.0);
  const char* formulas[] = {
      "=MAP(A1,LET(f,LAMBDA(x,x*B1),f))",
      "=MAP(A1,LET(f,LAMBDA(x,x*B1),g,f,g))",
      "=MAP(A1,Curry(0))",
      "=MAP(A1,LAMBDA(z,LAMBDA(x,x*B1))(0))",
      "=MAP(A1,LetB1)",
      "=REDUCE(0,A1,LET(f,LAMBDA(a,v,v*B1),f))",
      "=SUM(BYROW(A1,LET(f,LAMBDA(r,SUM(r)*B1),f)))",
      "=LET(f,LAMBDA(x,x*B1),MAP(A1,LET(g,f,g)))",
  };
  const std::uint32_t count = static_cast<std::uint32_t>(sizeof(formulas) / sizeof(formulas[0]));
  for (std::uint32_t row = 0U; row < count; ++row) {
    Formula(wb, {row, kD}, formulas[row]);
  }
  Recalc(wb);
  for (std::uint32_t row = 0U; row < count; ++row) {
    ExpectNumberAt(wb, {row, kD}, 3.0, formulas[row]);
  }
  Number(wb, {0U, kB}, 5.0);
  Recalc(wb);
  for (std::uint32_t row = 0U; row < count; ++row) {
    ExpectNumberAt(wb, {row, kD}, 5.0, formulas[row]);
  }
  Number(wb, {0U, kA}, 2.0);
  Recalc(wb);
  for (std::uint32_t row = 0U; row < count; ++row) {
    ExpectNumberAt(wb, {row, kD}, 10.0, formulas[row]);
  }
}

// A lambda reached through a computed callee is invoked by the call, so the
// cells its body reads are precedents of the calling formula.
TEST(DynamicReferenceRecalc, ComputedCalleeBodyReadsRecalc) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("TimesB1", "=LAMBDA(x,x*$B$1)")));
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("Curry", "=LAMBDA(z,LAMBDA(x,x*$B$1))")));
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("LetB1", "=LET(f,LAMBDA(x,x*$B$1),f)")));
  Number(wb, {0U, kA}, 1.0);
  Number(wb, {0U, kB}, 3.0);
  const char* formulas[] = {
      "=LAMBDA(z,LAMBDA(x,x*B1))(0)(A1)",
      "=Curry(0)(A1)",
      "=LET(f,LAMBDA(x,x*B1),IF(TRUE,f)(A1))",
      "=LET(f,LAMBDA(x,x*B1),SWITCH(1,1,f)(A1))",
      "=LET(f,LAMBDA(x,x*B1),IFS(TRUE,f)(A1))",
      "=LET(f,LAMBDA(x,x*B1),CHOOSE(1,f)(A1))",
      "=LET(f,LAMBDA(x,x*B1),LET(g,f,g)(A1))",
      "=IF(TRUE,TimesB1)(A1)",
      "=IF(TRUE,LAMBDA(x,x*B1))(A1)",
      "=LET(f,TimesB1,IF(TRUE,f)(A1))",
      "=LET(f,IF(TRUE,LAMBDA(x,x*B1)),f(A1))",
      "=IF(TRUE,LetB1)(A1)",
      "=(LetB1)(A1)",
      "=LetB1(A1)",
  };
  const std::uint32_t count = static_cast<std::uint32_t>(sizeof(formulas) / sizeof(formulas[0]));
  for (std::uint32_t row = 0U; row < count; ++row) {
    Formula(wb, {row, kD}, formulas[row]);
  }
  Recalc(wb);
  for (std::uint32_t row = 0U; row < count; ++row) {
    ExpectNumberAt(wb, {row, kD}, 3.0, formulas[row]);
  }
  Number(wb, {0U, kB}, 5.0);
  Recalc(wb);
  for (std::uint32_t row = 0U; row < count; ++row) {
    ExpectNumberAt(wb, {row, kD}, 5.0, formulas[row]);
  }
}

// With iterative calculation off, a cycle closing through an OFFSET read
// leaves every member -- the static one included -- at the value it showed
// before the recalc, an uncomputed member at 0, and recalculating changes
// nothing. On Mac Excel 365 (A1 `=B1+1`, B1 `=OFFSET(A1,0,0)`).
enum class CycleDriver { kSerial, kParallel };

void RecalcWith(Workbook& wb, CycleDriver driver) {
  if (driver == CycleDriver::kSerial) {
    Recalc(wb);
    return;
  }
  eval::SchedulerConfig cfg;
  cfg.num_threads = 2U;
  const auto done = wb.recalc_parallel(eval::default_registry(), cfg, nullptr);
  EXPECT_TRUE(static_cast<bool>(done)) << done.error().message();
}

void ExpectCycleValues(const Workbook& wb, double a1, double b1, const char* what) {
  ExpectNumberAt(wb, {0U, kA}, a1, what);
  ExpectNumberAt(wb, {0U, kB}, b1, what);
}

class DynamicCycleRecalc : public ::testing::TestWithParam<CycleDriver> {};

TEST_P(DynamicCycleRecalc, ClosingMemberShowsZeroOthersKeepTheirValue) {
  Workbook wb = Workbook::create();
  Formula(wb, {0U, kA}, "=B1+1");
  RecalcWith(wb, GetParam());
  Formula(wb, {0U, kB}, "=OFFSET(A1,0,0)");
  RecalcWith(wb, GetParam());
  ExpectCycleValues(wb, 1.0, 0.0, "S1");
  RecalcWith(wb, GetParam());
  RecalcWith(wb, GetParam());
  ExpectCycleValues(wb, 1.0, 0.0, "S1 recalculated");
}

TEST_P(DynamicCycleRecalc, StaticMemberEnteredLastShowsZero) {
  Workbook wb = Workbook::create();
  Formula(wb, {0U, kB}, "=OFFSET(A1,0,0)");
  RecalcWith(wb, GetParam());
  Formula(wb, {0U, kA}, "=B1+1");
  RecalcWith(wb, GetParam());
  ExpectCycleValues(wb, 0.0, 0.0, "S2");
}

TEST_P(DynamicCycleRecalc, ValueReplacedByFormulaShowsZero) {
  Workbook wb = Workbook::create();
  Number(wb, {0U, kA}, 10.0);
  Formula(wb, {0U, kB}, "=OFFSET(A1,0,0)");
  RecalcWith(wb, GetParam());
  ExpectNumberAt(wb, {0U, kB}, 10.0, "S4 before");
  Formula(wb, {0U, kA}, "=B1+1");
  RecalcWith(wb, GetParam());
  ExpectCycleValues(wb, 0.0, 10.0, "S4");
}

TEST_P(DynamicCycleRecalc, MemberIsNotRecomputedWhenItsOtherInputChanges) {
  Workbook wb = Workbook::create();
  Number(wb, {0U, kC}, 3.0);
  Formula(wb, {0U, kA}, "=B1+C1");
  RecalcWith(wb, GetParam());
  Formula(wb, {0U, kB}, "=OFFSET(A1,0,0)");
  RecalcWith(wb, GetParam());
  ExpectCycleValues(wb, 3.0, 0.0, "S6");
  Number(wb, {0U, kC}, 4.0);
  RecalcWith(wb, GetParam());
  ExpectCycleValues(wb, 3.0, 0.0, "S6 after C1 = 4");
}

INSTANTIATE_TEST_SUITE_P(Drivers, DynamicCycleRecalc, ::testing::Values(CycleDriver::kSerial, CycleDriver::kParallel));

TEST(CycleFreeze, DynamicReaderDownstreamKeepsItsPrior) {
  Workbook wb = Workbook::create();
  Number(wb, {0U, kA}, 10.0);
  Number(wb, {4U, kE}, 1.0);
  Formula(wb, {0U, kD}, "=INDIRECT(\"A\"&E5)");
  Formula(wb, {1U, kA}, "=D1+1");
  Formula(wb, {0U, kE}, "=D1+E5");
  Recalc(wb);
  ExpectNumberAt(wb, {0U, kD}, 10.0, "D1 before the dynamic cycle");
  ExpectNumberAt(wb, {1U, kA}, 11.0, "A2 before the dynamic cycle");
  ExpectNumberAt(wb, {0U, kE}, 11.0, "E1 before the dynamic cycle");

  Number(wb, {4U, kE}, 2.0);
  const eval::RecalcStats stats = Recalc(wb);
  EXPECT_EQ(stats.cycle_cells, 2U);
  ExpectNumberAt(wb, {0U, kD}, 10.0, "D1 frozen value");
  ExpectNumberAt(wb, {1U, kA}, 11.0, "A2 frozen value");
  // A computed E1 would be 12.
  ExpectNumberAt(wb, {0U, kE}, 11.0, "E1 frozen value");
  const std::vector<eval::CellNodeId> marks = CycleMarks(wb);
  EXPECT_TRUE(HasCycleMark(marks, eval::CellNodeId{0U, 0U, kD}));
  EXPECT_TRUE(HasCycleMark(marks, eval::CellNodeId{0U, 1U, kA}));
  EXPECT_TRUE(HasCycleMark(marks, eval::CellNodeId{0U, 0U, kE}));
}

TEST(CycleFreeze, DynamicCycleKeepsTheSpillBlockOfItsMember) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 2U, Value::boolean(false))));
  Formula(wb, {0U, kB}, "=SEQUENCE(2)+IF(C1,OFFSET(B1,0,0),0)");
  Recalc(wb);
  const SpillRegion* initial = wb.sheet(0U).spill_region_at_anchor(0U, kB);
  ASSERT_NE(initial, nullptr);
  EXPECT_EQ(initial->rows, 2U);
  ExpectNumberAt(wb, {0U, kB}, 1.0, "B1 initial anchor");
  ExpectNumberAt(wb, {1U, kB}, 2.0, "B2 initial spill cell");

  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 2U, Value::boolean(true))));
  const eval::RecalcStats stats = Recalc(wb);
  EXPECT_EQ(stats.cycle_cells, 1U);
  const SpillRegion* frozen = wb.sheet(0U).spill_region_at_anchor(0U, kB);
  ASSERT_NE(frozen, nullptr);
  EXPECT_EQ(frozen->rows, 2U);
  ExpectNumberAt(wb, {0U, kB}, 1.0, "B1 frozen anchor");
  ExpectNumberAt(wb, {1U, kB}, 2.0, "B2 frozen spill cell");
  EXPECT_TRUE(HasCycleMark(CycleMarks(wb), eval::CellNodeId{0U, 0U, kB}));
}

struct TargetFunctionState {
  std::string_view target = "G1";
};

eval::HostCallOutcome ReturnTarget(eval::HostCall& call, void* user_data) {
  const auto& state = *static_cast<TargetFunctionState*>(user_data);
  const auto result = call.set_result_value(Value::text(state.target));
  return result ? eval::HostCallOutcome::kOk : eval::HostCallOutcome::kFailed;
}

TEST(CycleFreeze, CellFirstDirtiedInALaterWaveKeepsItsPrior) {
  Workbook wb = Workbook::create();
  TargetFunctionState target;
  eval::HostFunctionSpec spec;
  spec.name = "TARGETFN";
  spec.callback = &ReturnTarget;
  spec.user_data = &target;
  ASSERT_TRUE(static_cast<bool>(wb.add_host_function(std::move(spec))));
  Number(wb, {0U, 6U}, 1.0);
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, kF, Value::boolean(true))));
  // Of two new spills over one cell the first evaluated wins, so B1 spills before A2 is entered.
  Formula(wb, {0U, kB}, "=IF(F1,SEQUENCE(3),0)");
  Recalc(wb);
  Formula(wb, {1U, kA}, "=SEQUENCE(1,3)+INDIRECT(TARGETFN())");
  Formula(wb, {1U, kD}, "=IFERROR(A2,5)");
  Formula(wb, {1U, kE}, "=D2+1");
  Recalc(wb);
  const Value blocked = At_(wb, {1U, kA});
  ASSERT_TRUE(blocked.is_error()) << blocked.debug_to_string();
  EXPECT_EQ(blocked.as_error(), ErrorCode::Spill);
  ExpectNumberAt(wb, {1U, kD}, 5.0, "D2 before the blocker is released");
  ExpectNumberAt(wb, {1U, kE}, 6.0, "E2 before the blocker is released");

  target.target = "E2";
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, kF, Value::boolean(false))));
  const eval::RecalcStats stats = Recalc(wb);
  EXPECT_EQ(stats.cycle_cells, 3U);
  const Value restored = At_(wb, {1U, kA});
  ASSERT_TRUE(restored.is_error()) << restored.debug_to_string();
  EXPECT_EQ(restored.as_error(), ErrorCode::Spill);
  ExpectNumberAt(wb, {1U, kD}, 5.0, "D2 prior value");
  ExpectNumberAt(wb, {1U, kE}, 6.0, "E2 prior value");
  const std::vector<eval::CellNodeId> marks = CycleMarks(wb);
  EXPECT_TRUE(HasCycleMark(marks, eval::CellNodeId{0U, 1U, kA}));
  EXPECT_TRUE(HasCycleMark(marks, eval::CellNodeId{0U, 1U, kD}));
  EXPECT_TRUE(HasCycleMark(marks, eval::CellNodeId{0U, 1U, kE}));
}

TEST(CycleFreeze, CycleClosedBySpillInALaterWaveHasNoPrior) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 7U, Value::boolean(true))));
  // C1's spill blocks B2 until H1 turns false; B2's spill then covers C2, which A2 reads.
  Formula(wb, {0U, kC}, "=IF(H1,SEQUENCE(3),0)");
  Recalc(wb);
  Formula(wb, {1U, kA}, "=C2+1");
  Formula(wb, {1U, kB}, "=SEQUENCE(1,2)+A2*0");
  Formula(wb, {1U, kD}, "=A2+10");
  Recalc(wb);
  ExpectNumberAt(wb, {1U, kA}, 3.0, "A2 before the cycle");
  ExpectNumberAt(wb, {1U, kD}, 13.0, "D2 before the cycle");

  // A2 and D2 commit in the first wave; the cycle through B2's spill closes in the wave that follows, so they
  // have no value from before the recalc and freeze at 0.
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 7U, Value::boolean(false))));
  const eval::RecalcStats stats = Recalc(wb);
  EXPECT_EQ(stats.cycle_cells, 2U);
  ExpectNumberAt(wb, {1U, kA}, 0.0, "A2 frozen value");
  ExpectNumberAt(wb, {1U, kB}, 0.0, "B2 frozen value");
  ExpectNumberAt(wb, {1U, kD}, 0.0, "D2 frozen value");
  EXPECT_TRUE(At_(wb, {1U, kC}).is_blank());
  EXPECT_EQ(CycleMarks(wb), (std::vector<eval::CellNodeId>{{0U, 1U, kA}, {0U, 1U, kB}, {0U, 1U, kD}}));
}

TEST(CycleReaders, DynamicReaderEvaluatedBeforeTheClosureIsJudgedAgain) {
  Workbook wb = Workbook::create();
  Number(wb, {0U, 6U}, 6.0);
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, kB, Value::text("G1"))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 7U, Value::boolean(true))));
  Formula(wb, {0U, kA}, "=INDIRECT(B1)+1");
  // C1's spill blocks B2 until H1 turns false; F1 reads itself only once B2 spills.
  Formula(wb, {0U, kC}, "=IF(H1,SEQUENCE(3),0)");
  Recalc(wb);
  Formula(wb, {1U, kB}, "=SEQUENCE(1,2)");
  Formula(wb, {0U, kF}, "=IF(ISERROR(B2),3,F1+1)");
  Recalc(wb);
  ExpectNumberAt(wb, {0U, kA}, 7.0, "A1 before the cycle");
  ExpectNumberAt(wb, {0U, kF}, 3.0, "F1 before the cycle");
  EXPECT_TRUE(CycleMarks(wb).empty());

  // A1 reads F1 (3) in the first wave; F1 closes its cycle in the release wave that follows.
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, kB, Value::text("F1"))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 7U, Value::boolean(false))));
  const eval::RecalcStats stats = Recalc(wb);
  EXPECT_EQ(stats.cycle_cells, 1U);
  ExpectNumberAt(wb, {0U, kA}, 7.0, "A1 frozen value");
  ExpectNumberAt(wb, {0U, kF}, 3.0, "F1 frozen value");
  EXPECT_EQ(CycleMarks(wb), (std::vector<eval::CellNodeId>{{0U, 0U, kA}, {0U, 0U, kF}}));
}

struct CallCountState {
  std::size_t calls = 0U;
};

eval::HostCallOutcome CountCall(eval::HostCall& call, void* user_data) {
  ++static_cast<CallCountState*>(user_data)->calls;
  const auto result = call.set_result_value(Value::number(0.0));
  return result ? eval::HostCallOutcome::kOk : eval::HostCallOutcome::kFailed;
}

TEST(CycleReaders, ReaderFrozenBeforeTheCycleBreaksIsJudgedAgain) {
  Workbook wb = Workbook::create();
  // Manual mode: one recalc is one calculation, so the call count is that calculation's alone.
  wb.set_calc_mode(CalcMode::kManual);
  CallCountState count;
  eval::HostFunctionSpec spec;
  spec.name = "COUNTFN";
  spec.callback = &CountCall;
  spec.user_data = &count;
  ASSERT_TRUE(static_cast<bool>(wb.add_host_function(std::move(spec))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, kF, Value::boolean(true))));
  // C1's spill blocks B2 until F1 turns false; B1 reads A1 only while B2 is an error.
  Formula(wb, {0U, kC}, "=IF(F1,SEQUENCE(3),0)");
  Recalc(wb);
  Formula(wb, {1U, kB}, "=SEQUENCE(1,2)");
  Formula(wb, {0U, kA}, "=B1+1");
  Formula(wb, {0U, kB}, "=IF(ISERROR(B2),A1+1,5)");
  Recalc(wb);
  EXPECT_EQ(CycleMarks(wb), (std::vector<eval::CellNodeId>{{0U, 0U, kA}, {0U, 0U, kB}}));

  // D1 reads A1 in the first wave while A1 is a member; the cycle breaks in the release wave that follows.
  Formula(wb, {0U, kD}, "=INDIRECT(\"A1\")+COUNTFN()");
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, kF, Value::boolean(false))));
  const eval::RecalcStats stats = Recalc(wb);
  EXPECT_EQ(stats.cycle_cells, 0U);
  EXPECT_EQ(count.calls, 2U);
  ExpectNumberAt(wb, {0U, kB}, 5.0, "B1 after the cycle breaks");
  ExpectNumberAt(wb, {0U, kA}, 6.0, "A1 after the cycle breaks");
  ExpectNumberAt(wb, {0U, kD}, 6.0, "D1 judged again");
  EXPECT_TRUE(CycleMarks(wb).empty());
}

// Excel judges circularity by what evaluation reads: a formula whose only
// path back to its own cell sits in a branch never taken is not circular.
// On Mac Excel 365 with each formula in A1.
TEST(ReadCircularity, BranchNotTakenIsNotCircular) {
  struct Case {
    const char* formula;
    double want;
  };
  const Case cases[] = {
      {"=LET(r,A1,IF(FALSE,r,ROW(r)))", 1.0},
      {"=IF(FALSE,A1,5)", 5.0},
      {"=IF(FALSE,A1+1,3)", 3.0},
      {"=CHOOSE(2,A1,7)", 7.0},
      {"=IFS(FALSE,A1,TRUE,8)", 8.0},
      {"=SWITCH(2,1,A1,2,9)", 9.0},
      {"=IFERROR(5,A1)", 5.0},
      {"=IFNA(5,A1)", 5.0},
      {"=IF(B1>0,A1,5)", 5.0},
      {"=XLOOKUP(1,{1},{6},A1)", 6.0},
      // Reads Excel does not count: formula text, formula-ness and
      // phonetic text.
      {"=LEN(FORMULATEXT(A1))", 21.0},
      {"=IF(ISFORMULA(A1),7,8)", 7.0},
      {"=LEN(PHONETIC(A1))+100", 100.0},
  };
  for (const Case& c : cases) {
    Workbook wb = Workbook::create();
    if (std::string_view(c.formula).find("PHONETIC") != std::string_view::npos) {
      wb.set_excel_profile(mac_365_ja_jp_profile());
    }
    Formula(wb, {0U, kA}, c.formula);
    EXPECT_EQ(Recalc(wb).cycle_cells, 0U) << c.formula;
    ExpectNumberAt(wb, {0U, kA}, c.want, c.formula);
  }
}

// A lambda in a callee's untaken branch adds a precedent but is never called,
// so reading the formula's own cell there is no cycle; the called one is.
TEST(ReadCircularity, CalleeLambdaReadsCountOnlyWhenCalled) {
  struct Case {
    const char* formula;
    bool circular;
  };
  const Case cases[] = {
      {"=IF(FALSE,LAMBDA(x,A1),LAMBDA(x,5))(0)", false},
      {"=CHOOSE(2,LAMBDA(x,A1),LAMBDA(x,5))(0)", false},
      {"=LAMBDA(z,IF(FALSE,LAMBDA(x,A1),LAMBDA(x,5)))(0)(0)", false},
      {"=OwnOrFive(0)", false},
      {"=(OwnOrFive)(0)", false},
      {"=IF(TRUE,LAMBDA(x,A1),LAMBDA(x,5))(0)", true},
      {"=LAMBDA(z,LAMBDA(x,A1+1))(0)(0)", true},
  };
  for (const Case& c : cases) {
    Workbook wb = Workbook::create();
    ASSERT_TRUE(
        static_cast<bool>(wb.set_defined_name("OwnOrFive", "=LET(f,LAMBDA(x,A1),g,LAMBDA(x,5),IF(FALSE,f,g))")));
    Formula(wb, {0U, kA}, c.formula);
    const eval::RecalcStats stats = Recalc(wb);
    if (c.circular) {
      EXPECT_GT(stats.cycle_cells, 0U) << c.formula;
    } else {
      EXPECT_EQ(stats.cycle_cells, 0U) << c.formula;
      ExpectNumberAt(wb, {0U, kA}, 5.0, c.formula);
    }
  }
}

TEST(ReadCircularity, ReadingTheOwnCellStaysCircular) {
  const char* formulas[] = {
      "=A1+1",
      "=IF(TRUE,A1,5)",
      "=CHOOSE(1,A1,7)",
      "=AND(FALSE,A1)",
      "=OR(TRUE,A1)",
      "=LET(x,A1+1,5)",
      "=LAMBDA(x,5)(A1+1)",
      "=SUM(A1:A3)",
      "=COUNTIF(A1:A3,1)",
      "=VLOOKUP(1,A1:B3,2,0)",
      "=SUMPRODUCT(A1:A3)",
      "=MATCH(1,A1:A3,0)",
      "=AVERAGE(A1:A3)",
      "=XLOOKUP(1,A1:A3,B1:B3)",
      "=SUMIF(A1:A3,\">0\")",
      "=MAX(A:A)",
      "=IF(ISBLANK(A1),7,8)",
      "=IF(ISNUMBER(A1),7,8)",
      "=N(A1)+100",
  };
  for (const char* f : formulas) {
    Workbook wb = Workbook::create();
    Formula(wb, {0U, kA}, f);
    EXPECT_GT(Recalc(wb).cycle_cells, 0U) << f;
  }
}

// Reading a spill reads its anchor's value: B1 `=SEQUENCE(2)+D1` with D1
// `=SUM(B1#)+100` is circular.
TEST(ReadCircularity, ReadingASpillOfTheComponentIsCircular) {
  Workbook wb = Workbook::create();
  Formula(wb, {0U, kB}, "=SEQUENCE(2)+D1");
  Formula(wb, {0U, kD}, "=SUM(B1#)+100");
  EXPECT_GT(Recalc(wb).cycle_cells, 0U);
}

// A1 `=IF(FALSE,B1,1)`, B1 `=A1+1`: a static cycle whose reads run one way,
// so both cells compute (Excel: 1 and 2), under either recalc driver and
// whichever cell was entered last.
TEST_P(DynamicCycleRecalc, StaticCycleWithOneWayReadsComputes) {
  for (const bool a_first : {true, false}) {
    Workbook wb = Workbook::create();
    if (a_first) {
      Formula(wb, {0U, kA}, "=IF(FALSE,B1,1)");
      Formula(wb, {0U, kB}, "=A1+1");
    } else {
      Formula(wb, {0U, kB}, "=A1+1");
      Formula(wb, {0U, kA}, "=IF(FALSE,B1,1)");
    }
    RecalcWith(wb, GetParam());
    ExpectCycleValues(wb, 1.0, 2.0, a_first ? "A1 first" : "B1 first");
  }
}

// Once the branch back to A1 is taken, the cycle is real and the cell keeps
// its prior value.
TEST(ReadCircularity, VerdictFollowsTheBranchTaken) {
  Workbook wb = Workbook::create();
  Number(wb, {0U, kB}, 0.0);
  Formula(wb, {0U, kA}, "=IF(B1>0,A1+1,5)");
  EXPECT_EQ(Recalc(wb).cycle_cells, 0U);
  ExpectNumberAt(wb, {0U, kA}, 5.0, "B1 = 0");
  Number(wb, {0U, kB}, 1.0);
  EXPECT_GT(Recalc(wb).cycle_cells, 0U);
  Number(wb, {0U, kB}, 0.0);
  EXPECT_EQ(Recalc(wb).cycle_cells, 0U);
  ExpectNumberAt(wb, {0U, kA}, 5.0, "B1 back to 0");
}

TEST(ReadCircularity, IterativeCalcStillSolvesTheComponent) {
  IterativeOptions opts;
  opts.enabled = true;
  Workbook wb = Workbook::create();
  wb.set_iterative_options(opts);
  Formula(wb, {0U, kA}, "=IF(FALSE,A1,5)");
  Recalc(wb);
  ExpectNumberAt(wb, {0U, kA}, 5.0, "IF(FALSE,A1,5)");
}

// A wave's commit ordinals are indexed only when first asked for; a cell
// committed twice reports its later ordinal, an uncommitted one none, and a
// cleared wave forgets them all.
TEST(DynamicReadLogCommits, LaterCommitOfACellWinsAndAClearedWaveForgetsIt) {
  Workbook wb = Workbook::create();
  const eval::RecalcEngine& engine = wb.recalc_engine();
  eval::VolatileTracker volatiles;
  eval::DynamicReadLog log(wb, volatiles, engine.dep_graph());
  const eval::CellNodeId a1{0U, 0U, kA};
  const eval::CellNodeId b1{0U, 0U, kB};
  log.note_commit(a1, 3U);
  log.note_commit(b1, 4U);
  log.note_commit(a1, 7U);
  EXPECT_EQ(log.commit_ordinal(a1), std::optional<std::uint64_t>{7U});
  EXPECT_EQ(log.commit_ordinal(b1), std::optional<std::uint64_t>{4U});
  EXPECT_FALSE(log.commit_ordinal(eval::CellNodeId{0U, 1U, kA}).has_value());

  log.clear_wave();
  EXPECT_FALSE(log.commit_ordinal(a1).has_value());
  log.clear_wave();
  log.note_commit(b1, 9U);
  EXPECT_EQ(log.commit_ordinal(b1), std::optional<std::uint64_t>{9U});
}

// ISFORMULA and FORMULATEXT read a cell's formula, never its value: no
// route to their own cell is circular, and a formula edit at the target
// wakes them. Mac Excel 365 16.118, each formula in A1.
void ExpectTextAt(const Workbook& wb, std::size_t sheet, At at, std::string_view want, const char* what) {
  const Value v = wb.sheet(sheet).resolve_cell_value(at.row, at.col);
  ASSERT_TRUE(v.is_text()) << what << " -> " << v.debug_to_string();
  EXPECT_EQ(v.as_text(), want) << what;
}

void ExpectBoolAt(const Workbook& wb, At at, bool want, const char* what) {
  const Value v = At_(wb, at);
  ASSERT_TRUE(v.is_boolean()) << what << " -> " << v.debug_to_string();
  EXPECT_EQ(v.as_boolean(), want) << what;
}

void ExpectNaAt(const Workbook& wb, At at, const char* what) {
  const Value v = At_(wb, at);
  ASSERT_TRUE(v.is_error()) << what << " -> " << v.debug_to_string();
  EXPECT_EQ(v.as_error(), ErrorCode::NA) << what;
}

TEST(FormulaReaders, OwnCellByAnyRouteIsNotCircular) {
  const char* formulas[] = {
      "=IF(ISFORMULA(A1),7,8)",
      "=IF(ISFORMULA(INDIRECT(\"A1\")),7,8)",
      "=IF(ISFORMULA(OFFSET(A1,0,0)),7,8)",
      "=IF(ISFORMULA(self_A1),7,8)",
      "=LET(r,A1,IF(ISFORMULA(r),7,8))",
      "=LEN(FORMULATEXT(A1))",
      "=LEN(FORMULATEXT(INDIRECT(\"A1\")))",
      "=LEN(FORMULATEXT(OFFSET(A1,0,0)))",
      "=LEN(FORMULATEXT(self_A1))",
  };
  for (const char* f : formulas) {
    Workbook wb = Workbook::create();
    ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("self_A1", "=Sheet1!$A$1")));
    Formula(wb, {0U, kA}, f);
    EXPECT_EQ(Recalc(wb).cycle_cells, 0U) << f;
    const double want = std::string_view(f).find("LEN") != std::string_view::npos
                            ? static_cast<double>(std::string_view(f).size())
                            : 7.0;
    ExpectNumberAt(wb, {0U, kA}, want, f);
  }
}

TEST(FormulaReaders, TwoCellLoopThroughAReaderIsNotCircular) {
  const char* readers[] = {"=IF(ISFORMULA(B1),7,8)", "=IF(ISFORMULA(INDIRECT(\"B1\")),7,8)"};
  for (const char* f : readers) {
    Workbook wb = Workbook::create();
    Formula(wb, {0U, kA}, f);
    Formula(wb, {0U, kB}, "=A1+1");
    EXPECT_EQ(Recalc(wb).cycle_cells, 0U) << f;
    ExpectNumberAt(wb, {0U, kA}, 7.0, f);
    ExpectNumberAt(wb, {0U, kB}, 8.0, f);
  }
}

// D5..D8 targets read statically, through INDIRECT and through a name; each
// reader follows the target's formula edits at once.
TEST(FormulaReaders, TargetFormulaEditsWakeEveryRoute) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("tgt", "=Sheet1!$D$8")));
  Formula(wb, {4U, kD}, "=1+1");
  Formula(wb, {4U, kF}, "=FORMULATEXT(D5)");
  Formula(wb, {5U, kD}, "=1");
  Formula(wb, {5U, kF}, "=ISFORMULA(D6)");
  Formula(wb, {6U, kD}, "=1");
  Formula(wb, {6U, kF}, "=ISFORMULA(INDIRECT(\"D7\"))");
  Formula(wb, {7U, kD}, "=1");
  Formula(wb, {7U, kF}, "=ISFORMULA(tgt)");
  Recalc(wb);
  ExpectTextAt(wb, 0U, {4U, kF}, "=1+1", "FORMULATEXT before");
  Formula(wb, {4U, kD}, "=2+2");
  Recalc(wb);
  ExpectTextAt(wb, 0U, {4U, kF}, "=2+2", "FORMULATEXT after the edit");
  for (std::uint32_t row = 5U; row <= 7U; ++row) {
    Number(wb, {row, kD}, 5.0);
  }
  Recalc(wb);
  ExpectBoolAt(wb, {5U, kF}, false, "static, constant");
  ExpectBoolAt(wb, {6U, kF}, false, "INDIRECT, constant");
  ExpectBoolAt(wb, {7U, kF}, false, "name, constant");
  for (std::uint32_t row = 5U; row <= 7U; ++row) {
    Formula(wb, {row, kD}, "=3");
  }
  Recalc(wb);
  ExpectBoolAt(wb, {5U, kF}, true, "static, formula again");
  ExpectBoolAt(wb, {6U, kF}, true, "INDIRECT, formula again");
  ExpectBoolAt(wb, {7U, kF}, true, "name, formula again");
}

TEST(FormulaReaders, MovedIndirectTargetFollowsTheNewCell) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_text(0U, 0U, 23U, "D11")));
  Formula(wb, {10U, kD}, "=5");
  Formula(wb, {11U, kD}, "=7");
  Formula(wb, {10U, kF}, "=FORMULATEXT(INDIRECT(X1))");
  Recalc(wb);
  ExpectTextAt(wb, 0U, {10U, kF}, "=5", "first target");
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_text(0U, 0U, 23U, "D12")));
  Recalc(wb);
  ExpectTextAt(wb, 0U, {10U, kF}, "=7", "moved target");
  Formula(wb, {10U, kD}, "=6");
  Recalc(wb);
  ExpectTextAt(wb, 0U, {10U, kF}, "=7", "old target edited");
  Formula(wb, {11U, kD}, "=8");
  Recalc(wb);
  ExpectTextAt(wb, 0U, {10U, kF}, "=8", "new target edited");
}

TEST(FormulaReaders, RetargetedNameFollowsTheNewCell) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("nm", "=Sheet1!$D$13")));
  Number(wb, {12U, kD}, 1.0);
  Formula(wb, {13U, kD}, "=1");
  Formula(wb, {12U, kF}, "=ISFORMULA(nm)");
  Formula(wb, {13U, kF}, "=FORMULATEXT(nm)");
  Recalc(wb);
  ExpectBoolAt(wb, {12U, kF}, false, "D13 constant");
  ExpectNaAt(wb, {13U, kF}, "D13 constant");
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("nm", "=Sheet1!$D$14")));
  Recalc(wb);
  ExpectBoolAt(wb, {12U, kF}, true, "retargeted");
  ExpectTextAt(wb, 0U, {13U, kF}, "=1", "retargeted");
  Formula(wb, {13U, kD}, "=2");
  Recalc(wb);
  ExpectTextAt(wb, 0U, {13U, kF}, "=2", "new target edited");
  Formula(wb, {12U, kD}, "=5");
  Recalc(wb);
  ExpectTextAt(wb, 0U, {13U, kF}, "=2", "old target edited");
}

// A dynamic spill's cells and a blocked spill's area hold no formula; a
// blocked anchor keeps its own.
TEST(FormulaReaders, SpillCellsReadAsNoFormula) {
  Workbook wb = Workbook::create();
  Formula(wb, {0U, kA}, "=SEQUENCE(3)");
  Formula(wb, {0U, kC}, "=ISFORMULA(A2)");
  Formula(wb, {1U, kC}, "=FORMULATEXT(A2)");
  Formula(wb, {2U, kC}, "=ISFORMULA(A1)");
  Number(wb, {12U, kA}, 1.0);
  Formula(wb, {10U, kA}, "=SEQUENCE(3)");
  Formula(wb, {10U, kC}, "=ISFORMULA(A11)");
  Formula(wb, {11U, kC}, "=FORMULATEXT(A11)");
  Formula(wb, {12U, kC}, "=ISFORMULA(A12)");
  Formula(wb, {13U, kC}, "=FORMULATEXT(A12)");
  Number(wb, {0U, kE}, 2.0);
  Formula(wb, {20U, kA}, "=SEQUENCE(E1)");
  Formula(wb, {20U, kC}, "=ISFORMULA(A23)");
  Formula(wb, {30U, kA}, "=SEQUENCE(1+ISFORMULA(A32))");
  EXPECT_EQ(Recalc(wb).cycle_cells, 0U);
  ExpectBoolAt(wb, {0U, kC}, false, "spill child");
  ExpectNaAt(wb, {1U, kC}, "spill child");
  ExpectBoolAt(wb, {2U, kC}, true, "spill anchor");
  ExpectBoolAt(wb, {10U, kC}, true, "blocked anchor");
  ExpectTextAt(wb, 0U, {11U, kC}, "=SEQUENCE(3)", "blocked anchor");
  ExpectBoolAt(wb, {12U, kC}, false, "blocked area");
  ExpectNaAt(wb, {13U, kC}, "blocked area");
  Number(wb, {0U, kE}, 4.0);
  Recalc(wb);
  ExpectNumberAt(wb, {22U, kA}, 3.0, "grown spill");
  ExpectBoolAt(wb, {20U, kC}, false, "cell the spill grew over");
  ExpectNumberAt(wb, {30U, kA}, 1.0, "self-sized spill");
  EXPECT_TRUE(At_(wb, {31U, kA}).is_blank());
}

// Every member of a legacy array block reads as the block's formula, so
// entering, growing, replacing or clearing the block through its anchor wakes
// the readers of all its cells, not the anchor's alone.
TEST(FormulaReaders, LegacyArrayBlockWakesTheReadersOfEveryMember) {
  Workbook wb = Workbook::create();
  for (std::uint32_t r = 0U; r < 4U; ++r) {
    const std::string reader = "=ISFORMULA(A" + std::to_string(r + 1U) + ")";
    Formula(wb, {r, kC}, reader.c_str());
  }
  Formula(wb, {1U, kD}, "=FORMULATEXT(A2)");
  Recalc(wb);
  ExpectBoolAt(wb, {1U, kC}, false, "before the block");
  std::uint32_t top = 0U;
  const auto expect_members = [&](std::uint32_t rows, const char* what) {
    for (std::uint32_t r = 0U; r < 4U; ++r) {
      ExpectBoolAt(wb, {top + r, kC}, r < rows, what);
    }
  };
  ASSERT_TRUE(static_cast<bool>(wb.set_array_formula(0U, 0U, kA, 3U, 1U, "=ROW(1:3)")));
  Recalc(wb);
  expect_members(3U, "entered");
  ExpectTextAt(wb, 0U, {1U, kD}, "{=ROW(1:3)}", "entered");
  ASSERT_TRUE(static_cast<bool>(wb.set_array_formula(0U, 0U, kA, 4U, 1U, "=ROW(1:4)")));
  Recalc(wb);
  expect_members(4U, "grown");
  ExpectTextAt(wb, 0U, {1U, kD}, "{=ROW(1:4)}", "grown");
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, kA, Value::blank())));
  Recalc(wb);
  expect_members(0U, "cleared through the anchor");
  ExpectNaAt(wb, {1U, kD}, "cleared through the anchor");
  ASSERT_TRUE(static_cast<bool>(wb.set_array_formula(0U, 1U, kA, 2U, 1U, "=ROW(1:2)")));
  ASSERT_TRUE(static_cast<bool>(wb.set_array_formula(0U, 0U, kA, 4U, 1U, "=7")));
  Recalc(wb);
  expect_members(4U, "inner block replaced by a larger one");
  ASSERT_TRUE(static_cast<bool>(wb.insert_rows(0U, 0U, 10U)));
  top = 10U;
  Recalc(wb);
  expect_members(4U, "moved by a row insert");
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, top, kA, Value::blank())));
  Recalc(wb);
  expect_members(0U, "moved block cleared through its anchor");
}

// A sheet rename and a row insert wake the reader of a rewritten formula at
// once. A table rename respells it and dirties nothing, so the reader shows
// the old text until the next calculation, as in Excel.
TEST(FormulaReaders, SheetRenameAndRowInsertWakeTheReader) {
  Workbook wb = Workbook::create();
  wb.add_sheet("Sheet2");
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(1U, 0U, 0U, Value::number(1.0))));
  Formula(wb, {19U, kD}, "=Sheet2!A1");
  Formula(wb, {19U, kF}, "=FORMULATEXT(D20)");
  Formula(wb, {29U, kD}, "=B40");
  Formula(wb, {29U, kF}, "=FORMULATEXT(D30)");
  Recalc(wb);
  ASSERT_TRUE(static_cast<bool>(wb.rename_sheet(1U, "Data")));
  Recalc(wb);
  ExpectTextAt(wb, 0U, {19U, kF}, "=Data!A1", "sheet rename");
  ASSERT_TRUE(static_cast<bool>(wb.insert_rows(0U, 25U, 1U)));
  Recalc(wb);
  ExpectTextAt(wb, 0U, {30U, kF}, "=B41", "row insert");
}

// A row insert moves a name's target without rewriting the reader's own text;
// the reader follows the moved cell.
TEST(FormulaReaders, NameTargetMovedByRowInsertStaysObserved) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("nm", "=Sheet1!$D$5")));
  Number(wb, {4U, kD}, 1.0);
  Formula(wb, {0U, kF}, "=ISFORMULA(nm)");
  Recalc(wb);
  ExpectBoolAt(wb, {0U, kF}, false, "constant target");
  ASSERT_TRUE(static_cast<bool>(wb.insert_rows(0U, 2U, 1U)));
  Recalc(wb);
  ExpectBoolAt(wb, {0U, kF}, false, "after insert");
  Formula(wb, {5U, kD}, "=1");
  Recalc(wb);
  ExpectBoolAt(wb, {0U, kF}, true, "moved target set to a formula");
  Number(wb, {5U, kD}, 2.0);
  Recalc(wb);
  ExpectBoolAt(wb, {0U, kF}, false, "moved target back to a constant");
}

TEST(FormulaReaders, TableRenameLeavesTheReaderStaleUntilTheNextCalculation) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_text(0U, 0U, 0U, "x")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_text(0U, 0U, 1U, "y")));
  for (std::uint32_t r = 1U; r <= 2U; ++r) {
    Number(wb, {r, kA}, 2.0 * r - 1.0);
    Number(wb, {r, kB}, 2.0 * r);
  }
  TableMetadata table;
  table.sheet_index = 0;
  table.name = "Table1";
  table.display_name = "Table1";
  table.ref = "A1:B3";
  for (const char* column_name : {"x", "y"}) {
    TableColumn column;
    column.name = column_name;
    table.columns.push_back(std::move(column));
  }
  ASSERT_TRUE(wb.add_table(std::move(table)).has_value());
  Formula(wb, {1U, kD}, "=SUM(Table1[x])");
  Formula(wb, {1U, kF}, "=FORMULATEXT(D2)");
  Recalc(wb);
  ExpectTextAt(wb, 0U, {1U, kF}, "=SUM(Table1[x])", "before the rename");
  ASSERT_TRUE(static_cast<bool>(wb.rename_table(0U, "TabB", "TabB")));
  EXPECT_FALSE(wb.has_dirty_cells());
  ExpectTextAt(wb, 0U, {1U, kF}, "=SUM(Table1[x])", "stale after the rename");
  Recalc(wb);
  ExpectNumberAt(wb, {1U, kD}, 4.0, "renamed table");
  ExpectTextAt(wb, 0U, {1U, kF}, "=SUM(TabB[x])", "after the next calculation");
  // A column rename, unlike a table rename, wakes the reader at once.
  ASSERT_TRUE(wb.rename_table_column(0U, 0U, "z").has_value());
  EXPECT_TRUE(wb.has_dirty_cells());
  Recalc(wb);
  ExpectTextAt(wb, 0U, {1U, kF}, "=SUM(TabB[z])", "column rename");
}

// A defined name respelled by redefinition respells its uses; the cells that
// use it are re-registered dirty, so the calculation that follows refreshes a
// FORMULATEXT reader. Unmeasured: the Mac object model cannot rename a name,
// so whether Excel wakes the reader at once waits on a Windows Name.Name
// measurement.
TEST(FormulaReaders, NameRespellRefreshesTheReaderOnTheNextCalculation) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("nm", "=Sheet1!$A$5")));
  Number(wb, {4U, kA}, 3.0);
  Formula(wb, {1U, kD}, "=nm+1");
  Formula(wb, {1U, kF}, "=FORMULATEXT(D2)");
  Recalc(wb);
  ExpectTextAt(wb, 0U, {1U, kF}, "=nm+1", "before the respell");
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("NM", "=Sheet1!$A$5")));
  EXPECT_TRUE(wb.has_dirty_cells());
  ExpectTextAt(wb, 0U, {1U, kF}, "=nm+1", "before the calculation");
  Recalc(wb);
  ExpectNumberAt(wb, {1U, kD}, 4.0, "respelled name");
  ExpectTextAt(wb, 0U, {1U, kF}, "=NM+1", "after the calculation");
}

// The observer index costs no probe while no formula reads ISFORMULA /
// FORMULATEXT, one per edited formula cell once one does, and none once the
// reader is gone.
TEST(FormulaReaders, ObserverProbesOnlyWhileAReaderExists) {
  Workbook wb = Workbook::create();
  for (std::uint32_t row = 0U; row < 50U; ++row) {
    Formula(wb, {row, kA}, "=ROW()");
  }
  Recalc(wb);
  EXPECT_EQ(wb.recalc_engine().observer_lookup_count(), 0U);
  Formula(wb, {0U, kF}, "=ISFORMULA(A1:A50)");
  const std::uint64_t before = wb.recalc_engine().observer_lookup_count();
  for (std::uint32_t row = 0U; row < 50U; ++row) {
    Formula(wb, {row, kA}, "=ROW()+1");
  }
  EXPECT_EQ(wb.recalc_engine().observer_lookup_count() - before, 50U);
  Number(wb, {0U, kF}, 0.0);
  const std::uint64_t cleared = wb.recalc_engine().observer_lookup_count();
  for (std::uint32_t row = 0U; row < 50U; ++row) {
    Formula(wb, {row, kA}, "=ROW()+2");
  }
  EXPECT_EQ(wb.recalc_engine().observer_lookup_count(), cleared);
}

// Deleting a reader's row or sheet leaves no observer behind; deleting the
// target rewrites the reader's reference to #REF!, an error argument.
TEST(FormulaReaders, DeletedReadersAndTargetsLeaveNoObserver) {
  Workbook wb = Workbook::create();
  wb.add_sheet("Sheet2");
  Formula(wb, {0U, kB}, "=1");
  Formula(wb, {4U, kA}, "=ISFORMULA(B1)");
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(1U, 0U, 0U, "=ISFORMULA(Sheet1!B1)")));
  Recalc(wb);
  ASSERT_TRUE(static_cast<bool>(wb.delete_rows(0U, 4U, 1U)));
  ASSERT_TRUE(static_cast<bool>(wb.remove_sheet(1U)));
  const std::uint64_t before = wb.recalc_engine().observer_lookup_count();
  Formula(wb, {0U, kB}, "=2");
  EXPECT_EQ(wb.recalc_engine().observer_lookup_count(), before);

  Formula(wb, {9U, kB}, "=1");
  Formula(wb, {0U, kD}, "=ISFORMULA(B10)");
  Recalc(wb);
  ExpectBoolAt(wb, {0U, kD}, true, "before the delete");
  ASSERT_TRUE(static_cast<bool>(wb.delete_rows(0U, 9U, 1U)));
  Recalc(wb);
  const Value v = At_(wb, {0U, kD});
  EXPECT_TRUE(v.is_error()) << v.debug_to_string();
  EXPECT_EQ(wb.sheet(0).cell_at(0U, kD)->formula_text, "=ISFORMULA(#REF!)");
}

// A data table's cells read as formulas, so adding or removing one wakes the readers of its cells.
TEST(FormulaReaders, AddingAndRemovingADataTableWakesItsReaders) {
  Workbook wb = Workbook::create();
  Formula(wb, {2U, kB}, "=B1*2");
  Number(wb, {3U, kA}, 1.0);
  Number(wb, {4U, kA}, 2.0);
  Formula(wb, {9U, kD}, "=ISFORMULA(B4)");
  Recalc(wb);
  ExpectBoolAt(wb, {9U, kD}, false, "before the table");
  DataTableInput input;
  input.present = true;
  input.row = 0U;
  input.col = kB;
  ASSERT_TRUE(static_cast<bool>(wb.add_data_table(0U, MergeRange{3U, kB, 4U, kB}, DataTableInput{}, input)));
  Recalc(wb);
  ExpectBoolAt(wb, {9U, kD}, true, "with the table");
  ASSERT_TRUE(static_cast<bool>(wb.remove_data_table(0U, 3U, kB)));
  Recalc(wb);
  ExpectBoolAt(wb, {9U, kD}, false, "after the table");
}

// A formula entered over a legacy array's anchor ends the array for the readers of its other cells too.
TEST(FormulaReaders, ReplacingALegacyArrayWakesTheReadersOfItsMembers) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_array_formula(0U, 0U, kA, 3U, 1U, "=E1:E3")));
  Recalc(wb);
  Formula(wb, {0U, kC}, "=ISFORMULA(A3)");
  Recalc(wb);
  ExpectBoolAt(wb, {0U, kC}, true, "array member");
  Formula(wb, {0U, kA}, "=1");
  Recalc(wb);
  ExpectBoolAt(wb, {0U, kC}, false, "after the replacement");
}

// A table growing over a formula writes its header there, which the readers of that formula follow.
TEST(FormulaReaders, ATableHeaderWrittenOverAFormulaWakesItsReaders) {
  Workbook wb = Workbook::create();
  const char* headers[] = {"a", "b", "c"};
  TableMetadata table;
  table.sheet_index = 0U;
  table.name = "T";
  table.display_name = "T";
  table.ref = "A1:C3";
  for (std::uint32_t col = 0U; col < 3U; ++col) {
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, col, Value::text(headers[col]))));
    TableColumn column;
    column.id = col + 1U;
    column.name = headers[col];
    table.columns.push_back(column);
  }
  ASSERT_TRUE(static_cast<bool>(wb.add_table(table)));
  Formula(wb, {0U, kD}, "=1+1");
  Formula(wb, {9U, kF}, "=ISFORMULA(D1)");
  Recalc(wb);
  ExpectBoolAt(wb, {9U, kF}, true, "before the growth");
  const auto growth = wb.plan_table_growth(0U, MergeRange{0U, kD, 0U, kD});
  ASSERT_TRUE(growth.has_value());
  wb.grow_table(*growth);
  Recalc(wb);
  ExpectBoolAt(wb, {9U, kF}, false, "after the growth");
}

}  // namespace
}  // namespace formulon
