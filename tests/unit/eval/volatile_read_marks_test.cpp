// The volatile half of the saved recalculation mark follows what a formula's evaluation reads: a reference-returning
// function counts the cells it resolves to, INDEX with an array index counts none, and the mark moves with edits.
// A plain recalc evaluates the changed cells' readers, the volatile cells and the marked formulas; a full one, all.

#include <cstddef>
#include <cstdint>
#include <string>
#include <unordered_set>
#include <vector>

#include "cell.h"
#include "eval/function_registry.h"
#include "eval/recalc_engine.h"
#include "eval/scheduler.h"
#include "gtest/gtest.h"
#include "io/ooxml_reader.h"
#include "io/ooxml_writer.h"
#include "workbook.h"

namespace formulon {
namespace {

using Marks = std::unordered_set<CellAddress, CellAddressHash>;

void Enter(Workbook& wb, std::uint32_t row, std::uint32_t col, const char* formula) {
  const auto entered = wb.set_cell_formula(0U, row, col, formula);
  ASSERT_TRUE(static_cast<bool>(entered)) << formula;
}

void Number(Workbook& wb, std::uint32_t row, std::uint32_t col, double value) {
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, row, col, Value::number(value))));
}

void Recalc(Workbook& wb) {
  const auto result = wb.recalc(eval::default_registry());
  ASSERT_TRUE(static_cast<bool>(result)) << (result ? "" : result.error().message());
}

void RecalcParallel(Workbook& wb) {
  eval::SchedulerConfig cfg;
  cfg.num_threads = 4U;
  const auto result = wb.recalc_parallel(eval::default_registry(), cfg, nullptr);
  ASSERT_TRUE(static_cast<bool>(result)) << (result ? "" : result.error().message());
}

void RecalcFull(Workbook& wb) {
  const auto result = wb.recalc_full(eval::default_registry());
  ASSERT_TRUE(static_cast<bool>(result)) << (result ? "" : result.error().message());
}

double At(const Workbook& wb, std::uint32_t row, std::uint32_t col) {
  const Value value = wb.sheet(0U).resolve_cell_value(row, col);
  EXPECT_TRUE(value.is_number()) << row << "," << col;
  return value.is_number() ? value.as_number() : 0.0;
}

Marks VolatileMarks(const Workbook& wb) {
  return wb.saved_recalc_marks()[0].volatile_chain;
}

struct Row {
  const char* formula;
  bool ca;
};

// B1:B3 hold 1..3 and B4 is volatile; each row's formula goes to column D, four rows apart so spills never meet.
const std::vector<Row>& Rows() {
  static const std::vector<Row> rows = {
      {"=B4", true},
      {"=XLOOKUP(2,{1;2;3;4},B1:B4)", false},
      {"=XLOOKUP(4,{1;2;3;4},B1:B4)", true},
      {"=XLOOKUP(2,{1;2;3;4},B1:B4)+0", false},
      {"=SUM(XLOOKUP(2,{1;2;3;4},B1:B4))", false},
      {"=TAKE(B1:B4,2)", false},
      {"=SUM(TAKE(B1:B4,2))", false},
      {"=LET(t,TAKE(B1:B4,2),SUM(t))", false},
      {"=SUM(TAKE(B1:B4,-1))", true},
      {"=DROP(B1:B4,2)", true},
      {"=INDEX(B1:B4,4)", true},
      {"=INDEX(B1:B4,2)", false},
      {"=INDEX(B1:B4,{4})", false},
      {"=INDEX(B1:B4,{2;4})", false},
      {"=SUM(INDEX(B1:B4,{4}))", false},
      {"=INDEX((B1:B2,B3:B4),2,1,2)", true},
      {"=INDEX((B1:B2,B3:B4),1,1,2)", false},
      {"=CHOOSE({1;2},B1,B4)", true},
      {"=CHOOSE({1;2},B1,B2)", false},
      {"=SUM(B1:B4)", true},
      {"=ROWS(B1:B4)", false},
      {"=COLUMNS(B4)", false},
  };
  return rows;
}

constexpr std::uint32_t kRowStep = 4U;
constexpr std::uint32_t kFormulaCol = 3U;
constexpr std::uint32_t kReaderCol = 5U;

// Column F reads each row's anchor, so a mark passes on only through a formula that carries one.
void BuildBook(Workbook& wb) {
  Number(wb, 0U, 1U, 1.0);
  Number(wb, 1U, 1U, 2.0);
  Number(wb, 2U, 1U, 3.0);
  Enter(wb, 3U, 1U, "=4+0*NOW()");
  for (std::size_t i = 0; i < Rows().size(); ++i) {
    const auto row = static_cast<std::uint32_t>(i) * kRowStep;
    Enter(wb, row, kFormulaCol, Rows()[i].formula);
    Enter(wb, row, kReaderCol, i == 0U ? "=D1+1" : ("=SUM(D" + std::to_string(row + 1U) + ")").c_str());
  }
}

void ExpectRowMarks(const Marks& marks, std::uint32_t row_offset) {
  EXPECT_EQ(marks.count(CellAddress{3U + row_offset, 1U}), 1U);
  for (std::size_t i = 0; i < Rows().size(); ++i) {
    const std::uint32_t row = static_cast<std::uint32_t>(i) * kRowStep + row_offset;
    EXPECT_EQ(marks.count(CellAddress{row, kFormulaCol}) != 0U, Rows()[i].ca) << Rows()[i].formula;
    EXPECT_EQ(marks.count(CellAddress{row, kReaderCol}) != 0U, Rows()[i].ca) << "reader of " << Rows()[i].formula;
  }
}

TEST(VolatileReadMarks, ResolvedReadsDecideTheMark) {
  Workbook wb = Workbook::create();
  BuildBook(wb);
  Recalc(wb);
  ExpectRowMarks(VolatileMarks(wb), 0U);
}

TEST(VolatileReadMarks, EditMovesTheResolvedCell) {
  Workbook wb = Workbook::create();
  Number(wb, 0U, 1U, 1.0);
  Number(wb, 1U, 1U, 2.0);
  Enter(wb, 1U, 2U, "=2+0*NOW()");
  Number(wb, 0U, 7U, 1.0);
  Enter(wb, 0U, 5U, "=XLOOKUP(H1,{1;2},B1:B2)");
  Recalc(wb);
  EXPECT_EQ(VolatileMarks(wb).count(CellAddress{0U, 5U}), 0U);
  Enter(wb, 1U, 1U, "=C2");
  Number(wb, 0U, 7U, 2.0);
  Recalc(wb);
  EXPECT_EQ(VolatileMarks(wb).count(CellAddress{0U, 5U}), 1U);
  Number(wb, 0U, 7U, 1.0);
  Recalc(wb);
  EXPECT_EQ(VolatileMarks(wb).count(CellAddress{0U, 5U}), 0U);
}

TEST(VolatileReadMarks, ReadMarkMovesWithStructuralEdits) {
  Workbook wb = Workbook::create();
  BuildBook(wb);
  Recalc(wb);
  ASSERT_TRUE(static_cast<bool>(wb.insert_rows(0U, 0U, 2U)));
  Recalc(wb);
  ExpectRowMarks(VolatileMarks(wb), 2U);
  ASSERT_TRUE(static_cast<bool>(wb.delete_rows(0U, 0U, 2U)));
  Recalc(wb);
  ExpectRowMarks(VolatileMarks(wb), 0U);
}

TEST(VolatileReadMarks, ParallelRecalcMatchesSerial) {
  Workbook serial = Workbook::create();
  BuildBook(serial);
  Recalc(serial);
  Workbook parallel = Workbook::create();
  BuildBook(parallel);
  eval::SchedulerConfig cfg;
  cfg.num_threads = 4U;
  ASSERT_TRUE(static_cast<bool>(parallel.recalc_parallel(eval::default_registry(), cfg, nullptr)));
  EXPECT_EQ(VolatileMarks(parallel), VolatileMarks(serial));
  ExpectRowMarks(VolatileMarks(parallel), 0U);
}

TEST(VolatileReadMarks, UnrecalculatedFormulaKeepsTheStaticMark) {
  Workbook wb = Workbook::create();
  BuildBook(wb);
  Recalc(wb);
  Enter(wb, 0U, 9U, "=XLOOKUP(2,{1;2;3;4},B1:B4)");
  EXPECT_EQ(VolatileMarks(wb).count(CellAddress{0U, 9U}), 1U);
  Recalc(wb);
  EXPECT_EQ(VolatileMarks(wb).count(CellAddress{0U, 9U}), 0U);
}

TEST(VolatileReadMarks, BookOpenedForRecalcSavesStaticMarksUntilAPass) {
  Workbook source = Workbook::create();
  BuildBook(source);
  source.mutable_calc_options().full_calc_on_load = true;
  const auto bytes = io::write_ooxml(source);
  ASSERT_TRUE(static_cast<bool>(bytes));
  auto loaded = io::read_ooxml(io::ByteSpan{bytes.value().data(), bytes.value().size()});
  ASSERT_TRUE(static_cast<bool>(loaded));
  Workbook& wb = loaded.value().workbook;
  ASSERT_TRUE(wb.opens_with_recalc());
  // Before any pass the static answer stands: a value reader of B1:B4 is marked whatever it resolves to.
  const Marks before = VolatileMarks(wb);
  for (std::size_t i = 0; i < Rows().size(); ++i) {
    if (Rows()[i].ca) {
      EXPECT_EQ(before.count(CellAddress{static_cast<std::uint32_t>(i) * kRowStep, kFormulaCol}), 1U)
          << Rows()[i].formula;
    }
  }
  EXPECT_EQ(before.count(CellAddress{1U * kRowStep, kFormulaCol}), 1U) << Rows()[1].formula;
  Recalc(wb);
  ExpectRowMarks(VolatileMarks(wb), 0U);
}

TEST(VolatileReadMarks, CycleReaderKeepsItsCycleMark) {
  Workbook wb = Workbook::create();
  Enter(wb, 3U, 1U, "=4+0*NOW()");
  Enter(wb, 0U, 10U, "=L1+1");
  Enter(wb, 0U, 11U, "=K1+1");
  Enter(wb, 0U, 12U, "=K1+B4");
  Recalc(wb);
  const auto marks = wb.saved_recalc_marks()[0];
  EXPECT_EQ(marks.cycle.count(CellAddress{0U, 12U}), 1U);
  EXPECT_EQ(marks.volatile_chain.count(CellAddress{0U, 12U}), 0U);
}

TEST(VolatileReadMarks, TrustedLoadSavesItsLoadedMarksUntilAnEdit) {
  Workbook source = Workbook::create();
  Enter(source, 0U, 0U, "=1+0*NOW()");
  Enter(source, 0U, 1U, "=A1+1");
  Enter(source, 0U, 2U, "=IF(FALSE,A1,1)");
  Recalc(source);
  ASSERT_EQ(VolatileMarks(source), (Marks{CellAddress{0U, 0U}, CellAddress{0U, 1U}}));
  const auto bytes = io::write_ooxml(source);
  ASSERT_TRUE(static_cast<bool>(bytes));
  auto loaded = io::read_ooxml(io::ByteSpan{bytes.value().data(), bytes.value().size()});
  ASSERT_TRUE(static_cast<bool>(loaded));
  Workbook& wb = loaded.value().workbook;
  ASSERT_FALSE(wb.opens_with_recalc());
  // A book trusted at open saves the marks it was loaded with, not the static closure.
  EXPECT_EQ(VolatileMarks(wb), (Marks{CellAddress{0U, 0U}, CellAddress{0U, 1U}}));
  // An unrelated edit leaves them: the unmarked reader is not evaluated by the next pass either.
  Enter(wb, 5U, 5U, "=1");
  EXPECT_EQ(VolatileMarks(wb), (Marks{CellAddress{0U, 0U}, CellAddress{0U, 1U}}));
  Recalc(wb);
  EXPECT_EQ(VolatileMarks(wb), (Marks{CellAddress{0U, 0U}, CellAddress{0U, 1U}}));
}

// B1:B3 hold 1..3 and B4 is =RAND(); D1 reads B4 through an array index, D2 through a scalar one, D3 reads D1.
void BuildClockBook(Workbook& wb) {
  Number(wb, 0U, 1U, 1.0);
  Number(wb, 1U, 1U, 2.0);
  Number(wb, 2U, 1U, 3.0);
  Enter(wb, 3U, 1U, "=RAND()");
  Enter(wb, 0U, 3U, "=INDEX(B1:B4,{4})");
  Enter(wb, 1U, 3U, "=INDEX(B1:B4,4)");
  Enter(wb, 2U, 3U, "=D1+0");
}

TEST(VolatileReadMarks, PlainRecalcLeavesAnUnmarkedReaderOfAVolatile) {
  for (const bool parallel : {false, true}) {
    Workbook wb = Workbook::create();
    BuildClockBook(wb);
    Recalc(wb);
    const double first = At(wb, 3U, 1U);
    EXPECT_EQ(At(wb, 0U, 3U), first);
    if (parallel) {
      RecalcParallel(wb);
    } else {
      Recalc(wb);
    }
    const double second = At(wb, 3U, 1U);
    ASSERT_NE(second, first);
    EXPECT_EQ(At(wb, 1U, 3U), second) << parallel;
    EXPECT_EQ(At(wb, 0U, 3U), first) << parallel;
    EXPECT_EQ(At(wb, 2U, 3U), first) << parallel;
    // An edit elsewhere does not reach it either.
    Number(wb, 9U, 9U, 1.0);
    Recalc(wb);
    EXPECT_EQ(At(wb, 0U, 3U), first) << parallel;
    // A full pass evaluates every formula; the reader takes the new value and stays unmarked.
    RecalcFull(wb);
    const double third = At(wb, 3U, 1U);
    EXPECT_EQ(At(wb, 0U, 3U), third) << parallel;
    EXPECT_EQ(At(wb, 2U, 3U), third) << parallel;
    EXPECT_EQ(VolatileMarks(wb).count(CellAddress{0U, 3U}), 0U);
    EXPECT_EQ(VolatileMarks(wb).count(CellAddress{1U, 3U}), 1U);
  }
}

TEST(VolatileReadMarks, PartialRecalcEvaluatesMarkedFormulasInItsViewportOnly) {
  Workbook wb = Workbook::create();
  BuildClockBook(wb);
  Recalc(wb);
  const double first = At(wb, 3U, 1U);
  eval::SheetCellRange viewport;
  viewport.first_row = 0U;
  viewport.last_row = 2U;
  viewport.first_col = 3U;
  viewport.last_col = 3U;
  ASSERT_TRUE(static_cast<bool>(wb.partial_recalc(eval::default_registry(), viewport)));
  const double second = At(wb, 3U, 1U);
  ASSERT_NE(second, first);
  EXPECT_EQ(At(wb, 1U, 3U), second);
  EXPECT_EQ(At(wb, 0U, 3U), first);
  EXPECT_EQ(At(wb, 2U, 3U), first);
}

TEST(VolatileReadMarks, AReaderJoiningTheChainRecalcsOnEveryPass) {
  Workbook wb = Workbook::create();
  Number(wb, 0U, 1U, 1.0);
  Number(wb, 1U, 1U, 2.0);
  Number(wb, 2U, 1U, 3.0);
  Enter(wb, 3U, 1U, "=RAND()");
  Number(wb, 0U, 7U, 2.0);
  Enter(wb, 0U, 5U, "=XLOOKUP(H1,{1;2;3;4},B1:B4)");
  Enter(wb, 1U, 5U, "=F1+0");
  Enter(wb, 2U, 5U, "=F2+0");
  Recalc(wb);
  EXPECT_EQ(At(wb, 2U, 5U), 2.0);
  EXPECT_EQ(VolatileMarks(wb).count(CellAddress{2U, 5U}), 0U);
  Number(wb, 0U, 7U, 4.0);
  Recalc(wb);
  const Marks joined = VolatileMarks(wb);
  for (std::uint32_t row = 0U; row < 3U; ++row) {
    EXPECT_EQ(joined.count(CellAddress{row, 5U}), 1U) << row;
  }
  for (int pass = 0; pass < 2; ++pass) {
    const double before = At(wb, 2U, 5U);
    Recalc(wb);
    EXPECT_EQ(At(wb, 2U, 5U), At(wb, 3U, 1U)) << pass;
    EXPECT_NE(At(wb, 2U, 5U), before) << pass;
  }
  // Moving off the volatile row takes the mark away again, and the readers hold.
  Number(wb, 0U, 7U, 2.0);
  Recalc(wb);
  EXPECT_EQ(VolatileMarks(wb).count(CellAddress{2U, 5U}), 0U);
  EXPECT_EQ(At(wb, 2U, 5U), 2.0);
}

TEST(VolatileReadMarks, ManualEntryOfAnUnmarkedReaderRecalcsOnceThenHolds) {
  Workbook wb = Workbook::create();
  Number(wb, 0U, 1U, 1.0);
  Number(wb, 1U, 1U, 2.0);
  Number(wb, 2U, 1U, 3.0);
  Enter(wb, 3U, 1U, "=RAND()");
  Recalc(wb);
  wb.set_calc_mode(CalcMode::kManual);
  Enter(wb, 0U, 12U, "=B4");
  Enter(wb, 2U, 12U, "=INDEX(B1:B4,{4})");
  Recalc(wb);
  const double first = At(wb, 3U, 1U);
  EXPECT_EQ(At(wb, 0U, 12U), first);
  EXPECT_EQ(At(wb, 2U, 12U), first);
  Recalc(wb);
  const double second = At(wb, 3U, 1U);
  ASSERT_NE(second, first);
  EXPECT_EQ(At(wb, 0U, 12U), second);
  EXPECT_EQ(At(wb, 2U, 12U), first);
}

TEST(VolatileReadMarks, TrustedLoadLeavesItsUnmarkedReadersUntilAFullPass) {
  Workbook source = Workbook::create();
  BuildClockBook(source);
  Recalc(source);
  const double saved = At(source, 3U, 1U);
  const auto bytes = io::write_ooxml(source);
  ASSERT_TRUE(static_cast<bool>(bytes));
  auto loaded = io::read_ooxml(io::ByteSpan{bytes.value().data(), bytes.value().size()});
  ASSERT_TRUE(static_cast<bool>(loaded));
  Workbook& wb = loaded.value().workbook;
  ASSERT_FALSE(wb.opens_with_recalc());
  Recalc(wb);
  const double now = At(wb, 3U, 1U);
  ASSERT_NE(now, saved);
  EXPECT_EQ(At(wb, 1U, 3U), now);
  EXPECT_EQ(At(wb, 0U, 3U), saved);
  EXPECT_EQ(At(wb, 2U, 3U), saved);
  RecalcFull(wb);
  const double full = At(wb, 3U, 1U);
  EXPECT_EQ(At(wb, 0U, 3U), full);
  EXPECT_EQ(At(wb, 2U, 3U), full);
}

}  // namespace
}  // namespace formulon
