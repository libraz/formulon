#include <cstddef>
#include <cstdint>
#include <cstdio>
#include <map>
#include <optional>
#include <string>
#include <string_view>
#include <unordered_set>
#include <utility>
#include <vector>

#include "cell.h"
#include "eval/dep_graph.h"
#include "eval/function_registry.h"
#include "eval/recalc_engine.h"
#include "eval/scheduler.h"
#include "excel_profile.h"
#include "gtest/gtest.h"
#include "io/ooxml/zip_part_writer.h"
#include "io/ooxml_reader.h"
#include "io/ooxml_writer.h"
#include "io/xlsb/reader.h"
#include "io/xlsb/sheet_record_flags.h"
#include "io/xlsb/writer.h"
#include "io/zip_reader.h"
#include "pugixml.hpp"
#include "sheet.h"
#include "stale_roundtrip_test_helpers.h"
#include "style_region.h"
#include "style_resolve.h"
#include "styles.h"
#include "support/ooxml_package_fixture.h"
#include "utils/a1_ref.h"
#include "value.h"
#include "workbook.h"
#include "xlsb/ptg_codec_udf_call_test_helpers.h"

#ifndef FORMULON_FIXTURES_DIR
#error "FORMULON_FIXTURES_DIR must be defined by the build"
#endif

namespace formulon {
using namespace stale_roundtrip_test;

TEST(CycleRecalcPass, OpenThenRecalcAdvancesTwoPasses) {
  for (const char* fixture : {"on_ca_c191029.xlsx", "on_noca_c181029.xlsx"}) {
    SCOPED_TRACE(fixture);
    Workbook wb = Load(ReadFixture(fixture, "cycle_load"));
    const Cell* a1 = wb.sheet(0).cell_at(0, 0);
    ASSERT_NE(a1, nullptr);
    ASSERT_TRUE(a1->cached_value.is_number());
    EXPECT_EQ(a1->cached_value.as_number(), 19.0);
    ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
    EXPECT_EQ(Number(wb, 0, 0, 0), 23.0);
  }
}

TEST(CycleRecalcPass, ReadThenRecalcAdvancesTwoPasses) {
  for (const char* fixture : {"on_ca_c191029.xlsx", "on_noca_c181029.xlsx"}) {
    SCOPED_TRACE(fixture);
    Workbook wb = Load(ReadFixture(fixture, "cycle_load"));
    ASSERT_TRUE(static_cast<bool>(wb.ensure_calculated(eval::default_registry())));
    EXPECT_EQ(Number(wb, 0U, 0U, 0U), 21.0);
    ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
    EXPECT_EQ(Number(wb, 0U, 0U, 0U), 23.0);
  }
}

TEST(CycleRecalcPass, OpenThenFullRecalcAdvancesTwoPasses) {
  for (const char* fixture : {"on_ca_c191029.xlsx", "on_noca_c181029.xlsx"}) {
    SCOPED_TRACE(fixture);
    Workbook wb = Load(ReadFixture(fixture, "cycle_load"));
    const Cell* a1 = wb.sheet(0U).cell_at(0U, 0U);
    ASSERT_NE(a1, nullptr);
    ASSERT_TRUE(a1->cached_value.is_number());
    EXPECT_EQ(a1->cached_value.as_number(), 19.0);
    ASSERT_TRUE(static_cast<bool>(wb.recalc_full(eval::default_registry())));
    EXPECT_EQ(Number(wb, 0U, 0U, 0U), 23.0);
  }
}

TEST(CycleRecalcPass, ParallelRecalcAccumulatesBothPasses) {
  Workbook serial = Load(ReadFixture("on_ca_c191029.xlsx", "cycle_load"));
  Workbook parallel = Load(ReadFixture("on_ca_c191029.xlsx", "cycle_load"));
  const auto serial_settle = serial.recalc(eval::default_registry(), CyclePass::kSkip);
  ASSERT_TRUE(static_cast<bool>(serial_settle));
  const auto serial_pass = serial.recalc(eval::default_registry());
  ASSERT_TRUE(static_cast<bool>(serial_pass));
  ASSERT_GT(serial_settle.value().cells_evaluated, 0U);
  ASSERT_GT(serial_pass.value().cells_evaluated, 0U);

  eval::SchedulerConfig config;
  config.num_threads = 2U;
  eval::SchedulerStats scheduler_stats;
  ASSERT_TRUE(static_cast<bool>(parallel.recalc_parallel(eval::default_registry(), config, &scheduler_stats)));
  EXPECT_EQ(Number(serial, 0U, 0U, 0U), 23.0);
  EXPECT_EQ(Number(parallel, 0U, 0U, 0U), 23.0);
  EXPECT_EQ(scheduler_stats.cells_evaluated,
            serial_settle.value().cells_evaluated + serial_pass.value().cells_evaluated);
}

TEST(CycleRecalcPass, ParallelFullRecalcAccumulatesBothPasses) {
  Workbook serial = Load(ReadFixture("on_ca_c191029.xlsx", "cycle_load"));
  Workbook parallel = Load(ReadFixture("on_ca_c191029.xlsx", "cycle_load"));
  const auto serial_settle = serial.recalc(eval::default_registry(), CyclePass::kSkip);
  ASSERT_TRUE(static_cast<bool>(serial_settle));
  const auto serial_pass = serial.recalc_full(eval::default_registry());
  ASSERT_TRUE(static_cast<bool>(serial_pass));
  ASSERT_GT(serial_settle.value().cells_evaluated, 0U);
  ASSERT_GT(serial_pass.value().cells_evaluated, 0U);

  eval::SchedulerConfig config;
  config.num_threads = 2U;
  eval::SchedulerStats scheduler_stats;
  ASSERT_TRUE(static_cast<bool>(parallel.recalc_full_parallel(eval::default_registry(), config, &scheduler_stats)));
  const Value serial_a1 = serial.sheet(0U).resolve_cell_value(0U, 0U);
  const Value parallel_a1 = parallel.sheet(0U).resolve_cell_value(0U, 0U);
  ASSERT_TRUE(serial_a1.is_number());
  ASSERT_TRUE(parallel_a1.is_number());
  EXPECT_EQ(serial_a1.as_number(), 23.0);
  EXPECT_EQ(parallel_a1.as_number(), 23.0);
  EXPECT_EQ(scheduler_stats.cells_evaluated,
            serial_settle.value().cells_evaluated + serial_pass.value().cells_evaluated);
}

TEST(CycleRecalcPass, ManualOpenAdvancesOncePerExplicitRecalc) {
  Workbook wb = Load(ReadFixture("on_ca_manual.xlsx", "cycle_load"));
  ASSERT_EQ(wb.calc_mode(), CalcMode::kManual);
  ASSERT_TRUE(wb.iterative_options().enabled);
  EXPECT_EQ(Number(wb, 0U, 0U, 0U), 5.0);
  EXPECT_EQ(Number(wb, 0U, 0U, 3U), 50.0);

  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  EXPECT_EQ(Number(wb, 0U, 0U, 0U), 6.0);
  EXPECT_EQ(Number(wb, 0U, 0U, 3U), 60.0);
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  EXPECT_EQ(Number(wb, 0U, 0U, 0U), 7.0);
  EXPECT_EQ(Number(wb, 0U, 0U, 3U), 70.0);
}

TEST(CycleRecalcPass, SkipDoesNotSettleBeforeItsPass) {
  Workbook wb = Load(ReadFixture("on_ca_c191029.xlsx", "cycle_load"));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry(), CyclePass::kSkip)));
  EXPECT_EQ(Number(wb, 0U, 0U, 0U), 21.0);
  EXPECT_EQ(wb.edit_calc_counters().settles, 0U);
}

TEST(CycleRecalcPass, FailedSettleDoesNotMarkCleanFormulasForFullRecalc) {
  Workbook wb = Load(ReadFixture("on_ca_c191029.xlsx", "cycle_load"));
  const auto& engine = wb.recalc_engine();
  ASSERT_TRUE(engine.awaits_recalc(Node(0U, 0U, 0U)));
  ASSERT_FALSE(engine.awaits_recalc(Node(0U, 3U, 10U)));
  wb.inject_calc_failures_for_testing(1U);
  const auto result = wb.recalc_full(eval::default_registry());
  ASSERT_FALSE(static_cast<bool>(result));
  EXPECT_EQ(result.error().code, FormulonErrorCode::kGraphScheduleFailed);
  EXPECT_TRUE(engine.awaits_recalc(Node(0U, 0U, 0U)));
  EXPECT_FALSE(engine.awaits_recalc(Node(0U, 3U, 10U)));
  EXPECT_EQ(Number(wb, 0U, 0U, 0U), 19.0);
}

TEST(EditCalc, AcyclicNoCacheLoadEvaluatesEachFormulaOnceOnFullRecalc) {
  Workbook source = Workbook::create();
  source.mutable_calc_options().full_calc_on_load = true;
  const std::size_t tail = source.add_sheet("Tail");
  ASSERT_TRUE(static_cast<bool>(source.set_cell_formula(0U, 0U, 0U, "=1")));
  ASSERT_TRUE(static_cast<bool>(source.set_cell_formula(tail, 0U, 0U, "=2")));
  ASSERT_TRUE(static_cast<bool>(source.set_cell_formula(0U, 0U, 1U, "=SUM(Sheet1:Tail!A1)")));
  Workbook wb = Load(Save(source));
  ASSERT_TRUE(wb.opens_with_recalc());
  EXPECT_FALSE(wb.counts_edits());

  ASSERT_TRUE(static_cast<bool>(wb.begin_counted_edit(eval::default_registry(), EditSettle::kWhenCounting)));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 2U, Value::number(3.0))));
  ASSERT_TRUE(static_cast<bool>(wb.finish_counted_edit(eval::default_registry(), EditPasses{1U, false}, true)));
  EXPECT_EQ(wb.edit_calc_counters().settles, 0U);
  EXPECT_EQ(wb.edit_calc_counters().passes, 0U);

  const auto stats = wb.recalc_full(eval::default_registry());
  ASSERT_TRUE(static_cast<bool>(stats));
  EXPECT_EQ(stats.value().cells_evaluated, 3U);
  EXPECT_EQ(Number(wb, 0U, 0U, 1U), 3.0);
}

TEST(EditCalc, NoCacheLoadWithCycleThroughThreeDimensionalSpanSettlesBeforeFirstCountedEdit) {
  // B1 reaches Tail!A1 only through the 3-D span, and Tail!A1 reads B1.
  Workbook source = Workbook::create();
  source.mutable_calc_options().full_calc_on_load = true;
  const std::size_t tail = source.add_sheet("Tail");
  ASSERT_TRUE(static_cast<bool>(source.set_cell_formula(0U, 0U, 1U, "=SUM(Sheet1:Tail!A1)")));
  ASSERT_TRUE(static_cast<bool>(source.set_cell_formula(tail, 0U, 0U, "=Sheet1!B1+1")));
  Workbook wb = Load(Save(source));
  ASSERT_TRUE(wb.opens_with_recalc());
  EXPECT_TRUE(wb.counts_edits());

  ASSERT_TRUE(static_cast<bool>(wb.begin_counted_edit(eval::default_registry(), EditSettle::kWhenCounting)));
  EXPECT_EQ(wb.edit_calc_counters().settles, 1U);
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 2U, Value::number(3.0))));
  ASSERT_TRUE(static_cast<bool>(wb.finish_counted_edit(eval::default_registry(), EditPasses{1U, false}, true)));
}

TEST(EditCalc, NoCacheCycleLoadSettlesBeforeFirstCountedEdit) {
  Workbook wb = Load(ReadFixture("on_noca_c181029.xlsx", "cycle_load"));
  ASSERT_TRUE(wb.opens_with_recalc());
  for (unsigned pass = 0; pass < 2U; ++pass) {
    ASSERT_TRUE(static_cast<bool>(wb.begin_counted_edit(eval::default_registry(), EditSettle::kWhenCounting)));
    EXPECT_EQ(wb.edit_calc_counters().settles, 1U);
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 4U, Value::number(pass))));
    ASSERT_TRUE(static_cast<bool>(wb.finish_counted_edit(eval::default_registry(), EditPasses{1U, false}, true)));
    EXPECT_EQ(Number(wb, 0U, 0U, 0U), 23.0 + 2.0 * pass);
  }
  EXPECT_EQ(wb.edit_calc_counters().passes, 2U);
}

// Measured on Mac Excel 16.118: a kept book leaves its cycle and the stale K4 alone until a full recalculation,
// whether or not the cycle members carry ca.
TEST(CycleRecalcPass, KeptCycleWaitsForFullRecalc) {
  Workbook wb = Load(ReadFixture("on_noca_c191029.xlsx", "cycle_load"));
  ASSERT_TRUE(static_cast<bool>(wb.ensure_calculated(eval::default_registry())));
  EXPECT_EQ(Number(wb, 0, 0, 0), 19.0);
  EXPECT_EQ(Number(wb, 0, 3, 10), 999.0);
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  EXPECT_EQ(Number(wb, 0, 0, 0), 19.0);
  EXPECT_EQ(Number(wb, 0, 3, 10), 999.0);
  ASSERT_TRUE(static_cast<bool>(wb.recalc_full(eval::default_registry())));
  EXPECT_EQ(Number(wb, 0, 0, 0), 21.0);
  EXPECT_EQ(Number(wb, 0, 3, 10), 10.0);
}

// Measured on Mac Excel 16.118: FORMULATEXT cells stored without ca make Excel recalculate this book whole at open.
TEST(CycleRecalcPass, UnmarkedFormulaTextBookRecalculatesAtOpen) {
  Workbook wb = Load(ReadFixture("on_noca_all_c191029.xlsx", "cycle_load"));
  ASSERT_TRUE(static_cast<bool>(wb.ensure_calculated(eval::default_registry())));
  EXPECT_EQ(Number(wb, 0, 0, 0), 21.0);
  EXPECT_EQ(Number(wb, 0, 3, 10), 10.0);
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  EXPECT_EQ(Number(wb, 0, 0, 0), 23.0);
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  EXPECT_EQ(Number(wb, 0, 0, 0), 25.0);
  ASSERT_TRUE(static_cast<bool>(wb.recalc_full(eval::default_registry())));
  EXPECT_EQ(Number(wb, 0, 0, 0), 27.0);
}

namespace {

// Iterative calculation with one solver pass per recalc.
void EnableIteration(Workbook& wb) {
  IterativeOptions options;
  options.enabled = true;
  options.max_iterations = 1U;
  wb.set_iterative_options(options);
}

// A1 and B1 read each other; C1 and D1, entered after the cycle closed, read its values; L1 reads only K1.
void ExpectMembersAndReadersCarryCa(SaveFormat format) {
  for (const bool iterate : {false, true}) {
    SCOPED_TRACE(iterate ? "iteration on" : "iteration off");
    Workbook wb = Workbook::create();
    if (iterate) {
      EnableIteration(wb);
    }
    Enter(wb, 0U, 0U, "=B1+1");
    Recalc(wb);
    Enter(wb, 0U, 1U, "=A1+1");
    Recalc(wb);
    Enter(wb, 0U, 2U, "=A1+1");
    Enter(wb, 0U, 3U, "=B1*2");
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 10U, Value::number(3.0))));
    Enter(wb, 0U, 11U, "=K1*2");
    Recalc(wb);
    const SavedMarks marks(wb, format);
    EXPECT_TRUE(marks.ca(0U, 0U));
    EXPECT_TRUE(marks.ca(0U, 1U));
    EXPECT_TRUE(marks.ca(0U, 2U));
    EXPECT_TRUE(marks.ca(0U, 3U));
    EXPECT_FALSE(marks.ca(0U, 11U));
  }
}

// An iterating cycle A1/B1 with readers C1 and D1; C2 and C3 take only formula text, and FORMULATEXT is volatile.
void ExpectFormulaTextChainCarriesCa(SaveFormat format) {
  Workbook wb = Workbook::create();
  EnableIteration(wb);
  Enter(wb, 0U, 0U, "=B1+1");
  Recalc(wb);
  Enter(wb, 0U, 1U, "=A1+1");
  Enter(wb, 0U, 2U, "=A1*2");
  Enter(wb, 0U, 3U, "=C1+1");
  Enter(wb, 1U, 2U, "=LEN(FORMULATEXT(A1))");
  Enter(wb, 0U, 10U, "=1");
  Enter(wb, 2U, 2U, "=LEN(FORMULATEXT(K1))");
  Enter(wb, 3U, 10U, "=K1*3");
  Recalc(wb);
  EXPECT_EQ(Number(wb, 0, 1U, 2U), 5.0);
  EXPECT_EQ(Number(wb, 0, 2U, 2U), 2.0);
  const SavedMarks marks(wb, format);
  for (const std::uint32_t col : {0U, 1U, 2U, 3U}) {
    EXPECT_TRUE(marks.ca(0U, col)) << a1::encode_a1(0U, col);
  }
  EXPECT_TRUE(marks.ca(1U, 2U));
  EXPECT_TRUE(marks.ca(2U, 2U));
  EXPECT_FALSE(marks.ca(0U, 10U));
  EXPECT_FALSE(marks.ca(3U, 10U));
}

// ISFORMULA and ROW take only the member's formula or position; N reads its value.
void ExpectIsFormulaCarriesNoCa(SaveFormat format) {
  Workbook wb = Workbook::create();
  Enter(wb, 0U, 0U, "=B1+1");
  Recalc(wb);
  Enter(wb, 0U, 1U, "=A1+1");
  Recalc(wb);
  Enter(wb, 0U, 2U, "=ISFORMULA(A1)");
  Enter(wb, 0U, 3U, "=ROW(A1)");
  Enter(wb, 0U, 4U, "=N(A1)+10");
  Recalc(wb);
  const SavedMarks marks(wb, format);
  EXPECT_TRUE(marks.ca(0U, 0U));
  EXPECT_TRUE(marks.ca(0U, 1U));
  EXPECT_FALSE(marks.ca(0U, 2U));
  EXPECT_FALSE(marks.ca(0U, 3U));
  EXPECT_TRUE(marks.ca(0U, 4U));
}

// F1, a dynamic-array formula entered after the cycle closed, reads a member and never spills.
void ExpectFrozenAnchorCarriesAca(SaveFormat format) {
  Workbook wb = Workbook::create();
  Enter(wb, 0U, 0U, "=B1+1");
  Recalc(wb);
  Enter(wb, 0U, 1U, "=A1+1");
  Recalc(wb);
  Enter(wb, 0U, 5U, "=SEQUENCE(2)+A1*0");
  Recalc(wb);
  ASSERT_EQ(wb.sheet(0).spill_region_at_anchor(0U, 5U), nullptr);
  EXPECT_EQ(Number(wb, 0, 0U, 5U), 0.0);
  const SavedMarks marks(wb, format);
  EXPECT_TRUE(marks.ca(0U, 5U));
  EXPECT_TRUE(marks.aca(0U, 5U));
  if (format == SaveFormat::kXlsx) {
    EXPECT_EQ(marks.Tag(0U, 5U), "<f t=\"array\" aca=\"1\" ref=\"F1\" ca=\"1\">");
  }
}

// P1 spills P1:P3 from A1, then the cycle closes through B1 and P1 keeps its spill.
void ExpectFrozenSpillChildrenCarryCa(SaveFormat format) {
  Workbook wb = Workbook::create();
  Enter(wb, 0U, 0U, "=B1+1");
  Enter(wb, 0U, 15U, "=SEQUENCE(3)+A1*0");
  Recalc(wb);
  Enter(wb, 0U, 1U, "=A1+1");
  Recalc(wb);
  const SpillRegion* region = wb.sheet(0).spill_region_at_anchor(0U, 15U);
  ASSERT_NE(region, nullptr);
  ASSERT_EQ(region->rows, 3U);
  const SavedMarks marks(wb, format);
  EXPECT_TRUE(marks.ca(0U, 15U));
  EXPECT_TRUE(marks.aca(0U, 15U));
  EXPECT_TRUE(marks.ca(1U, 15U));
  EXPECT_TRUE(marks.ca(2U, 15U));
  if (format == SaveFormat::kXlsx) {
    EXPECT_EQ(marks.Tag(1U, 15U), "<f ca=\"1\"/>");
    EXPECT_EQ(marks.Tag(2U, 15U), "<f ca=\"1\"/>");
  }
}

// H1:H2, a legacy array block entered after the cycle closed, reads a member.
void ExpectLegacyArrayReaderCarriesCaWithoutAca(SaveFormat format) {
  Workbook wb = Workbook::create();
  Enter(wb, 0U, 0U, "=B1+1");
  Recalc(wb);
  Enter(wb, 0U, 1U, "=A1+1");
  Recalc(wb);
  ASSERT_TRUE(static_cast<bool>(wb.set_array_formula(0U, 0U, 7U, 2U, 1U, "=A1+{1;2}")));
  Recalc(wb);
  const SavedMarks marks(wb, format);
  EXPECT_TRUE(marks.ca(0U, 7U));
  EXPECT_FALSE(marks.aca(0U, 7U));
  if (format == SaveFormat::kXlsx) {
    EXPECT_EQ(marks.Tag(0U, 7U), "<f t=\"array\" ref=\"H1:H2\" ca=\"1\">");
  }
}

// Under manual calculation F1 (SEQUENCE), F5 (legacy array), F7 (one-cell SEQUENCE) and F9 read Z1, and F11, F14,
// F16 and F18 the same over Z2; after a calculation Z1 changes. The Z1 readers are saved stale: each carries ca, a
// dynamic-array anchor adds aca, a legacy array anchor does not. The Z2 readers carry nothing.
void ExpectStaleArrayAnchorMarks(const Workbook& wb, SaveFormat format) {
  const SavedMarks marks(wb, format);
  for (const std::uint32_t row : {0U, 4U, 6U, 8U}) {
    EXPECT_TRUE(marks.ca(row, 5U)) << "F" << row + 1U;
  }
  EXPECT_TRUE(marks.aca(0U, 5U));
  EXPECT_FALSE(marks.aca(4U, 5U));
  EXPECT_TRUE(marks.aca(6U, 5U));
  for (const std::uint32_t row : {10U, 13U, 15U, 17U}) {
    EXPECT_FALSE(marks.ca(row, 5U)) << "F" << row + 1U;
  }
  EXPECT_FALSE(marks.aca(10U, 5U));
  EXPECT_FALSE(marks.aca(13U, 5U));
  EXPECT_FALSE(marks.aca(15U, 5U));
  if (format == SaveFormat::kXlsx) {
    EXPECT_EQ(marks.Tag(0U, 5U), "<f t=\"array\" aca=\"1\" ref=\"F1:F3\" ca=\"1\">");
    EXPECT_EQ(marks.Tag(4U, 5U), "<f t=\"array\" ref=\"F5\" ca=\"1\">");
  }
}

CellSet CycleMarks(const Workbook& wb, std::uint32_t sheet_id = 0U) {
  std::vector<eval::CellNodeId> cells;
  wb.recalc_engine().cycle_mark_cells(sheet_id, &cells);
  return CellSet(cells.begin(), cells.end());
}

CellSet CycleMembers(const Workbook& wb, std::uint32_t sheet_id = 0U) {
  const std::vector<eval::CellNodeId> cells = wb.recalc_engine().unresolved_cycle_cells(sheet_id);
  return CellSet(cells.begin(), cells.end());
}

void ExpectOffCycleState(const Workbook& wb) {
  const CellSet members = {Node(0U, 0U, 0U), Node(0U, 0U, 1U), Node(0U, 0U, 6U), Node(0U, 4U, 4U)};
  const CellSet marks = {Node(0U, 0U, 0U), Node(0U, 0U, 1U), Node(0U, 0U, 2U),
                         Node(0U, 0U, 3U), Node(0U, 0U, 6U), Node(0U, 4U, 4U)};
  EXPECT_EQ(CycleMembers(wb), members);
  EXPECT_EQ(CycleMarks(wb), marks);
  EXPECT_EQ(Number(wb, 0U, 0U, 0U), 1.0);
  EXPECT_EQ(Number(wb, 0U, 0U, 1U), 0.0);
  EXPECT_EQ(Number(wb, 0U, 0U, 2U), 0.0);
  EXPECT_EQ(Number(wb, 0U, 0U, 3U), 0.0);
  EXPECT_EQ(Number(wb, 0U, 4U, 4U), 0.0);
  const Value g1 = wb.sheet(0U).resolve_cell_value(0U, 6U);
  ASSERT_TRUE(g1.is_error());
  EXPECT_EQ(g1.as_error(), ErrorCode::Ref);
}

void ExpectRef(const Workbook& wb, std::uint32_t row, std::uint32_t col) {
  const Value value = wb.sheet(0U).resolve_cell_value(row, col);
  ASSERT_TRUE(value.is_error()) << row << "," << col;
  EXPECT_EQ(value.as_error(), ErrorCode::Ref) << row << "," << col;
}

void ExpectFrozenSpillCycle(const Workbook& wb) {
  EXPECT_EQ(CycleMembers(wb), (CellSet{Node(0U, 0U, 0U), Node(0U, 0U, 1U)}));
  EXPECT_EQ(CycleMarks(wb), (CellSet{Node(0U, 0U, 0U), Node(0U, 0U, 1U), Node(0U, 0U, 15U)}));
  EXPECT_EQ(Number(wb, 0U, 0U, 0U), 1.0);
  EXPECT_EQ(Number(wb, 0U, 0U, 1U), 0.0);
  ASSERT_NE(wb.sheet(0U).spill_region_at_anchor(0U, 15U), nullptr);
  EXPECT_EQ(Number(wb, 0U, 0U, 15U), 7.0);
  EXPECT_EQ(Number(wb, 0U, 1U, 15U), 8.0);
  EXPECT_EQ(Number(wb, 0U, 2U, 15U), 9.0);
}

void ExpectFrozenSpillCycleMarks(const SavedMarks& marks) {
  EXPECT_TRUE(marks.ca(0U, 0U));
  EXPECT_TRUE(marks.ca(0U, 1U));
  EXPECT_TRUE(marks.ca(0U, 15U));
  EXPECT_TRUE(marks.aca(0U, 15U));
  EXPECT_TRUE(marks.ca(1U, 15U));
  EXPECT_TRUE(marks.ca(2U, 15U));
}

void ExpectFrozenSpillCycleRoundTrip(SaveFormat format) {
  Workbook source = Workbook::create();
  Enter(source, 0U, 0U, "=B1+1");
  Enter(source, 0U, 15U, "=SEQUENCE(3)+A1+C1");
  ASSERT_TRUE(static_cast<bool>(source.set_cell_value(0U, 0U, 2U, Value::number(5.0))));
  Recalc(source);
  ASSERT_NE(source.sheet(0U).spill_region_at_anchor(0U, 15U), nullptr);
  ASSERT_TRUE(static_cast<bool>(source.set_cell_value(0U, 0U, 2U, Value::number(10.0))));
  Enter(source, 0U, 1U, "=A1+1");
  Recalc(source);
  ExpectFrozenSpillCycle(source);
  ExpectFrozenSpillCycleMarks(SavedMarks(source, format));

  Workbook loaded = format == SaveFormat::kXlsx ? Load(Save(source)) : LoadXlsb(SaveXlsb(source));
  ExpectFrozenSpillCycle(loaded);
  ExpectFrozenSpillCycleMarks(SavedMarks(loaded, format));
  ASSERT_TRUE(static_cast<bool>(loaded.recalc(eval::default_registry())));
  ExpectFrozenSpillCycle(loaded);
  ExpectFrozenSpillCycleMarks(SavedMarks(loaded, format));
}

// A1 reads B2 through the whole column B and B2 reads A1; D1 reads A1 and C1, which changed before B2 closed the cycle.
void ExpectCompactRangeCycle(const Workbook& wb) {
  EXPECT_EQ(CycleMembers(wb), (CellSet{Node(0U, 0U, 0U), Node(0U, 1U, 1U)}));
  EXPECT_EQ(CycleMarks(wb), (CellSet{Node(0U, 0U, 0U), Node(0U, 1U, 1U), Node(0U, 0U, 3U)}));
  EXPECT_EQ(Number(wb, 0U, 0U, 0U), 5.0);
  EXPECT_EQ(Number(wb, 0U, 1U, 1U), 0.0);
  EXPECT_EQ(Number(wb, 0U, 0U, 3U), 10.0);
}

}  // namespace

TEST(CycleSaveMarks, MembersAndReadersCarryCaXlsx) {
  ExpectMembersAndReadersCarryCa(SaveFormat::kXlsx);
}

TEST(CycleSaveMarks, MembersAndReadersCarryCaXlsb) {
  ExpectMembersAndReadersCarryCa(SaveFormat::kXlsb);
}

TEST(CycleSaveMarks, FormulaTextChainCarriesCaXlsx) {
  ExpectFormulaTextChainCarriesCa(SaveFormat::kXlsx);
}

TEST(CycleSaveMarks, FormulaTextChainCarriesCaXlsb) {
  ExpectFormulaTextChainCarriesCa(SaveFormat::kXlsb);
}

TEST(CycleSaveMarks, IsFormulaCarriesNoCaXlsx) {
  ExpectIsFormulaCarriesNoCa(SaveFormat::kXlsx);
}

TEST(CycleSaveMarks, IsFormulaCarriesNoCaXlsb) {
  ExpectIsFormulaCarriesNoCa(SaveFormat::kXlsb);
}

TEST(CycleSaveMarks, FrozenAnchorCarriesAcaXlsx) {
  ExpectFrozenAnchorCarriesAca(SaveFormat::kXlsx);
}

TEST(CycleSaveMarks, FrozenAnchorCarriesAcaXlsb) {
  ExpectFrozenAnchorCarriesAca(SaveFormat::kXlsb);
}

TEST(CycleSaveMarks, FrozenSpillChildrenCarryCaXlsx) {
  ExpectFrozenSpillChildrenCarryCa(SaveFormat::kXlsx);
}

TEST(CycleSaveMarks, FrozenSpillChildrenCarryCaXlsb) {
  ExpectFrozenSpillChildrenCarryCa(SaveFormat::kXlsb);
}

TEST(CycleSaveMarks, LegacyArrayReaderCarriesCaWithoutAcaXlsx) {
  ExpectLegacyArrayReaderCarriesCaWithoutAca(SaveFormat::kXlsx);
}

TEST(CycleSaveMarks, LegacyArrayReaderCarriesCaWithoutAcaXlsb) {
  ExpectLegacyArrayReaderCarriesCaWithoutAca(SaveFormat::kXlsb);
}

// B1 calls a registered host function that is not always recalculated; as a cycle member it is still marked.
TEST(StaleSaveMarks, DynamicArrayAnchorCarriesAcaLegacyArrayCaOnlyXlsx) {
  const Workbook wb = StaleArrayAnchors();
  ExpectStaleArrayAnchorMarks(wb, SaveFormat::kXlsx);
  ExpectStaleArrayAnchorMarks(Load(Save(wb)), SaveFormat::kXlsx);
}
TEST(StaleSaveMarks, DynamicArrayAnchorCarriesAcaLegacyArrayCaOnlyXlsb) {
  const Workbook wb = StaleArrayAnchors();
  ExpectStaleArrayAnchorMarks(wb, SaveFormat::kXlsb);
  ExpectStaleArrayAnchorMarks(LoadXlsb(SaveXlsb(wb)), SaveFormat::kXlsb);
}
TEST(CycleSaveMarks, HostFunctionMemberCarriesCa) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.add_host_function(udf_wire::HostSpec("HOSTMANUAL", false))));
  Enter(wb, 0U, 0U, "=B1+1");
  Recalc(wb);
  Enter(wb, 0U, 1U, "=HOSTMANUAL(A1)");
  Recalc(wb);
  for (const SaveFormat format : {SaveFormat::kXlsx, SaveFormat::kXlsb}) {
    SCOPED_TRACE(format == SaveFormat::kXlsx ? "xlsx" : "xlsb");
    const SavedMarks marks(wb, format);
    EXPECT_TRUE(marks.ca(0U, 0U));
    EXPECT_TRUE(marks.ca(0U, 1U));
  }
}

TEST(CycleLoad, CacheKeptOffBookKeepsValuesAndRef) {
  for (const char* fixture : {"w03_off_c181029.xlsx", "w03_off_c191029.xlsx"}) {
    SCOPED_TRACE(fixture);
    Workbook wb = Load(ReadFixture(fixture, "cycle_load"));
    ASSERT_EQ(wb.calc_mode(), CalcMode::kAuto);
    ExpectOffCycleState(wb);
    EXPECT_EQ(CycleMarks(wb).count(Node(0U, 0U, 11U)), 0U);

    ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
    ExpectOffCycleState(wb);
    ASSERT_TRUE(static_cast<bool>(wb.recalc_full(eval::default_registry())));
    ExpectOffCycleState(wb);
  }
}

TEST(CycleLoad, OnBookSeedsCachedRef) {
  Workbook wb = Load(ReadFixture("w05_ca_c191029_iton_auto.xlsx", "cycle_load"));
  ASSERT_EQ(wb.calc_mode(), CalcMode::kAuto);
  ASSERT_TRUE(wb.iterative_options().enabled);
  const CellSet error_members = {Node(0U, 0U, 0U), Node(0U, 0U, 1U), Node(0U, 0U, 6U)};
  const CellSet marks = {Node(0U, 0U, 0U), Node(0U, 0U, 1U), Node(0U, 0U, 2U),
                         Node(0U, 0U, 3U), Node(0U, 0U, 6U), Node(0U, 4U, 4U)};
  EXPECT_TRUE(CycleMembers(wb).empty());
  EXPECT_EQ(CycleMarks(wb), marks);
  for (const eval::CellNodeId& member : error_members) {
    const Value value = wb.sheet(member.sheet_id).resolve_cell_value(member.row, member.col);
    ASSERT_TRUE(value.is_error());
    EXPECT_EQ(value.as_error(), ErrorCode::Ref);
  }
  EXPECT_EQ(Number(wb, 0U, 4U, 4U), 0.0);
  EXPECT_EQ(Number(wb, 0U, 0U, 2U), 0.0);
  ExpectRef(wb, 0U, 3U);

  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  EXPECT_EQ(CycleMarks(wb), marks);
  for (const eval::CellNodeId& member : error_members) {
    const Value value = wb.sheet(member.sheet_id).resolve_cell_value(member.row, member.col);
    ASSERT_TRUE(value.is_error());
    EXPECT_EQ(value.as_error(), ErrorCode::Ref);
  }
  ExpectRef(wb, 4U, 4U);
  ExpectRef(wb, 0U, 2U);
}

TEST(CycleLoad, IndirectReaderIsObservedBeforeFirstEvaluation) {
  constexpr std::string_view kCells =
      "<row r=\"1\"><c r=\"A1\"><f ca=\"1\">A1+1</f><v>7</v></c>"
      "<c r=\"B1\"><f ca=\"1\">INDIRECT(\"A1\")+1</f><v>41</v></c></row>";
  Workbook wb = Load(Package("calcId=\"191029\"", kCells));
  ASSERT_EQ(wb.calc_mode(), CalcMode::kAuto);
  EXPECT_EQ(CycleMembers(wb), (CellSet{Node(0U, 0U, 0U)}));
  EXPECT_EQ(CycleMarks(wb), (CellSet{Node(0U, 0U, 0U)}));
  EXPECT_EQ(Number(wb, 0U, 0U, 0U), 7.0);
  EXPECT_EQ(Number(wb, 0U, 0U, 1U), 41.0);

  const eval::SheetCellRange viewport{0U, 0U, 0U, 1U, 1U};
  auto stats = wb.partial_recalc(eval::default_registry(), viewport);
  ASSERT_TRUE(static_cast<bool>(stats)) << (stats ? "" : stats.error().message());
  EXPECT_GT(stats.value().observed_cells, 0U);
  EXPECT_EQ(Number(wb, 0U, 0U, 1U), 41.0);
  EXPECT_EQ(CycleMembers(wb), (CellSet{Node(0U, 0U, 0U)}));
  EXPECT_EQ(CycleMarks(wb), (CellSet{Node(0U, 0U, 0U), Node(0U, 0U, 1U)}));
}

TEST(CycleLoad, UnmarkedMembersAreNotRegistered) {
  Workbook wb = Load(ReadFixture("w05_noca_c191029_itoff_auto.xlsx", "cycle_load"));
  ASSERT_EQ(wb.calc_mode(), CalcMode::kAuto);
  ASSERT_FALSE(wb.iterative_options().enabled);
  const CellSet marked_cycle = {Node(0U, 0U, 6U), Node(0U, 4U, 4U)};
  EXPECT_EQ(CycleMembers(wb), marked_cycle);
  EXPECT_EQ(CycleMarks(wb), marked_cycle);
  ExpectRef(wb, 0U, 0U);
  ExpectRef(wb, 0U, 1U);
  ExpectRef(wb, 0U, 6U);
  EXPECT_EQ(Number(wb, 0U, 4U, 4U), 0.0);
  EXPECT_EQ(Number(wb, 0U, 0U, 2U), 0.0);

  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  EXPECT_EQ(CycleMembers(wb), marked_cycle);
  EXPECT_EQ(CycleMarks(wb), marked_cycle);
  ExpectRef(wb, 0U, 0U);
  ExpectRef(wb, 0U, 1U);
  ExpectRef(wb, 0U, 6U);
  EXPECT_EQ(Number(wb, 0U, 4U, 4U), 0.0);
  ExpectRef(wb, 0U, 2U);
}

TEST(CycleLoad, FormulonRoundTripKeepsFrozenStateXlsx) {
  ExpectFrozenSpillCycleRoundTrip(SaveFormat::kXlsx);
}

TEST(CycleLoad, FormulonRoundTripKeepsFrozenStateXlsb) {
  ExpectFrozenSpillCycleRoundTrip(SaveFormat::kXlsb);
}

TEST(CycleLoad, CompactRangeDoesNotKeepAnUnreadCycleAfterRecalc) {
  constexpr std::string_view kCells =
      "<row r=\"1\"><c r=\"A1\"><f ca=\"1\">IF(TRUE,NOW(),SUM(A:A))</f><v>1</v></c></row>";
  Workbook wb = Load(Package("calcId=\"191029\"", kCells));
  EXPECT_EQ(CycleMembers(wb), (CellSet{Node(0U, 0U, 0U)}));
  EXPECT_EQ(CycleMarks(wb), (CellSet{Node(0U, 0U, 0U)}));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  EXPECT_TRUE(CycleMembers(wb).empty());
  EXPECT_TRUE(CycleMarks(wb).empty());
}

TEST(CycleLoad, CycleThroughACompactRangeKeepsItsMembersAndReaders) {
  Workbook source = Workbook::create();
  Enter(source, 0U, 0U, "=SUM(B:B)+C1");
  Enter(source, 0U, 3U, "=A1+C1");
  ASSERT_TRUE(static_cast<bool>(source.set_cell_value(0U, 0U, 2U, Value::number(5.0))));
  Recalc(source);
  ASSERT_TRUE(static_cast<bool>(source.set_cell_value(0U, 0U, 2U, Value::number(10.0))));
  Enter(source, 1U, 1U, "=A1+1");
  Recalc(source);
  ExpectCompactRangeCycle(source);

  for (const SaveFormat format : {SaveFormat::kXlsx, SaveFormat::kXlsb}) {
    SCOPED_TRACE(format == SaveFormat::kXlsx ? "xlsx" : "xlsb");
    Workbook loaded = format == SaveFormat::kXlsx ? Load(Save(source)) : LoadXlsb(SaveXlsb(source));
    ExpectCompactRangeCycle(loaded);
    ASSERT_TRUE(static_cast<bool>(loaded.recalc(eval::default_registry())));
    ExpectCompactRangeCycle(loaded);
  }
}

}  // namespace formulon
