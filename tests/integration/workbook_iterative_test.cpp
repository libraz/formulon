//
// Integration tests for the workbook-level iterative-calc surface.
// Drives the public Workbook API (`set_cell_formula`, `set_cell_value`,
// `set_iterative_options`, `recalc`) against real cyclic dep-graph
// configurations and verifies the recalc engine forwards SCCs to the
// iterative solver under the expected conditions:
//
//   * iterative calc disabled (default) -> cycle members keep their prior
//     values, initially 0, and `RecalcStats::cycle_cells` counts the members.
//   * iterative calc enabled, convergent recurrence -> SCC members hold
//     the converged numeric values, `RecalcStats::iterative_cells`
//     reports per-member counts.
//   * iterative calc enabled, divergent recurrence -> SCC members hold
//     #NUM! and `RecalcStats::cycle_cells` accounts for the failure.
//   * `max_iterations` is honoured: a tight cap forces the iteration
//     limit to fire and the engine writes #NUM! on exhaustion.

#include <array>
#include <cmath>
#include <cstdint>
#include <limits>
#include <string>
#include <string_view>
#include <utility>

#include "cell.h"
#include "eval/function_registry.h"
#include "eval/iterative_solver.h"
#include "eval/recalc_engine.h"
#include "eval/recalc_reentry.h"
#include "eval/scheduler.h"
#include "gtest/gtest.h"
#include "sheet.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace {

Value StoredValue(const Workbook& wb, std::size_t sheet_index, std::uint32_t row, std::uint32_t col) {
  const Sheet& s = wb.sheet(sheet_index);
  if (const Cell* c = s.cell_at(row, col); c != nullptr) {
    return c->cached_value;
  }
  return Value::blank();
}

void EnableSinglePassIteration(Workbook& wb) {
  IterativeOptions options;
  options.enabled = true;
  options.max_iterations = 1U;
  options.max_change = 0.0;
  wb.set_iterative_options(options);
}

::testing::AssertionResult WriteCountedFormula(Workbook& wb, std::uint32_t row, std::uint32_t col,
                                               std::string_view formula, EditPasses passes = {1U, false}) {
  const EditClosure closure = wb.formula_write_closure(0U, row, col, row, col, formula);
  const EditSettle settle = closure == EditClosure::kMay ? EditSettle::kBeforeClosing : EditSettle::kWhenCounting;
  const auto begun = wb.begin_counted_edit(eval::default_registry(), settle);
  if (!begun) {
    return ::testing::AssertionFailure() << begun.error().message();
  }
  const auto applied = wb.set_cell_formula(0U, row, col, std::string(formula));
  const auto finished = wb.finish_counted_edit(eval::default_registry(), passes, static_cast<bool>(applied));
  if (!applied) {
    return ::testing::AssertionFailure() << applied.error().message();
  }
  if (!finished) {
    return ::testing::AssertionFailure() << finished.error().message();
  }
  return ::testing::AssertionSuccess();
}

TEST(CycleRecalcPass, ExplicitRecalcAdvancesWithoutDirtyRecalc) {
  Workbook wb = Workbook::create();
  EnableSinglePassIteration(wb);
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=B1+1")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 1U, "=A1+1")));

  // The first call also settles the pending entry.
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  ASSERT_TRUE(StoredValue(wb, 0U, 0U, 0U).is_number());
  ASSERT_TRUE(StoredValue(wb, 0U, 0U, 1U).is_number());
  EXPECT_EQ(StoredValue(wb, 0U, 0U, 0U).as_number(), 3.0);
  EXPECT_EQ(StoredValue(wb, 0U, 0U, 1U).as_number(), 4.0);

  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  ASSERT_TRUE(StoredValue(wb, 0U, 0U, 0U).is_number());
  ASSERT_TRUE(StoredValue(wb, 0U, 0U, 1U).is_number());
  EXPECT_EQ(StoredValue(wb, 0U, 0U, 0U).as_number(), 5.0);
  EXPECT_EQ(StoredValue(wb, 0U, 0U, 1U).as_number(), 6.0);
}

TEST(CycleRecalcPass, ExplicitRecalcAdvancesWithoutDirtyRecalcParallel) {
  Workbook wb = Workbook::create();
  EnableSinglePassIteration(wb);
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=B1+1")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 1U, "=A1+1")));
  eval::SchedulerConfig cfg;
  cfg.num_threads = 2U;

  // The first call also settles the pending entry.
  ASSERT_TRUE(static_cast<bool>(wb.recalc_parallel(eval::default_registry(), cfg, nullptr)));
  ASSERT_TRUE(StoredValue(wb, 0U, 0U, 0U).is_number());
  ASSERT_TRUE(StoredValue(wb, 0U, 0U, 1U).is_number());
  EXPECT_EQ(StoredValue(wb, 0U, 0U, 0U).as_number(), 3.0);
  EXPECT_EQ(StoredValue(wb, 0U, 0U, 1U).as_number(), 4.0);

  ASSERT_TRUE(static_cast<bool>(wb.recalc_parallel(eval::default_registry(), cfg, nullptr)));
  ASSERT_TRUE(StoredValue(wb, 0U, 0U, 0U).is_number());
  ASSERT_TRUE(StoredValue(wb, 0U, 0U, 1U).is_number());
  EXPECT_EQ(StoredValue(wb, 0U, 0U, 0U).as_number(), 5.0);
  EXPECT_EQ(StoredValue(wb, 0U, 0U, 1U).as_number(), 6.0);
}

TEST(CycleRecalcPass, ExplicitRecalcAdvancesWithoutDirtyFull) {
  Workbook wb = Workbook::create();
  EnableSinglePassIteration(wb);
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=B1+1")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 1U, "=A1+1")));

  // The first call also settles the pending entry.
  ASSERT_TRUE(static_cast<bool>(wb.recalc_full(eval::default_registry())));
  ASSERT_TRUE(StoredValue(wb, 0U, 0U, 0U).is_number());
  ASSERT_TRUE(StoredValue(wb, 0U, 0U, 1U).is_number());
  EXPECT_EQ(StoredValue(wb, 0U, 0U, 0U).as_number(), 3.0);
  EXPECT_EQ(StoredValue(wb, 0U, 0U, 1U).as_number(), 4.0);

  ASSERT_TRUE(static_cast<bool>(wb.recalc_full(eval::default_registry())));
  ASSERT_TRUE(StoredValue(wb, 0U, 0U, 0U).is_number());
  ASSERT_TRUE(StoredValue(wb, 0U, 0U, 1U).is_number());
  EXPECT_EQ(StoredValue(wb, 0U, 0U, 0U).as_number(), 5.0);
  EXPECT_EQ(StoredValue(wb, 0U, 0U, 1U).as_number(), 6.0);
}

TEST(CycleRecalcPass, ExplicitRecalcAdvancesWithoutDirtyFullParallel) {
  Workbook wb = Workbook::create();
  EnableSinglePassIteration(wb);
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=B1+1")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 1U, "=A1+1")));
  eval::SchedulerConfig cfg;
  cfg.num_threads = 2U;

  // The first call also settles the pending entry.
  ASSERT_TRUE(static_cast<bool>(wb.recalc_full_parallel(eval::default_registry(), cfg, nullptr)));
  ASSERT_TRUE(StoredValue(wb, 0U, 0U, 0U).is_number());
  ASSERT_TRUE(StoredValue(wb, 0U, 0U, 1U).is_number());
  EXPECT_EQ(StoredValue(wb, 0U, 0U, 0U).as_number(), 3.0);
  EXPECT_EQ(StoredValue(wb, 0U, 0U, 1U).as_number(), 4.0);

  ASSERT_TRUE(static_cast<bool>(wb.recalc_full_parallel(eval::default_registry(), cfg, nullptr)));
  ASSERT_TRUE(StoredValue(wb, 0U, 0U, 0U).is_number());
  ASSERT_TRUE(StoredValue(wb, 0U, 0U, 1U).is_number());
  EXPECT_EQ(StoredValue(wb, 0U, 0U, 0U).as_number(), 5.0);
  EXPECT_EQ(StoredValue(wb, 0U, 0U, 1U).as_number(), 6.0);
}

TEST(CycleRecalcPass, OnePassIsOneSolveOfMaxIterations) {
  Workbook wb = Workbook::create();
  IterativeOptions options;
  options.enabled = true;
  options.max_iterations = 5U;
  options.max_change = 0.0;
  wb.set_iterative_options(options);
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=A1+1")));

  // The first call also settles the pending entry.
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  ASSERT_TRUE(StoredValue(wb, 0U, 0U, 0U).is_number());
  EXPECT_EQ(StoredValue(wb, 0U, 0U, 0U).as_number(), 10.0);

  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  ASSERT_TRUE(StoredValue(wb, 0U, 0U, 0U).is_number());
  EXPECT_EQ(StoredValue(wb, 0U, 0U, 0U).as_number(), 15.0);
}

TEST(CycleRecalcPass, ReadDoesNotAdvance) {
  Workbook wb = Workbook::create();
  EnableSinglePassIteration(wb);
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=B1+1")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 1U, "=A1+1")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 3U, Value::number(1.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 2U, "=D1+1")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 3U, Value::number(7.0))));

  ASSERT_TRUE(static_cast<bool>(wb.ensure_calculated(eval::default_registry())));
  ASSERT_TRUE(StoredValue(wb, 0U, 0U, 0U).is_number());
  ASSERT_TRUE(StoredValue(wb, 0U, 0U, 1U).is_number());
  EXPECT_EQ(StoredValue(wb, 0U, 0U, 0U).as_number(), 3.0);
  EXPECT_EQ(StoredValue(wb, 0U, 0U, 1U).as_number(), 4.0);
  ASSERT_TRUE(StoredValue(wb, 0U, 0U, 2U).is_number());
  EXPECT_EQ(StoredValue(wb, 0U, 0U, 2U).as_number(), 8.0);
}

TEST(CycleRecalcPass, ViewportDoesNotAdvance) {
  Workbook wb = Workbook::create();
  EnableSinglePassIteration(wb);
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=B1+1")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 1U, "=A1+1")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 3U, Value::number(1.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 2U, "=D1+1")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 3U, Value::number(7.0))));

  eval::SheetCellRange viewport;
  viewport.sheet_id = 0U;
  viewport.first_row = 0U;
  viewport.last_row = 0U;
  viewport.first_col = 0U;
  viewport.last_col = 2U;
  ASSERT_TRUE(static_cast<bool>(wb.partial_recalc(eval::default_registry(), viewport)));
  ASSERT_TRUE(StoredValue(wb, 0U, 0U, 0U).is_number());
  ASSERT_TRUE(StoredValue(wb, 0U, 0U, 1U).is_number());
  EXPECT_EQ(StoredValue(wb, 0U, 0U, 0U).as_number(), 3.0);
  EXPECT_EQ(StoredValue(wb, 0U, 0U, 1U).as_number(), 4.0);
  ASSERT_TRUE(StoredValue(wb, 0U, 0U, 2U).is_number());
  EXPECT_EQ(StoredValue(wb, 0U, 0U, 2U).as_number(), 8.0);
}

TEST(CycleRecalcPass, OnReadersAdvanceInTheSamePassSerial) {
  Workbook wb = Workbook::create();
  EnableSinglePassIteration(wb);
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=B1+1")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 1U, "=A1+1")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 2U, "=A1*2")));

  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  ASSERT_TRUE(StoredValue(wb, 0U, 0U, 0U).is_number());
  ASSERT_TRUE(StoredValue(wb, 0U, 0U, 1U).is_number());
  ASSERT_TRUE(StoredValue(wb, 0U, 0U, 2U).is_number());
  EXPECT_EQ(StoredValue(wb, 0U, 0U, 0U).as_number(), 5.0);
  EXPECT_EQ(StoredValue(wb, 0U, 0U, 1U).as_number(), 6.0);
  EXPECT_EQ(StoredValue(wb, 0U, 0U, 2U).as_number(), 10.0);
}

TEST(CycleRecalcPass, OnReadersAdvanceInTheSamePassParallel) {
  Workbook wb = Workbook::create();
  EnableSinglePassIteration(wb);
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=B1+1")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 1U, "=A1+1")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 2U, "=A1*2")));
  eval::SchedulerConfig cfg;
  cfg.num_threads = 2U;

  ASSERT_TRUE(static_cast<bool>(wb.recalc_parallel(eval::default_registry(), cfg, nullptr)));
  ASSERT_TRUE(StoredValue(wb, 0U, 0U, 0U).is_number());
  ASSERT_TRUE(StoredValue(wb, 0U, 0U, 1U).is_number());
  ASSERT_TRUE(StoredValue(wb, 0U, 0U, 2U).is_number());
  EXPECT_EQ(StoredValue(wb, 0U, 0U, 0U).as_number(), 5.0);
  EXPECT_EQ(StoredValue(wb, 0U, 0U, 1U).as_number(), 6.0);
  EXPECT_EQ(StoredValue(wb, 0U, 0U, 2U).as_number(), 10.0);
}

TEST(CycleRecalcPass, IterationToggleOffToOnSettlesThenRecalculates) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=A1+1")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));

  EnableSinglePassIteration(wb);
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  ASSERT_TRUE(StoredValue(wb, 0U, 0U, 0U).is_number());
  EXPECT_EQ(StoredValue(wb, 0U, 0U, 0U).as_number(), 2.0);
}

TEST(CycleRecalcPass, IterationToggleSwitchReadRecalcTwoPasses) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=A1+1")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));

  EnableSinglePassIteration(wb);
  ASSERT_TRUE(static_cast<bool>(wb.ensure_calculated(eval::default_registry())));
  ASSERT_TRUE(StoredValue(wb, 0U, 0U, 0U).is_number());
  EXPECT_EQ(StoredValue(wb, 0U, 0U, 0U).as_number(), 1.0);
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  ASSERT_TRUE(StoredValue(wb, 0U, 0U, 0U).is_number());
  EXPECT_EQ(StoredValue(wb, 0U, 0U, 0U).as_number(), 2.0);
}

TEST(CycleRecalcPass, CrossSheetOrderFollowsSheetIndex) {
  Workbook wb = Workbook::create();
  const std::size_t created_first = wb.add_sheet("CreatedFirst");
  const std::size_t created_second = wb.add_sheet("CreatedSecond");
  ASSERT_TRUE(static_cast<bool>(
      wb.move_sheet(static_cast<std::uint32_t>(created_second), static_cast<std::uint32_t>(created_first))));
  EnableSinglePassIteration(wb);
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(1U, 0U, 0U, "=CreatedFirst!A1+1")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(2U, 0U, 0U, "=CreatedSecond!A1+1")));

  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  ASSERT_TRUE(StoredValue(wb, 1U, 0U, 0U).is_number());
  ASSERT_TRUE(StoredValue(wb, 2U, 0U, 0U).is_number());
  EXPECT_EQ(StoredValue(wb, 1U, 0U, 0U).as_number(), 3.0);
  EXPECT_EQ(StoredValue(wb, 2U, 0U, 0U).as_number(), 4.0);
}

TEST(WorkbookIterative, DefaultDisabledHoldsZeroWithoutAnEarlierRead) {
  // Default iterative options: enabled = false. A cycle between A1 and
  // B1 keeps the initial value 0 on both cells, and
  // `RecalcStats::cycle_cells` must report 2; `iterative_cells` stays at 0.
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=B1+1")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 1U, "=A1+1")));

  EXPECT_FALSE(wb.iterative_options().enabled);

  auto stats = wb.recalc(eval::default_registry());
  ASSERT_TRUE(static_cast<bool>(stats));
  EXPECT_EQ(stats.value().cycle_cells, 2U);
  EXPECT_EQ(stats.value().iterative_cells, 0U);

  Value a1 = StoredValue(wb, 0U, 0U, 0U);
  Value b1 = StoredValue(wb, 0U, 0U, 1U);
  ASSERT_TRUE(a1.is_number());
  ASSERT_TRUE(b1.is_number());
  EXPECT_EQ(a1.as_number(), 0.0);
  EXPECT_EQ(b1.as_number(), 0.0);
}

TEST(CycleFreeze, OnToOffFreezes) {
  Workbook wb = Workbook::create();
  EnableSinglePassIteration(wb);
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=A1+1")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 2U, "=A1*2")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));

  const Value member_before = StoredValue(wb, 0U, 0U, 0U);
  const Value reader_before = StoredValue(wb, 0U, 0U, 2U);
  ASSERT_TRUE(member_before.is_number());
  ASSERT_TRUE(reader_before.is_number());
  EXPECT_EQ(member_before.as_number(), 4.0);
  EXPECT_EQ(reader_before.as_number(), 8.0);

  IterativeOptions disabled;
  disabled.enabled = false;
  wb.set_iterative_options(disabled);
  ASSERT_TRUE(static_cast<bool>(wb.ensure_calculated(eval::default_registry())));

  ASSERT_TRUE(StoredValue(wb, 0U, 0U, 0U).is_number());
  ASSERT_TRUE(StoredValue(wb, 0U, 0U, 2U).is_number());
  EXPECT_EQ(StoredValue(wb, 0U, 0U, 0U).as_number(), 4.0);
  EXPECT_EQ(StoredValue(wb, 0U, 0U, 2U).as_number(), 8.0);
}

TEST(WorkbookIterative, ChangingOptionsInvalidatesCachedCycleResults) {
  // A self-referential averaging formula converges to 2 only when iterative
  // calculation is enabled; disabled, the cell is its cycle's only member
  // and starts at 0. Changing the workbook option must therefore re-run the
  // already-cached cycle in both directions. Disabling iteration freezes
  // the value from the last enabled solve.
  Workbook wb = Workbook::create();
  // Manual mode: each explicit recalc is exactly one solve.
  wb.set_calc_mode(CalcMode::kManual);
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=(A1+2)/2")));

  auto disabled_stats = wb.recalc(eval::default_registry());
  ASSERT_TRUE(static_cast<bool>(disabled_stats));
  EXPECT_EQ(disabled_stats.value().cycle_cells, 1U);
  Value a1 = StoredValue(wb, 0U, 0U, 0U);
  ASSERT_TRUE(a1.is_number());
  EXPECT_EQ(a1.as_number(), 0.0);

  IterativeOptions enabled;
  enabled.enabled = true;
  enabled.max_iterations = 100U;
  enabled.max_change = 1e-9;
  wb.set_iterative_options(enabled);

  auto enabled_stats = wb.recalc(eval::default_registry());
  ASSERT_TRUE(static_cast<bool>(enabled_stats));
  EXPECT_EQ(enabled_stats.value().iterative_cells, 1U);
  EXPECT_EQ(enabled_stats.value().cycle_cells, 0U);
  a1 = StoredValue(wb, 0U, 0U, 0U);
  ASSERT_TRUE(a1.is_number());
  EXPECT_NEAR(a1.as_number(), 2.0, 1e-9);

  // An explicit recalc advances an enabled cycle even when its options did not change.
  wb.set_iterative_options(enabled);
  auto next_pass_stats = wb.recalc(eval::default_registry());
  ASSERT_TRUE(static_cast<bool>(next_pass_stats));
  EXPECT_EQ(next_pass_stats.value().cells_evaluated, 1U);
  EXPECT_EQ(next_pass_stats.value().iterative_cells, 1U);
  EXPECT_EQ(next_pass_stats.value().cycle_cells, 0U);

  // A numeric option change is also a recalculation boundary. The one
  // allowed sweep is measured from the held value, which is already within
  // MaxChange, so the cycle converges.
  enabled.max_iterations = 1U;
  wb.set_iterative_options(enabled);
  auto budget_stats = wb.recalc(eval::default_registry());
  ASSERT_TRUE(static_cast<bool>(budget_stats));
  EXPECT_EQ(budget_stats.value().cycle_cells, 0U);
  EXPECT_EQ(budget_stats.value().iterative_cells, 1U);
  const double budget_a1 = StoredValue(wb, 0U, 0U, 0U).as_number();
  EXPECT_EQ(budget_a1, 2.0 - std::ldexp(1.0, -32));

  // A tighter MaxChange puts the held value out of tolerance: the one sweep
  // moves the cycle and leaves it unresolved.
  enabled.max_change = 1e-12;
  wb.set_iterative_options(enabled);
  auto tightened_stats = wb.recalc(eval::default_registry());
  ASSERT_TRUE(static_cast<bool>(tightened_stats));
  EXPECT_EQ(tightened_stats.value().cycle_cells, 1U);
  EXPECT_EQ(tightened_stats.value().iterative_cells, 0U);
  a1 = StoredValue(wb, 0U, 0U, 0U);
  ASSERT_TRUE(a1.is_number());
  EXPECT_EQ(a1.as_number(), 2.0 - std::ldexp(1.0, -33));
  EXPECT_NE(a1.as_number(), budget_a1);
  const double last_enabled = a1.as_number();

  enabled.enabled = false;
  wb.set_iterative_options(enabled);
  auto disabled_again_stats = wb.recalc(eval::default_registry());
  ASSERT_TRUE(static_cast<bool>(disabled_again_stats));
  EXPECT_EQ(disabled_again_stats.value().cycle_cells, 1U);
  EXPECT_EQ(disabled_again_stats.value().iterative_cells, 0U);
  a1 = StoredValue(wb, 0U, 0U, 0U);
  ASSERT_TRUE(a1.is_number());
  EXPECT_EQ(a1.as_number(), last_enabled);
}

TEST(WorkbookIterative, EnablingIterationPreservesIndependentRefUntilRecalc) {
  // A1 is an ordinary formula whose #REF! is genuine. B1 is an independent
  // circular formula, 0 while iterative calculation is off, that should be
  // re-seeded only when its SCC is actually evaluated. Enabling the option
  // dirties both formulas, but must not erase either cached result before
  // the caller chooses a recalc scope.
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=#REF!")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 1U, "=(B1+2)/2")));

  auto disabled_stats = wb.recalc(eval::default_registry());
  ASSERT_TRUE(static_cast<bool>(disabled_stats));
  EXPECT_EQ(disabled_stats.value().cycle_cells, 1U);
  const Value disabled_a1 = StoredValue(wb, 0U, 0U, 0U);
  const Value disabled_b1 = StoredValue(wb, 0U, 0U, 1U);
  ASSERT_TRUE(disabled_a1.is_error()) << "A1 kind=" << static_cast<int>(disabled_a1.kind());
  ASSERT_TRUE(disabled_b1.is_number()) << "B1 kind=" << static_cast<int>(disabled_b1.kind());
  EXPECT_EQ(disabled_a1.as_error(), ErrorCode::Ref);
  EXPECT_EQ(disabled_b1.as_number(), 0.0);

  IterativeOptions enabled;
  enabled.enabled = true;
  enabled.max_iterations = 100U;
  enabled.max_change = 1e-9;
  wb.set_iterative_options(enabled);

  // This is the regression witness: changing an option must not globally
  // rewrite cached values before the subsequent recalc.
  const Value cached_a1 = StoredValue(wb, 0U, 0U, 0U);
  const Value cached_b1 = StoredValue(wb, 0U, 0U, 1U);
  ASSERT_TRUE(cached_a1.is_error()) << "A1 kind=" << static_cast<int>(cached_a1.kind());
  ASSERT_TRUE(cached_b1.is_number()) << "B1 kind=" << static_cast<int>(cached_b1.kind());
  EXPECT_EQ(cached_a1.as_error(), ErrorCode::Ref);
  EXPECT_EQ(cached_b1.as_number(), 0.0);

  eval::SheetCellRange b1;
  b1.sheet_id = 0U;
  b1.first_row = 0U;
  b1.last_row = 0U;
  b1.first_col = 1U;
  b1.last_col = 1U;
  auto partial_stats = wb.partial_recalc(eval::default_registry(), b1);
  ASSERT_TRUE(static_cast<bool>(partial_stats));
  EXPECT_EQ(partial_stats.value().iterative_cells, 1U);
  ASSERT_TRUE(StoredValue(wb, 0U, 0U, 1U).is_number());
  EXPECT_NEAR(StoredValue(wb, 0U, 0U, 1U).as_number(), 2.0, 1e-9);
  // A1 was outside the partial viewport and remains both the genuine error
  // value and dirty for the next full pass.
  const Value partial_a1 = StoredValue(wb, 0U, 0U, 0U);
  ASSERT_TRUE(partial_a1.is_error()) << "A1 kind=" << static_cast<int>(partial_a1.kind());
  EXPECT_EQ(partial_a1.as_error(), ErrorCode::Ref);

  auto full_stats = wb.recalc(eval::default_registry());
  ASSERT_TRUE(static_cast<bool>(full_stats));
  EXPECT_EQ(full_stats.value().cells_evaluated, 2U);
  const Value full_a1 = StoredValue(wb, 0U, 0U, 0U);
  ASSERT_TRUE(full_a1.is_error()) << "A1 kind=" << static_cast<int>(full_a1.kind());
  EXPECT_EQ(full_a1.as_error(), ErrorCode::Ref);
  ASSERT_TRUE(StoredValue(wb, 0U, 0U, 1U).is_number());
  EXPECT_NEAR(StoredValue(wb, 0U, 0U, 1U).as_number(), 2.0, 1e-9);
}

TEST(WorkbookIterative, EnablingIterationPreservesIndependentRefOnParallelRecalc) {
  // Keep the same two independent formula shapes on the parallel entry point
  // so option toggling cannot diverge between the serial and worker paths.
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=#REF!")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 1U, "=(B1+2)/2")));

  eval::SchedulerConfig cfg;
  cfg.num_threads = 2U;
  auto disabled_stats = wb.recalc_parallel(eval::default_registry(), cfg, nullptr);
  ASSERT_TRUE(static_cast<bool>(disabled_stats));
  const Value disabled_a1 = StoredValue(wb, 0U, 0U, 0U);
  const Value disabled_b1 = StoredValue(wb, 0U, 0U, 1U);
  ASSERT_TRUE(disabled_a1.is_error()) << "A1 kind=" << static_cast<int>(disabled_a1.kind());
  ASSERT_TRUE(disabled_b1.is_number()) << "B1 kind=" << static_cast<int>(disabled_b1.kind());
  EXPECT_EQ(disabled_a1.as_error(), ErrorCode::Ref);
  EXPECT_EQ(disabled_b1.as_number(), 0.0);

  IterativeOptions enabled;
  enabled.enabled = true;
  enabled.max_iterations = 100U;
  enabled.max_change = 1e-9;
  wb.set_iterative_options(enabled);
  const Value cached_a1 = StoredValue(wb, 0U, 0U, 0U);
  const Value cached_b1 = StoredValue(wb, 0U, 0U, 1U);
  ASSERT_TRUE(cached_a1.is_error()) << "A1 kind=" << static_cast<int>(cached_a1.kind());
  ASSERT_TRUE(cached_b1.is_number()) << "B1 kind=" << static_cast<int>(cached_b1.kind());
  EXPECT_EQ(cached_a1.as_error(), ErrorCode::Ref);
  EXPECT_EQ(cached_b1.as_number(), 0.0);

  auto enabled_stats = wb.recalc_parallel(eval::default_registry(), cfg, nullptr);
  ASSERT_TRUE(static_cast<bool>(enabled_stats));
  const Value full_a1 = StoredValue(wb, 0U, 0U, 0U);
  ASSERT_TRUE(full_a1.is_error()) << "A1 kind=" << static_cast<int>(full_a1.kind());
  EXPECT_EQ(full_a1.as_error(), ErrorCode::Ref);
  ASSERT_TRUE(StoredValue(wb, 0U, 0U, 1U).is_number());
  EXPECT_NEAR(StoredValue(wb, 0U, 0U, 1U).as_number(), 2.0, 1e-9);
}

TEST(WorkbookIterative, EnabledIdentityCycleObservedBehaviour) {
  // `=A1+1` and `=B1-1`-style "non-fixed-point" identity cycle:
  // A1 = B1 + 1, B1 = A1 - 1. Substituting into either equation yields
  // a tautology (any pair (a, a-1) satisfies both), so there is no
  // unique fixed point — but Gauss-Seidel-style iteration finds
  // *some* pair quickly because each pass commits A then B, and the
  // commit order means B always recomputes from the freshly-committed
  // A. Empirically: pass 1 commits A=1 (B was Blank, treated as 0),
  // then B = A - 1 = 0. Pass 2 commits A = B + 1 = 1, B = A - 1 = 0.
  // Delta is 0 -> converged. We pin this observable shape.
  //
  // Documents the design decision noted in the bundle plan:
  // "non-fixed-point identity cycles are observed and the test pins the
  // outcome".
  Workbook wb = Workbook::create();
  // Manual mode: the explicit recalc is the only solve.
  wb.set_calc_mode(CalcMode::kManual);
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=B1+1")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 1U, "=A1-1")));

  IterativeOptions opts;
  opts.enabled = true;
  opts.max_iterations = 100U;
  opts.max_change = 0.001;
  wb.set_iterative_options(opts);
  EXPECT_TRUE(wb.iterative_options().enabled);

  auto stats = wb.recalc(eval::default_registry());
  ASSERT_TRUE(static_cast<bool>(stats));
  // The Gauss-Seidel pass converges on the (1, 0) pair.
  EXPECT_EQ(stats.value().iterative_cells, 2U);
  EXPECT_EQ(stats.value().cells_evaluated, 2U);
  EXPECT_EQ(stats.value().cycle_cells, 0U);

  Value a1 = StoredValue(wb, 0U, 0U, 0U);
  Value b1 = StoredValue(wb, 0U, 0U, 1U);
  ASSERT_TRUE(a1.is_number()) << "A1 expected numeric, got " << (a1.is_error() ? static_cast<int>(a1.as_error()) : -1);
  ASSERT_TRUE(b1.is_number()) << "B1 expected numeric, got " << (b1.is_error() ? static_cast<int>(b1.as_error()) : -1);
  EXPECT_EQ(a1.as_number(), 1.0);
  EXPECT_EQ(b1.as_number(), 0.0);
}

TEST(WorkbookIterative, EnabledAveragingCycleConvergesToSharedValue) {
  // A1 = B1 / 2 + 10, B1 = A1.
  // Substituting B1 = A1 into A1 = B1 / 2 + 10 -> A1 = A1 / 2 + 10
  // -> A1 / 2 = 10 -> A1 = 20. The system has a true fixed point
  // (A1, B1) = (20, 20), reached geometrically.
  Workbook wb = Workbook::create();
  // Manual mode: the explicit recalc is the only solve.
  wb.set_calc_mode(CalcMode::kManual);
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=B1/2+10")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 1U, "=A1")));

  IterativeOptions opts;
  opts.enabled = true;
  opts.max_iterations = 200U;
  opts.max_change = 0.0001;
  wb.set_iterative_options(opts);

  auto stats = wb.recalc(eval::default_registry());
  ASSERT_TRUE(static_cast<bool>(stats));
  EXPECT_EQ(stats.value().iterative_cells, 2U);
  EXPECT_EQ(stats.value().cycle_cells, 0U);

  Value a1 = StoredValue(wb, 0U, 0U, 0U);
  Value b1 = StoredValue(wb, 0U, 0U, 1U);
  ASSERT_TRUE(a1.is_number());
  ASSERT_TRUE(b1.is_number());
  EXPECT_NEAR(a1.as_number(), 20.0, 0.001);
  EXPECT_NEAR(b1.as_number(), 20.0, 0.001);
}

TEST(WorkbookIterative, WholeColumnAggregateCycleConvergesAndCountsBothCells) {
  Workbook wb = Workbook::create();
  // Manual mode: the explicit recalc is the only solve.
  wb.set_calc_mode(CalcMode::kManual);
  // A1 = C1 * 0.5 + 1 and C1 = SUM(A:A) form a cycle through a compact
  // whole-column dependency. The ordering edge must preserve the fresh A1
  // value before C1 is evaluated on each Gauss-Seidel sweep.
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=C1*0.5+1")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 2U, "=SUM(A:A)")));

  IterativeOptions opts;
  opts.enabled = true;
  opts.max_iterations = 200U;
  opts.max_change = 1e-9;
  wb.set_iterative_options(opts);

  auto stats = wb.recalc(eval::default_registry());
  ASSERT_TRUE(static_cast<bool>(stats));
  EXPECT_EQ(stats.value().iterative_cells, 2U);
  EXPECT_EQ(stats.value().cycle_cells, 0U);

  const Value a1 = StoredValue(wb, 0U, 0U, 0U);
  const Value c1 = StoredValue(wb, 0U, 0U, 2U);
  ASSERT_TRUE(a1.is_number());
  ASSERT_TRUE(c1.is_number());
  EXPECT_NEAR(a1.as_number(), 2.0, 1e-6);
  EXPECT_NEAR(c1.as_number(), 2.0, 1e-6);
}

TEST(WorkbookIterative, EnabledGrowingCycleKeepsFiniteApproximation) {
  // A1 = 2 * A1 + 1: a single-cell self-referential SCC whose recurrence
  // grows without bound. Excel has no residual-growth cutoff, so 100
  // iterations from a blank seed simply leave `2^100 - 1` in the cell.
  // Only an actual non-finite result would surface #NUM!.
  Workbook wb = Workbook::create();
  // Manual mode: the explicit recalc is the only solve.
  wb.set_calc_mode(CalcMode::kManual);
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=2*A1+1")));

  IterativeOptions opts;
  opts.enabled = true;
  opts.max_iterations = 100U;
  opts.max_change = 0.001;
  wb.set_iterative_options(opts);

  auto stats = wb.recalc(eval::default_registry());
  ASSERT_TRUE(static_cast<bool>(stats));
  // The solve never met `max_change`, so the members are tallied as
  // unresolved rather than iterative.
  EXPECT_EQ(stats.value().cycle_cells, 1U);
  EXPECT_EQ(stats.value().iterative_cells, 0U);

  Value a1 = StoredValue(wb, 0U, 0U, 0U);
  ASSERT_TRUE(a1.is_number()) << "iteration-limit exhaustion must retain the last approximation";
  EXPECT_EQ(a1.as_number(), std::pow(2.0, 100.0) - 1.0);
}

TEST(WorkbookIterative, MaxIterationsHonoured) {
  // Convergent-but-slow recurrence: A1 = (A1 + 1000) / 2, fixed point at
  // A1 = 1000. With max_iterations = 3 and a tight max_change the solver
  // cannot converge in time. Excel leaves the last approximation in the
  // cell, so three halvings from a blank seed give 500, 750, 875.
  Workbook wb = Workbook::create();
  // Manual mode: the explicit recalc is the only solve.
  wb.set_calc_mode(CalcMode::kManual);
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=(A1+1000)/2")));

  IterativeOptions opts;
  opts.enabled = true;
  opts.max_iterations = 3U;
  opts.max_change = 1e-9;
  wb.set_iterative_options(opts);

  auto stats = wb.recalc(eval::default_registry());
  ASSERT_TRUE(static_cast<bool>(stats));
  EXPECT_EQ(stats.value().cycle_cells, 1U);
  EXPECT_EQ(stats.value().iterative_cells, 0U);

  Value a1 = StoredValue(wb, 0U, 0U, 0U);
  ASSERT_TRUE(a1.is_number()) << "iteration-limit exhaustion must retain the last approximation";
  EXPECT_EQ(a1.as_number(), 875.0);
}

TEST(WorkbookIterative, OptionsRoundTrip) {
  // Sanity: `set_iterative_options` round-trips through
  // `iterative_options()` and the defaults match the documented Excel
  // values.
  Workbook wb = Workbook::create();
  EXPECT_FALSE(wb.iterative_options().enabled);
  EXPECT_EQ(wb.iterative_options().max_iterations, 100U);
  EXPECT_EQ(wb.iterative_options().max_change, 0.001);

  IterativeOptions opts;
  opts.enabled = true;
  opts.max_iterations = 42U;
  opts.max_change = 0.5;
  wb.set_iterative_options(opts);
  EXPECT_TRUE(wb.iterative_options().enabled);
  EXPECT_EQ(wb.iterative_options().max_iterations, 42U);
  EXPECT_EQ(wb.iterative_options().max_change, 0.5);
}

// The count is stored as given: any uint32, 0 included, with no cap.
TEST(WorkbookIterative, OptionsStoreTheIterationCountVerbatim) {
  Workbook wb = Workbook::create();

  IterativeOptions opts;
  opts.enabled = true;
  opts.max_change = 0.0;
  for (const std::uint32_t count :
       {std::numeric_limits<std::uint32_t>::max(), kMaxIterationsCap + 1U, kMaxIterationsCap, 1U, 0U}) {
    opts.max_iterations = count;
    wb.set_iterative_options(opts);
    EXPECT_EQ(wb.iterative_options().max_iterations, count);
  }
}

// A count of 0 runs no pass: a cycle member entered under it has no prior value and reads 0.
TEST(WorkbookIterative, ZeroCountLeavesAFreshCycleMemberAtZero) {
  for (const bool parallel : {false, true}) {
    SCOPED_TRACE(parallel);
    Workbook wb = Workbook::create();
    IterativeOptions opts;
    opts.enabled = true;
    opts.max_iterations = 0U;
    wb.set_iterative_options(opts);
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=A1+1")));

    if (parallel) {
      eval::SchedulerConfig cfg;
      cfg.num_threads = 2U;
      ASSERT_TRUE(static_cast<bool>(wb.recalc_parallel(eval::default_registry(), cfg, nullptr)));
    } else {
      ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
    }
    const Value a1 = StoredValue(wb, 0U, 0U, 0U);
    ASSERT_TRUE(a1.is_number());
    EXPECT_EQ(a1.as_number(), 0.0);
  }
}

TEST(WorkbookIterative, GenuineRefFromEnabledSolveSeedsTheNextSolve) {
  // A #REF! produced by an enabled solve is a real value, so the next solve
  // seeds from it (IFERROR -> 0, ending at 99).
  Workbook wb = Workbook::create();
  IterativeOptions enabled;
  enabled.enabled = true;
  enabled.max_iterations = 100U;
  enabled.max_change = 1e-9;
  wb.set_iterative_options(enabled);
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 1U, Value::boolean(true))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=IF(B1,#REF!,IFERROR(A1+1,0))")));

  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  const Value first = StoredValue(wb, 0U, 0U, 0U);
  ASSERT_TRUE(first.is_error());
  EXPECT_EQ(first.as_error(), ErrorCode::Ref);

  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 1U, Value::boolean(false))));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  const Value second = StoredValue(wb, 0U, 0U, 0U);
  ASSERT_TRUE(second.is_number()) << second.debug_to_string();
  EXPECT_EQ(second.as_number(), 99.0);
}

TEST(WorkbookIterative, GenuineRefFromEnabledSolveSeedsTheNextParallelSolve) {
  // Parallel-scheduler counterpart of the serial test above.
  eval::SchedulerConfig cfg;
  cfg.num_threads = 2U;
  Workbook wb = Workbook::create();
  IterativeOptions enabled;
  enabled.enabled = true;
  enabled.max_iterations = 100U;
  enabled.max_change = 1e-9;
  wb.set_iterative_options(enabled);
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 1U, Value::boolean(true))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=IF(B1,#REF!,IFERROR(A1+1,0))")));

  ASSERT_TRUE(static_cast<bool>(wb.recalc_parallel(eval::default_registry(), cfg, nullptr)));
  const Value first = StoredValue(wb, 0U, 0U, 0U);
  ASSERT_TRUE(first.is_error());
  EXPECT_EQ(first.as_error(), ErrorCode::Ref);

  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 1U, Value::boolean(false))));
  ASSERT_TRUE(static_cast<bool>(wb.recalc_parallel(eval::default_registry(), cfg, nullptr)));
  const Value second = StoredValue(wb, 0U, 0U, 0U);
  ASSERT_TRUE(second.is_number()) << second.debug_to_string();
  EXPECT_EQ(second.as_number(), 99.0);
}

TEST(EditCalc, IterationOffClosingEditKeepsInputTimeValues) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(WriteCountedFormula(wb, 0U, 0U, "=B1+1"));
  EXPECT_EQ(wb.edit_calc_counters().passes, 0U);

  ASSERT_TRUE(WriteCountedFormula(wb, 0U, 1U, "=A1+1"));
  const Value a1 = StoredValue(wb, 0U, 0U, 0U);
  const Value b1 = StoredValue(wb, 0U, 0U, 1U);
  ASSERT_TRUE(a1.is_number());
  ASSERT_TRUE(b1.is_number());
  EXPECT_EQ(a1.as_number(), 1.0);
  EXPECT_EQ(b1.as_number(), 0.0);
  const EditCalcCounters counters = wb.edit_calc_counters();
  EXPECT_EQ(counters.settles, 1U);
  EXPECT_EQ(counters.passes, 1U);
}

TEST(EditCalc, ThreeCellCycleKeepsInputTimeValuesInEveryWriteOrder) {
  constexpr std::array<std::array<std::uint32_t, 3>, 6> kOrders = {{
      {{0U, 1U, 2U}},
      {{0U, 2U, 1U}},
      {{1U, 0U, 2U}},
      {{1U, 2U, 0U}},
      {{2U, 0U, 1U}},
      {{2U, 1U, 0U}},
  }};
  constexpr std::array<std::string_view, 3> kFormulas = {"=B1+1", "=C1+1", "=A1+1"};

  for (const auto& order : kOrders) {
    SCOPED_TRACE(order[0]);
    SCOPED_TRACE(order[1]);
    SCOPED_TRACE(order[2]);
    Workbook wb = Workbook::create();
    for (const std::uint32_t cell : order) {
      ASSERT_TRUE(WriteCountedFormula(wb, 0U, cell, kFormulas[cell]));
    }

    const std::uint32_t last = order[2];
    const std::uint32_t predecessor = (last + 2U) % 3U;
    for (std::uint32_t cell = 0U; cell < 3U; ++cell) {
      const Value value = StoredValue(wb, 0U, 0U, cell);
      ASSERT_TRUE(value.is_number()) << "cell " << cell << ": " << value.debug_to_string();
      const double expected = cell == last ? 0.0 : cell == predecessor ? 1.0 : 2.0;
      EXPECT_EQ(value.as_number(), expected) << "cell " << cell;
    }
  }
}

TEST(EditCalc, CountedPassCountsAndCycleMembershipCacheFollowEdits) {
  Workbook wb = Workbook::create();
  EnableSinglePassIteration(wb);
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 1U, Value::number(1.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 2U, Value::number(5.0))));
  ASSERT_TRUE(WriteCountedFormula(wb, 0U, 0U, "=A1+B1"));
  ASSERT_TRUE(StoredValue(wb, 0U, 0U, 0U).is_number());
  EXPECT_EQ(StoredValue(wb, 0U, 0U, 0U).as_number(), 1.0);

  const std::uint64_t initial_tarjan_runs = wb.recalc_engine().explicit_cycle_tarjan_runs();
  ASSERT_TRUE(static_cast<bool>(wb.begin_counted_edit(eval::default_registry(), EditSettle::kWhenCounting)));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 1U, Value::number(2.0))));
  ASSERT_TRUE(static_cast<bool>(wb.finish_counted_edit(eval::default_registry(), EditPasses{1U, false}, true)));
  EXPECT_EQ(wb.edit_calc_counters().passes, 2U);
  EXPECT_EQ(wb.recalc_engine().explicit_cycle_tarjan_runs(), initial_tarjan_runs);
  ASSERT_TRUE(StoredValue(wb, 0U, 0U, 0U).is_number());
  EXPECT_EQ(StoredValue(wb, 0U, 0U, 0U).as_number(), 3.0);

  ASSERT_TRUE(static_cast<bool>(wb.begin_counted_edit(eval::default_registry(), EditSettle::kWhenCounting)));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 1U, Value::number(3.0))));
  ASSERT_TRUE(static_cast<bool>(wb.finish_counted_edit(eval::default_registry(), EditPasses{2U, false}, true)));
  EXPECT_EQ(wb.edit_calc_counters().passes, 4U);
  ASSERT_TRUE(StoredValue(wb, 0U, 0U, 0U).is_number());
  EXPECT_EQ(StoredValue(wb, 0U, 0U, 0U).as_number(), 9.0);

  ASSERT_TRUE(static_cast<bool>(wb.begin_counted_edit(eval::default_registry(), EditSettle::kWhenCounting)));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 1U, Value::number(4.0))));
  ASSERT_TRUE(static_cast<bool>(wb.finish_counted_edit(eval::default_registry(), EditPasses{1U, true}, true)));
  EXPECT_EQ(wb.edit_calc_counters().passes, 5U);
  ASSERT_TRUE(StoredValue(wb, 0U, 0U, 0U).is_number());
  EXPECT_EQ(StoredValue(wb, 0U, 0U, 0U).as_number(), 13.0);

  ASSERT_TRUE(static_cast<bool>(wb.begin_counted_edit(eval::default_registry(), EditSettle::kWhenCounting)));
  ASSERT_TRUE(static_cast<bool>(wb.finish_counted_edit(eval::default_registry(), EditPasses{1U, true}, true)));
  EXPECT_EQ(wb.edit_calc_counters().passes, 5U);

  ASSERT_TRUE(static_cast<bool>(wb.begin_counted_edit(eval::default_registry(), EditSettle::kWhenCounting)));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=A1+C1")));
  ASSERT_TRUE(static_cast<bool>(wb.finish_counted_edit(eval::default_registry(), EditPasses{1U, false}, true)));
  EXPECT_EQ(wb.recalc_engine().explicit_cycle_tarjan_runs(), initial_tarjan_runs + 1U);
  ASSERT_TRUE(StoredValue(wb, 0U, 0U, 0U).is_number());
  EXPECT_EQ(StoredValue(wb, 0U, 0U, 0U).as_number(), 5.0);

  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=C1")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  EXPECT_FALSE(wb.recalc_engine().has_cycle_state());
}

TEST(EditCalc, ManualModeLeavesTheCycleForAnExplicitPass) {
  Workbook wb = Workbook::create();
  wb.set_calc_mode(CalcMode::kManual);
  EnableSinglePassIteration(wb);
  ASSERT_TRUE(WriteCountedFormula(wb, 0U, 0U, "=A1+1"));
  EXPECT_EQ(wb.edit_calc_counters().settles, 0U);
  EXPECT_EQ(wb.edit_calc_counters().passes, 0U);
  EXPECT_TRUE(wb.has_dirty_cells());
  EXPECT_TRUE(wb.counts_edits());
  EXPECT_FALSE(wb.recalc_engine().has_cycle_state());

  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  ASSERT_TRUE(StoredValue(wb, 0U, 0U, 0U).is_number());
  EXPECT_EQ(StoredValue(wb, 0U, 0U, 0U).as_number(), 1.0);
  EXPECT_TRUE(wb.recalc_engine().has_cycle_state());
  EXPECT_EQ(wb.edit_calc_counters().settles, 0U);
  EXPECT_EQ(wb.edit_calc_counters().passes, 0U);
}

TEST(EditCalc, FailedSettleLeavesDirtyStateAndLaterEditRecovers) {
  Workbook wb = Workbook::create();
  EnableSinglePassIteration(wb);
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 1U, Value::number(1.0))));
  ASSERT_TRUE(WriteCountedFormula(wb, 0U, 0U, "=A1+B1"));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 1U, Value::number(2.0))));
  wb.inject_calc_failures_for_testing(2U);
  const EditCalcCounters before = wb.edit_calc_counters();

  ASSERT_TRUE(static_cast<bool>(wb.begin_counted_edit(eval::default_registry(), EditSettle::kWhenCounting)));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 1U, Value::number(3.0))));
  auto failed_finish = wb.finish_counted_edit(eval::default_registry(), EditPasses{1U, false}, true);
  ASSERT_FALSE(static_cast<bool>(failed_finish));
  EXPECT_EQ(failed_finish.error().code, FormulonErrorCode::kGraphScheduleFailed);
  EXPECT_TRUE(wb.has_dirty_cells());
  EXPECT_EQ(wb.sheet(0U).resolve_cell_value(0U, 1U), Value::number(3.0));
  EXPECT_EQ(wb.edit_calc_counters().settles, before.settles + 1U);
  EXPECT_EQ(wb.edit_calc_counters().passes, before.passes + 1U);

  ASSERT_TRUE(static_cast<bool>(wb.begin_counted_edit(eval::default_registry(), EditSettle::kWhenCounting)));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=B1*2")));
  ASSERT_TRUE(static_cast<bool>(wb.finish_counted_edit(eval::default_registry(), EditPasses{1U, false}, true)));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  EXPECT_FALSE(wb.has_dirty_cells());
  ASSERT_TRUE(StoredValue(wb, 0U, 0U, 0U).is_number());
  EXPECT_EQ(StoredValue(wb, 0U, 0U, 0U).as_number(), 6.0);
}

TEST(EditCalc, FailedEditSettlesCellsDirtiedBeforeFailure) {
  Workbook wb = Workbook::create();
  EnableSinglePassIteration(wb);
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 1U, Value::number(1.0))));
  ASSERT_TRUE(WriteCountedFormula(wb, 0U, 0U, "=A1+B1"));
  const EditCalcCounters before = wb.edit_calc_counters();

  ASSERT_TRUE(static_cast<bool>(wb.begin_counted_edit(eval::default_registry(), EditSettle::kWhenCounting)));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 1U, Value::number(2.0))));
  ASSERT_TRUE(static_cast<bool>(wb.finish_counted_edit(eval::default_registry(), EditPasses{1U, false}, false)));
  EXPECT_EQ(wb.edit_calc_counters().settles, before.settles + 1U);
  EXPECT_EQ(wb.edit_calc_counters().passes, before.passes);
  EXPECT_FALSE(wb.has_dirty_cells());
  ASSERT_TRUE(StoredValue(wb, 0U, 0U, 0U).is_number());
  EXPECT_EQ(StoredValue(wb, 0U, 0U, 0U).as_number(), 3.0);
}

TEST(EditCalc, FailedFirstPassKeepsACyclePending) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.begin_counted_edit(eval::default_registry(), EditSettle::kWhenCounting)));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=A1+1")));
  wb.inject_calc_failures_for_testing(1U);
  const auto result = wb.finish_counted_edit(eval::default_registry(), EditPasses{1U, false}, true);
  ASSERT_FALSE(static_cast<bool>(result));
  EXPECT_EQ(result.error().code, FormulonErrorCode::kGraphScheduleFailed);
  EXPECT_FALSE(wb.recalc_engine().has_cycle_state());
  EXPECT_TRUE(wb.counts_edits());
  EXPECT_TRUE(wb.has_dirty_cells());
  ASSERT_TRUE(static_cast<bool>(wb.ensure_calculated(eval::default_registry())));
  EXPECT_TRUE(wb.recalc_engine().has_cycle_state());
}

struct ProgressProbe {
  std::uint32_t calls = 0U;
  bool keep_going = false;
};

bool CountProgress(std::uint32_t, double, std::uint32_t, void* data) {
  auto& probe = *static_cast<ProgressProbe*>(data);
  ++probe.calls;
  return probe.keep_going;
}

// A1 and B1 form a cycle fed by C1; after the first recalc C1 is rewritten so the cycle is dirty.
void MakeDirtyCycle(Workbook& wb) {
  EnableSinglePassIteration(wb);
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 2U, Value::number(1.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=B1+C1")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 1U, "=A1+1")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  ASSERT_TRUE(wb.recalc_engine().has_cycle_state());
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 2U, Value::number(2.0))));
  ASSERT_TRUE(wb.has_dirty_cells());
}

TEST(ProgressAbort, AbortedSettleEndsExplicitRecalc) {
  Workbook wb = Workbook::create();
  ASSERT_NO_FATAL_FAILURE(MakeDirtyCycle(wb));
  ProgressProbe probe;
  wb.set_iterative_progress(&CountProgress, &probe);
  const std::uint64_t settles = wb.edit_calc_counters().settles;

  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  EXPECT_EQ(probe.calls, 1U);
  EXPECT_EQ(wb.edit_calc_counters().settles, settles + 1U);

  // The next call is not latched.
  probe = ProgressProbe{0U, true};
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  wb.set_iterative_progress(nullptr, nullptr);
  EXPECT_GE(probe.calls, 1U);
  EXPECT_FALSE(wb.has_dirty_cells());
}

TEST(ProgressAbort, AbortedSettleEndsExplicitParallelRecalc) {
  Workbook wb = Workbook::create();
  ASSERT_NO_FATAL_FAILURE(MakeDirtyCycle(wb));
  ProgressProbe probe;
  wb.set_iterative_progress(&CountProgress, &probe);
  eval::SchedulerConfig cfg;
  cfg.num_threads = 2U;

  ASSERT_TRUE(static_cast<bool>(wb.recalc_parallel(eval::default_registry(), cfg, nullptr)));
  EXPECT_EQ(probe.calls, 1U);

  probe = ProgressProbe{0U, true};
  ASSERT_TRUE(static_cast<bool>(wb.recalc_parallel(eval::default_registry(), cfg, nullptr)));
  wb.set_iterative_progress(nullptr, nullptr);
  EXPECT_GE(probe.calls, 1U);
  EXPECT_FALSE(wb.has_dirty_cells());
}

TEST(ProgressAbort, AbortedEditSettleAppliesTheEditWithoutCalculating) {
  Workbook wb = Workbook::create();
  ASSERT_NO_FATAL_FAILURE(MakeDirtyCycle(wb));
  ProgressProbe probe;
  wb.set_iterative_progress(&CountProgress, &probe);
  const EditCalcCounters before = wb.edit_calc_counters();

  ASSERT_TRUE(static_cast<bool>(wb.begin_counted_edit(eval::default_registry(), EditSettle::kWhenCounting)));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 2U, Value::number(3.0))));
  ASSERT_TRUE(static_cast<bool>(wb.finish_counted_edit(eval::default_registry(), EditPasses{1U, false}, true)));
  wb.set_iterative_progress(nullptr, nullptr);
  EXPECT_EQ(probe.calls, 1U);
  EXPECT_EQ(wb.edit_calc_counters().settles, before.settles + 1U);
  EXPECT_EQ(wb.edit_calc_counters().passes, before.passes);
  EXPECT_EQ(wb.sheet(0U).resolve_cell_value(0U, 2U), Value::number(3.0));
  EXPECT_TRUE(wb.has_dirty_cells());
}

TEST(ProgressAbort, LaterComponentsOfTheAbortedCalculationSkipTheCallback) {
  for (const bool parallel : {false, true}) {
    SCOPED_TRACE(parallel);
    Workbook wb = Workbook::create();
    // Manual mode: the explicit recalc is the only calculation.
    wb.set_calc_mode(CalcMode::kManual);
    IterativeOptions options;
    options.enabled = true;
    options.max_iterations = 100U;
    options.max_change = 1e-12;
    wb.set_iterative_options(options);
    // C1 sits between the cycles, so they are solved as two components.
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=(B1+10)/2")));
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 1U, "=A1")));
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 2U, "=B1")));
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 3U, "=(E1+C1)/2")));
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 4U, "=D1")));
    ProgressProbe probe;
    wb.set_iterative_progress(&CountProgress, &probe);

    if (parallel) {
      eval::SchedulerConfig cfg;
      cfg.num_threads = 2U;
      ASSERT_TRUE(static_cast<bool>(wb.recalc_parallel(eval::default_registry(), cfg, nullptr)));
    } else {
      ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
    }
    wb.set_iterative_progress(nullptr, nullptr);
    EXPECT_EQ(probe.calls, 1U);
    // The second cycle stops after its first sweep, as the aborted one did.
    ASSERT_TRUE(StoredValue(wb, 0U, 0U, 0U).is_number());
    EXPECT_EQ(StoredValue(wb, 0U, 0U, 0U).as_number(), 5.0);
    ASSERT_TRUE(StoredValue(wb, 0U, 0U, 3U).is_number());
    EXPECT_EQ(StoredValue(wb, 0U, 0U, 3U).as_number(), 2.5);
  }
}

struct StopAtProbe {
  std::uint32_t calls = 0U;
  std::uint32_t stop_at = 0U;
};

bool StopAtProgressCallback(std::uint32_t, double, std::uint32_t, void* data) {
  auto& probe = *static_cast<StopAtProbe*>(data);
  ++probe.calls;
  return probe.calls < probe.stop_at;
}

// A count no host would wait out is bounded by the progress callback, which is consulted after every pass.
TEST(ProgressAbort, HugeCountIsInterruptedByTheCallback) {
  for (const bool parallel : {false, true}) {
    SCOPED_TRACE(parallel);
    Workbook wb = Workbook::create();
    wb.set_calc_mode(CalcMode::kManual);
    IterativeOptions options;
    options.enabled = true;
    options.max_iterations = 4000000000U;
    options.max_change = 1e-12;
    wb.set_iterative_options(options);
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=A1+1")));
    StopAtProbe probe;
    probe.stop_at = 5U;
    wb.set_iterative_progress(&StopAtProgressCallback, &probe);

    if (parallel) {
      eval::SchedulerConfig cfg;
      cfg.num_threads = 2U;
      ASSERT_TRUE(static_cast<bool>(wb.recalc_parallel(eval::default_registry(), cfg, nullptr)));
    } else {
      ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
    }
    wb.set_iterative_progress(nullptr, nullptr);
    EXPECT_EQ(probe.calls, 5U);
    ASSERT_TRUE(StoredValue(wb, 0U, 0U, 0U).is_number());
    EXPECT_EQ(StoredValue(wb, 0U, 0U, 0U).as_number(), 5.0);
  }
}

TEST(EditCalc, BeginRefusesReentryInEveryMode) {
  Workbook wb = Workbook::create();
  for (const CalcMode mode : {CalcMode::kAuto, CalcMode::kAutoNoTable, CalcMode::kManual}) {
    wb.set_calc_mode(mode);
    const eval::detail::RecalcReentryGuard calculating;
    const auto result = wb.begin_counted_edit(eval::default_registry(), EditSettle::kNever);
    ASSERT_FALSE(static_cast<bool>(result));
    EXPECT_EQ(result.error().code, FormulonErrorCode::kGraphRecalcReentrant);
    EXPECT_EQ(wb.formula_write_closure(0U, 0U, 0U, 0U, 0U, "=A1"), EditClosure::kCannot);
  }
  EXPECT_FALSE(wb.has_dirty_cells());
}

TEST(EditCalc, ManualOverflowPassesOnlyWhenTheGraphHasACycle) {
  enum class Shape { kAcyclic, kCycle, kThreeDimensional };
  for (const Shape shape : {Shape::kAcyclic, Shape::kCycle, Shape::kThreeDimensional}) {
    SCOPED_TRACE(static_cast<int>(shape));
    Workbook wb = Workbook::create();
    wb.set_calc_mode(CalcMode::kManual);
    if (shape == Shape::kCycle) {
      ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=A1+1")));
    } else if (shape == Shape::kThreeDimensional) {
      wb.add_sheet("Tail");
      ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=SUM(Sheet1:Tail!B1)")));
    }
    for (std::uint32_t row = 1U; row <= 1025U; ++row) {
      ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, row, 0U, "=1")));
    }
    ASSERT_TRUE(static_cast<bool>(wb.begin_counted_edit(eval::default_registry(), EditSettle::kWhenCounting)));
    wb.set_calc_mode(CalcMode::kAuto);
    ASSERT_TRUE(static_cast<bool>(wb.finish_counted_edit(eval::default_registry(), EditPasses{1U, false}, true)));
    EXPECT_EQ(wb.edit_calc_counters().settles, 0U);
    const std::uint64_t first_passes = shape == Shape::kCycle ? 1U : 0U;
    EXPECT_EQ(wb.edit_calc_counters().passes, first_passes);
    EXPECT_EQ(wb.counts_edits(), shape == Shape::kCycle);
    ASSERT_TRUE(static_cast<bool>(wb.begin_counted_edit(eval::default_registry(), EditSettle::kWhenCounting)));
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 1U, Value::number(1.0))));
    ASSERT_TRUE(static_cast<bool>(wb.finish_counted_edit(eval::default_registry(), EditPasses{1U, false}, true)));
    EXPECT_EQ(wb.edit_calc_counters().passes, first_passes + (shape == Shape::kCycle ? 1U : 0U));
  }
}

TEST(EditCalc, StableOffsetEdgesKeepTheIterativeMembersCache) {
  Workbook wb = Workbook::create();
  EnableSinglePassIteration(wb);
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 1U, Value::number(1.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 1U, 3U, "=B1")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=A1+OFFSET(D1,1,0)")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  const auto& engine = wb.recalc_engine();
  EXPECT_TRUE(engine.dep_graph().has_dependency_source({0U, 0U, 0U}, {0U, 1U, 3U},
                                                       eval::DepGraph::DependencySource::kDynamicReference));
  const auto revision = engine.dep_graph().revision();
  const auto runs = engine.explicit_cycle_tarjan_runs();
  ASSERT_TRUE(static_cast<bool>(wb.begin_counted_edit(eval::default_registry(), EditSettle::kWhenCounting)));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 1U, Value::number(2.0))));
  ASSERT_TRUE(static_cast<bool>(wb.finish_counted_edit(eval::default_registry(), EditPasses{1U, false}, true)));
  EXPECT_EQ(engine.dep_graph().revision(), revision);
  EXPECT_EQ(engine.explicit_cycle_tarjan_runs(), runs);

  wb.set_iterative_options(IterativeOptions{});
  EnableSinglePassIteration(wb);
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  EXPECT_EQ(engine.explicit_cycle_tarjan_runs(), runs + 1U);
}

TEST(EditCalc, TableRenameKeepsSpillsDynamicReadsAndCycleValues) {
  Workbook wb = Workbook::create();
  EnableSinglePassIteration(wb);
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_text(0U, 0U, 1U, "Col")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 1U, 1U, Value::number(2.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 2U, 1U, Value::number(3.0))));
  TableMetadata table;
  table.name = table.display_name = "PriorTable";
  table.ref = "B1:B3";
  table.columns.emplace_back(1U, "Col", "", "", "");
  const auto index = wb.add_table(std::move(table));
  ASSERT_TRUE(static_cast<bool>(index));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 3U, Value::number(4.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 1U, 4U, "=D1")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 5U, "=SUM(PriorTable[Col])+OFFSET(E1,1,0)")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 6U, "=PriorTable[Col]")));
  ASSERT_TRUE(WriteCountedFormula(wb, 0U, 0U, "=A1+1"));
  ASSERT_NE(wb.sheet(0U).spill_region_at_anchor(0U, 6U), nullptr);
  const auto& engine = wb.recalc_engine();
  const auto revision = engine.dep_graph().revision();
  const auto dirty_marks = engine.dirty_mark_count();
  const auto prior = StoredValue(wb, 0U, 0U, 0U);
  ASSERT_TRUE(prior.is_number());
  ASSERT_TRUE(engine.dep_graph().has_dependency_source({0U, 0U, 5U}, {0U, 1U, 4U},
                                                       eval::DepGraph::DependencySource::kDynamicReference));
  ASSERT_TRUE(static_cast<bool>(wb.rename_table(index.value(), "NextTable", "NextTable")));
  EXPECT_EQ(engine.dep_graph().revision(), revision);
  EXPECT_EQ(engine.dirty_mark_count(), dirty_marks);
  EXPECT_EQ(StoredValue(wb, 0U, 0U, 0U), prior);
  EXPECT_FALSE(wb.has_dirty_cells());
  EXPECT_NE(wb.sheet(0U).spill_region_at_anchor(0U, 6U), nullptr);
  EXPECT_EQ(wb.sheet(0U).resolve_cell_value(1U, 6U), Value::number(3.0));
  EXPECT_TRUE(engine.dep_graph().has_dependency_source({0U, 0U, 5U}, {0U, 1U, 4U},
                                                       eval::DepGraph::DependencySource::kDynamicReference));

  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 7U, "=SUM(FinalTable[Col])")));
  ASSERT_TRUE(static_cast<bool>(wb.ensure_calculated(eval::default_registry())));
  ASSERT_TRUE(static_cast<bool>(wb.rename_table(index.value(), "FinalTable", "FinalTable")));
  EXPECT_TRUE(engine.awaits_recalc({0U, 0U, 7U}));
  EXPECT_FALSE(engine.awaits_recalc({0U, 0U, 0U}));
  EXPECT_FALSE(engine.dirty().contains({0U, 0U, 5U}));
  EXPECT_FALSE(engine.awaits_recalc({0U, 0U, 6U}));

  ASSERT_TRUE(static_cast<bool>(wb.begin_counted_edit(eval::default_registry(), EditSettle::kWhenCounting)));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 3U, Value::number(8.0))));
  ASSERT_TRUE(static_cast<bool>(wb.finish_counted_edit(eval::default_registry(), EditPasses{1U, false}, true)));
  EXPECT_EQ(StoredValue(wb, 0U, 0U, 0U), Value::number(prior.as_number() + 1.0));
  EXPECT_EQ(StoredValue(wb, 0U, 0U, 5U), Value::number(13.0));
  EXPECT_EQ(StoredValue(wb, 0U, 0U, 7U), Value::number(5.0));
}

}  // namespace
}  // namespace formulon
