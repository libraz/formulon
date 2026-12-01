// Concurrency scheduler tests grouped by fixture size and execution mode.
// Shared probes and workbook-pair helpers live in scheduler_test_helpers.h.

#include "scheduler_test_helpers.h"

namespace formulon::eval {
namespace {

using namespace scheduler_test;

std::vector<CellNodeId> CycleMarks(const Workbook& wb) {
  std::vector<CellNodeId> marks;
  wb.recalc_engine().cycle_mark_cells(0U, &marks);
  return marks;
}

void SetSinglePassIteration(Workbook& wb) {
  IterativeOptions options;
  options.enabled = true;
  options.max_iterations = 1U;
  options.max_change = 0.0;
  wb.set_iterative_options(options);
}

TEST(Scheduler, EmptyWorkbookProducesZeroStats) {
  Workbook wb = Workbook::create();
  SchedulerStats stats;
  SchedulerConfig cfg;
  cfg.num_threads = 4U;
  auto result = wb.recalc_parallel(default_registry(), cfg, &stats);
  ASSERT_TRUE(static_cast<bool>(result));
  EXPECT_EQ(stats.cells_evaluated, 0U);
  EXPECT_EQ(stats.sccs_processed, 0U);
  EXPECT_EQ(stats.parallel_steps, 0U);
  EXPECT_EQ(stats.serial_fallback_steps, 0U);
  EXPECT_EQ(stats.cycle_recoveries, 0U);
}

TEST(Scheduler, SingleConstantCellSingleThread) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 0U, Value::number(42.0))));
  SchedulerStats stats;
  SchedulerConfig cfg;
  cfg.num_threads = 1U;
  ASSERT_TRUE(static_cast<bool>(wb.recalc_parallel(default_registry(), cfg, &stats)));
  EXPECT_EQ(stats.cells_evaluated, 0U);  // No formula to execute.
  EXPECT_EQ(stats.worker_threads_started, 0U);
  EXPECT_EQ(stats.worker_threads_used, 0U);
  // A literal mark may seed the dirty set but nothing in the SCC graph;
  // the standalone-dirty sweep will skip it because formula_text is empty.
}

TEST(Scheduler, SingleConstantCellEightThreads) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 0U, Value::number(42.0))));
  SchedulerStats stats;
  SchedulerConfig cfg;
  cfg.num_threads = 8U;
  ASSERT_TRUE(static_cast<bool>(wb.recalc_parallel(default_registry(), cfg, &stats)));
  EXPECT_EQ(stats.cells_evaluated, 0U);
}

TEST(Scheduler, ParallelIterativeProgressCallbackCanAbort) {
  Workbook wb = Workbook::create();
  // Manual mode: the explicit recalc is the only solve.
  wb.set_calc_mode(CalcMode::kManual);
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=(A1+1000)/2")));

  IterativeOptions options;
  options.enabled = true;
  options.max_iterations = 100U;
  options.max_change = 1e-12;
  wb.set_iterative_options(options);

  ProgressAbortAfter progress;
  progress.abort_after = 3U;
  wb.recalc_engine().set_iterative_progress(&AbortIterativeSolve, &progress);

  SchedulerConfig config;
  config.num_threads = 4U;
  ASSERT_TRUE(static_cast<bool>(wb.recalc_parallel(default_registry(), config, nullptr)));
  EXPECT_EQ(progress.calls.load(std::memory_order_relaxed), 3U);

  // Aborting is a "stop here", not a failure: the cell keeps whatever the
  // last completed pass committed, exactly as iteration-limit exhaustion
  // does. Three halvings toward the fixed point 1000 give 500, 750, 875.
  const Value value = StoredValue(wb, 0U, 0U, 0U);
  ASSERT_TRUE(value.is_number()) << "an aborted solve must retain the last approximation";
  EXPECT_DOUBLE_EQ(value.as_number(), 875.0);
}

TEST(Scheduler, IterativeProgressCallbackRunsOnCallerThread) {
  Workbook wb = Workbook::create();
  // Manual mode: the explicit recalc is the only solve.
  wb.set_calc_mode(CalcMode::kManual);
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=(A1+1000)/2")));
  // A second, disjoint self-cycle. Excel's stop test is workbook-wide, so the
  // two cycles are solved as one fused component on the caller's thread.
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 2U, "=(C1+2000)/2")));

  IterativeOptions options;
  options.enabled = true;
  options.max_iterations = 100U;
  options.max_change = 1e-6;
  wb.set_iterative_options(options);

  ProgressThreadProbe probe;
  probe.caller = std::this_thread::get_id();
  wb.recalc_engine().set_iterative_progress(&RecordIterativeProgressThread, &probe);

  SchedulerConfig config;
  config.num_threads = 4U;
  SchedulerStats stats;
  ASSERT_TRUE(static_cast<bool>(wb.recalc_parallel(default_registry(), config, &stats)));
  EXPECT_EQ(stats.cycle_recoveries, 1U);
  EXPECT_EQ(stats.cells_evaluated, 2U);
  EXPECT_EQ(stats.parallel_steps, 0U);
  EXPECT_EQ(stats.serial_fallback_steps, 1U);

  {
    std::lock_guard<std::mutex> guard(probe.mutex);
    ASSERT_FALSE(probe.callback_threads.empty());
    for (const std::thread::id callback_thread : probe.callback_threads) {
      EXPECT_EQ(callback_thread, probe.caller);
    }
  }

  const Value a1 = StoredValue(wb, 0U, 0U, 0U);
  const Value c1 = StoredValue(wb, 0U, 0U, 2U);
  ASSERT_TRUE(a1.is_number());
  ASSERT_TRUE(c1.is_number());
  EXPECT_NEAR(a1.as_number(), 1000.0, 1e-4);
  EXPECT_NEAR(c1.as_number(), 2000.0, 1e-4);
}

TEST(CycleObserver, ParallelMatchesSerial) {
  WorkbookPair wp;
  wp.serial.set_excel_profile(mac_365_ja_jp_profile());
  wp.parallel.set_excel_profile(mac_365_ja_jp_profile());
  wp.set_value(0U, 0U, 1U, Value::number(2.0));
  wp.set_formula(0U, 0U, 0U, "=SEQUENCE(B1)");
  wp.set_formula(0U, 0U, 3U, "=A1*2");
  ASSERT_TRUE(static_cast<bool>(wp.serial.recalc(default_registry())));
  SchedulerConfig cfg;
  cfg.num_threads = 4U;
  ASSERT_TRUE(static_cast<bool>(wp.parallel.recalc_parallel(default_registry(), cfg, nullptr)));

  wp.set_formula(0U, 0U, 1U, "=A1");
  wp.set_formula(0U, 0U, 7U, "=SEQUENCE(4,1)");
  wp.set_formula(0U, 2U, 6U, "=SEQUENCE(1,3)");
  RecalcBothAndExpectEqual(wp, 4U);

  for (std::uint32_t row = 0U; row < 6U; ++row) {
    for (std::uint32_t col = 0U; col < 9U; ++col) {
      EXPECT_EQ(wp.serial.sheet(0U).resolve_cell_value(row, col), wp.parallel.sheet(0U).resolve_cell_value(row, col))
          << "value mismatch at (" << row << ", " << col << ")";
    }
  }

  const Value frozen_spill_child = wp.serial.sheet(0U).resolve_cell_value(1U, 0U);
  const Value frozen_reader = wp.serial.sheet(0U).resolve_cell_value(0U, 3U);
  ASSERT_TRUE(frozen_spill_child.is_number()) << frozen_spill_child.debug_to_string();
  ASSERT_TRUE(frozen_reader.is_number()) << frozen_reader.debug_to_string();
  EXPECT_DOUBLE_EQ(frozen_spill_child.as_number(), 2.0);
  EXPECT_DOUBLE_EQ(frozen_reader.as_number(), 2.0);

  const Value h1 = StoredValue(wp.serial, 0U, 0U, 7U);
  const Value g3 = StoredValue(wp.serial, 0U, 2U, 6U);
  const bool h1_blocked = h1.is_error() && h1.as_error() == ErrorCode::Spill;
  const bool g3_blocked = g3.is_error() && g3.as_error() == ErrorCode::Spill;
  EXPECT_NE(h1_blocked, g3_blocked);
  EXPECT_EQ(wp.serial.sheet(0U).blocked_spill_anchors().size(), 1U);
  EXPECT_EQ(wp.parallel.sheet(0U).blocked_spill_anchors().size(), 1U);

  const SpillRegion* serial_member_spill = wp.serial.sheet(0U).spill_region_at_anchor(0U, 0U);
  const SpillRegion* parallel_member_spill = wp.parallel.sheet(0U).spill_region_at_anchor(0U, 0U);
  ASSERT_NE(serial_member_spill, nullptr);
  ASSERT_NE(parallel_member_spill, nullptr);
  EXPECT_EQ(serial_member_spill->rows, parallel_member_spill->rows);
  EXPECT_EQ(serial_member_spill->cols, parallel_member_spill->cols);
  EXPECT_EQ(wp.serial.recalc_engine().unresolved_cycle_cells(0U),
            wp.parallel.recalc_engine().unresolved_cycle_cells(0U));
  EXPECT_EQ(CycleMarks(wp.serial), CycleMarks(wp.parallel));
  EXPECT_EQ(CycleMarks(wp.serial),
            (std::vector<CellNodeId>{CellNodeId{0U, 0U, 0U}, CellNodeId{0U, 0U, 1U}, CellNodeId{0U, 0U, 3U}}));
}

TEST(CycleObserver, OffCycleRecalcParallelRunsOnTheCaller) {
  FunctionRegistry registry;
  FunctionDef record{};
  record.canonical_name = "RECORD_WORKER_THREAD";
  record.min_arity = 1U;
  record.max_arity = 1U;
  record.impl = &RecordWorkerThreadImpl;
  ASSERT_TRUE(static_cast<bool>(registry.register_function(record)));

  ResetWorkerThreadProbe(/*synchronize=*/false);
  Workbook wb = Workbook::create();
  constexpr std::uint32_t kRows = 16U;
  for (std::uint32_t row = 0U; row < kRows; ++row) {
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, row, 0U, Value::number(static_cast<double>(row)))));
    ASSERT_TRUE(static_cast<bool>(
        wb.set_cell_formula(0U, row, 1U, "=RECORD_WORKER_THREAD(A" + std::to_string(row + 1U) + ")")));
  }
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 40U, 0U, "=B41+1")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 40U, 1U, "=A41+1")));

  SchedulerConfig cfg;
  cfg.num_threads = 4U;
  SchedulerStats stats;
  const std::thread::id caller = std::this_thread::get_id();
  ASSERT_TRUE(static_cast<bool>(wb.recalc_parallel(registry, cfg, &stats)));
  EXPECT_EQ(stats.parallel_steps, 0U);
  EXPECT_GE(stats.serial_fallback_steps, 1U);

  std::set<std::thread::id> observed_threads;
  {
    std::lock_guard<std::mutex> guard(g_worker_thread_probe.mutex);
    observed_threads = g_worker_thread_probe.ids;
  }
  EXPECT_EQ(observed_threads, (std::set<std::thread::id>{caller}));
}

TEST(CycleObserver, OffCycleFallbackHonorsTheCallerArenaLimit) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=A1+1")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 2U, "=SEQUENCE(128,128)")));
  SchedulerConfig cfg;
  cfg.num_threads = 2U;
  cfg.max_arena_bytes = 4096U;
  const auto result = wb.recalc_parallel(default_registry(), cfg, nullptr);
  ASSERT_FALSE(static_cast<bool>(result));
  EXPECT_EQ(result.error().code, FormulonErrorCode::kOutOfMemory);
}

TEST(CycleObserver, DynamicCycleFoundInALaterWaveMatchesSerial) {
  WorkbookPair wp;
  wp.set_value(0U, 0U, 1U, Value::text("Z1"));
  wp.set_value(0U, 0U, 25U, Value::number(3.0));
  wp.set_formula(0U, 0U, 0U, "=D1+1");
  wp.set_formula(0U, 0U, 3U, "=INDIRECT(B1)");
  // E1 also reads the edited B1, so a computed E1 would be 6 rather than its prior 5.
  wp.set_formula(0U, 0U, 4U, "=A1+(B1=\"A1\")+1");
  constexpr std::uint32_t kVolatileRows = 16U;
  for (std::uint32_t row = 10U; row < 10U + kVolatileRows; ++row) {
    wp.set_formula(0U, row, 0U, "=RAND()*0+1");
  }
  RecalcBothAndExpectEqual(wp, 4U);

  wp.set_value(0U, 0U, 1U, Value::text("A1"));
  auto serial_result = wp.serial.recalc(default_registry());
  ASSERT_TRUE(static_cast<bool>(serial_result));
  SchedulerConfig cfg;
  cfg.num_threads = 4U;
  SchedulerStats parallel_stats;
  ASSERT_TRUE(static_cast<bool>(wp.parallel.recalc_parallel(default_registry(), cfg, &parallel_stats)));
  EXPECT_GE(parallel_stats.parallel_steps, 1U);
  EXPECT_GE(parallel_stats.serial_fallback_steps, 1U);
  const Value serial_reader = wp.serial.sheet(0U).resolve_cell_value(0U, 4U);
  const Value parallel_reader = wp.parallel.sheet(0U).resolve_cell_value(0U, 4U);
  ASSERT_TRUE(serial_reader.is_number()) << serial_reader.debug_to_string();
  ASSERT_TRUE(parallel_reader.is_number()) << parallel_reader.debug_to_string();
  EXPECT_DOUBLE_EQ(serial_reader.as_number(), 5.0);
  EXPECT_DOUBLE_EQ(parallel_reader.as_number(), 5.0);
  EXPECT_EQ(CycleMarks(wp.serial), CycleMarks(wp.parallel));
  EXPECT_EQ(CycleMarks(wp.serial),
            (std::vector<CellNodeId>{CellNodeId{0U, 0U, 0U}, CellNodeId{0U, 0U, 3U}, CellNodeId{0U, 0U, 4U}}));
}

TEST(CycleObserver, OnReadersJudgedOnTheCaller) {
  FunctionRegistry registry;
  FunctionDef record{};
  record.canonical_name = "RECORD_WORKER_THREAD";
  record.min_arity = 1U;
  record.max_arity = 1U;
  record.impl = &RecordWorkerThreadImpl;
  ASSERT_TRUE(static_cast<bool>(registry.register_function(record)));

  ResetWorkerThreadProbe(/*synchronize=*/false);
  Workbook wb = Workbook::create();
  SetSinglePassIteration(wb);
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=B1+1")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 1U, "=A1/2")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 2U, "=RECORD_WORKER_THREAD(A1)")));

  SchedulerConfig cfg;
  cfg.num_threads = 4U;
  const std::thread::id caller = std::this_thread::get_id();
  ASSERT_TRUE(static_cast<bool>(wb.recalc_parallel(registry, cfg, nullptr)));
  std::set<std::thread::id> observed_threads;
  {
    std::lock_guard<std::mutex> guard(g_worker_thread_probe.mutex);
    observed_threads = g_worker_thread_probe.ids;
  }
  EXPECT_EQ(observed_threads, (std::set<std::thread::id>{caller}));
  EXPECT_EQ(CycleMarks(wb),
            (std::vector<CellNodeId>{CellNodeId{0U, 0U, 0U}, CellNodeId{0U, 0U, 1U}, CellNodeId{0U, 0U, 2U}}));
}

TEST(CycleObserver, NewOnCycleReadersMarkedInParallel) {
  Workbook wb = Workbook::create();
  SetSinglePassIteration(wb);
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=B1+1")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 1U, "=A1/2")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 2U, "=A1*2")));

  SchedulerConfig cfg;
  cfg.num_threads = 4U;
  ASSERT_TRUE(static_cast<bool>(wb.recalc_parallel(default_registry(), cfg, nullptr)));
  EXPECT_EQ(CycleMarks(wb),
            (std::vector<CellNodeId>{CellNodeId{0U, 0U, 0U}, CellNodeId{0U, 0U, 1U}, CellNodeId{0U, 0U, 2U}}));
}

TEST(CycleObserver, OnComponentInternalReadersMarkedInParallel) {
  Workbook wb = Workbook::create();
  SetSinglePassIteration(wb);
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=IF(TRUE,B1,C1)")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 1U, "=A1+1")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 2U, "=A1+2")));

  SchedulerConfig cfg;
  cfg.num_threads = 4U;
  ASSERT_TRUE(static_cast<bool>(wb.recalc_parallel(default_registry(), cfg, nullptr)));
  EXPECT_EQ(CycleMarks(wb),
            (std::vector<CellNodeId>{CellNodeId{0U, 0U, 0U}, CellNodeId{0U, 0U, 1U}, CellNodeId{0U, 0U, 2U}}));
}

TEST(CycleObserver, SweptDynamicReaderMarkMatchesSerial) {
  WorkbookPair wp;
  SetSinglePassIteration(wp.serial);
  SetSinglePassIteration(wp.parallel);
  wp.set_formula(0U, 0U, 0U, "=B1+1");
  wp.set_formula(0U, 0U, 1U, "=A1/2");
  wp.set_formula(0U, 0U, 2U, "=INDIRECT(\"A1\")");
  RecalcBothAndExpectEqual(wp, 4U);

  const std::vector<CellNodeId> serial_marks = CycleMarks(wp.serial);
  const std::vector<CellNodeId> parallel_marks = CycleMarks(wp.parallel);
  EXPECT_EQ(serial_marks, parallel_marks);
  EXPECT_EQ(serial_marks,
            (std::vector<CellNodeId>{CellNodeId{0U, 0U, 0U}, CellNodeId{0U, 0U, 1U}, CellNodeId{0U, 0U, 2U}}));
}

}  // namespace
}  // namespace formulon::eval
