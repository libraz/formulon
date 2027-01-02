//
// A calculation the heap has no room for is refused with `kOutOfMemory`
// before it changes anything, and a later one gives the values.

#include <cstddef>
#include <cstdint>
#include <string>

#include "calc_settings.h"
#include "data_table.h"
#include "eval/function_registry.h"
#include "eval/recalc_engine.h"
#include "eval/scheduler.h"
#include "gtest/gtest.h"
#include "merge_range.h"
#include "sheet.h"
#include "utils/error.h"
#include "utils/heap_budget.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace {

struct UnlimitedAfter {
  ~UnlimitedAfter() { reset_heap_for_testing(); }
};

double NumberAt(const Workbook& wb, std::uint32_t row, std::uint32_t col) {
  const Cell* cell = wb.sheet(0).cell_at(row, col);
  return cell != nullptr && cell->cached_value.is_number() ? cell->cached_value.as_number() : -1.0;
}

const eval::FunctionRegistry& Registry() {
  return eval::default_registry();
}

// A1 = 1, B1 = A1 * 2, C1 = B1 + 1, all calculated; then A1 = 5 with its readers pending.
Workbook PendingBook(CalcMode mode) {
  Workbook wb = Workbook::create();
  wb.set_calc_mode(mode);
  EXPECT_TRUE(static_cast<bool>(wb.set_cell_value(0, 0, 0, Value::number(1))));
  EXPECT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 0, 1, "=A1*2")));
  EXPECT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 0, 2, "=B1+1")));
  EXPECT_TRUE(static_cast<bool>(wb.recalc(Registry())));
  EXPECT_TRUE(static_cast<bool>(wb.set_cell_value(0, 0, 0, Value::number(5))));
  return wb;
}

// `calculate` is refused without room, leaves the book as it was, and then works.
template <typename Calculate>
void ExpectRefusedThenCalculated(const char* name, Calculate&& calculate) {
  SCOPED_TRACE(name);
  const UnlimitedAfter restore;
  Workbook wb = PendingBook(CalcMode::kAuto);
  set_heap_for_testing(0U);
  const auto refused = calculate(wb);
  EXPECT_GT(reset_heap_for_testing(), 0);
  ASSERT_FALSE(static_cast<bool>(refused));
  EXPECT_EQ(refused.error().code, FormulonErrorCode::kOutOfMemory);
  EXPECT_EQ(refused.error().context().rfind("part=heap requested=", 0), 0U) << refused.error().context();
  EXPECT_TRUE(wb.has_dirty_cells());
  EXPECT_EQ(NumberAt(wb, 0, 1), 2.0);
  EXPECT_EQ(NumberAt(wb, 0, 2), 3.0);
  ASSERT_TRUE(static_cast<bool>(calculate(wb)));
  EXPECT_EQ(NumberAt(wb, 0, 1), 10.0);
  EXPECT_EQ(NumberAt(wb, 0, 2), 11.0);
}

TEST(RecalcOutOfMemory, EveryEntryIsRefusedWithNothingChanged) {
  ExpectRefusedThenCalculated("recalc", [](Workbook& wb) { return wb.recalc(Registry()); });
  ExpectRefusedThenCalculated("recalc_full", [](Workbook& wb) { return wb.recalc_full(Registry()); });
  ExpectRefusedThenCalculated("ensure_calculated", [](Workbook& wb) { return wb.ensure_calculated(Registry()); });
  ExpectRefusedThenCalculated("partial_recalc", [](Workbook& wb) {
    return wb.partial_recalc(Registry(), eval::SheetCellRange{0U, 0U, 0U, 0U, 2U});
  });
  ExpectRefusedThenCalculated("recalc_parallel", [](Workbook& wb) {
    eval::SchedulerConfig config;
    config.num_threads = 2U;
    return wb.recalc_parallel(Registry(), config, nullptr);
  });
  ExpectRefusedThenCalculated("recalc_full_parallel", [](Workbook& wb) {
    eval::SchedulerConfig config;
    config.num_threads = 2U;
    return wb.recalc_full_parallel(Registry(), config, nullptr);
  });
}

// The settle before an explicit pass and the pass share one question.
TEST(RecalcOutOfMemory, AnExplicitCalculationAsksOnce) {
  const UnlimitedAfter restore;
  Workbook wb = PendingBook(CalcMode::kAuto);
  EXPECT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 2, 0, "=B3+1")));
  EXPECT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 2, 1, "=A3+1")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(Registry())));
  EXPECT_TRUE(static_cast<bool>(wb.set_cell_value(0, 0, 0, Value::number(7))));
  const std::uint64_t settles = wb.edit_calc_counters().settles;
  set_heap_for_testing(UINT64_MAX);
  ASSERT_TRUE(static_cast<bool>(wb.recalc(Registry())));
  EXPECT_EQ(reset_heap_for_testing(), 1);
  EXPECT_EQ(wb.edit_calc_counters().settles, settles + 1U);
  EXPECT_EQ(NumberAt(wb, 0, 2), 15.0);
}

// With room for the cells a change reaches but not for every formula, the change still calculates.
TEST(RecalcOutOfMemory, OnlyTheReachedCellsNeedRoom) {
  constexpr std::uint32_t kFormulas = 3000U;
  constexpr std::uint64_t kRoomForFew = kHeapReserveBytes + 64U * 1024U;
  const UnlimitedAfter restore;
  Workbook wb = Workbook::create();
  for (std::uint32_t row = 0; row < kFormulas; ++row) {
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, row, 1, row < 5U ? "=$A$1+1" : "=$A$2+1")));
  }
  ASSERT_TRUE(static_cast<bool>(wb.recalc(Registry())));

  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0, 0, 0, Value::number(8))));
  set_heap_for_testing(kRoomForFew);
  EXPECT_FALSE(static_cast<bool>(wb.recalc_full(Registry())));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(Registry())));
  reset_heap_for_testing();
  EXPECT_EQ(NumberAt(wb, 4, 1), 9.0);

  // One changed cell that nearly every formula reads.
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0, 1, 0, Value::number(3))));
  set_heap_for_testing(kRoomForFew);
  const auto viewport = wb.partial_recalc(Registry(), eval::SheetCellRange{0U, 10U, 10U, 1U, 1U});
  const auto refused = wb.recalc(Registry());
  reset_heap_for_testing();
  EXPECT_TRUE(static_cast<bool>(viewport));
  EXPECT_EQ(NumberAt(wb, 10, 1), 4.0);
  ASSERT_FALSE(static_cast<bool>(refused));
  EXPECT_EQ(refused.error().code, FormulonErrorCode::kOutOfMemory);
  EXPECT_EQ(NumberAt(wb, 20, 1), 1.0);
  ASSERT_TRUE(static_cast<bool>(wb.recalc(Registry())));
  EXPECT_EQ(NumberAt(wb, 20, 1), 4.0);
}

// A refused data-table calculation leaves the input, its readers and the results as they were.
TEST(RecalcOutOfMemory, DataTablesAreLeftAsTheyWere) {
  const UnlimitedAfter restore;
  Workbook wb = Workbook::create();
  wb.set_calc_mode(CalcMode::kAutoNoTable);
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0, 0, 0, Value::number(2))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 0, 4, "=A1*10")));
  for (std::uint32_t row = 1; row < 4U; ++row) {
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0, row, 3, Value::number(row))));
  }
  DataTableInput column;
  column.present = true;
  ASSERT_TRUE(static_cast<bool>(wb.add_data_table(0, MergeRange{1U, 4U, 3U, 4U}, DataTableInput{}, column)));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(Registry())));

  set_heap_for_testing(0U);
  const auto refused = wb.recalc_data_tables(Registry());
  reset_heap_for_testing();
  ASSERT_FALSE(static_cast<bool>(refused));
  EXPECT_EQ(refused.error().code, FormulonErrorCode::kOutOfMemory);
  EXPECT_EQ(NumberAt(wb, 0, 0), 2.0);
  EXPECT_EQ(NumberAt(wb, 0, 4), 20.0);
  EXPECT_EQ(NumberAt(wb, 2, 4), 0.0);
  ASSERT_TRUE(static_cast<bool>(wb.recalc_data_tables(Registry())));
  EXPECT_EQ(NumberAt(wb, 0, 0), 2.0);
  EXPECT_EQ(NumberAt(wb, 2, 4), 20.0);
}

}  // namespace
}  // namespace formulon
