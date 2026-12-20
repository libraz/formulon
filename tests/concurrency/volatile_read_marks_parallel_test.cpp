//
// ThreadSanitizer-targeted test for the volatile read marks a parallel recalc
// records. Pooled workers test their reads against the volatile chain while
// earlier layers' verdicts are merged into it, so the chain is written only
// between layers; the fixture spreads chained readers over several layers and
// checks the marks against the single-threaded engine's on every pass.

#include <cstdint>
#include <string>

#include "eval/function_registry.h"
#include "eval/recalc_engine.h"
#include "eval/scheduler.h"
#include "gtest/gtest.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace {

// Enough rows that each layer holds several pooled tasks per worker.
constexpr std::uint32_t kRows = 64U;
constexpr int kPasses = 4;

void Enter(Workbook& wb, std::uint32_t row, std::uint32_t col, const std::string& formula) {
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, row, col, formula))) << formula;
}

// A holds literals and A1 alone reads NOW(). Column B reads A through INDEX, so only row 1 resolves to the
// volatile cell; C and D chain off B and C, putting the verdicts of B into the layers after it.
void BuildBook(Workbook& wb) {
  Enter(wb, 0U, 0U, "=1+0*NOW()");
  for (std::uint32_t row = 1U; row < kRows; ++row) {
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, row, 0U, Value::number(row + 1U))));
  }
  for (std::uint32_t row = 0U; row < kRows; ++row) {
    const std::string n = std::to_string(row + 1U);
    Enter(wb, row, 1U, "=INDEX(A1:A" + std::to_string(kRows) + "," + n + ")");
    Enter(wb, row, 2U, "=B" + n + "*2");
    Enter(wb, row, 3U, "=C" + n + "+B" + n);
  }
}

TEST(VolatileReadMarksParallel, PooledVerdictsMatchSerial) {
  Workbook serial = Workbook::create();
  BuildBook(serial);
  ASSERT_TRUE(static_cast<bool>(serial.recalc(eval::default_registry())));
  const auto expected = serial.saved_recalc_marks()[0].volatile_chain;
  // Row 1's chain and the volatile cell; every other row resolves to a literal.
  ASSERT_EQ(expected.size(), 4U);

  Workbook parallel = Workbook::create();
  BuildBook(parallel);
  eval::SchedulerConfig cfg;
  cfg.num_threads = 4U;
  for (int pass = 0; pass < kPasses; ++pass) {
    ASSERT_TRUE(static_cast<bool>(parallel.recalc_parallel(eval::default_registry(), cfg, nullptr)));
    EXPECT_EQ(parallel.saved_recalc_marks()[0].volatile_chain, expected) << "pass " << pass;
  }
}

}  // namespace
}  // namespace formulon
