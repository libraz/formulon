// A cell's volatile mark belongs to the formula that read the volatile value; a literal written over the formula
// takes the mark away with it.

#include <cstdint>

#include "cell.h"
#include "eval/function_registry.h"
#include "eval/recalc_engine.h"
#include "gtest/gtest.h"
#include "workbook.h"

namespace formulon {
namespace {

bool InVolatileClosure(const Workbook& wb, std::uint32_t row, std::uint32_t col) {
  return wb.recalc_engine().volatile_closure().count(eval::CellNodeId{0U, row, col}) != 0U;
}

TEST(RecalcVolatileReads, ALiteralWrittenOverAVolatileFormulaLeavesTheVolatileClosure) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=RAND()")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 1U, "=A1+1")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc_full(eval::default_registry())));
  ASSERT_TRUE(InVolatileClosure(wb, 0U, 0U));
  ASSERT_TRUE(InVolatileClosure(wb, 0U, 1U));

  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 0U, Value::number(5.0))));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  EXPECT_FALSE(InVolatileClosure(wb, 0U, 0U));
  EXPECT_FALSE(InVolatileClosure(wb, 0U, 1U));
}

TEST(RecalcVolatileReads, AFormulaEnteredWhereAVolatileOneWasIsNotMarkedUntilItReadsOne) {
  Workbook wb = Workbook::create();
  wb.set_calc_mode(CalcMode::kManual);
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=RAND()")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc_full(eval::default_registry())));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 0U, Value::number(5.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=B1+1")));
  EXPECT_EQ(wb.saved_recalc_marks()[0].volatile_chain.count(CellAddress{0U, 0U}), 0U);
}

}  // namespace
}  // namespace formulon
