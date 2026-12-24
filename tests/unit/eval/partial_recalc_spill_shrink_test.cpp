// A partial recalc whose viewport shrinks a spill must leave the spill's readers outside the viewport awaiting
// recalculation, so the next full recalc reads the vacated cells as empty.

#include <cstdint>
#include <limits>

#include "eval/function_registry.h"
#include "eval/recalc_engine.h"
#include "gtest/gtest.h"
#include "value.h"
#include "workbook.h"

namespace formulon::eval {
namespace {

// The number shown at (row, col), spilled cells included; NaN for anything else.
double NumberAt(const Workbook& wb, std::uint32_t row, std::uint32_t col) {
  const Value value = wb.sheet(0).resolve_cell_value(row, col);
  return value.is_number() ? value.as_number() : std::numeric_limits<double>::quiet_NaN();
}

SheetCellRange A1ToB1() {
  SheetCellRange r;
  r.sheet_id = 0U;
  r.first_row = 0U;
  r.last_row = 0U;
  r.first_col = 0U;
  r.last_col = 1U;
  return r;
}

TEST(PartialRecalcSpillShrink, ReadersOutsideTheViewportAwaitRecalc) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 1U, Value::number(5.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=SEQUENCE(B1)")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 9U, 2U, "=A4")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 9U, 3U, "=SUM(A3:A5)")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  ASSERT_EQ(NumberAt(wb, 9U, 2U), 4.0);
  ASSERT_EQ(NumberAt(wb, 9U, 3U), 12.0);

  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 1U, Value::number(2.0))));
  ASSERT_TRUE(static_cast<bool>(wb.partial_recalc(default_registry(), A1ToB1())));
  ASSERT_EQ(NumberAt(wb, 1U, 0U), 2.0);
  EXPECT_TRUE(wb.recalc_engine().awaits_recalc(CellNodeId{0U, 9U, 2U}));
  EXPECT_TRUE(wb.recalc_engine().awaits_recalc(CellNodeId{0U, 9U, 3U}));

  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(NumberAt(wb, 9U, 2U), 0.0);
  EXPECT_EQ(NumberAt(wb, 9U, 3U), 0.0);
}

}  // namespace
}  // namespace formulon::eval
