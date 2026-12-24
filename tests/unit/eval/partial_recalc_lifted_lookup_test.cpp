// A partial recalc must find a LOOKUP over an array query as a formula that can spill onto the cells its viewport
// reads, as the next full recalc does.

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

SheetCellRange B1Only() {
  SheetCellRange r;
  r.sheet_id = 0U;
  r.first_row = 0U;
  r.last_row = 0U;
  r.first_col = 1U;
  r.last_col = 1U;
  return r;
}

TEST(PartialRecalcLiftedLookup, ViewportReaderSeesTheSpill) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=LOOKUP({1;2;3},{1;2;3},{10;20;30})")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 1U, "=A2")));
  ASSERT_TRUE(static_cast<bool>(wb.partial_recalc(default_registry(), B1Only())));
  EXPECT_EQ(NumberAt(wb, 0U, 1U), 20.0);

  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(NumberAt(wb, 0U, 1U), 20.0);
}

}  // namespace
}  // namespace formulon::eval
