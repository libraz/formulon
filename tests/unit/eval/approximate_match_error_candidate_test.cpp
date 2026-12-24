// Approximate XMATCH / XLOOKUP whose next-larger search finds no larger value lands on a trailing error
// candidate, as Excel does.

#include <cstddef>
#include <cstdint>

#include "eval/function_registry.h"
#include "eval/recalc_engine.h"
#include "gtest/gtest.h"
#include "utils/error.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace {

Value EvalAt(Workbook& wb, std::size_t sheet, std::uint32_t row, std::uint32_t col, const char* formula) {
  EXPECT_TRUE(static_cast<bool>(wb.set_cell_formula(sheet, row, col, formula))) << formula;
  EXPECT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  return wb.sheet(sheet).resolve_cell_value(row, col);
}

TEST(ApproximateMatchErrorCandidate, NextLargerWithNoLargerValueLandsOnTheTrailingErrorCandidate) {
  Workbook wb = Workbook::create();
  // A1:A3 holds 1, 2, #N/A; no value reaches 5, so the search lands on the trailing #N/A slot.
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 0U, Value::number(1.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 1U, 0U, Value::number(2.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 2U, 0U, "=NA()")));
  const Value literal = EvalAt(wb, 0U, 0U, 6U, "=XMATCH(5,{1,2,#N/A},1)");
  ASSERT_TRUE(literal.is_number()) << literal.debug_to_string();
  EXPECT_EQ(literal.as_number(), 3.0);
  const Value range = EvalAt(wb, 0U, 1U, 6U, "=XMATCH(5,A1:A3,1)");
  ASSERT_TRUE(range.is_number()) << range.debug_to_string();
  EXPECT_EQ(range.as_number(), 3.0);
  const Value lookup = EvalAt(wb, 0U, 2U, 6U, "=XLOOKUP(5,{1,2,#N/A},{\"p\",\"q\",\"r\"},\"nf\",1)");
  ASSERT_TRUE(lookup.is_text()) << lookup.debug_to_string();
  EXPECT_EQ(lookup.as_text(), "r");
}

}  // namespace
}  // namespace formulon
