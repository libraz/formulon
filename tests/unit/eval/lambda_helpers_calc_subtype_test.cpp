// The #CALC! a lambda helper gives when its function returns more than one cell for an output slot carries
// subType 2 for a multi-cell reference (BYROW, BYCOL, MAP, SCAN, MAKEARRAY) and 1 for a multi-cell array.

#include <cstdint>
#include <optional>

#include "eval/function_registry.h"
#include "eval/recalc_engine.h"
#include "gtest/gtest.h"
#include "sheet_metadata.h"
#include "utils/error.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace {

// D1:E2 holds 1, 2 / 3, 4; the formula is entered at K1.
std::optional<CellErrorDetail> CalcDetail(const char* formula) {
  Workbook wb = Workbook::create();
  EXPECT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 3U, Value::number(1.0))));
  EXPECT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 4U, Value::number(2.0))));
  EXPECT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 1U, 3U, Value::number(3.0))));
  EXPECT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 1U, 4U, Value::number(4.0))));
  EXPECT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 10U, formula))) << formula;
  EXPECT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  const Value v = wb.sheet(0U).resolve_cell_value(0U, 10U);
  EXPECT_TRUE(v.is_error() && v.as_error() == ErrorCode::Calc) << formula << " " << v.debug_to_string();
  return wb.sheet(0U).error_detail_at(0U, 10U);
}

void ExpectSubType(const char* formula, std::uint32_t sub_type) {
  SCOPED_TRACE(formula);
  const std::optional<CellErrorDetail> detail = CalcDetail(formula);
  ASSERT_TRUE(detail.has_value());
  EXPECT_EQ(detail->shape, CellErrorDetail::Shape::kSubType);
  EXPECT_EQ(detail->sub_type, sub_type);
}

TEST(LambdaHelperCalcSubType, MultiCellReferenceResultIsSubTypeTwo) {
  ExpectSubType("=BYROW(D1:E2,LAMBDA(r,r))", 2U);
  ExpectSubType("=BYCOL(D1:E2,LAMBDA(c,c))", 2U);
  ExpectSubType("=MAP(D1:D2,LAMBDA(x,D1:E1))", 2U);
  ExpectSubType("=SCAN(0,D1:D2,LAMBDA(a,x,D1:E1))", 2U);
  ExpectSubType("=MAKEARRAY(2,2,LAMBDA(r,c,D1:E1))", 2U);
}

TEST(LambdaHelperCalcSubType, MultiCellArrayResultIsSubTypeOne) {
  ExpectSubType("=BYROW(D1:E2,LAMBDA(r,{1,2}))", 1U);
  ExpectSubType("=MAP(D1:D2,LAMBDA(x,{1,2}))", 1U);
}

}  // namespace
}  // namespace formulon
