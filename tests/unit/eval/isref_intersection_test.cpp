// A reference built by the intersection operator is a reference when the
// ranges overlap and #NULL! when they do not, for ISREF as for every function
// that takes a reference argument.

#include <cstdint>
#include <string>

#include "eval/function_registry.h"
#include "eval/recalc_engine.h"
#include "gtest/gtest.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace {

Value eval_in_e5(const std::string& formula) {
  Workbook wb = Workbook::create();
  if (!wb.set_cell_formula(0U, 4U, 4U, formula)) {
    return Value::error(ErrorCode::Value);
  }
  if (!wb.recalc(eval::default_registry())) {
    return Value::error(ErrorCode::Value);
  }
  return wb.sheet(0U).resolve_cell_value(4U, 4U);
}

TEST(IsRefIntersection, OverlappingIntersectionIsAReference) {
  for (const char* formula : {"=ISREF(A1:A3 A1:C1)", "=ISREF((A1:A3 A1:C1))", "=ISREF(A1:C3 B2:D4)"}) {
    SCOPED_TRACE(formula);
    const Value v = eval_in_e5(formula);
    ASSERT_TRUE(v.is_boolean()) << v.debug_to_string();
    EXPECT_TRUE(v.as_boolean());
  }
}

TEST(IsRefIntersection, DisjointIntersectionIsNotAReference) {
  const struct {
    const char* formula;
    bool want;
  } rows[] = {{"=ISREF(A1:B2 C3:D4)", false}, {"=ISREF((A1:B2 C3:D4))", false}, {"=ISERROR(ROW(A1:B2 C3:D4))", true}};
  for (const auto& r : rows) {
    SCOPED_TRACE(r.formula);
    const Value v = eval_in_e5(r.formula);
    ASSERT_TRUE(v.is_boolean()) << v.debug_to_string();
    EXPECT_EQ(v.as_boolean(), r.want);
  }
}

TEST(IsRefIntersection, ReferenceFunctionsOverADisjointIntersectionAreNull) {
  for (const char* formula :
       {"=ROW(A1:B2 C3:D4)", "=COLUMN(A1:B2 C3:D4)", "=ROWS(A1:B2 C3:D4)", "=COLUMNS(A1:B2 C3:D4)",
        "=ISFORMULA(A1:B2 C3:D4)", "=FORMULATEXT(A1:B2 C3:D4)", "=AREAS(A1:B2 C3:D4)"}) {
    SCOPED_TRACE(formula);
    const Value v = eval_in_e5(formula);
    ASSERT_TRUE(v.is_error()) << v.debug_to_string();
    EXPECT_EQ(v.as_error(), ErrorCode::Null);
  }
}

// Row 1 holds 1, 10, 100, 1000, 10000 in A:E, row 2 twice that; the formula sits in AE10.
Value eval_over_rows(const std::string& formula) {
  Workbook wb = Workbook::create();
  double cell = 1.0;
  for (std::uint32_t col = 0; col < 5U; ++col, cell *= 10.0) {
    wb.sheet(0U).set_cell_value(0U, col, Value::number(cell));
    wb.sheet(0U).set_cell_value(1U, col, Value::number(2.0 * cell));
  }
  if (!wb.set_cell_formula(0U, 9U, 30U, formula) || !wb.recalc(eval::default_registry())) {
    return Value::error(ErrorCode::Value);
  }
  return wb.sheet(0U).resolve_cell_value(9U, 30U);
}

// The space operator overlaps each area of a union with the other operand, however the overlap is read.
TEST(IntersectionValue, UnionOperandOverlapsAreaByArea) {
  const struct {
    const char* formula;
    double want;
  } rows[] = {{"=SUM((A1:B2,D1:E2) B1:D1)", 1010.0},        {"=LET(u,(A1:B2,D1:E2),SUM(u B1:D1))", 1010.0},
              {"=SUBTOTAL(9,(A1:B2,D1:E2) B1:D1)", 1010.0}, {"=COUNT((A1:B2,D1:E2) B1:D1)", 2.0},
              {"=AREAS((A1:B2,D1:E2) B1:D1)", 2.0},         {"=AREAS((A1:B2,D1:E2) B1:B2)", 1.0}};
  for (const auto& r : rows) {
    const Value v = eval_over_rows(r.formula);
    ASSERT_TRUE(v.is_number()) << r.formula << " " << v.debug_to_string();
    EXPECT_EQ(v.as_number(), r.want) << r.formula;
  }
  const Value several = eval_over_rows("=(A1:B2,D1:E2) B1:D1");
  ASSERT_TRUE(several.is_error()) << several.debug_to_string();
  EXPECT_EQ(several.as_error(), ErrorCode::Value);
}

// An overlap spanning a whole column or row is read as the whole column or row it is.
TEST(IntersectionValue, WholeAxisOverlapReadsAsAWholeAxis) {
  const struct {
    const char* formula;
    double want;
  } rows[] = {{"=SUM(A:Z B:M)", 33330.0},
              {"=SUM((A:C B:B)*2)", 60.0},
              {"=COUNTBLANK(A:C B:B)", 1048574.0},
              {"=SUM(1:5 2:2)", 22222.0}};
  for (const auto& r : rows) {
    const Value v = eval_over_rows(r.formula);
    ASSERT_TRUE(v.is_number()) << r.formula << " " << v.debug_to_string();
    EXPECT_EQ(v.as_number(), r.want) << r.formula;
  }
}

}  // namespace
}  // namespace formulon
