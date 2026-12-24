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

}  // namespace
}  // namespace formulon
