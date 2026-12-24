// ISFORMULA and FORMULATEXT read a reference built by the intersection
// operator as the cells it denotes, like any other reference.

#include <cstdint>
#include <vector>

#include "eval/function_registry.h"
#include "eval/recalc_engine.h"
#include "gtest/gtest.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace {

TEST(FormulaReadIntersection, IsFormulaReadsTheCellsAnIntersectionDenotes) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=ISFORMULA(A1:A3 A1:C1)")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 4U, 1U, "=ISFORMULA(A1:A3 A1:C1)")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 5U, 1U, "=ISFORMULA(A2:A3 A2:C2)")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  std::vector<eval::CellNodeId> marks;
  wb.recalc_engine().cycle_mark_cells(0U, &marks);
  EXPECT_TRUE(marks.empty());
  const struct {
    std::uint32_t row;
    std::uint32_t col;
    bool want;
  } reads[] = {{0U, 0U, true}, {4U, 1U, true}, {5U, 1U, false}};
  for (const auto& r : reads) {
    SCOPED_TRACE(r.row);
    const Value v = wb.sheet(0U).resolve_cell_value(r.row, r.col);
    if (!v.is_boolean()) {
      ADD_FAILURE() << v.debug_to_string();
      continue;
    }
    EXPECT_EQ(v.as_boolean(), r.want);
  }
}

TEST(FormulaReadIntersection, FormulaTextReadsTheCellAnIntersectionDenotes) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=1+2")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 4U, 1U, "=FORMULATEXT(A1:A3 A1:C1)")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  const Value v = wb.sheet(0U).resolve_cell_value(4U, 1U);
  ASSERT_TRUE(v.is_text()) << v.debug_to_string();
  EXPECT_EQ(v.as_text(), "=1+2");
}

}  // namespace
}  // namespace formulon
