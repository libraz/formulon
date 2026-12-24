// A reference built by the intersection operator, given to an argument that
// reads only its position or shape, is not a read of its cells: covering the
// formula's own cell closes no circular reference.

#include <algorithm>
#include <string>
#include <vector>

#include "eval/function_registry.h"
#include "eval/recalc_engine.h"
#include "gtest/gtest.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace {

struct Case {
  const char* formula;
  double value;
};

TEST(PositionOnlyIntersection, AnIntersectionOverTheOwnCellIsNoCircularReference) {
  const Case cases[] = {
      {"=ROW(A1:A3 A1:C1)", 1.0},     {"=COLUMN(A1:C1 A1:A3)", 1.0}, {"=ROWS(A1:A3 A1:C3)", 3.0},
      {"=COLUMNS(A1:C1 A1:C3)", 3.0}, {"=AREAS(A1:A3 A1:C1)", 1.0},
  };
  for (const Case& c : cases) {
    SCOPED_TRACE(c.formula);
    Workbook wb = Workbook::create();
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, c.formula)));
    ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
    std::vector<eval::CellNodeId> marks;
    wb.recalc_engine().cycle_mark_cells(0U, &marks);
    EXPECT_TRUE(marks.empty());
    const Value v = wb.sheet(0U).resolve_cell_value(0U, 0U);
    if (!v.is_number()) {
      ADD_FAILURE() << v.debug_to_string();
      continue;
    }
    EXPECT_EQ(v.as_number(), c.value);
  }
}

TEST(PositionOnlyIntersection, AValueReadOfTheSameIntersectionStaysCircular) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=SUM(A1:A3 A1:C1)")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  std::vector<eval::CellNodeId> marks;
  wb.recalc_engine().cycle_mark_cells(0U, &marks);
  EXPECT_EQ(marks.size(), 1U);
}

}  // namespace
}  // namespace formulon
