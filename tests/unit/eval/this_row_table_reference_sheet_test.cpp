// A this-row table reference entered on another sheet reads the table row at the formula's row.

#include <cstddef>
#include <cstdint>

#include "eval/function_registry.h"
#include "eval/recalc_engine.h"
#include "gtest/gtest.h"
#include "table.h"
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

TEST(ThisRowReferenceOnAnotherSheet, ReadsTheTableRowAtTheFormulaRow) {
  Workbook wb = Workbook::create();
  wb.add_sheet("S2");
  Sheet& data = wb.sheet(1U);
  data.set_cell_value(0U, 0U, Value::text("Col1"));
  data.set_cell_value(0U, 1U, Value::text("Col2"));
  for (std::uint32_t r = 1U; r < 6U; ++r) {
    data.set_cell_value(r, 0U, Value::number(10.0 * r));
    data.set_cell_value(r, 1U, Value::number(r + 1.0));
  }
  TableMetadata table;
  table.id = 1;
  table.name = "TblA";
  table.display_name = "TblA";
  table.ref = "A1:B6";
  table.sheet_index = 1;
  table.header_row = true;
  TableColumn col1;
  col1.id = 1;
  col1.name = "Col1";
  TableColumn col2;
  col2.id = 2;
  col2.name = "Col2";
  table.columns = {col1, col2};
  wb.set_tables({table});
  // Row 3 of sheet 1 is the table's second data row on S2.
  const Value v = EvalAt(wb, 0U, 2U, 8U, "=TblA[@Col1]");
  ASSERT_TRUE(v.is_number()) << v.debug_to_string();
  EXPECT_EQ(v.as_number(), 20.0);
}

}  // namespace
}  // namespace formulon
