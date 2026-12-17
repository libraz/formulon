// A formula that reads a defined name depends on what the name's current body
// references, through every path that rewrites or removes a body: the next
// recalc after an input changes sees the new body.

#include <cstdint>
#include <string>

#include "defined_name.h"
#include "eval/function_registry.h"
#include "eval/recalc_engine.h"
#include "gtest/gtest.h"
#include "sheet.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace {

void SetNumber(Workbook& wb, std::uint32_t row, std::uint32_t col, double value) {
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0, row, col, Value::number(value))));
}

void Recalc(Workbook& wb) {
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
}

Value CachedAt(const Workbook& wb, std::uint32_t row, std::uint32_t col) {
  const auto* cell = wb.sheet(0).cell_at(row, col);
  return cell == nullptr ? Value::blank() : cell->cached_value;
}

// Sheet1: A1 = 3, A2 = 5, B1 = Rate * 2, with Rate = Sheet1!$A$1.
Workbook RateBook() {
  Workbook wb = Workbook::create();
  wb.set_defined_names({DefinedName{"Rate", "Sheet1!$A$1", -1, false, ""}});
  EXPECT_TRUE(static_cast<bool>(wb.set_cell_value(0, 0, 0, Value::number(3.0))));
  EXPECT_TRUE(static_cast<bool>(wb.set_cell_value(0, 1, 0, Value::number(5.0))));
  EXPECT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 0, 1, "=Rate*2")));
  EXPECT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  EXPECT_EQ(CachedAt(wb, 0, 1).as_number(), 6.0);
  return wb;
}

TEST(WorkbookDefinedNameBody, SetBodyMovesTheDependency) {
  Workbook wb = RateBook();
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("Rate", "Sheet1!$A$2")));
  Recalc(wb);
  EXPECT_EQ(CachedAt(wb, 0, 1).as_number(), 10.0);

  SetNumber(wb, 1, 0, 7.0);
  Recalc(wb);
  EXPECT_EQ(CachedAt(wb, 0, 1).as_number(), 14.0);
  SetNumber(wb, 0, 0, 100.0);
  Recalc(wb);
  EXPECT_EQ(CachedAt(wb, 0, 1).as_number(), 14.0);
}

TEST(WorkbookDefinedNameBody, SheetRenameRewritesTheBody) {
  Workbook wb = RateBook();
  ASSERT_TRUE(static_cast<bool>(wb.rename_sheet(0, "Data")));
  ASSERT_EQ(wb.defined_names()[0].formula, "Data!$A$1");
  // Re-entering the formula extracts its dependencies through the rewritten body.
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 0, 1, "=Rate*3")));
  Recalc(wb);
  EXPECT_EQ(CachedAt(wb, 0, 1).as_number(), 9.0);

  SetNumber(wb, 0, 0, 4.0);
  Recalc(wb);
  EXPECT_EQ(CachedAt(wb, 0, 1).as_number(), 12.0);
}

TEST(WorkbookDefinedNameBody, StructuralEditShiftsTheBody) {
  Workbook wb = RateBook();
  ASSERT_TRUE(static_cast<bool>(wb.insert_rows(0, 0, 1)));
  ASSERT_EQ(wb.defined_names()[0].formula, "Sheet1!$A$2");
  Recalc(wb);
  EXPECT_EQ(CachedAt(wb, 1, 1).as_number(), 6.0);

  SetNumber(wb, 1, 0, 9.0);
  Recalc(wb);
  EXPECT_EQ(CachedAt(wb, 1, 1).as_number(), 18.0);

  ASSERT_TRUE(static_cast<bool>(wb.delete_rows(0, 0, 1)));
  ASSERT_EQ(wb.defined_names()[0].formula, "Sheet1!$A$1");
  SetNumber(wb, 0, 0, 2.0);
  Recalc(wb);
  EXPECT_EQ(CachedAt(wb, 0, 1).as_number(), 4.0);
}

TEST(WorkbookDefinedNameBody, DeletingANameMovesTheOthers) {
  Workbook wb = Workbook::create();
  wb.set_defined_names(
      {DefinedName{"Gone", "Sheet1!$A$3", -1, false, ""}, DefinedName{"Rate", "Sheet1!$A$1", -1, false, ""}});
  SetNumber(wb, 0, 0, 3.0);
  SetNumber(wb, 2, 0, 50.0);
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 0, 1, "=Rate*2")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 1, 1, "=Gone")));
  Recalc(wb);
  EXPECT_EQ(CachedAt(wb, 0, 1).as_number(), 6.0);
  EXPECT_EQ(CachedAt(wb, 1, 1).as_number(), 50.0);

  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("Gone", "")));
  ASSERT_EQ(wb.defined_names().size(), 1U);
  // Rate now sits where Gone was; re-entering the formula must read Rate's body.
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 0, 1, "=Rate*2")));
  Recalc(wb);
  EXPECT_TRUE(CachedAt(wb, 1, 1).is_error());

  SetNumber(wb, 0, 0, 8.0);
  SetNumber(wb, 2, 0, 60.0);
  Recalc(wb);
  EXPECT_EQ(CachedAt(wb, 0, 1).as_number(), 16.0);
}

// A defined name holding a control character makes Excel fail to open the
// file; the name syntax refuses one, TAB / LF / CR included.
TEST(WorkbookDefinedNameBody, SetRefusesAControlCharacterInTheName) {
  Workbook wb = Workbook::create();
  for (const char* name : {"a\tb", "a\nb", "a\rb", "a\x01b"}) {
    EXPECT_FALSE(static_cast<bool>(wb.set_defined_name(name, "Sheet1!$A$1"))) << name;
  }
  EXPECT_TRUE(wb.defined_names().empty());
}

}  // namespace
}  // namespace formulon
