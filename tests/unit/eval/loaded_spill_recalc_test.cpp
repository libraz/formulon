//
// Edits made to a workbook opened on its cached values before anything has been calculated: a plain recalculation
// gives what a full one gives for the readers of spilled cells.

#include <cstdint>
#include <functional>
#include <tuple>
#include <utility>
#include <vector>

#include "eval/function_registry.h"
#include "eval/recalc_engine.h"
#include "gtest/gtest.h"
#include "io/ooxml_reader.h"
#include "io/ooxml_writer.h"
#include "sheet.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace {

// A1 spills over A1:A3; C1 reads a spilled cell, C2 a range of spilled cells alone and C3 a reader.
Workbook OpenedOnCachedValues() {
  Workbook source = Workbook::create();
  for (const auto& [row, col, formula] : {std::tuple<std::uint32_t, std::uint32_t, const char*>{0U, 0U, "=SEQUENCE(3)"},
                                          {0U, 2U, "=A3"},
                                          {1U, 2U, "=SUM(A2:A5000)"},
                                          {2U, 2U, "=C1*10"}}) {
    EXPECT_TRUE(static_cast<bool>(source.set_cell_formula(0U, row, col, formula))) << formula;
  }
  EXPECT_TRUE(static_cast<bool>(source.recalc(eval::default_registry())));
  const auto bytes = io::write_ooxml(source);
  EXPECT_TRUE(static_cast<bool>(bytes));
  auto loaded = io::read_ooxml(io::ByteSpan{bytes.value().data(), bytes.value().size()});
  EXPECT_TRUE(static_cast<bool>(loaded));
  return std::move(loaded.value().workbook);
}

TEST(LoadedSpillRecalc, AFirstEditOverASpillReachesTheReadersOfItsCells) {
  const std::pair<const char*, std::function<bool(Workbook&)>> edits[] = {
      {"anchor overwritten",
       [](Workbook& wb) { return static_cast<bool>(wb.set_cell_value(0U, 0U, 0U, Value::number(5.0))); }},
      {"spilled cell overwritten",
       [](Workbook& wb) { return static_cast<bool>(wb.set_cell_value(0U, 1U, 0U, Value::number(7.0))); }},
      {"anchor given a shorter formula",
       [](Workbook& wb) { return static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=SEQUENCE(2)")); }},
      {"row inserted above",
       [](Workbook& wb) {
         return static_cast<bool>(wb.insert_rows(0U, 0U, 1U)) &&
                static_cast<bool>(wb.set_cell_value(0U, 2U, 0U, Value::number(7.0)));
       }},
  };
  for (const auto& [name, edit] : edits) {
    Workbook wb = OpenedOnCachedValues();
    ASSERT_FALSE(wb.opens_with_recalc());
    ASSERT_EQ(wb.sheet(0).resolve_cell_value(0U, 2U), Value::number(3.0));
    ASSERT_TRUE(edit(wb)) << name;
    ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry()))) << name;
    std::vector<Value> plain;
    for (std::uint32_t row = 0; row < 4U; ++row) {
      plain.push_back(wb.sheet(0).resolve_cell_value(row, 2U));
    }
    ASSERT_TRUE(static_cast<bool>(wb.recalc_full(eval::default_registry()))) << name;
    for (std::uint32_t row = 0; row < 4U; ++row) {
      EXPECT_EQ(plain[row], wb.sheet(0).resolve_cell_value(row, 2U)) << name << ", row " << row;
    }
  }
}

TEST(LoadedSpillRecalc, OpeningLeavesTheReadersOfASpillCalculated) {
  const Workbook wb = OpenedOnCachedValues();
  EXPECT_TRUE(wb.recalc_engine().stale_cells().empty());
}

}  // namespace
}  // namespace formulon
