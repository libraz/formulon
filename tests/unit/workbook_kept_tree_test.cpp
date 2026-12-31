// The workbook's kept-tree ledger always equals the bytes of the trees its
// cells still hold, through every edit that drops, moves or rewrites a
// formula cell, and through a move of the workbook itself.

#include <atomic>
#include <cstddef>
#include <cstdint>
#include <memory>
#include <string>
#include <utility>

#include "cell.h"
#include "eval/function_registry.h"
#include "eval/recalc_engine.h"
#include "formula_tree.h"
#include "gtest/gtest.h"
#include "merge_range.h"
#include "sheet.h"
#include "sheet_metadata.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace {

constexpr std::uint32_t kGridRows = 24U;
constexpr std::uint32_t kGridCols = 12U;

// Bytes of every tree the cells of the scanned grid keep, over all sheets.
std::size_t LiveTreeBytes(const Workbook& wb) {
  std::size_t total = 0U;
  for (std::size_t s = 0; s < wb.sheet_count(); ++s) {
    for (std::uint32_t r = 0; r < kGridRows; ++r) {
      for (std::uint32_t c = 0; c < kGridCols; ++c) {
        const Cell* cell = wb.sheet(s).cell_at(r, c);
        if (cell != nullptr && cell->tree != nullptr) {
          total += cell->tree->bytes();
        }
      }
    }
  }
  return total;
}

std::size_t Ledger(const Workbook& wb) {
  return wb.kept_tree_ledger()->load();
}

// Fills rows 0..3 of columns 1..3 of `sheet` with formulas over column A.
void EnterFormulas(Workbook& wb, std::size_t sheet) {
  for (std::uint32_t r = 0; r < 4U; ++r) {
    const std::string row = std::to_string(r + 1U);
    ASSERT_TRUE(wb.set_cell_value(sheet, r, 0U, Value::number(r + 1.0)).has_value());
    ASSERT_TRUE(wb.set_cell_formula(sheet, r, 1U, "=A" + row + "*2").has_value());
    ASSERT_TRUE(wb.set_cell_formula(sheet, r, 2U, "=SUM($A$1:A" + row + ")+B" + row).has_value());
    ASSERT_TRUE(wb.set_cell_formula(sheet, r, 3U, "=IF(A" + row + ">2,\"big\",\"small\")").has_value());
  }
}

void ExpectLedgerMatchesCells(const Workbook& wb) {
  EXPECT_EQ(Ledger(wb), LiveTreeBytes(wb));
}

TEST(WorkbookKeptTreeLedger, RemovingASheetReleasesItsTrees) {
  Workbook wb = Workbook::create();
  wb.add_sheet("Second");
  EnterFormulas(wb, 0);
  EnterFormulas(wb, 1);
  ASSERT_GT(LiveTreeBytes(wb), 0U);
  ExpectLedgerMatchesCells(wb);

  ASSERT_TRUE(wb.remove_sheet(1U).has_value());
  ExpectLedgerMatchesCells(wb);
  EXPECT_GT(Ledger(wb), 0U);
}

// Past 1 GiB of trees a formula keeps its text only and calculates as one that keeps its tree.
TEST(WorkbookKeptTreeLedger, ASpentBudgetKeepsNoTreeAndTheSameResults) {
  constexpr std::size_t kSpent = std::size_t{1} << 30U;
  Workbook kept = Workbook::create();
  EnterFormulas(kept, 0);
  ASSERT_GT(LiveTreeBytes(kept), 0U);

  Workbook spent = Workbook::create();
  spent.kept_tree_ledger()->fetch_add(kSpent);
  EnterFormulas(spent, 0);
  EXPECT_EQ(LiveTreeBytes(spent), 0U);
  EXPECT_EQ(Ledger(spent), kSpent);

  ASSERT_TRUE(kept.recalc(eval::default_registry()).has_value());
  ASSERT_TRUE(spent.recalc(eval::default_registry()).has_value());
  for (std::uint32_t r = 0; r < 4U; ++r) {
    for (std::uint32_t c = 1U; c < 4U; ++c) {
      SCOPED_TRACE(std::to_string(r) + "," + std::to_string(c));
      const Cell* a = kept.sheet(0).cell_at(r, c);
      const Cell* b = spent.sheet(0).cell_at(r, c);
      ASSERT_NE(a, nullptr);
      ASSERT_NE(b, nullptr);
      EXPECT_EQ(a->formula_text, b->formula_text);
      ASSERT_EQ(a->cached_value.kind(), b->cached_value.kind());
      if (c == 3U) {
        ASSERT_TRUE(a->cached_value.is_text());
        EXPECT_EQ(a->cached_value.as_text(), b->cached_value.as_text());
      } else {
        ASSERT_TRUE(a->cached_value.is_number());
        EXPECT_EQ(a->cached_value.as_number(), b->cached_value.as_number());
      }
    }
  }

  spent.kept_tree_ledger()->fetch_sub(kSpent);
  ASSERT_TRUE(spent.set_cell_formula(0, 0U, 1U, "=A1*2").has_value());
  EXPECT_GT(LiveTreeBytes(spent), 0U);
  ExpectLedgerMatchesCells(spent);
}

TEST(WorkbookKeptTreeLedger, ClearingFormulaCellsReleasesTheirTrees) {
  Workbook wb = Workbook::create();
  EnterFormulas(wb, 0);
  ASSERT_GT(Ledger(wb), 0U);

  ASSERT_TRUE(wb.delete_cells(0, MergeRange{0U, 3U, 3U, 3U}, CellShift::kLeft).has_value());
  ExpectLedgerMatchesCells(wb);
  for (std::uint32_t r = 0; r < 4U; ++r) {
    for (std::uint32_t c = 1U; c < 3U; ++c) {
      ASSERT_TRUE(wb.set_cell_value(0, r, c, Value::blank()).has_value());
    }
  }
  EXPECT_EQ(Ledger(wb), 0U);
}

TEST(WorkbookKeptTreeLedger, RowAndColumnEditsKeepTheLedgerExact) {
  Workbook wb = Workbook::create();
  EnterFormulas(wb, 0);
  ASSERT_GT(Ledger(wb), 0U);

  ASSERT_TRUE(wb.insert_rows(0, 0U, 2U).has_value());
  ExpectLedgerMatchesCells(wb);
  ASSERT_TRUE(wb.insert_cols(0, 0U, 1U).has_value());
  ExpectLedgerMatchesCells(wb);
  ASSERT_TRUE(wb.set_cell_formula(0, 20U, 5U, "=SUM(1,2)*3").has_value());
  ExpectLedgerMatchesCells(wb);
  ASSERT_TRUE(wb.move_cells(0, MergeRange{20U, 5U, 20U, 5U}, 20U, 8U).has_value());
  ASSERT_NE(wb.sheet(0).cell_at(20U, 8U), nullptr);
  ExpectLedgerMatchesCells(wb);
  ASSERT_TRUE(wb.delete_cols(0, 0U, 1U).has_value());
  ExpectLedgerMatchesCells(wb);

  ASSERT_TRUE(wb.delete_rows(0, 0U, kGridRows).has_value());
  EXPECT_EQ(Ledger(wb), 0U);
}

TEST(WorkbookKeptTreeLedger, DeletingEveryFormulaReturnsTheLedgerToZero) {
  Workbook wb = Workbook::create();
  wb.add_sheet("Second");
  EnterFormulas(wb, 0);
  EnterFormulas(wb, 1);
  ASSERT_GT(Ledger(wb), 0U);
  for (std::size_t s = 0; s < 2U; ++s) {
    for (std::uint32_t r = 0; r < 4U; ++r) {
      for (std::uint32_t c = 1U; c < 4U; ++c) {
        ASSERT_TRUE(wb.set_cell_value(s, r, c, Value::number(0.0)).has_value());
      }
    }
  }
  EXPECT_EQ(Ledger(wb), 0U);
}

TEST(WorkbookKeptTreeLedger, MovedWorkbookCarriesItsLedger) {
  Workbook source = Workbook::create();
  EnterFormulas(source, 0);
  const std::size_t charged = Ledger(source);
  ASSERT_GT(charged, 0U);

  Workbook constructed(std::move(source));
  EXPECT_EQ(Ledger(constructed), charged);
  ExpectLedgerMatchesCells(constructed);

  Workbook assigned = Workbook::create();
  EnterFormulas(assigned, 0);
  const std::shared_ptr<std::atomic<std::size_t>> replaced = assigned.kept_tree_ledger();
  assigned = std::move(constructed);
  EXPECT_EQ(Ledger(assigned), charged);
  EXPECT_EQ(replaced->load(), 0U);

  ASSERT_TRUE(assigned.delete_rows(0, 0U, kGridRows).has_value());
  EXPECT_EQ(Ledger(assigned), 0U);
}

}  // namespace
}  // namespace formulon
