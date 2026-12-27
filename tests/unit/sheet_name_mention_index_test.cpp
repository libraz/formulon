// The name-mention index over a sheet's formula cells, which the defined-name
// reindex and respell walks take their candidates from. A cell the index
// misses keeps stale dependencies, so the workbook tests check each probe
// against the same formula entered fresh, before and after an input it reads
// changes; the sheet tests check the lookup's own answer.

#include <cstddef>
#include <cstdint>
#include <string>
#include <utility>
#include <vector>

#include "cell.h"
#include "eval/function_registry.h"
#include "gtest/gtest.h"
#include "sheet.h"
#include "value.h"
#include "workbook.h"
#include "workbook_formula_index.h"

namespace formulon {
namespace {

using Cells = std::vector<std::pair<std::uint32_t, std::uint32_t>>;

constexpr std::uint32_t kProbeCol = 1U;
constexpr std::uint32_t kScratchCol = 25U;

struct Probe {
  std::size_t sheet;
  std::uint32_t row;
  std::string formula;
};

// Inputs 1..4 in A1:A4 of the first sheet.
Workbook InputBook() {
  Workbook wb = Workbook::create();
  for (std::uint32_t row = 0; row < 4U; ++row) {
    EXPECT_TRUE(static_cast<bool>(wb.set_cell_value(0, row, 0, Value::number(1.0 + row))));
  }
  return wb;
}

void Recalc(Workbook& wb) {
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
}

Value CachedAt(const Workbook& wb, std::size_t sheet, std::uint32_t row, std::uint32_t col) {
  const Cell* cell = wb.sheet(sheet).cell_at(row, col);
  return cell == nullptr ? Value::blank() : cell->cached_value;
}

void Enter(Workbook& wb, const Probe& probe) {
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(probe.sheet, probe.row, kProbeCol, probe.formula)));
}

void Define(Workbook& wb, const std::string& name, const std::string& formula) {
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name(name, formula)));
}

// Every probe reads what its formula entered now reads, before and after input A`bump_row + 1` changes.
void ExpectFresh(Workbook& wb, const std::vector<Probe>& probes, std::uint32_t bump_row, const std::string& step) {
  for (int round = 0; round < 2; ++round) {
    if (round == 1) {
      const double before = CachedAt(wb, 0, bump_row, 0).as_number();
      ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0, bump_row, 0, Value::number(before * 10.0 + 1.0))));
    }
    Recalc(wb);
    for (const Probe& probe : probes) {
      ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(probe.sheet, probe.row, kScratchCol, probe.formula)));
    }
    Recalc(wb);
    for (const Probe& probe : probes) {
      EXPECT_EQ(CachedAt(wb, probe.sheet, probe.row, kProbeCol), CachedAt(wb, probe.sheet, probe.row, kScratchCol))
          << step << " round " << round << ": sheet " << probe.sheet << " row " << probe.row << " " << probe.formula;
      ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(probe.sheet, probe.row, kScratchCol, Value::blank())));
    }
  }
}

// Enters a formula naming `Seed` and defines it, so the first sheet's index is built before the step under test.
void BuildIndex(Workbook& wb) {
  Enter(wb, {0, 9, "=Seed"});
  Define(wb, "Seed", "Sheet1!$A$1");
}

TEST(SheetNameMentionIndex, FormulaEnteredAfterTheIndexIsBuiltIsFound) {
  Workbook wb = InputBook();
  BuildIndex(wb);
  const std::vector<Probe> probes{{0, 1, "=Late*2"}, {0, 2, "=SUM(late,Seed)"}};
  for (const Probe& probe : probes) {
    Enter(wb, probe);
  }
  Define(wb, "Late", "Sheet1!$A$2");
  ExpectFresh(wb, probes, 1, "define Late");
  Define(wb, "LATE", "Sheet1!$A$3");
  ExpectFresh(wb, probes, 2, "retarget Late");
}

TEST(SheetNameMentionIndex, FormulaReenteredAfterTheIndexIsBuiltIsFoundUnderItsNewName) {
  Workbook wb = InputBook();
  Enter(wb, {0, 1, "=Before+0"});
  BuildIndex(wb);
  const std::vector<Probe> probes{{0, 1, "=After+0"}};
  Enter(wb, probes[0]);
  Define(wb, "After", "Sheet1!$A$4");
  ExpectFresh(wb, probes, 3, "define After");
}

TEST(SheetNameMentionIndex, InsertedRowsMoveTheCandidates) {
  Workbook wb = InputBook();
  Enter(wb, {0, 3, "=Moved*3"});
  BuildIndex(wb);
  ASSERT_TRUE(static_cast<bool>(wb.insert_rows(0, 0, 2)));
  // The inputs moved to A3:A6 with the probe.
  const std::vector<Probe> probes{{0, 5, "=Moved*3"}};
  Define(wb, "Moved", "Sheet1!$A$4");
  ExpectFresh(wb, probes, 3, "define Moved after insert");
}

TEST(SheetNameMentionIndex, DeletedRowsMoveTheCandidates) {
  Workbook wb = InputBook();
  Enter(wb, {0, 6, "=Moved*3"});
  BuildIndex(wb);
  ASSERT_TRUE(static_cast<bool>(wb.delete_rows(0, 4, 2)));
  const std::vector<Probe> probes{{0, 4, "=Moved*3"}};
  Define(wb, "Moved", "Sheet1!$A$2");
  ExpectFresh(wb, probes, 1, "define Moved after delete");
}

TEST(SheetNameMentionIndex, CopiedSheetFindsItsOwnCells) {
  Workbook wb = InputBook();
  Enter(wb, {0, 1, "=Later+1"});
  BuildIndex(wb);
  ASSERT_TRUE(static_cast<bool>(wb.copy_sheet(0, 1, std::string("Copy"))));
  Enter(wb, {1, 2, "=Later*2"});
  const std::vector<Probe> probes{{0, 1, "=Later+1"}, {1, 1, "=Later+1"}, {1, 2, "=Later*2"}};
  Define(wb, "Later", "Sheet1!$A$3");
  ExpectFresh(wb, probes, 2, "define Later after copy");
}

TEST(SheetNameMentionIndex, NewNameRespellsAFormulaEnteredAfterTheBuild) {
  Workbook wb = InputBook();
  BuildIndex(wb);
  Enter(wb, {0, 2, "=renamed+1"});
  Define(wb, "Renamed", "Sheet1!$A$4");
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 2, kScratchCol, "=Renamed+1")));
  const Cell* respelled = wb.sheet(0).cell_at(2, kProbeCol);
  ASSERT_NE(respelled, nullptr);
  EXPECT_EQ(respelled->formula_text, wb.sheet(0).cell_at(2, kScratchCol)->formula_text);
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0, 2, kScratchCol, Value::blank())));
  ExpectFresh(wb, {{0, 2, "=Renamed+1"}}, 3, "define Renamed");
}

TEST(SheetNameMentionIndex, LookupIsInRowThenColumnOrderAndUnderTheNameFold) {
  Sheet sheet("S");
  sheet.set_cell_formula(4, 0, "=Rate*2");
  sheet.set_cell_formula(1, 3, "=SUM(rate)");
  sheet.set_cell_formula(1, 1, "=RATE+Other");
  sheet.set_cell_formula(0, 2, "=Other");
  EXPECT_EQ(formula_cells_maybe_referencing(sheet, {"Rate"}, false), (Cells{{1, 1}, {1, 3}, {4, 0}}));
  EXPECT_EQ(formula_cells_maybe_referencing(sheet, {"other", "nothing"}, false), (Cells{{0, 2}, {1, 1}}));
}

TEST(SheetNameMentionIndex, WidthFoldCallAndSelfBookMentionsAreFound) {
  Sheet sheet("S");
  sheet.set_cell_formula(2, 0, "=Ｒａｔｅ*2");
  sheet.set_cell_formula(0, 1, "=MyFn(1)");
  sheet.set_cell_formula(1, 0, "=[0]!Rate");
  sheet.set_cell_formula(3, 0, "=Other");
  EXPECT_EQ(formula_cells_maybe_referencing(sheet, {"Rate"}, false), (Cells{{1, 0}, {2, 0}}));
  EXPECT_EQ(formula_cells_maybe_referencing(sheet, {"ｒate"}, false), (Cells{{1, 0}, {2, 0}}));
  EXPECT_EQ(formula_cells_maybe_referencing(sheet, {"myfn"}, false), (Cells{{0, 1}}));
}

TEST(SheetNameMentionIndex, UnparsedCellsJoinOnlyWhenAsked) {
  Sheet sheet("S");
  sheet.set_cell_formula(3, 0, "=(");
  sheet.set_cell_formula(1, 2, "=Name1");
  EXPECT_EQ(formula_cells_maybe_referencing(sheet, {"Zed"}, false), Cells{});
  EXPECT_EQ(formula_cells_maybe_referencing(sheet, {"Zed"}, true), (Cells{{3, 0}}));
  EXPECT_EQ(formula_cells_maybe_referencing(sheet, {"NAME1"}, true), (Cells{{1, 2}, {3, 0}}));
}

TEST(SheetNameMentionIndex, TextRewriteAfterTheBuildIsFound) {
  Sheet sheet("S");
  sheet.set_cell_formula(0, 0, "=Old");
  sheet.set_cell_formula(2, 1, "=Other");
  EXPECT_EQ(formula_cells_maybe_referencing(sheet, {"Old"}, false), (Cells{{0, 0}}));
  sheet.set_cell_formula_text(0, 0, "=New");
  EXPECT_EQ(formula_cells_maybe_referencing(sheet, {"New"}, false), (Cells{{0, 0}}));
}

TEST(SheetNameMentionIndex, RewritesPastOnePerCellRebuildTheIndex) {
  Sheet sheet("S");
  sheet.set_cell_formula(0, 0, "=Start");
  sheet.set_cell_formula(1, 0, "=Fixed");
  EXPECT_EQ(formula_cells_maybe_referencing(sheet, {"Start"}, false), (Cells{{0, 0}}));
  for (const char* name : {"=Step_1", "=Step_2", "=Step_3", "=Step_4", "=Step_5"}) {
    sheet.set_cell_formula_text(0, 0, name);
  }
  EXPECT_EQ(formula_cells_maybe_referencing(sheet, {"Step_5"}, false), (Cells{{0, 0}}));
  EXPECT_EQ(formula_cells_maybe_referencing(sheet, {"Start"}, false), Cells{});
  EXPECT_EQ(formula_cells_maybe_referencing(sheet, {"Fixed"}, false), (Cells{{1, 0}}));
}

}  // namespace
}  // namespace formulon
