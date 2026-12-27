// A formula that reaches a defined name only through other names is re-read
// whenever any name on that path is appended, retargeted, respelled or
// removed. Each probe cell is checked against the same formula entered fresh
// after the edit, then again after an input it should depend on changes, so a
// formula the edit left with stale dependencies shows up as a mismatch.

#include <cstdint>
#include <string>
#include <utility>
#include <vector>

#include "defined_name.h"
#include "eval/function_registry.h"
#include "eval/recalc_engine.h"
#include "gtest/gtest.h"
#include "sheet.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace {

constexpr std::uint32_t kScratchCol = 25U;

struct Probe {
  std::size_t sheet;
  std::uint32_t row;
  std::string formula;
};

struct NameDef {
  std::string name;
  std::string formula;
  std::int32_t scope;
};

Workbook InputBook() {
  Workbook wb = Workbook::create();
  EXPECT_TRUE(static_cast<bool>(wb.add_sheet_validated("Sheet2")));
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

// Every probe reads what its formula entered now reads, before and after input `bump_row` changes.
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
      EXPECT_EQ(CachedAt(wb, probe.sheet, probe.row, 1), CachedAt(wb, probe.sheet, probe.row, kScratchCol))
          << step << " round " << round << ": sheet " << probe.sheet << " " << probe.formula;
      ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(probe.sheet, probe.row, kScratchCol, Value::blank())));
    }
  }
}

void EnterProbes(Workbook& wb, const std::vector<Probe>& probes) {
  for (const Probe& probe : probes) {
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(probe.sheet, probe.row, 1, probe.formula)));
  }
}

// Defines `defs` one at a time, in the given order and then reversed, checking the probes after each.
template <typename Then>
void ForBothOrders(const std::vector<NameDef>& defs, const std::vector<Probe>& probes, const Then& then) {
  for (const bool reversed : {false, true}) {
    SCOPED_TRACE(reversed ? "referee first" : "referrer first");
    Workbook wb = InputBook();
    EnterProbes(wb, probes);
    std::vector<NameDef> order = defs;
    if (reversed) {
      order.assign(defs.rbegin(), defs.rend());
    }
    for (const NameDef& def : order) {
      ASSERT_TRUE(static_cast<bool>(wb.set_defined_name_scoped(def.name, def.formula, def.scope)));
      ExpectFresh(wb, probes, 0, "append " + def.name);
    }
    then(wb);
  }
}

void Set(Workbook& wb, const std::vector<Probe>& probes, NameDef def, std::uint32_t bump_row) {
  const std::string step = "set " + def.name + " = " + def.formula;
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name_scoped(std::move(def.name), std::move(def.formula), def.scope)));
  ExpectFresh(wb, probes, bump_row, step);
}

TEST(WorkbookDefinedNameClosure, ChainOfThree) {
  const std::vector<Probe> probes{{0, 0, "=SUM(Top)"}, {1, 0, "=ROWS(Top)+SUM(Top)"}};
  ForBothOrders({{"Top", "Mid", -1}, {"Mid", "Base", -1}, {"Base", "Sheet1!$A$1:$A$2", -1}}, probes, [&](Workbook& wb) {
    Set(wb, probes, {"Base", "Sheet1!$A$3:$A$4", -1}, 3);
    Set(wb, probes, {"BASE", "Sheet1!$A$3:$A$4", -1}, 2);
    Set(wb, probes, {"Mid", "", -1}, 3);
    Set(wb, probes, {"Mid", "base", -1}, 3);
    Set(wb, probes, {"Top", "Mid+0", -1}, 2);
  });
}

TEST(WorkbookDefinedNameClosure, LambdaBodiedNameCallsAnother) {
  const std::vector<Probe> probes{{0, 1, "=Outer(Sheet1!$A$2:$A$3)"}, {0, 2, "=Inner(Sheet1!$A$1:$A$4)"}};
  ForBothOrders({{"Outer", "LAMBDA(x,Inner(x)+Scale)", -1},
                 {"Inner", "LAMBDA(y,SUM(y)*Scale)", -1},
                 {"Scale", "Sheet1!$A$1", -1}},
                probes, [&](Workbook& wb) {
                  Set(wb, probes, {"Scale", "Sheet1!$A$4", -1}, 3);
                  Set(wb, probes, {"Inner", "LAMBDA(y,ROWS(y)*Scale)", -1}, 3);
                  Set(wb, probes, {"Inner", "", -1}, 3);
                  Set(wb, probes, {"INNER", "LAMBDA(y,SUM(y)+SCALE)", -1}, 1);
                });
}

TEST(WorkbookDefinedNameClosure, SheetScopeAndBookScopeOfOneSpelling) {
  const std::vector<Probe> probes{{0, 2, "=Use"}, {1, 2, "=Use"}, {1, 3, "=Rate"}, {0, 3, "=Rate"}};
  ForBothOrders({{"Use", "Rate*10", -1}, {"Rate", "Sheet1!$A$1", -1}, {"Rate", "Sheet1!$A$2", 1}}, probes,
                [&](Workbook& wb) {
                  Set(wb, probes, {"Rate", "Sheet1!$A$3", 1}, 2);
                  Set(wb, probes, {"Rate", "Sheet1!$A$4", -1}, 3);
                  Set(wb, probes, {"Rate", "", 1}, 3);
                  Set(wb, probes, {"Use", "Sheet2!Rate*10", -1}, 3);
                });
}

TEST(WorkbookDefinedNameClosure, SpellingsUnderTheNameFold) {
  const std::vector<Probe> probes{{0, 4, "=Twice"}, {0, 5, "=Wide"}, {0, 6, "=Half"}, {0, 7, "=Hira"}};
  ForBothOrders({{"Twice", "rate*2", -1},
                 {"Wide", "\xEF\xBC\xB2\xEF\xBC\xA1\xEF\xBC\xB4\xEF\xBC\xA5*3", -1},
                 {"Half", "\xEF\xBD\xB6\xEF\xBE\x85*4", -1},
                 {"Hira", "\xE3\x81\x8B\xE3\x81\xAA*5", -1},
                 {"Rate", "Sheet1!$A$1", -1},
                 {"\xE3\x82\xAB\xE3\x83\x8A", "Sheet1!$A$2", -1}},
                probes, [&](Workbook& wb) {
                  Set(wb, probes, {"RATE", "Sheet1!$A$3", -1}, 2);
                  Set(wb, probes, {"\xE3\x82\xAB\xE3\x83\x8A", "Sheet1!$A$4", -1}, 3);
                  Set(wb, probes, {"Rate", "", -1}, 0);
                });
}

TEST(WorkbookDefinedNameClosure, ReplacingTheWholeList) {
  const std::vector<Probe> probes{{0, 8, "=SUM(Top)"}};
  Workbook wb = InputBook();
  EnterProbes(wb, probes);
  wb.set_defined_names({DefinedName{"Top", "Mid", -1, false, ""}, DefinedName{"Mid", "Sheet1!$A$1", -1, false, ""}});
  ExpectFresh(wb, probes, 0, "first list");
  wb.set_defined_names({DefinedName{"Mid", "Base", -1, false, ""}, DefinedName{"Top", "Mid", -1, false, ""},
                        DefinedName{"Base", "Sheet1!$A$2:$A$3", -1, false, ""}});
  ExpectFresh(wb, probes, 2, "second list");
}

// A cell-shaped name is stored bare and spelled with its storage prefix in a body.
TEST(WorkbookDefinedNameClosure, CellShapedNameInABody) {
  const std::vector<Probe> probes{{0, 9, "=Use"}};
  Workbook wb = InputBook();
  EnterProbes(wb, probes);
  wb.set_defined_names(
      {DefinedName{"Use", "_xlnm.B2*2", -1, false, ""}, DefinedName{"B2", "Sheet1!$A$1", -1, false, ""}});
  ExpectFresh(wb, probes, 0, "first list");
  wb.set_defined_names(
      {DefinedName{"Use", "_xlnm.B2*2", -1, false, ""}, DefinedName{"B2", "Sheet1!$A$3", -1, false, ""}});
  ExpectFresh(wb, probes, 2, "retargeted");
}

// The stored body of each name, by name.
std::string BodyOf(const Workbook& wb, const std::string& name) {
  for (const DefinedName& entry : wb.defined_names()) {
    if (entry.name == name) {
      return entry.formula;
    }
  }
  return "<absent>";
}

// Defining or respelling a name respells the other names' bodies that use it, and only those uses.
TEST(WorkbookDefinedNameRespell, AppendRespellsOnlyFreeUses) {
  Workbook wb = InputBook();
  wb.set_defined_names(
      {DefinedName{"Plain", "fresh*2", -1, false, ""}, DefinedName{"Called", "fresh(1)", -1, false, ""},
       DefinedName{"LetBound", "LET(fresh,1,fresh*3)", -1, false, ""},
       DefinedName{"LambdaBound", "LAMBDA(fresh,fresh+1)(4)", -1, false, ""},
       DefinedName{"Qualified", "Sheet1!fresh*5", -1, false, ""}, DefinedName{"Other", "Sheet1!$A$1", -1, false, ""}});
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("Fresh", "Sheet1!$A$2")));
  EXPECT_EQ(BodyOf(wb, "Plain"), "Fresh*2");
  EXPECT_EQ(BodyOf(wb, "Called"), "Fresh(1)");
  EXPECT_EQ(BodyOf(wb, "LetBound"), "LET(fresh,1,fresh*3)");
  EXPECT_EQ(BodyOf(wb, "LambdaBound"), "LAMBDA(fresh,fresh+1)(4)");
  EXPECT_EQ(BodyOf(wb, "Qualified"), "[0]!Fresh*5");
  EXPECT_EQ(BodyOf(wb, "Other"), "Sheet1!$A$1");
}

TEST(WorkbookDefinedNameRespell, RespellingAnEntryRespellsOnlyFreeUses) {
  Workbook wb = InputBook();
  wb.set_defined_names(
      {DefinedName{"Rate", "Sheet1!$A$1", -1, false, ""}, DefinedName{"Plain", "rate*2", -1, false, ""},
       DefinedName{"SameCase", "RATE*3", -1, false, ""}, DefinedName{"LetBound", "LET(rate,1,rate*3)", -1, false, ""},
       DefinedName{"LambdaBound", "LAMBDA(rate,rate+1)(4)", -1, false, ""},
       DefinedName{"Qualified", "Sheet1!rate*5", -1, false, ""}, DefinedName{"Local", "rate*7", 1, false, ""},
       DefinedName{"Rate", "Sheet1!$A$3", 1, false, ""}});
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("RATE", "Sheet1!$A$1")));
  EXPECT_EQ(BodyOf(wb, "Plain"), "RATE*2");
  EXPECT_EQ(BodyOf(wb, "SameCase"), "RATE*3");
  EXPECT_EQ(BodyOf(wb, "LetBound"), "LET(rate,1,rate*3)");
  EXPECT_EQ(BodyOf(wb, "LambdaBound"), "LAMBDA(rate,rate+1)(4)");
  EXPECT_EQ(BodyOf(wb, "Qualified"), "[0]!RATE*5");
  EXPECT_EQ(BodyOf(wb, "Local"), "rate*7");
}

}  // namespace
}  // namespace formulon
