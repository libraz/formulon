// Hand-checked cases for the structural-edit shape classifiers. The combinations of edit shape and formula
// feature are covered by the equivalence matrix in unit/eval/structural_rekey_test.cpp; these pin the hazards
// one at a time.

#include "eval/structural_edit_shape.h"

#include <cstdint>
#include <optional>
#include <string>
#include <utility>
#include <vector>

#include "defined_name.h"
#include "eval/eval_profile_scope.h"
#include "gtest/gtest.h"
#include "parser/ast.h"
#include "parser/parser.h"
#include "sheet_metadata.h"
#include "table.h"
#include "utils/arena.h"
#include "utils/band.h"
#include "workbook.h"

namespace formulon::eval {
namespace {

// Rows 5..6 (zero-based 4..5) inserted or deleted across the whole of Sheet1.
StructuralEdit Rows(bool is_delete) {
  StructuralEdit edit;
  edit.row_axis = true;
  edit.is_delete = is_delete;
  edit.index = 4U;
  edit.count = 2U;
  return edit;
}

class StructuralEditShape : public ::testing::Test {
 protected:
  StructuralEditShape() : wb_(Workbook::create()) { wb_.add_sheet("Sheet2"); }

  bool Translates(const char* formula, const StructuralEdit& edit,
                  std::optional<std::uint16_t> formula_sheet = std::uint16_t{0}) {
    Arena arena;
    parser::Parser parser(formula, arena);
    const parser::AstNode* root = parser.parse();
    EXPECT_NE(root, nullptr) << formula;
    return root != nullptr && references_translate(*root, formula_sheet, 0U, edit, wb_);
  }

  Workbook wb_;
};

TEST_F(StructuralEditShape, CellsAndRectanglesUnderRowInsert) {
  const StructuralEdit edit = Rows(false);
  EXPECT_TRUE(Translates("C2", edit));
  EXPECT_TRUE(Translates("C10", edit));
  EXPECT_TRUE(Translates("C6:D10", edit));
  EXPECT_FALSE(Translates("C2:C10", edit));
  EXPECT_FALSE(Translates("SUM(C2:C10)+1", edit));
  EXPECT_TRUE(Translates("C:C", edit));
  EXPECT_TRUE(Translates("Sheet2!C2:C10", edit));
}

TEST_F(StructuralEditShape, DeletedCellsDoNotTranslate) {
  const StructuralEdit edit = Rows(true);
  EXPECT_FALSE(Translates("C5", edit));
  EXPECT_FALSE(Translates("C5:C6", edit));
  EXPECT_TRUE(Translates("C10", edit));
  EXPECT_FALSE(Translates("C2:C10", edit));
}

TEST_F(StructuralEditShape, ChainedRangeAndIntersectionReachingTheEditRegisterAgain) {
  const StructuralEdit edit = Rows(false);
  EXPECT_FALSE(Translates("C2:C3:C10", edit));
  EXPECT_TRUE(Translates("C2:C3:D3", edit));
  EXPECT_FALSE(Translates("C2:C3 C10", edit));
  EXPECT_TRUE(Translates("C2:D3 C3:E3", edit));
}

TEST_F(StructuralEditShape, UnqualifiedReferencesResolveAgainstTheFormulaSheet) {
  const StructuralEdit edit = Rows(false);
  EXPECT_TRUE(Translates("C2:C10", edit, std::uint16_t{1}));
  EXPECT_FALSE(Translates("C2", edit, std::nullopt));
  EXPECT_TRUE(Translates("Sheet1!C2", edit, std::nullopt));
  EXPECT_FALSE(Translates("Sheet1!C2:C10", edit, std::nullopt));
}

TEST_F(StructuralEditShape, BandInsertKeepsRectanglesThatLeaveTheBand) {
  StructuralEdit edit = Rows(false);
  edit.band = Band{2U, 3U};
  EXPECT_TRUE(Translates("C10", edit));
  EXPECT_TRUE(Translates("E10", edit));
  EXPECT_TRUE(Translates("C6:D10", edit));
  EXPECT_FALSE(Translates("B6:E10", edit));
  EXPECT_TRUE(Translates("C:C", edit));
}

TEST_F(StructuralEditShape, TableRectangles) {
  const StructuralEdit edit = Rows(false);
  TableMetadata table;
  table.sheet_index = 0U;
  table.ref = "A6:B10";
  EXPECT_FALSE(table_reshaped(table, 0U, edit));
  table.ref = "A2:B10";
  EXPECT_TRUE(table_reshaped(table, 0U, edit));
  table.sheet_index = 1U;
  EXPECT_FALSE(table_reshaped(table, 0U, edit));
  table.sheet_index = 0U;
  table.ref = "";
  EXPECT_TRUE(table_reshaped(table, 0U, edit));
}

TEST_F(StructuralEditShape, NamedObjectsAreThoseTheTextItselfNames) {
  TableMetadata table;
  table.id = 1U;
  table.name = "Sales";
  table.display_name = "Sales";
  table.ref = "A1:A3";
  table.columns.push_back(TableColumn(1U, "v", "", "", ""));
  ASSERT_TRUE(static_cast<bool>(wb_.add_table(table)));
  for (const auto& [name, body] : {std::pair<const char*, const char*>{"base", "Sheet1!$C$2"},
                                   std::pair<const char*, const char*>{"outer", "base+1"},
                                   std::pair<const char*, const char*>{"twice", "LAMBDA(x,x*base)"}}) {
    ASSERT_TRUE(static_cast<bool>(wb_.set_defined_name(name, body))) << name;
  }
  const auto named = [this](const char* formula) {
    Arena arena;
    parser::Parser parser(formula, arena);
    const parser::AstNode* root = parser.parse();
    EXPECT_NE(root, nullptr) << formula;
    std::vector<NamedObject> objects;
    const ScopedEvalProfile profile_scope(wb_.excel_profile(), wb_.text_index_unit());
    if (root != nullptr) {
      append_named_objects(*root, 1U, wb_, objects);
    }
    std::string out;
    for (const NamedObject& object : objects) {
      out += (object.name != nullptr ? object.name->name : object.table->name) + ";";
    }
    return out;
  };
  EXPECT_EQ(named("base+BASE"), "base;base;");
  EXPECT_EQ(named("outer*2"), "outer;");
  EXPECT_EQ(named("twice(outer)"), "twice;outer;");
  EXPECT_EQ(named("SUM(Sales[v])+Sheet1!C2"), "Sales;");
  EXPECT_EQ(named("Sheet1!base+[0]!outer"), "base;outer;");
  EXPECT_EQ(named("LET(a,base,a+1)"), "base;");
  // A binding shadows a defined name of its spelling from the next binding on, calls included.
  EXPECT_EQ(named("LET(base,base,base+1)"), "base;");
  EXPECT_EQ(named("LET(\xEF\xBD\x82\xEF\xBD\x81\xEF\xBD\x93\xEF\xBD\x85,1,base+1)"), "");
  EXPECT_EQ(named("LET(twice,LAMBDA(outer,outer),twice(1))+outer"), "outer;");
  EXPECT_EQ(named("missing+Sheet2!C2"), "");
}

}  // namespace
}  // namespace formulon::eval
