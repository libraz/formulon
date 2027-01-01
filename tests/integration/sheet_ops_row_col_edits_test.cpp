// Structural workbook mutation tests grouped by public surface.
#include <limits>

#include "io/ooxml_reader.h"
#include "io/xlsb/reader.h"
#include "sheet_ops_test_support.h"
#include "workbook_format.h"

namespace formulon {
namespace {
using namespace sheet_ops_test;

TEST(WorkbookRowColEdits, QualifiedBuiltinsStayOpaqueAndEdgeFreeAfterEdits) {
  for (const bool rows : {false, true}) {
    for (const bool deletion : {false, true}) {
      SCOPED_TRACE(std::string(rows ? "rows" : "cols") + (deletion ? " delete" : " insert"));
      Workbook wb = Workbook::create();
      ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 1, 1, "=Sheet1!SUM(C3)")));
      ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 2, 2, "=B2")));
      EXPECT_TRUE(wb.recalc_engine().dep_graph().dependencies_of({0, 1, 1}).empty());
      ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
      ASSERT_TRUE(static_cast<bool>(rows ? (deletion ? wb.delete_rows(0, 0, 1) : wb.insert_rows(0, 0, 1))
                                         : (deletion ? wb.delete_cols(0, 0, 1) : wb.insert_cols(0, 0, 1))));
      const std::uint32_t moved = deletion ? 0U : 2U;
      const std::uint32_t dependent = deletion ? 1U : 3U;
      const eval::CellNodeId invalid{0, rows ? moved : 1U, rows ? 1U : moved};
      EXPECT_TRUE(wb.recalc_engine().dep_graph().dependencies_of(invalid).empty());
      ASSERT_NE(wb.sheet(0).cell_at(invalid.row, invalid.col), nullptr);
      EXPECT_EQ(wb.sheet(0).cell_at(invalid.row, invalid.col)->formula_text, "=Sheet1!SUM(C3)");
      ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
      for (const auto coordinate :
           {CellAddress{invalid.row, invalid.col}, CellAddress{rows ? dependent : 2U, rows ? 2U : dependent}}) {
        const Cell* cell = wb.sheet(0).cell_at(coordinate.row, coordinate.col);
        ASSERT_NE(cell, nullptr);
        ASSERT_TRUE(cell->cached_value.is_error());
        EXPECT_EQ(cell->cached_value.as_error(), ErrorCode::Name);
      }
    }
  }
}

TEST(WorkbookRowColEdits, QualifiedBuiltinsStayEdgeFreeWhenNamesForceFullReindex) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("Region", "=Sheet1!$A$2")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 1, 1, "=Sheet1!SUM(C3)")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 2, 2, "=B2")));
  ASSERT_TRUE(static_cast<bool>(wb.insert_rows(0, 0, 1)));
  ASSERT_EQ(wb.defined_names().size(), 1U);
  EXPECT_EQ(wb.defined_names()[0].formula, "Sheet1!$A$3");
  EXPECT_TRUE(wb.recalc_engine().dep_graph().dependencies_of({0, 2, 1}).empty());
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  ASSERT_TRUE(wb.sheet(0).cell_at(3, 2)->cached_value.is_error());
  EXPECT_EQ(wb.sheet(0).cell_at(3, 2)->cached_value.as_error(), ErrorCode::Name);
}

TEST(WorkbookRowColEdits, QualifiedBuiltinsStayEdgeFreeWhenNamesAreRetargeted) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("Region", "=$C$1")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 0, 1, "=Sheet1!SUM(Region)")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 0, 0, "=B1")));
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("Region", "=$A$1")));
  EXPECT_TRUE(wb.recalc_engine().dep_graph().dependencies_of({0, 0, 1}).empty());
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  ASSERT_TRUE(wb.sheet(0).cell_at(0, 0)->cached_value.is_error());
  EXPECT_EQ(wb.sheet(0).cell_at(0, 0)->cached_value.as_error(), ErrorCode::Name);
}

TEST(WorkbookRowColEdits, MovedInvalidFormulasAreRecalculatedAtTheirNewCoordinates) {
  for (const bool rows : {false, true}) {
    for (const bool deletion : {false, true}) {
      SCOPED_TRACE(std::string(rows ? "rows" : "cols") + (deletion ? " delete" : " insert"));
      Workbook wb = Workbook::create();
      ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 1, 1, "=A1 3")));
      const auto edited = rows ? (deletion ? wb.delete_rows(0, 0, 1) : wb.insert_rows(0, 0, 1))
                               : (deletion ? wb.delete_cols(0, 0, 1) : wb.insert_cols(0, 0, 1));
      ASSERT_TRUE(static_cast<bool>(edited));
      const std::uint32_t moved = deletion ? 0U : 2U;
      const Cell* cell = wb.sheet(0).cell_at(rows ? moved : 1U, rows ? 1U : moved);
      ASSERT_NE(cell, nullptr);
      EXPECT_EQ(cell->formula_text, "=A1 3");
      ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
      cell = wb.sheet(0).cell_at(rows ? moved : 1U, rows ? 1U : moved);
      ASSERT_NE(cell, nullptr);
      ASSERT_TRUE(cell->cached_value.is_error());
      EXPECT_EQ(cell->cached_value.as_error(), ErrorCode::Name);
    }
  }
}

TEST(WorkbookRowColEdits, DeletingInvalidFormulasDoesNotOverwriteReplacementValues) {
  for (const bool rows : {false, true}) {
    Workbook wb = Workbook::create();
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 0, 0, "=A1 3")));
    ASSERT_TRUE(static_cast<bool>(rows ? wb.delete_rows(0, 0, 1) : wb.delete_cols(0, 0, 1)));
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0, 0, 0, Value::number(42.0))));
    ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
    const Cell* cell = wb.sheet(0).cell_at(0, 0);
    ASSERT_NE(cell, nullptr);
    EXPECT_TRUE(cell->formula_text.empty());
    ASSERT_TRUE(cell->cached_value.is_number());
    EXPECT_EQ(cell->cached_value.as_number(), 42.0);
  }
}

TEST(WorkbookSheetOps, InsertRowsRekeysAllDependenciesBeforeRegisteringNewCoordinates) {
  Workbook wb = Workbook::create();
  constexpr std::uint32_t kRows = 60U;
  for (std::uint32_t row = 0; row < kRows; ++row) {
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, row, 0U, Value::number(static_cast<double>(row)))));
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, row, 1U, "=A" + std::to_string(row + 1U))));
  }
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));

  ASSERT_TRUE(static_cast<bool>(wb.insert_rows(0U, 0U, 1U)));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 1U, 0U, Value::number(999.0))));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));

  for (std::uint32_t row = 0; row < kRows; ++row) {
    const Cell* dependent = wb.sheet(0).cell_at(row + 1U, 1U);
    ASSERT_NE(dependent, nullptr) << "missing formula at row " << row + 2U;
    ASSERT_TRUE(dependent->cached_value.is_number());
    const double expected = (row == 0U) ? 999.0 : static_cast<double>(row);
    EXPECT_EQ(dependent->cached_value.as_number(), expected) << "stale dependent at row " << row + 2U;
  }
}

TEST(WorkbookSheetOps, ConsecutiveRowInsertsKeepShiftedDependenciesLive) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0, 0, 0, Value::number(1.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0, 1, 0, Value::number(2.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 2, 1, "=SUM(A1:A2)")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  EXPECT_EQ(wb.sheet(0).cell_at(2, 1)->cached_value.as_number(), 3.0);

  // Inserting inside the range expands it; the original second input moves
  // to A3 and the dependent moves to B4.
  ASSERT_TRUE(static_cast<bool>(wb.insert_rows(0, 1, 1)));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0, 1, 0, Value::number(5.0))));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  ASSERT_NE(wb.sheet(0).cell_at(3, 1), nullptr);
  EXPECT_EQ(wb.sheet(0).cell_at(3, 1)->formula_text, "=SUM(A1:A3)");
  EXPECT_EQ(wb.sheet(0).cell_at(3, 1)->cached_value.as_number(), 8.0);

  // A second insert must re-key the already-shifted dependency. Updating
  // the moved original A1 (now A2) must still invalidate the formula B5.
  ASSERT_TRUE(static_cast<bool>(wb.insert_rows(0, 0, 1)));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0, 1, 0, Value::number(10.0))));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  ASSERT_NE(wb.sheet(0).cell_at(4, 1), nullptr);
  EXPECT_EQ(wb.sheet(0).cell_at(4, 1)->formula_text, "=SUM(A2:A4)");
  EXPECT_EQ(wb.sheet(0).cell_at(4, 1)->cached_value.as_number(), 17.0);
}

TEST(WorkbookRowColEdits, InsertRowsShiftsCellsAndFormulas) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0, 0, 0, Value::number(10.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0, 5, 0, Value::number(20.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 6, 0, "=A1+A6")));

  ASSERT_TRUE(static_cast<bool>(wb.insert_rows(0, /*row=*/3, /*count=*/2)));

  // Cells at row 0 stayed put; cell at row 5 moved to row 7; the formula
  // cell at row 6 moved to row 8 and its A6 ref shifted to A8.
  const Sheet& s = wb.sheet(0);
  ASSERT_NE(s.cell_at(0, 0), nullptr);
  EXPECT_EQ(s.cell_at(0, 0)->cached_value.as_number(), 10.0);
  EXPECT_EQ(s.cell_at(5, 0), nullptr);
  ASSERT_NE(s.cell_at(7, 0), nullptr);
  EXPECT_EQ(s.cell_at(7, 0)->cached_value.as_number(), 20.0);
  ASSERT_NE(s.cell_at(8, 0), nullptr);
  EXPECT_EQ(s.cell_at(8, 0)->formula_text, "=A1+A8");
}

TEST(WorkbookRowColEdits, InsertRowsShiftsConditionalFormatsLayoutAndBreaks) {
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  cf::ConditionalFormat format;
  format.sqref.push_back(cf::CFCellRange{CellAddress{1, 0}, CellAddress{2, 1}});
  cf::CFRule rule;
  rule.formula1 = "A2";
  format.rules.push_back(std::move(rule));
  sheet.mutable_conditional_formats().push_back(std::move(format));
  sheet.mutable_layout().row_overrides.push_back(RowLayout{2, 24.0, true, 1, true});
  sheet.mutable_layout().columns.push_back(ColumnLayout{1, 2, 18.0, true, 2});
  sheet.mutable_print_settings().manual_row_breaks.push_back(ManualBreak{3, 0, 10, true});
  sheet.mutable_print_settings().manual_col_breaks.push_back(ManualBreak{2, 0, 10, true});
  TableMetadata table;
  table.id = 1;
  table.name = "Table1";
  table.display_name = "Table1";
  table.sheet_index = 0;
  table.ref = "A2:B3";
  table.columns.push_back(TableColumn{1, "Value", {}, {}, "A2"});
  wb.set_tables({table});
  auto pivot = std::make_unique<pivot::PivotTable>();
  pivot->set_anchor(2, 1, 3, 2);
  sheet.add_pivot_table(std::move(pivot));
  ASSERT_TRUE(sheet.commit_spill(4, 4, 2, 1, std::vector<Value>{Value::number(1), Value::number(2)}));

  ASSERT_TRUE(static_cast<bool>(wb.insert_rows(0, 1, 1)));
  const cf::CFCellRange row_shifted = sheet.conditional_formats()[0].sqref[0];
  EXPECT_EQ(row_shifted.first.row, 2U);
  EXPECT_EQ(row_shifted.last.row, 3U);
  ASSERT_TRUE(sheet.conditional_formats()[0].rules[0].formula1.has_value());
  EXPECT_EQ(*sheet.conditional_formats()[0].rules[0].formula1, "A3");
  EXPECT_EQ(sheet.layout().row_overrides[0].row, 3U);
  EXPECT_EQ(sheet.print_settings().manual_row_breaks[0].id, 4U);
  ASSERT_EQ(sheet.pivot_tables().size(), 1U);
  EXPECT_EQ(sheet.pivot_tables()[0]->anchor_row(), 3U);
  EXPECT_EQ(sheet.spill_region_at_anchor(5, 4), nullptr);
  ASSERT_EQ(wb.tables().size(), 1U);
  EXPECT_EQ(wb.tables()[0].ref, "A3:B4");
  EXPECT_EQ(wb.tables()[0].columns[0].calculated_column_formula, "A3");
  // Column-bound metadata is not touched by a row edit.
  EXPECT_EQ(sheet.layout().columns[0].first, 1U);
  EXPECT_EQ(sheet.print_settings().manual_col_breaks[0].id, 2U);

  ASSERT_TRUE(static_cast<bool>(wb.insert_cols(0, 0, 1)));
  const cf::CFCellRange col_shifted = sheet.conditional_formats()[0].sqref[0];
  EXPECT_EQ(col_shifted.first.col, 1U);
  EXPECT_EQ(col_shifted.last.col, 2U);
  EXPECT_EQ(sheet.layout().columns[0].first, 2U);
  EXPECT_EQ(sheet.layout().columns[0].last, 3U);
  EXPECT_EQ(sheet.print_settings().manual_col_breaks[0].id, 3U);
  EXPECT_EQ(sheet.pivot_tables()[0]->anchor_col(), 2U);
  EXPECT_EQ(wb.tables()[0].ref, "B3:C4");
}

TEST(WorkbookRowColEdits, DeleteRowsRemovesConditionalFormatWhoseRangeIsDeleted) {
  Workbook wb = Workbook::create();
  cf::ConditionalFormat format;
  format.sqref.push_back(cf::CFCellRange{CellAddress{1, 0}, CellAddress{2, 1}});
  cf::CFRule rule;
  rule.formula1 = "A2";
  format.rules.push_back(std::move(rule));
  wb.sheet(0).mutable_conditional_formats().push_back(std::move(format));

  ASSERT_TRUE(static_cast<bool>(wb.delete_rows(0, 1, 2)));
  EXPECT_TRUE(wb.sheet(0).conditional_formats().empty());
}

TEST(WorkbookRowColEdits, DeleteRowsCollapsesReferencesInsideInterval) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 0, 0, "=A5")));     // A5 lives inside the deletion.
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 0, 1, "=A8+A2")));  // A8 trails the deletion; A2 is below.

  ASSERT_TRUE(static_cast<bool>(wb.delete_rows(0, /*row=*/3, /*count=*/3)));

  const Sheet& s = wb.sheet(0);
  // A5 falls inside [3, 6); collapses to #REF!.
  EXPECT_EQ(s.cell_at(0, 0)->formula_text, "=#REF!");
  // A8 -> A5 (shifted up by 3); A2 unchanged.
  EXPECT_EQ(s.cell_at(0, 1)->formula_text, "=A5+A2");
}

TEST(WorkbookRowColEdits, DeleteRowsShrinksRangeAtFirstLastAndMiddle) {
  {
    Workbook wb = Workbook::create();
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 10, 0, "=SUM(A1:A3)")));
    ASSERT_TRUE(static_cast<bool>(wb.delete_rows(0, /*row=*/0, /*count=*/1)));
    ASSERT_NE(wb.sheet(0).cell_at(9, 0), nullptr);
    EXPECT_EQ(wb.sheet(0).cell_at(9, 0)->formula_text, "=SUM(A1:A2)");
  }
  {
    Workbook wb = Workbook::create();
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 10, 0, "=SUM(A1:A3)")));
    ASSERT_TRUE(static_cast<bool>(wb.delete_rows(0, /*row=*/2, /*count=*/1)));
    ASSERT_NE(wb.sheet(0).cell_at(9, 0), nullptr);
    EXPECT_EQ(wb.sheet(0).cell_at(9, 0)->formula_text, "=SUM(A1:A2)");
  }
  {
    Workbook wb = Workbook::create();
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 10, 0, "=SUM(A1:A5)")));
    ASSERT_TRUE(static_cast<bool>(wb.delete_rows(0, /*row=*/2, /*count=*/1)));
    ASSERT_NE(wb.sheet(0).cell_at(9, 0), nullptr);
    EXPECT_EQ(wb.sheet(0).cell_at(9, 0)->formula_text, "=SUM(A1:A4)");
  }
}

TEST(WorkbookRowColEdits, DeleteRowsCollapsesSingletonAndShrinksWholeRowRange) {
  {
    Workbook wb = Workbook::create();
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 10, 0, "=SUM(A2:A2)")));
    ASSERT_TRUE(static_cast<bool>(wb.delete_rows(0, /*row=*/1, /*count=*/1)));
    ASSERT_NE(wb.sheet(0).cell_at(9, 0), nullptr);
    EXPECT_EQ(wb.sheet(0).cell_at(9, 0)->formula_text, "=SUM(#REF!)");
  }
  {
    Workbook wb = Workbook::create();
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 10, 0, "=SUM(1:4)")));
    ASSERT_TRUE(static_cast<bool>(wb.delete_rows(0, /*row=*/1, /*count=*/1)));
    ASSERT_NE(wb.sheet(0).cell_at(9, 0), nullptr);
    EXPECT_EQ(wb.sheet(0).cell_at(9, 0)->formula_text, "=SUM(1:3)");
  }
}

TEST(WorkbookRowColEdits, DeleteRowsCollapsesFullyDeletedMultiCellRange) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 10, 0, "=SUM(A2:A4)")));
  ASSERT_TRUE(static_cast<bool>(wb.delete_rows(0, /*row=*/1, /*count=*/3)));
  ASSERT_NE(wb.sheet(0).cell_at(7, 0), nullptr);
  EXPECT_EQ(wb.sheet(0).cell_at(7, 0)->formula_text, "=SUM(#REF!)");
}

TEST(WorkbookRowColEdits, DeletedQualifiedReferenceKeepsItsSheet) {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  wb.add_sheet("Sheet3");
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 0, 0, "=Sheet3!A5")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 1, 0, "=Sheet3!$A$5*2")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 2, 0, "=SUM(Sheet3!A5:A5)")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(1, 0, 2, "=Sheet3!A5")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(1, 1, 2, "=A5")));
  wb.set_defined_names({DefinedName{"Nm", "Sheet3!$A$5", -1, false, ""}});

  ASSERT_TRUE(static_cast<bool>(wb.delete_rows(1, /*row=*/4, /*count=*/1)));

  EXPECT_EQ(wb.sheet(0).cell_at(0, 0)->formula_text, "=Sheet3!#REF!");
  EXPECT_EQ(wb.sheet(0).cell_at(1, 0)->formula_text, "=Sheet3!#REF!*2");
  EXPECT_EQ(wb.sheet(0).cell_at(2, 0)->formula_text, "=SUM(Sheet3!#REF!)");
  EXPECT_EQ(wb.sheet(1).cell_at(0, 2)->formula_text, "=Sheet3!#REF!") << "a self-sheet qualifier is kept too";
  EXPECT_EQ(wb.sheet(1).cell_at(1, 2)->formula_text, "=#REF!") << "an unqualified reference collapses bare";
  EXPECT_EQ(wb.defined_names()[0].formula, "Sheet3!#REF!");
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  EXPECT_TRUE(wb.sheet(0).cell_at(1, 0)->cached_value.is_error());
}

TEST(WorkbookRowColEdits, DeletedSpillAnchorKeepsTheHash) {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  wb.add_sheet("Sheet3");
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(1, 4, 3, "=SEQUENCE(3)")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 0, 3, "=SUM(Sheet3!D5#)")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(1, 0, 5, "=SUM(D5#)")));

  ASSERT_TRUE(static_cast<bool>(wb.delete_rows(1, /*row=*/4, /*count=*/1)));

  EXPECT_EQ(wb.sheet(0).cell_at(0, 3)->formula_text, "=SUM(Sheet3!#REF!#)");
  EXPECT_EQ(wb.sheet(1).cell_at(0, 5)->formula_text, "=SUM(#REF!#)");
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  for (const Cell* cell : {wb.sheet(0).cell_at(0, 3), wb.sheet(1).cell_at(0, 5)}) {
    ASSERT_NE(cell, nullptr);
    ASSERT_TRUE(cell->cached_value.is_error());
    EXPECT_EQ(cell->cached_value.as_error(), ErrorCode::Ref);
  }
}

TEST(WorkbookRowColEdits, DeletedQuotedQualifierKeepsItsQuotes) {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  wb.add_sheet("Data 1");
  wb.add_sheet("Q1");
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 0, 0, "='Data 1'!A1")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 1, 0, "='Q1'!A1")));

  ASSERT_TRUE(static_cast<bool>(wb.delete_rows(1, /*row=*/0, /*count=*/1)));
  ASSERT_TRUE(static_cast<bool>(wb.delete_rows(2, /*row=*/0, /*count=*/1)));

  EXPECT_EQ(wb.sheet(0).cell_at(0, 0)->formula_text, "='Data 1'!#REF!");
  EXPECT_EQ(wb.sheet(0).cell_at(1, 0)->formula_text, "='Q1'!#REF!");
}

TEST(WorkbookRowColEdits, DeletedQualifiedColumnKeepsItsSheet) {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  wb.add_sheet("Sheet3");
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 0, 0, "=Sheet3!B5")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 1, 0, "=SUM(Sheet3!B1:B3)")));

  ASSERT_TRUE(static_cast<bool>(wb.delete_cols(1, /*col=*/1, /*count=*/1)));

  EXPECT_EQ(wb.sheet(0).cell_at(0, 0)->formula_text, "=Sheet3!#REF!");
  EXPECT_EQ(wb.sheet(0).cell_at(1, 0)->formula_text, "=SUM(Sheet3!#REF!)");
}

TEST(WorkbookRowColEdits, DeleteRowsShrunkRangeRecalculatesAfterSurvivorChange) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0, 0, 0, Value::number(10.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0, 1, 0, Value::number(20.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0, 2, 0, Value::number(30.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0, 3, 0, Value::number(40.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 6, 3, "=SUM(A1:A4)")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  ASSERT_EQ(wb.sheet(0).cell_at(6, 3)->cached_value.as_number(), 100.0);

  ASSERT_TRUE(static_cast<bool>(wb.delete_rows(0, /*row=*/0, /*count=*/1)));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  ASSERT_NE(wb.sheet(0).cell_at(5, 3), nullptr);
  EXPECT_EQ(wb.sheet(0).cell_at(5, 3)->formula_text, "=SUM(A1:A3)");
  EXPECT_EQ(wb.sheet(0).cell_at(5, 3)->cached_value.as_number(), 90.0);

  // The surviving dependency at A2 must still point at the moved formula;
  // changing it and recalculating proves the structural edit rebuilt the
  // dependency graph rather than merely changing formula text.
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0, 1, 0, Value::number(50.0))));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  EXPECT_EQ(wb.sheet(0).cell_at(5, 3)->cached_value.as_number(), 110.0);
}

TEST(WorkbookRowColEdits, InsertColsShiftsCellsAcrossRow) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0, 0, 0, Value::number(1.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0, 0, 3, Value::number(4.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 1, 0, "=A1+D1")));

  ASSERT_TRUE(static_cast<bool>(wb.insert_cols(0, /*col=*/1, /*count=*/2)));

  const Sheet& s = wb.sheet(0);
  EXPECT_EQ(s.cell_at(0, 0)->cached_value.as_number(), 1.0);
  // The value that used to live at (0, 3) migrated forward, leaving no
  // stored cell behind.
  EXPECT_EQ(s.cell_at(0, 3), nullptr);
  ASSERT_NE(s.cell_at(0, 5), nullptr);
  EXPECT_EQ(s.cell_at(0, 5)->cached_value.as_number(), 4.0);
  // The formula cell sat at (1, 0), which is below the insert origin
  // (col 1) and so does not move. Its references shift: D1 -> F1.
  ASSERT_NE(s.cell_at(1, 0), nullptr);
  EXPECT_EQ(s.cell_at(1, 0)->formula_text, "=A1+F1");
}

TEST(WorkbookRowColEdits, DeleteColsRewritesFormulaAndDropsCell) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 0, 5, "=B1+C1+E1")));

  // Delete cols B..C (col indices 1..2).
  ASSERT_TRUE(static_cast<bool>(wb.delete_cols(0, /*col=*/1, /*count=*/2)));

  const Sheet& s = wb.sheet(0);
  // Source cell moved from F1 (col 5) to D1 (col 3).
  ASSERT_NE(s.cell_at(0, 3), nullptr);
  // B1 and C1 are inside the deleted span: collapse the entire formula
  // to #REF! because every range / sum endpoint that lands inside the
  // deletion poisons its enclosing expression.
  EXPECT_EQ(s.cell_at(0, 3)->formula_text, "=#REF!+#REF!+C1");
}

TEST(WorkbookRowColEdits, DeleteColsShrinksRangeAtFirstLastAndMiddle) {
  {
    Workbook wb = Workbook::create();
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 0, 10, "=SUM(A1:D1)")));
    ASSERT_TRUE(static_cast<bool>(wb.delete_cols(0, /*col=*/0, /*count=*/1)));
    ASSERT_NE(wb.sheet(0).cell_at(0, 9), nullptr);
    EXPECT_EQ(wb.sheet(0).cell_at(0, 9)->formula_text, "=SUM(A1:C1)");
  }
  {
    Workbook wb = Workbook::create();
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 0, 10, "=SUM(A1:D1)")));
    ASSERT_TRUE(static_cast<bool>(wb.delete_cols(0, /*col=*/3, /*count=*/1)));
    ASSERT_NE(wb.sheet(0).cell_at(0, 9), nullptr);
    EXPECT_EQ(wb.sheet(0).cell_at(0, 9)->formula_text, "=SUM(A1:C1)");
  }
  {
    Workbook wb = Workbook::create();
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 0, 10, "=SUM(A1:F1)")));
    ASSERT_TRUE(static_cast<bool>(wb.delete_cols(0, /*col=*/2, /*count=*/2)));
    ASSERT_NE(wb.sheet(0).cell_at(0, 8), nullptr);
    EXPECT_EQ(wb.sheet(0).cell_at(0, 8)->formula_text, "=SUM(A1:D1)");
  }
}

TEST(WorkbookRowColEdits, DeleteColsCollapsesSingletonAndShrinksWholeColumnRange) {
  {
    Workbook wb = Workbook::create();
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 0, 10, "=SUM(B1:B1)")));
    ASSERT_TRUE(static_cast<bool>(wb.delete_cols(0, /*col=*/1, /*count=*/1)));
    ASSERT_NE(wb.sheet(0).cell_at(0, 9), nullptr);
    EXPECT_EQ(wb.sheet(0).cell_at(0, 9)->formula_text, "=SUM(#REF!)");
  }
  {
    Workbook wb = Workbook::create();
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 0, 10, "=SUM(A:D)")));
    ASSERT_TRUE(static_cast<bool>(wb.delete_cols(0, /*col=*/1, /*count=*/1)));
    ASSERT_NE(wb.sheet(0).cell_at(0, 9), nullptr);
    EXPECT_EQ(wb.sheet(0).cell_at(0, 9)->formula_text, "=SUM(A:C)");
  }
}

TEST(WorkbookRowColEdits, DeleteColsCollapsesFullyDeletedMultiCellRange) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 0, 10, "=SUM(B1:D1)")));
  ASSERT_TRUE(static_cast<bool>(wb.delete_cols(0, /*col=*/1, /*count=*/3)));
  ASSERT_NE(wb.sheet(0).cell_at(0, 7), nullptr);
  EXPECT_EQ(wb.sheet(0).cell_at(0, 7)->formula_text, "=SUM(#REF!)");
}

TEST(WorkbookRowColEdits, DeleteColsShrunkRangeRecalculatesAfterSurvivorChange) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0, 0, 0, Value::number(10.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0, 0, 1, Value::number(20.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0, 0, 2, Value::number(30.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0, 0, 3, Value::number(40.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 5, 6, "=SUM(A1:D1)")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  ASSERT_EQ(wb.sheet(0).cell_at(5, 6)->cached_value.as_number(), 100.0);

  ASSERT_TRUE(static_cast<bool>(wb.delete_cols(0, /*col=*/0, /*count=*/1)));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  ASSERT_NE(wb.sheet(0).cell_at(5, 5), nullptr);
  EXPECT_EQ(wb.sheet(0).cell_at(5, 5)->formula_text, "=SUM(A1:C1)");
  EXPECT_EQ(wb.sheet(0).cell_at(5, 5)->cached_value.as_number(), 90.0);

  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0, 0, 1, Value::number(50.0))));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  EXPECT_EQ(wb.sheet(0).cell_at(5, 5)->cached_value.as_number(), 110.0);
}

TEST(WorkbookRowColEdits, InsertRowsShiftsMergeRanges) {
  Workbook wb = Workbook::create();
  Sheet& s = wb.sheet(0);
  s.mutable_merges() = {MergeRange{0, 0, 0, 1}, MergeRange{5, 0, 7, 1}};

  ASSERT_TRUE(static_cast<bool>(wb.insert_rows(0, /*row=*/3, /*count=*/2)));

  ASSERT_EQ(s.merges().size(), 2U);
  // First merge sits entirely below the insert; unchanged.
  EXPECT_EQ(s.merges()[0].first_row, 0U);
  EXPECT_EQ(s.merges()[0].last_row, 0U);
  // Second merge shifted forward by 2.
  EXPECT_EQ(s.merges()[1].first_row, 7U);
  EXPECT_EQ(s.merges()[1].last_row, 9U);
}

TEST(WorkbookRowColEdits, DeleteRowsClampsStraddlingMerge) {
  Workbook wb = Workbook::create();
  Sheet& s = wb.sheet(0);
  s.mutable_merges() = {MergeRange{2, 0, 8, 1}};

  // Delete rows 4..6.
  ASSERT_TRUE(static_cast<bool>(wb.delete_rows(0, /*row=*/4, /*count=*/3)));

  ASSERT_EQ(s.merges().size(), 1U);
  EXPECT_EQ(s.merges()[0].first_row, 2U);
  // Last row was 8 (past the deletion); shifts up by 3 to 5.
  EXPECT_EQ(s.merges()[0].last_row, 5U);
}

TEST(WorkbookRowColEdits, InsertDropsOffGridRangesAndKeepsPartialOverhangConsistent) {
  for (const bool rows : {false, true}) {
    SCOPED_TRACE(rows ? "rows" : "columns");
    Workbook wb = Workbook::create();
    Sheet& s = wb.sheet(0);
    const std::uint32_t bound = rows ? Sheet::kMaxRows : Sheet::kMaxCols;
    const std::uint32_t insert_at = bound - 4U;
    const std::uint32_t count = 2U;

    const auto make_range = [rows](std::uint32_t first, std::uint32_t last) {
      return rows ? MergeRange{first, 0U, last, 1U} : MergeRange{0U, first, 1U, last};
    };
    const auto make_cf_range = [rows](std::uint32_t first, std::uint32_t last) {
      return rows ? cf::CFCellRange{CellAddress{first, 0U}, CellAddress{last, 1U}}
                  : cf::CFCellRange{CellAddress{0U, first}, CellAddress{1U, last}};
    };
    const auto make_hyperlink = [](const MergeRange& range, const char* target) {
      Hyperlink hyperlink;
      hyperlink.row = range.first_row;
      hyperlink.col = range.first_col;
      hyperlink.last_row = range.last_row;
      hyperlink.last_col = range.last_col;
      hyperlink.target = target;
      return hyperlink;
    };

    // The first range is wholly pushed off-grid. The second starts at the
    // insertion point and overhangs by one coordinate; it must remain as a
    // valid clipped range. The third is below the edit and is unchanged. A
    // merge there would refuse the insert, so only dropped kinds are placed.
    const MergeRange off_grid = make_range(bound - 2U, bound - 1U);
    const MergeRange partial = make_range(insert_at, bound - 2U);
    const MergeRange untouched = make_range(0U, 1U);
    s.mutable_hyperlinks() = {make_hyperlink(off_grid, "https://off-grid"), make_hyperlink(partial, "https://partial"),
                              make_hyperlink(untouched, "https://untouched")};
    DataValidation validation;
    validation.ranges = {off_grid, partial, untouched};
    s.mutable_validations().push_back(std::move(validation));
    cf::ConditionalFormat conditional;
    conditional.sqref = {make_cf_range(bound - 2U, bound - 1U), make_cf_range(insert_at, bound - 2U),
                         make_cf_range(0U, 1U)};
    s.mutable_conditional_formats().push_back(std::move(conditional));

    const auto edited = rows ? wb.insert_rows(0U, insert_at, count) : wb.insert_cols(0U, insert_at, count);
    ASSERT_TRUE(static_cast<bool>(edited));

    const MergeRange expected_partial = make_range(bound - 2U, bound - 1U);
    const MergeRange expected_untouched = untouched;
    ASSERT_EQ(s.hyperlinks().size(), 2U);
    EXPECT_EQ(s.hyperlinks()[0].row, expected_partial.first_row);
    EXPECT_EQ(s.hyperlinks()[0].col, expected_partial.first_col);
    EXPECT_EQ(s.hyperlinks()[0].last_row, expected_partial.last_row);
    EXPECT_EQ(s.hyperlinks()[0].last_col, expected_partial.last_col);
    EXPECT_EQ(s.hyperlinks()[0].target, "https://partial");
    EXPECT_EQ(s.hyperlinks()[1].row, expected_untouched.first_row);
    EXPECT_EQ(s.hyperlinks()[1].col, expected_untouched.first_col);
    EXPECT_EQ(s.hyperlinks()[1].last_row, expected_untouched.last_row);
    EXPECT_EQ(s.hyperlinks()[1].last_col, expected_untouched.last_col);
    EXPECT_EQ(s.hyperlinks()[1].target, "https://untouched");

    ASSERT_EQ(s.validations().size(), 1U);
    ASSERT_EQ(s.validations()[0].ranges.size(), 2U);
    EXPECT_EQ(s.validations()[0].ranges[0].first_row, expected_partial.first_row);
    EXPECT_EQ(s.validations()[0].ranges[0].first_col, expected_partial.first_col);
    EXPECT_EQ(s.validations()[0].ranges[0].last_row, expected_partial.last_row);
    EXPECT_EQ(s.validations()[0].ranges[0].last_col, expected_partial.last_col);
    EXPECT_EQ(s.validations()[0].ranges[1].first_row, expected_untouched.first_row);
    EXPECT_EQ(s.validations()[0].ranges[1].first_col, expected_untouched.first_col);
    EXPECT_EQ(s.validations()[0].ranges[1].last_row, expected_untouched.last_row);
    EXPECT_EQ(s.validations()[0].ranges[1].last_col, expected_untouched.last_col);

    ASSERT_EQ(s.conditional_formats().size(), 1U);
    ASSERT_EQ(s.conditional_formats()[0].sqref.size(), 2U);
    EXPECT_EQ(s.conditional_formats()[0].sqref[0].first.row, expected_partial.first_row);
    EXPECT_EQ(s.conditional_formats()[0].sqref[0].first.col, expected_partial.first_col);
    EXPECT_EQ(s.conditional_formats()[0].sqref[0].last.row, expected_partial.last_row);
    EXPECT_EQ(s.conditional_formats()[0].sqref[0].last.col, expected_partial.last_col);
    EXPECT_EQ(s.conditional_formats()[0].sqref[1].first.row, expected_untouched.first_row);
    EXPECT_EQ(s.conditional_formats()[0].sqref[1].first.col, expected_untouched.first_col);
    EXPECT_EQ(s.conditional_formats()[0].sqref[1].last.row, expected_untouched.last_row);
    EXPECT_EQ(s.conditional_formats()[0].sqref[1].last.col, expected_untouched.last_col);
  }
}

TEST(WorkbookRowColEdits, InsertMaxCountDropsWhollyOffGridRangesWithoutWraparound) {
  for (const bool rows : {false, true}) {
    SCOPED_TRACE(rows ? "rows" : "columns");
    Workbook wb = Workbook::create();
    Sheet& s = wb.sheet(0);
    const MergeRange range = rows ? MergeRange{0U, 0U, 0U, 1U} : MergeRange{0U, 0U, 1U, 0U};
    Hyperlink hyperlink;
    hyperlink.row = range.first_row;
    hyperlink.col = range.first_col;
    hyperlink.last_row = range.last_row;
    hyperlink.last_col = range.last_col;
    hyperlink.target = "https://off-grid";
    s.mutable_hyperlinks().push_back(std::move(hyperlink));
    DataValidation validation;
    validation.ranges.push_back(range);
    s.mutable_validations().push_back(std::move(validation));

    const auto edited = rows ? wb.insert_rows(0U, 0U, std::numeric_limits<std::uint32_t>::max())
                             : wb.insert_cols(0U, 0U, std::numeric_limits<std::uint32_t>::max());
    ASSERT_TRUE(static_cast<bool>(edited));
    EXPECT_TRUE(s.hyperlinks().empty());
    EXPECT_TRUE(s.validations().empty());
  }
}

TEST(WorkbookRowColEdits, InsertRowsRewritesDefinedName) {
  Workbook wb = Workbook::create();
  std::vector<DefinedName> names;
  DefinedName dn;
  dn.name = "Region";
  dn.formula = "Sheet1!$A$5:$A$10";
  dn.local_sheet_id = -1;
  names.push_back(dn);
  wb.set_defined_names(std::move(names));

  ASSERT_TRUE(static_cast<bool>(wb.insert_rows(0, /*row=*/3, /*count=*/2)));

  EXPECT_EQ(wb.defined_names()[0].formula, "Sheet1!$A$7:$A$12");
}

TEST(WorkbookRowColEdits, InsertRowsReindexesFormulasThatReachRangesViaDefinedName) {
  Workbook wb = Workbook::create();
  std::vector<DefinedName> names;
  DefinedName dn;
  dn.name = "Region";
  dn.formula = "Sheet1!$A$2:$A$3";
  dn.local_sheet_id = -1;
  names.push_back(dn);
  wb.set_defined_names(std::move(names));

  // A2 = 10, A3 = 20 (0-based rows 1 and 2).
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0, 1, 0, Value::number(10.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0, 2, 0, Value::number(20.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 0, 2, "=SUM(Region)")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  ASSERT_NE(wb.sheet(0).cell_at(0, 2), nullptr);
  EXPECT_EQ(wb.sheet(0).cell_at(0, 2)->cached_value.as_number(), 30.0);

  // Insert a row above the named range: the definition moves to $A$3:$A$4 and
  // the two values move with it. `=SUM(Region)` is unchanged as text.
  ASSERT_TRUE(static_cast<bool>(wb.insert_rows(0, /*row=*/1, /*count=*/1)));
  EXPECT_EQ(wb.defined_names()[0].formula, "Sheet1!$A$3:$A$4");

  // Write to A4 (0-based row 3). That row is inside the *new* definition and
  // outside the old one, so the edit only marks `=SUM(Region)` dirty if the
  // dep graph was re-indexed against the rewritten definition.
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0, 3, 0, Value::number(25.0))));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  ASSERT_NE(wb.sheet(0).cell_at(0, 2), nullptr);
  EXPECT_EQ(wb.sheet(0).cell_at(0, 2)->cached_value.as_number(), 35.0)
      << "SUM over the defined name did not follow the shifted definition";
}

TEST(WorkbookRowColEdits, InsertRowsRecomputesShiftedFormulasAndAggregates) {
  Workbook wb = Workbook::create();
  // Items: qty (col 1), unit (col 2), subtotal=qty*unit (col 3), tax=sub*0.08 (col 4).
  // Row 0 reserved for headers (left empty).
  // Item rows 1..5.
  const double qty[] = {24, 30, 4, 12, 5};
  const double unit[] = {0.42, 2.5, 4.45, 2.0, 0.75};
  for (std::uint32_t i = 0; i < 5; ++i) {
    const std::uint32_t r = i + 1;
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0, r, 1, Value::number(qty[i]))));
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0, r, 2, Value::number(unit[i]))));
    // Excel-text uses 1-based addressing; the formula at cell row=i+1 references row=i+1 (1-based).
    const std::string subtotal_formula = "=B" + std::to_string(r + 1) + "*C" + std::to_string(r + 1);
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, r, 3, subtotal_formula)));
    const std::string tax_formula = "=D" + std::to_string(r + 1) + "*0.08";
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, r, 4, tax_formula)));
  }
  // Totals at row 7 (1-based row 8). =SUM(D2:D6) covers the entire item range.
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 7, 3, "=SUM(D2:D6)")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 7, 4, "=SUM(E2:E6)")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 8, 3, "=D8+E8")));

  // Initial recalc establishes the baseline.
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  {
    const Sheet& s = wb.sheet(0);
    EXPECT_EQ(s.cell_at(5, 3)->cached_value.as_number(), 5.0 * 0.75);  // eraser subtotal pre-shift
    EXPECT_EQ(s.cell_at(7, 3)->cached_value.as_number(), 24 * 0.42 + 30 * 2.5 + 4 * 4.45 + 12 * 2.0 + 5 * 0.75);
  }

  // Insert one blank row at row index 1, push every item down by 1.
  ASSERT_TRUE(static_cast<bool>(wb.insert_rows(0, /*row=*/1, /*count=*/1)));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));

  const Sheet& s = wb.sheet(0);
  // Items now at rows 2..6, totals at row 8, with-tax at row 9.
  for (std::uint32_t i = 0; i < 5; ++i) {
    const std::uint32_t r = i + 2;
    ASSERT_NE(s.cell_at(r, 3), nullptr) << "subtotal cell missing at row " << r;
    ASSERT_NE(s.cell_at(r, 4), nullptr) << "tax cell missing at row " << r;
    EXPECT_EQ(s.cell_at(r, 3)->cached_value.as_number(), qty[i] * unit[i])
        << "subtotal mismatch at post-shift row " << r;
    EXPECT_EQ(s.cell_at(r, 4)->cached_value.as_number(), qty[i] * unit[i] * 0.08)
        << "tax mismatch at post-shift row " << r;
  }
  ASSERT_NE(s.cell_at(8, 3), nullptr);
  EXPECT_EQ(s.cell_at(8, 3)->cached_value.as_number(), 24 * 0.42 + 30 * 2.5 + 4 * 4.45 + 12 * 2.0 + 5 * 0.75)
      << "post-shift SUM mismatch (should NOT be #REF!)";
  ASSERT_NE(s.cell_at(8, 4), nullptr);
  EXPECT_NEAR(s.cell_at(8, 4)->cached_value.as_number(), (24 * 0.42 + 30 * 2.5 + 4 * 4.45 + 12 * 2.0 + 5 * 0.75) * 0.08,
              1e-9);
  ASSERT_NE(s.cell_at(9, 3), nullptr);
  EXPECT_NEAR(s.cell_at(9, 3)->cached_value.as_number(), (24 * 0.42 + 30 * 2.5 + 4 * 4.45 + 12 * 2.0 + 5 * 0.75) * 1.08,
              1e-9);
}

TEST(WorkbookRowColEdits, InsertColsRecomputesShiftedFormulasAndAggregates) {
  Workbook wb = Workbook::create();
  // Layout (1-based): row 3 has qty/unit per item; row 4 has the
  // subtotal formulas; H4 = SUM(B4:F4).
  const double qty[] = {2, 3, 4, 5, 6};
  const double unit[] = {1.5, 2.5, 3.5, 4.5, 5.5};
  for (std::uint32_t i = 0; i < 5; ++i) {
    const std::uint32_t c = i + 1;  // cols 1..5 (B..F in 1-based)
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0, 2, c, Value::number(qty[i]))));
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0, 3, c, Value::number(unit[i]))));
    const std::string col_letter(1, static_cast<char>('A' + c));
    const std::string sub_formula = "=" + col_letter + "3*" + col_letter + "4";
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 4, c, sub_formula)));
  }
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 4, 7, "=SUM(B5:F5)")));

  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  double expected_sum = 0.0;
  for (std::uint32_t i = 0; i < 5; ++i) {
    expected_sum += qty[i] * unit[i];
  }
  EXPECT_EQ(wb.sheet(0).cell_at(4, 7)->cached_value.as_number(), expected_sum);

  ASSERT_TRUE(static_cast<bool>(wb.insert_cols(0, /*col=*/1, /*count=*/1)));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));

  const Sheet& s = wb.sheet(0);
  for (std::uint32_t i = 0; i < 5; ++i) {
    const std::uint32_t c = i + 2;  // cols 2..6 post-shift
    ASSERT_NE(s.cell_at(4, c), nullptr);
    EXPECT_EQ(s.cell_at(4, c)->cached_value.as_number(), qty[i] * unit[i])
        << "post-shift subtotal mismatch at col " << c;
  }
  ASSERT_NE(s.cell_at(4, 8), nullptr);
  EXPECT_EQ(s.cell_at(4, 8)->cached_value.as_number(), expected_sum) << "post-shift SUM stale or #REF!";
}

TEST(WorkbookRowColEdits, DeleteRowsRecomputesShiftedFormulasAndAggregates) {
  Workbook wb = Workbook::create();
  const double qty[] = {2, 3, 4, 5, 6};
  for (std::uint32_t i = 0; i < 5; ++i) {
    const std::uint32_t r = i + 1;
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0, r, 1, Value::number(qty[i]))));
    const std::string subtotal_formula = "=B" + std::to_string(r + 1) + "*2";
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, r, 3, subtotal_formula)));
  }
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 7, 3, "=SUM(D2:D6)")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  double expected_pre = 0.0;
  for (std::uint32_t i = 0; i < 5; ++i) {
    expected_pre += qty[i] * 2;
  }
  EXPECT_EQ(wb.sheet(0).cell_at(7, 3)->cached_value.as_number(), expected_pre);

  // Delete rows 2..3 (0-based), removing the second and third items.
  ASSERT_TRUE(static_cast<bool>(wb.delete_rows(0, /*row=*/2, /*count=*/2)));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));

  const Sheet& s = wb.sheet(0);
  ASSERT_NE(s.cell_at(5, 3), nullptr);  // SUM moved from row 7 → 5
  // SUM range was D2:D6 covering rows 1..5; after deleting rows 2..3
  // the range refs collapse: D2 (row 1, untouched) + D5..D6 (rows 4..5
  // pre-delete, now rows 2..3) survive; rows 2..3 (qty[1], qty[2]) drop.
  const double expected_post = qty[0] * 2 + qty[3] * 2 + qty[4] * 2;
  EXPECT_EQ(s.cell_at(5, 3)->cached_value.as_number(), expected_post)
      << "post-delete SUM mismatch (range refs should collapse, not stale)";
}

TEST(WorkbookRowColEdits, RejectsZeroCount) {
  Workbook wb = Workbook::create();
  auto r = wb.insert_rows(0, /*row=*/0, /*count=*/0);
  ASSERT_FALSE(static_cast<bool>(r));
  EXPECT_EQ(r.error().code, FormulonErrorCode::kInvalidArgument);
}

TEST(WorkbookRowColEdits, RejectsOutOfRangeSheetIndex) {
  Workbook wb = Workbook::create();
  auto r = wb.delete_cols(99, /*col=*/0, /*count=*/1);
  ASSERT_FALSE(static_cast<bool>(r));
  EXPECT_EQ(r.error().code, FormulonErrorCode::kSheetIndexOutOfRange);
}

TEST(WorkbookSheetOps, RowInsertKeepsWrittenParentheses) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 4U, 1U, "=(A1)+1")));
  ASSERT_TRUE(static_cast<bool>(wb.insert_rows(0U, 0U, 1U)));
  const Cell* cell = wb.sheet(0).cell_at(5U, 1U);
  ASSERT_NE(cell, nullptr);
  EXPECT_EQ(cell->formula_text, "=(A2)+1");
}

void ExpectPreconditionFailed(const Expected<void, Error>& result) {
  ASSERT_FALSE(static_cast<bool>(result));
  EXPECT_EQ(result.error().code, FormulonErrorCode::kPreconditionFailed);
}

// A1 = {=B1:B3*2} as a 3x1 legacy array block, with 999 just below it.
Workbook ArrayBlockWorkbook() {
  Workbook wb = Workbook::create();
  EXPECT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 0, 0, "=B1:B3*2")));
  wb.sheet(0).set_cell_array_block(0, 0, 3, 1);
  EXPECT_TRUE(static_cast<bool>(wb.set_cell_value(0, 3, 0, Value::number(999.0))));
  return wb;
}

TEST(WorkbookRowColEdits, EditCuttingIntoAnArrayBlockIsRefusedAndChangesNothing) {
  Workbook wb = ArrayBlockWorkbook();
  ExpectPreconditionFailed(wb.delete_rows(0, 1, 1));                     // One row of the block.
  ExpectPreconditionFailed(wb.delete_rows(0, 2, 5));                     // Its last row and past it.
  ExpectPreconditionFailed(wb.insert_rows(0, 1, 1));                     // Between two block rows.
  ExpectPreconditionFailed(wb.insert_rows(0, 0, Sheet::kMaxRows - 2U));  // Pushes its last row off the sheet.
  const Sheet& s = wb.sheet(0);
  const Cell* anchor = s.cell_at(0, 0);
  ASSERT_NE(anchor, nullptr);
  EXPECT_EQ(anchor->formula_text, "=B1:B3*2");
  EXPECT_EQ(anchor->array_block_rows, 3U);
  EXPECT_EQ(anchor->array_block_cols, 1U);
  ASSERT_NE(s.cell_at(3, 0), nullptr);
  EXPECT_EQ(s.cell_at(3, 0)->cached_value.as_number(), 999.0);
}

std::string RefusalMessage(const Expected<void, Error>& result) {
  ExpectPreconditionFailed(result);
  return result.has_value() ? std::string() : result.error().message();
}

TEST(WorkbookRowColEdits, ArrayBlockRefusalNamesTheCut) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(wb.set_array_formula(0, 0, 0, 3, 1, "=1").has_value());
  EXPECT_EQ(RefusalMessage(wb.insert_rows(0, 1, 1)), "Cannot change part of an array");
  EXPECT_EQ(RefusalMessage(wb.delete_rows(0, 1, 1)), "Cannot change part of an array");
  EXPECT_EQ(RefusalMessage(wb.insert_rows(0, 0, Sheet::kMaxRows - 2U)), "Cannot shift an array off the sheet");
}

TEST(WorkbookRowColEdits, ColumnEditPushingAnArrayBlockOffTheGridIsRefused) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(wb.set_array_formula(0, 0, 0, 1, 2, "=1").has_value());
  EXPECT_EQ(RefusalMessage(wb.insert_cols(0, 0, Sheet::kMaxCols - 1U)), "Cannot shift an array off the sheet");
  EXPECT_EQ(RefusalMessage(wb.insert_cols(0, 1, 1)), "Cannot change part of an array");
}

TEST(WorkbookRowColEdits, TheFirstArrayBlockInColumnMajorOrderDecidesTheRefusal) {
  const std::uint32_t bottom = Sheet::kMaxRows - 2U;
  {
    // A2:A3 is split by the insert at row 3; D1048575:D1048576 is pushed off, but sits in a later column.
    Workbook wb = Workbook::create();
    ASSERT_TRUE(wb.set_array_formula(0, 1, 0, 2, 1, "=1").has_value());
    ASSERT_TRUE(wb.set_array_formula(0, bottom, 3, 2, 1, "=1").has_value());
    EXPECT_EQ(RefusalMessage(wb.insert_rows(0, 2, 1)), "Cannot change part of an array");
  }
  {
    Workbook wb = Workbook::create();
    ASSERT_TRUE(wb.set_array_formula(0, bottom, 0, 2, 1, "=1").has_value());
    ASSERT_TRUE(wb.set_array_formula(0, 1, 3, 2, 1, "=1").has_value());
    EXPECT_EQ(RefusalMessage(wb.insert_rows(0, 2, 1)), "Cannot shift an array off the sheet");
  }
}

TEST(WorkbookRowColEdits, AnInsertSeesOnlyTheRowsItPushesOffTheGrid) {
  // More stored rows than the insert pushes off, so the lost rows are looked up one by one.
  Workbook wb = Workbook::create();
  for (std::uint32_t row = 0; row < 8U; ++row) {
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0, row, 0, Value::number(static_cast<double>(row)))));
  }
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0, Sheet::kMaxRows - 3U, 1, Value::number(7.0))));
  ASSERT_TRUE(static_cast<bool>(wb.insert_rows(0, 0, 2)));
  ASSERT_NE(wb.sheet(0).cell_at(Sheet::kMaxRows - 1U, 1), nullptr);
  EXPECT_EQ(RefusalMessage(wb.insert_rows(0, 0, 1)), "Cannot shift a value or formula off the sheet");
  EXPECT_EQ(RefusalMessage(wb.insert_rows(0, Sheet::kMaxRows - 1U, 1)),
            "Cannot shift a value or formula off the sheet");
  EXPECT_EQ(wb.sheet(0).cell_at(Sheet::kMaxRows - 1U, 1)->cached_value.as_number(), 7.0);
}

TEST(WorkbookRowColEdits, ArrayBlockMovesWholeAndGoesWithAWholeDelete) {
  Workbook wb = ArrayBlockWorkbook();
  // An insert at the anchor row moves the block whole.
  ASSERT_TRUE(static_cast<bool>(wb.insert_rows(0, 0, 1)));
  const Cell* anchor = wb.sheet(0).cell_at(1, 0);
  ASSERT_NE(anchor, nullptr);
  EXPECT_EQ(anchor->formula_text, "=B2:B4*2");
  EXPECT_EQ(anchor->array_block_rows, 3U);
  // Deleting every block row drops the block; the 999 moves up into its place.
  ASSERT_TRUE(static_cast<bool>(wb.delete_rows(0, 1, 3)));
  const Cell* moved = wb.sheet(0).cell_at(1, 0);
  ASSERT_NE(moved, nullptr);
  EXPECT_TRUE(moved->formula_text.empty());
  EXPECT_EQ(moved->cached_value.as_number(), 999.0);
}

// A PivotTable whose location is rows 5..15, columns A..C.
Workbook PivotWorkbook() {
  Workbook wb = Workbook::create();
  auto pivot = std::make_unique<pivot::PivotTable>();
  pivot->set_anchor(/*row=*/4U, /*col=*/0U, /*rows=*/11U, /*cols=*/3U);
  wb.sheet(0).add_pivot_table(std::move(pivot));
  return wb;
}

TEST(WorkbookRowColEdits, EditCuttingIntoAPivotTableIsRefusedAndChangesNothing) {
  Workbook wb = PivotWorkbook();
  ExpectPreconditionFailed(wb.insert_rows(0, 6, 1));
  ExpectPreconditionFailed(wb.delete_rows(0, 4, 5));    // Its first rows only.
  ExpectPreconditionFailed(wb.delete_rows(0, 10, 10));  // Its last rows and past it.
  ExpectPreconditionFailed(wb.insert_cols(0, 1, 1));
  ExpectPreconditionFailed(wb.delete_cols(0, 2, 1));
  ASSERT_EQ(wb.sheet(0).pivot_tables().size(), 1U);
  const pivot::PivotTable& p = *wb.sheet(0).pivot_tables()[0];
  EXPECT_EQ(p.anchor_row(), 4U);
  EXPECT_EQ(p.anchor_col(), 0U);
  EXPECT_EQ(p.span_rows(), 11U);
  EXPECT_EQ(p.span_cols(), 3U);
}

TEST(WorkbookRowColEdits, PivotTableMovesWholeAndGoesWithAWholeDelete) {
  Workbook wb = PivotWorkbook();
  ASSERT_TRUE(static_cast<bool>(wb.insert_rows(0, 4, 2)));   // At its first row: it moves whole.
  ASSERT_TRUE(static_cast<bool>(wb.delete_rows(0, 20, 5)));  // Below it: untouched.
  ASSERT_EQ(wb.sheet(0).pivot_tables().size(), 1U);
  EXPECT_EQ(wb.sheet(0).pivot_tables()[0]->anchor_row(), 6U);
  EXPECT_EQ(wb.sheet(0).pivot_tables()[0]->span_rows(), 11U);
  ASSERT_TRUE(static_cast<bool>(wb.delete_rows(0, 0, 20)));  // Its whole extent.
  EXPECT_TRUE(wb.sheet(0).pivot_tables().empty());
}

TEST(WorkbookRowColEdits, InsertPushingADataTableOffTheSheetIsRefused) {
  Workbook wb = Workbook::create();
  const MergeRange ref{Sheet::kMaxRows - 3U, 2U, Sheet::kMaxRows - 1U, 3U};
  ASSERT_TRUE(static_cast<bool>(wb.add_data_table(0, ref, DataTableInput{}, DataTableInput{true, false, 0U, 0U})));
  ExpectPreconditionFailed(wb.insert_rows(0, 0, 1));
  ExpectPreconditionFailed(wb.insert_rows(0, Sheet::kMaxRows - 4U, 1));  // At its header row.
  const DataTable* t = wb.data_table_at(0, Sheet::kMaxRows - 1U, 3U);
  ASSERT_NE(t, nullptr);
  EXPECT_EQ(t->ref, ref);
  EXPECT_FALSE(t->r1.deleted);
}

// Table1 over B2:D5 with columns c1..c3, a sort state on its data rows and
// =SUM(Table1[c1]) in A1.
Workbook TableWorkbook() {
  Workbook wb = Workbook::create();
  const char* const names[] = {"c1", "c2", "c3"};
  for (std::uint32_t i = 0; i < 3; ++i) {
    EXPECT_TRUE(static_cast<bool>(wb.set_cell_text(0, 1, 1 + i, names[i])));
    for (std::uint32_t r = 0; r < 3; ++r) {
      EXPECT_TRUE(static_cast<bool>(wb.set_cell_value(0, 2 + r, 1 + i, Value::number(r + 1.0))));
    }
  }
  TableMetadata table;
  table.id = 1;
  table.name = "Table1";
  table.display_name = "Table1";
  table.ref = "B2:D5";
  table.sheet_index = 0;
  for (std::uint32_t i = 0; i < 3; ++i) {
    table.columns.emplace_back(i + 1U, names[i], "", "", "");
  }
  table.sort_state_xml = "<sortState ref=\"B3:D5\"><sortCondition ref=\"C3:C5\"/></sortState>";
  wb.mutable_tables().push_back(std::move(table));
  wb.reindex_formulas_for_table_change({"Table1"});
  EXPECT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 0, 0, "=SUM(Table1[c1])")));
  EXPECT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  return wb;
}

TEST(WorkbookRowColEdits, StructuredReferencesFollowARowInsertInsideTheTable) {
  Workbook wb = TableWorkbook();
  ASSERT_EQ(wb.sheet(0).cell_at(0, 0)->cached_value.as_number(), 6.0);
  ASSERT_TRUE(static_cast<bool>(wb.insert_rows(0, 3, 1)));
  ASSERT_EQ(wb.tables().size(), 1U);
  EXPECT_EQ(wb.tables()[0].ref, "B2:D6");
  // B6 held the last value before the insert; it is still inside Table1[c1].
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0, 5, 1, Value::number(100.0))));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  EXPECT_EQ(wb.sheet(0).cell_at(0, 0)->cached_value.as_number(), 103.0);
}

TEST(WorkbookRowColEdits, ColumnEditsInsideATableKeepItsColumnsAndSortState) {
  Workbook wb = TableWorkbook();
  ASSERT_TRUE(static_cast<bool>(wb.insert_cols(0, 2, 1)));
  ASSERT_EQ(wb.tables().size(), 1U);
  const TableMetadata& widened = wb.tables()[0];
  EXPECT_EQ(widened.ref, "B2:E5");
  ASSERT_EQ(widened.columns.size(), 4U);
  EXPECT_EQ(widened.columns[0].name, "c1");
  EXPECT_EQ(widened.columns[1].name, "c12");
  EXPECT_EQ(widened.columns[1].id, 4U);
  EXPECT_EQ(widened.columns[2].name, "c2");
  ASSERT_NE(wb.sheet(0).cell_at(1, 2), nullptr);
  EXPECT_EQ(wb.sheet(0).cell_at(1, 2)->cached_value.as_text(), "c12");
  EXPECT_NE(widened.sort_state_xml.find("ref=\"B3:E5\""), std::string::npos) << widened.sort_state_xml;
  EXPECT_NE(widened.sort_state_xml.find("ref=\"D3:D5\""), std::string::npos) << widened.sort_state_xml;

  ASSERT_TRUE(static_cast<bool>(wb.delete_cols(0, 2, 2)));  // c12 and c2.
  const TableMetadata& narrowed = wb.tables()[0];
  EXPECT_EQ(narrowed.ref, "B2:C5");
  ASSERT_EQ(narrowed.columns.size(), 2U);
  EXPECT_EQ(narrowed.columns[0].name, "c1");
  EXPECT_EQ(narrowed.columns[1].name, "c3");
  // The sort condition sat on the deleted c2, so the sort state goes with it.
  EXPECT_TRUE(narrowed.sort_state_xml.empty()) << narrowed.sort_state_xml;

  for (const WorkbookFormat format : {WorkbookFormat::Ooxml, WorkbookFormat::Xlsb}) {
    const auto saved = wb.save_as(format);
    ASSERT_TRUE(static_cast<bool>(saved));
    const io::ByteSpan bytes{saved.value().data(), saved.value().size()};
    if (format == WorkbookFormat::Ooxml) {
      const auto loaded = io::read_ooxml(bytes);
      ASSERT_TRUE(static_cast<bool>(loaded));
      ASSERT_EQ(loaded.value().workbook.tables().size(), 1U);
      EXPECT_EQ(loaded.value().workbook.tables()[0].columns.size(), 2U);
    } else {
      const auto loaded = io::xlsb::read_xlsb(bytes);
      ASSERT_TRUE(static_cast<bool>(loaded));
      ASSERT_EQ(loaded.value().workbook.tables().size(), 1U);
      EXPECT_EQ(loaded.value().workbook.tables()[0].columns.size(), 2U);
    }
  }
}

TEST(WorkbookRowColEdits, DeletingATableColumnSendsReferencesToItToRef) {
  Workbook wb = TableWorkbook();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 0, 6, "=SUM(Table1[c2])")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 0, 8, "=SUM(Table1[c3])")));
  ASSERT_TRUE(static_cast<bool>(wb.delete_cols(0, 2, 1)));  // c2, column C.
  const Sheet& s = wb.sheet(0);
  // The formulas right of the deleted column moved one column left.
  EXPECT_EQ(s.cell_at(0, 5)->formula_text, "=SUM(#REF!)");
  EXPECT_EQ(s.cell_at(0, 7)->formula_text, "=SUM(Table1[c3])");
  EXPECT_EQ(s.cell_at(0, 0)->formula_text, "=SUM(Table1[c1])");
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  EXPECT_EQ(s.cell_at(0, 5)->cached_value.as_error(), ErrorCode::Ref);
  EXPECT_EQ(s.cell_at(0, 7)->cached_value.as_number(), 6.0);
}

// Mac Excel 16.114: a place-in-this-document link to Sheet1!D10 keeps
// `location="Sheet1!D10"` after inserting row 5, deleting row 10 and renaming
// Sheet1, in the object model and in the saved file.
TEST(WorkbookRowColEdits, InternalHyperlinkLocationSurvivesEditsRenameAndRoundTrip) {
  Workbook wb = Workbook::create();
  Hyperlink link;
  link.location = "Sheet1!D10";
  link.display = "go";
  wb.sheet(0).mutable_hyperlinks().push_back(link);
  ASSERT_TRUE(static_cast<bool>(wb.insert_rows(0, 4, 1)));
  ASSERT_TRUE(static_cast<bool>(wb.delete_rows(0, 10, 1)));
  ASSERT_TRUE(static_cast<bool>(wb.rename_sheet(0, "X")));
  ASSERT_EQ(wb.sheet(0).hyperlinks().size(), 1U);
  EXPECT_EQ(wb.sheet(0).hyperlinks()[0].location, "Sheet1!D10");

  for (const WorkbookFormat format : {WorkbookFormat::Ooxml, WorkbookFormat::Xlsb}) {
    const auto saved = wb.save_as(format);
    ASSERT_TRUE(static_cast<bool>(saved));
    const io::ByteSpan bytes{saved.value().data(), saved.value().size()};
    if (format == WorkbookFormat::Ooxml) {
      const auto loaded = io::read_ooxml(bytes);
      ASSERT_TRUE(static_cast<bool>(loaded));
      ASSERT_EQ(loaded.value().workbook.sheet(0).hyperlinks().size(), 1U);
      EXPECT_EQ(loaded.value().workbook.sheet(0).hyperlinks()[0].location, "Sheet1!D10");
    } else {
      const auto loaded = io::xlsb::read_xlsb(bytes);
      ASSERT_TRUE(static_cast<bool>(loaded));
      ASSERT_EQ(loaded.value().workbook.sheet(0).hyperlinks().size(), 1U);
      EXPECT_EQ(loaded.value().workbook.sheet(0).hyperlinks()[0].location, "Sheet1!D10");
    }
  }
}

TEST(WorkbookRowColEdits, DeletingATablesWholeExtentRemovesIt) {
  Workbook wb = TableWorkbook();
  ASSERT_TRUE(static_cast<bool>(wb.delete_rows(0, 1, 4)));
  EXPECT_TRUE(wb.tables().empty());
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  const Cell* sum = wb.sheet(0).cell_at(0, 0);
  ASSERT_NE(sum, nullptr);
  EXPECT_EQ(sum->formula_text, "=SUM(#REF!)");
  ASSERT_TRUE(sum->cached_value.is_error());
  EXPECT_EQ(sum->cached_value.as_error(), ErrorCode::Ref);
  ASSERT_TRUE(static_cast<bool>(wb.save()));
  ASSERT_TRUE(static_cast<bool>(wb.save_as(WorkbookFormat::Xlsb)));
}

}  // namespace
}  // namespace formulon
