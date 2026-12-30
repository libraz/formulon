//
// C ABI tests for `fm_sheet_update_table` changing a table's range, as Excel's Resize Table does: added columns named
// from their header cells, dropped columns left as plain cells, structured references to a dropped column sent to
// #REF!, and a totals row moved to the new last row with the rows between rotating past it.

#include <array>
#include <cstddef>
#include <cstdint>
#include <functional>
#include <string>
#include <tuple>
#include <vector>

#include "c_api/formulon_c.h"
#include "formulon_c_out_index.h"
#include "formulon_c_setters.h"
#include "formulon_c_test_helpers.h"
#include "gtest/gtest.h"

namespace {

using Prepare = std::function<void(fm_workbook_t*)>;

/// Table T over A1:C5: a = 1..4, b = 5..8, c empty. `prepare` runs before the table exists.
void BuildTable(WorkbookGuard& wb, const Prepare& prepare = nullptr) {
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  if (prepare) {
    prepare(wb.handle);
  }
  const char* columns[] = {"a", "b", "c"};
  for (std::uint32_t c = 0; c < 3U; ++c) {
    ASSERT_EQ(fm_sheet_set_text(wb.handle, 0, 0, c, columns[c]), 0);
  }
  for (std::uint32_t r = 1; r <= 4U; ++r) {
    ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, r, 0, static_cast<double>(r)), 0);
    ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, r, 1, static_cast<double>(r + 4U)), 0);
  }
  const fm_cell_rect_t ref{0, 0, 4, 2};
  std::size_t index = 99U;
  ASSERT_EQ(AddTable(wb.handle, 0, &ref, "T", columns, 3, "TableStyleMedium2", 1, 0, &index), 0)
      << fm_get_last_error_message();
}

fm_status_t Resize(fm_workbook_t* wb, fm_cell_rect_t range) {
  return UpdateTableRange(wb, 0, 0, range);
}

fm_cell_rect_t Range(fm_workbook_t* wb) {
  fm_table_info_t info = FM_STRUCT_INIT(fm_table_info_t);
  EXPECT_EQ(fm_sheet_get_table_at(wb, 0, 0, &info), 0);
  return info.range;
}

bool RangeIs(fm_workbook_t* wb, fm_cell_rect_t want) {
  const fm_cell_rect_t got = Range(wb);
  return got.first_row == want.first_row && got.first_col == want.first_col && got.last_row == want.last_row &&
         got.last_col == want.last_col;
}

constexpr fm_cell_rect_t kOriginal{0, 0, 4, 2};

std::vector<std::string> ColumnNames(fm_workbook_t* wb) {
  fm_table_info_t info = FM_STRUCT_INIT(fm_table_info_t);
  EXPECT_EQ(fm_sheet_get_table_at(wb, 0, 0, &info), 0);
  std::vector<std::string> out;
  for (std::uint32_t c = 0; c < info.column_count; ++c) {
    fm_table_column_info_t column = FM_STRUCT_INIT(fm_table_column_info_t);
    EXPECT_EQ(fm_sheet_get_table_column_at(wb, 0, 0, c, &column), 0);
    out.emplace_back(column.name);
  }
  return out;
}

std::string Formula(fm_workbook_t* wb, std::uint32_t row, std::uint32_t col, std::size_t sheet = 0U) {
  std::int32_t present = 0;
  const char* text = nullptr;
  EXPECT_EQ(fm_sheet_get_formula(wb, sheet, row, col, &present, &text), 0);
  return present != 0 && text != nullptr ? text : "";
}

fm_value_t Value(fm_workbook_t* wb, std::uint32_t row, std::uint32_t col, std::size_t sheet = 0U) {
  fm_value_t v{};
  EXPECT_EQ(fm_sheet_get_value(wb, sheet, row, col, &v), 0);
  return v;
}

std::string Text(fm_workbook_t* wb, std::uint32_t row, std::uint32_t col) {
  const fm_value_t v = Value(wb, row, col);
  return v.kind == FM_VALUE_KIND_TEXT ? v.u.text : "";
}

// --- Widening -------------------------------------------------------------------------------------------------------

struct HeaderCase {
  const char* label;
  Prepare prepare;
  const char* name;
};

TEST(FormulonCApiTableResize, AnAddedColumnIsNamedFromItsHeaderCell) {
  const std::vector<HeaderCase> cases = {
      {"blank", nullptr, "Column1"},
      {"text", [](fm_workbook_t* wb) { ASSERT_EQ(fm_sheet_set_text(wb, 0, 0, 3, "x"), 0); }, "x"},
      {"repeated name", [](fm_workbook_t* wb) { ASSERT_EQ(fm_sheet_set_text(wb, 0, 0, 3, "a"), 0); }, "a2"},
      {"number", [](fm_workbook_t* wb) { ASSERT_EQ(fm_sheet_set_number(wb, 0, 0, 3, 5.0), 0); }, "5"},
      {"formula",
       [](fm_workbook_t* wb) {
         ASSERT_EQ(fm_sheet_set_formula(wb, 0, 0, 3, "=1+1"), 0);
         ASSERT_EQ(fm_workbook_recalc(wb), 0);
       },
       "2"},
  };
  for (const HeaderCase& c : cases) {
    WorkbookGuard wb;
    BuildTable(wb, c.prepare);
    ASSERT_EQ(Resize(wb.handle, {0, 0, 4, 3}), 0) << c.label << ' ' << fm_get_last_error_message();
    EXPECT_EQ(ColumnNames(wb.handle), (std::vector<std::string>{"a", "b", "c", c.name})) << c.label;
    EXPECT_EQ(Text(wb.handle, 0, 3), c.name) << c.label;
    EXPECT_EQ(Formula(wb.handle, 0, 3), "") << c.label;
  }
}

TEST(FormulonCApiTableResize, WideningKeepsTheAddedDataCells) {
  WorkbookGuard wb;
  BuildTable(wb, [](fm_workbook_t* book) { ASSERT_EQ(fm_sheet_set_number(book, 0, 2, 3, 7.0), 0); });
  ASSERT_EQ(Resize(wb.handle, {0, 0, 4, 3}), 0);
  EXPECT_EQ(Value(wb.handle, 2, 3).u.number, 7.0);
}

TEST(FormulonCApiTableResize, WideningReadsTheTotalsRowContentUnderTheAddedColumn) {
  WorkbookGuard wb;
  BuildTable(wb, [](fm_workbook_t* book) { ASSERT_EQ(fm_sheet_set_text(book, 0, 5, 3, "x"), 0); });
  fm_table_patch_t totals = FM_STRUCT_INIT(fm_table_patch_t);
  totals.totals_row_op = FM_PATCH_OP_SET;
  totals.totals_row = 1;
  ASSERT_EQ(fm_sheet_update_table(wb.handle, 0, 0, &totals), 0);
  ASSERT_EQ(Text(wb.handle, 5, 3), "x");
  ASSERT_EQ(Resize(wb.handle, {0, 0, 5, 3}), 0) << fm_get_last_error_message();
  fm_table_column_info_t column = FM_STRUCT_INIT(fm_table_column_info_t);
  ASSERT_EQ(fm_sheet_get_table_column_at(wb.handle, 0, 0, 3, &column), 0);
  ASSERT_NE(column.totals_row_label, nullptr);
  EXPECT_STREQ(column.totals_row_label, "x");
}

// A totals setting given with the range replaces what the added column's totals cell held.
TEST(FormulonCApiTableResize, WideningWithATotalsSettingReplacesTheTotalsRowContent) {
  for (const bool label : {true, false}) {
    SCOPED_TRACE(label ? "label" : "formula alone");
    WorkbookGuard wb;
    BuildTable(wb, [](fm_workbook_t* book) { ASSERT_EQ(fm_sheet_set_formula(book, 0, 5, 3, "=1+1"), 0); });
    fm_table_patch_t patch = FM_STRUCT_INIT(fm_table_patch_t);
    patch.totals_row_op = FM_PATCH_OP_SET;
    patch.totals_row = 1;
    ASSERT_EQ(fm_sheet_update_table(wb.handle, 0, 0, &patch), 0);
    patch = FM_STRUCT_INIT(fm_table_patch_t);
    patch.range_op = FM_PATCH_OP_SET;
    patch.range = {0, 0, 5, 3};
    std::array<fm_table_column_patch_t, 4> columns{};
    if (label) {
      columns[3].totals_row_label_op = FM_PATCH_OP_SET;
      columns[3].totals_row_label = "Sum";
    } else {
      columns[3].totals_row_formula_op = FM_PATCH_OP_SET;
      columns[3].totals_row_formula = "SUM(";
    }
    patch.columns_op = FM_PATCH_OP_SET;
    patch.columns = columns.data();
    patch.columns_count = columns.size();
    ASSERT_EQ(fm_sheet_update_table(wb.handle, 0, 0, &patch), 0) << fm_get_last_error_message();
    fm_table_column_info_t column = FM_STRUCT_INIT(fm_table_column_info_t);
    ASSERT_EQ(fm_sheet_get_table_column_at(wb.handle, 0, 0, 3, &column), 0);
    EXPECT_EQ(column.totals_row_function, FM_TABLE_TOTALS_ROW_FUNCTION_NONE);
    if (label) {
      ASSERT_NE(column.totals_row_label, nullptr);
      EXPECT_STREQ(column.totals_row_label, "Sum");
    }
  }
}

TEST(FormulonCApiTableResize, WideningByTwoColumnsAndRows) {
  WorkbookGuard wb;
  BuildTable(wb);
  ASSERT_EQ(Resize(wb.handle, {0, 0, 4, 4}), 0);
  EXPECT_EQ(ColumnNames(wb.handle), (std::vector<std::string>{"a", "b", "c", "Column1", "Column2"}));
  ASSERT_EQ(Resize(wb.handle, {0, 0, 6, 5}), 0);
  EXPECT_TRUE(RangeIs(wb.handle, {0, 0, 6, 5}));
  EXPECT_EQ(ColumnNames(wb.handle), (std::vector<std::string>{"a", "b", "c", "Column1", "Column2", "Column3"}));
}

TEST(FormulonCApiTableResize, WideningOverATableAMergeOrASpillIsRefused) {
  const std::vector<Prepare> blockers = {
      [](fm_workbook_t* wb) {
        ASSERT_EQ(fm_sheet_set_text(wb, 0, 2, 3, "x"), 0);
        ASSERT_EQ(fm_sheet_set_number(wb, 0, 3, 3, 1.0), 0);
        const char* columns[] = {"x"};
        const fm_cell_rect_t ref{2, 3, 3, 3};
        std::size_t index = 0;
        ASSERT_EQ(AddTable(wb, 0, &ref, "U", columns, 1, "TableStyleMedium2", 1, 0, &index), 0);
      },
      [](fm_workbook_t* wb) {
        const fm_cell_rect_t merge{2, 3, 3, 3};
        fm_cell_rect_t out{};
        ASSERT_EQ(fm_sheet_add_merge(wb, 0, &merge, &out), 0);
      },
      [](fm_workbook_t* wb) {
        ASSERT_EQ(fm_sheet_set_formula(wb, 0, 2, 3, "=SEQUENCE(3)"), 0);
        ASSERT_EQ(fm_workbook_recalc(wb), 0);
      },
  };
  for (std::size_t i = 0; i < blockers.size(); ++i) {
    WorkbookGuard wb;
    BuildTable(wb, blockers[i]);
    // T is the last table added after U.
    std::size_t count = 0;
    ASSERT_EQ(fm_sheet_get_table_count(wb.handle, 0, &count), 0);
    EXPECT_EQ(UpdateTableRange(wb.handle, 0, count - 1U, {0, 0, 4, 3}), FM_STATUS_PRECONDITION_FAILED) << i;
  }
}

// --- Narrowing ------------------------------------------------------------------------------------------------------

TEST(FormulonCApiTableResize, NarrowingLeavesTheDroppedCellsAsPlainCells) {
  WorkbookGuard wb;
  BuildTable(wb);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 1, 2, 9.0), 0);
  ASSERT_EQ(Resize(wb.handle, {0, 0, 4, 1}), 0) << fm_get_last_error_message();
  EXPECT_EQ(ColumnNames(wb.handle), (std::vector<std::string>{"a", "b"}));
  EXPECT_EQ(Text(wb.handle, 0, 2), "c");
  EXPECT_EQ(Value(wb.handle, 1, 2).u.number, 9.0);
}

TEST(FormulonCApiTableResize, NarrowingKeepsADroppedCalculatedColumnsFormulas) {
  WorkbookGuard wb;
  BuildTable(wb);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 1, 2, "=A2+B2"), 0);
  ASSERT_EQ(Formula(wb.handle, 4, 2), "=A5+B5");
  ASSERT_EQ(Resize(wb.handle, {0, 0, 4, 1}), 0);
  EXPECT_EQ(ColumnNames(wb.handle), (std::vector<std::string>{"a", "b"}));
  for (std::uint32_t row = 1; row <= 4U; ++row) {
    EXPECT_EQ(Formula(wb.handle, row, 2), "=A" + std::to_string(row + 1U) + "+B" + std::to_string(row + 1U));
  }
  EXPECT_EQ(Value(wb.handle, 4, 2).u.number, 12.0);
}

TEST(FormulonCApiTableResize, ReferencesToADroppedColumnBecomeRefErrors) {
  WorkbookGuard wb;
  BuildTable(wb);
  fm_defined_name_t defined = FM_STRUCT_INIT(fm_defined_name_t);
  defined.name = "tn";
  defined.formula = "=T[c]";
  defined.local_sheet_id = FM_DEFINED_NAME_SCOPE_WORKBOOK;
  ASSERT_EQ(fm_workbook_set_defined_name(wb.handle, &defined), 0) << fm_get_last_error_message();
  std::size_t other = 0;
  ASSERT_EQ(fm_workbook_add_sheet(wb.handle, "Other", append_position(wb.handle), &other), 0);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 0, 6, "=SUM(T[c])"), 0);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 1, 6, "=SUM(T[b])"), 0);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, other, 0, 0, "=SUM(T[c])"), 0);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, other, 1, 0, "=SUM(tn)"), 0);
  ASSERT_EQ(Resize(wb.handle, {0, 0, 4, 1}), 0);
  EXPECT_EQ(Formula(wb.handle, 0, 6), "=SUM(#REF!)");
  EXPECT_EQ(Formula(wb.handle, 1, 6), "=SUM(T[b])");
  EXPECT_EQ(Formula(wb.handle, 0, 0, other), "=SUM(#REF!)");
  EXPECT_EQ(Value(wb.handle, 1, 6).u.number, 26.0);
  for (const auto& [row, col, sheet] :
       {std::tuple<std::uint32_t, std::uint32_t, std::size_t>{0, 6, 0}, {0, 0, other}, {1, 0, other}}) {
    const fm_value_t v = Value(wb.handle, row, col, sheet);
    EXPECT_EQ(v.kind, FM_VALUE_KIND_ERROR) << row << ',' << col;
    EXPECT_EQ(v.u.error_code, FM_ERROR_CODE_REF) << row << ',' << col;
  }
}

TEST(FormulonCApiTableResize, ADroppedColumnsTotalsCellKeepsItsFormula) {
  WorkbookGuard wb;
  BuildTable(wb);
  fm_table_patch_t totals = FM_STRUCT_INIT(fm_table_patch_t);
  totals.totals_row_op = FM_PATCH_OP_SET;
  totals.totals_row = 1;
  ASSERT_EQ(fm_sheet_update_table(wb.handle, 0, 0, &totals), 0);
  ASSERT_EQ(Formula(wb.handle, 5, 2), "=SUBTOTAL(103,[c])");
  ASSERT_EQ(Resize(wb.handle, {0, 0, 5, 1}), 0) << fm_get_last_error_message();
  EXPECT_TRUE(RangeIs(wb.handle, {0, 0, 5, 1}));
  EXPECT_EQ(Formula(wb.handle, 5, 2), "=SUBTOTAL(103,#REF!)");
}

TEST(FormulonCApiTableResize, NarrowingFromEitherSide) {
  {
    WorkbookGuard wb;
    BuildTable(wb);
    ASSERT_EQ(Resize(wb.handle, {0, 0, 4, 0}), 0);
    EXPECT_EQ(ColumnNames(wb.handle), (std::vector<std::string>{"a"}));
  }
  {
    WorkbookGuard wb;
    BuildTable(wb);
    ASSERT_EQ(Resize(wb.handle, {0, 1, 4, 2}), 0) << fm_get_last_error_message();
    EXPECT_EQ(ColumnNames(wb.handle), (std::vector<std::string>{"b", "c"}));
    EXPECT_EQ(Text(wb.handle, 0, 0), "a");
  }
}

// --- Refusals -------------------------------------------------------------------------------------------------------

TEST(FormulonCApiTableResize, RangesExcelRefusesChangeNothing) {
  WorkbookGuard wb;
  BuildTable(wb);
  EXPECT_EQ(Resize(wb.handle, {1, 0, 4, 2}), FM_STATUS_INVALID_ARGUMENT);  // the header row moves
  EXPECT_EQ(Resize(wb.handle, {0, 4, 4, 6}), FM_STATUS_INVALID_ARGUMENT);  // no overlap
  EXPECT_TRUE(RangeIs(wb.handle, kOriginal));
  EXPECT_EQ(ColumnNames(wb.handle), (std::vector<std::string>{"a", "b", "c"}));
}

TEST(FormulonCApiTableResize, ARangeLeavingNoRowBetweenTheHeaderAndTotalsRowsIsRefused) {
  WorkbookGuard wb;
  BuildTable(wb);
  fm_table_patch_t totals = FM_STRUCT_INIT(fm_table_patch_t);
  totals.totals_row_op = FM_PATCH_OP_SET;
  totals.totals_row = 1;
  ASSERT_EQ(fm_sheet_update_table(wb.handle, 0, 0, &totals), 0) << fm_get_last_error_message();
  ASSERT_TRUE(RangeIs(wb.handle, {0, 0, 5, 2}));
  EXPECT_EQ(Resize(wb.handle, {0, 0, 1, 2}), FM_STATUS_INVALID_ARGUMENT);
  EXPECT_TRUE(RangeIs(wb.handle, {0, 0, 5, 2}));
  EXPECT_EQ(Resize(wb.handle, {0, 0, 2, 2}), 0) << fm_get_last_error_message();
  EXPECT_TRUE(RangeIs(wb.handle, {0, 0, 2, 2}));
}

TEST(FormulonCApiTableResize, ARangeTurningTheTotalsRowOnChecksTheRowsItLeaves) {
  WorkbookGuard wb;
  BuildTable(wb);
  fm_table_patch_t patch = FM_STRUCT_INIT(fm_table_patch_t);
  patch.totals_row_op = FM_PATCH_OP_SET;
  patch.totals_row = 1;
  patch.range_op = FM_PATCH_OP_SET;
  patch.range = {0, 0, 1, 2};
  EXPECT_EQ(fm_sheet_update_table(wb.handle, 0, 0, &patch), FM_STATUS_INVALID_ARGUMENT);
  EXPECT_TRUE(RangeIs(wb.handle, kOriginal));
}

/// Applies a filter on column `a` keeping values above 2, which hides rows 2 and 3 (a = 1 and 2).
void FilterAboveTwo(fm_workbook_t* wb) {
  fm_filter_column_t column{};
  column.kind = 2;
  column.show_button = 1;
  static const fm_filter_condition_t kAboveTwo{FM_COMPARISON_OPERATOR_GREATER_THAN, "2"};
  column.conditions = &kAboveTwo;
  column.condition_count = 1;
  fm_auto_filter_t filter = FM_STRUCT_INIT(fm_auto_filter_t);
  filter.range = kOriginal;
  filter.columns = &column;
  filter.column_count = 1;
  ASSERT_EQ(fm_sheet_set_table_auto_filter(wb, 0, 0, &filter), 0) << fm_get_last_error_message();
  ASSERT_EQ(fm_sheet_apply_table_auto_filter(wb, 0, 0), 0) << fm_get_last_error_message();
}

TEST(FormulonCApiTableResize, DroppingDataRowsWhileTheAutoFilterHidesRowsIsRefused) {
  WorkbookGuard wb;
  BuildTable(wb);
  FilterAboveTwo(wb.handle);
  EXPECT_EQ(Resize(wb.handle, {0, 0, 3, 2}), FM_STATUS_PRECONDITION_FAILED);
  EXPECT_EQ(Resize(wb.handle, {0, 0, 3, 1}), FM_STATUS_PRECONDITION_FAILED);
  EXPECT_TRUE(RangeIs(wb.handle, kOriginal));
  EXPECT_EQ(Resize(wb.handle, kOriginal), 0) << "the current range is a no-op";
}

TEST(FormulonCApiTableResize, DroppingADataRowAboveATotalsRowWhileTheAutoFilterHidesRowsIsRefused) {
  WorkbookGuard wb;
  BuildTable(wb);
  fm_table_patch_t totals = FM_STRUCT_INIT(fm_table_patch_t);
  totals.totals_row_op = FM_PATCH_OP_SET;
  totals.totals_row = 1;
  ASSERT_EQ(fm_sheet_update_table(wb.handle, 0, 0, &totals), 0) << fm_get_last_error_message();
  FilterAboveTwo(wb.handle);
  const fm_cell_rect_t with_totals{0, 0, 5, 2};
  ASSERT_TRUE(RangeIs(wb.handle, with_totals));
  const std::vector<std::tuple<std::string, std::string>> before = {{Text(wb.handle, 5, 0), Formula(wb.handle, 5, 0)},
                                                                    {Text(wb.handle, 5, 1), Formula(wb.handle, 5, 1)}};
  EXPECT_EQ(Resize(wb.handle, {0, 0, 4, 2}), FM_STATUS_PRECONDITION_FAILED);
  EXPECT_TRUE(RangeIs(wb.handle, with_totals));
  const std::vector<std::tuple<std::string, std::string>> after = {{Text(wb.handle, 5, 0), Formula(wb.handle, 5, 0)},
                                                                   {Text(wb.handle, 5, 1), Formula(wb.handle, 5, 1)}};
  EXPECT_EQ(after, before);
  EXPECT_EQ(Value(wb.handle, 4, 0).u.number, 4.0);
  EXPECT_EQ(Value(wb.handle, 4, 1).u.number, 8.0);
}

TEST(FormulonCApiTableResize, TurningTheHeaderRowOffDropsTheFilterBeforeTheRangeIsChecked) {
  WorkbookGuard wb;
  BuildTable(wb);
  FilterAboveTwo(wb.handle);
  fm_table_patch_t patch = FM_STRUCT_INIT(fm_table_patch_t);
  patch.header_row_op = FM_PATCH_OP_SET;
  patch.header_row = 0;
  patch.range_op = FM_PATCH_OP_SET;
  patch.range = {1, 0, 3, 2};
  EXPECT_EQ(fm_sheet_update_table(wb.handle, 0, 0, &patch), 0) << fm_get_last_error_message();
  EXPECT_TRUE(RangeIs(wb.handle, {1, 0, 3, 2}));
}

TEST(FormulonCApiTableResize, AddingColumnsOnTheLeftIsRefused) {
  WorkbookGuard wb;
  BuildTable(wb);
  ASSERT_EQ(Resize(wb.handle, {0, 1, 4, 2}), 0);
  EXPECT_EQ(Resize(wb.handle, {0, 0, 4, 2}), FM_STATUS_INVALID_ARGUMENT);
  EXPECT_TRUE(RangeIs(wb.handle, {0, 1, 4, 2}));
}

// --- Column patches beside a width change ---------------------------------------------------------------------------

TEST(FormulonCApiTableResize, ColumnPatchesCountTheColumnsAfterTheRange) {
  WorkbookGuard wb;
  BuildTable(wb);
  std::vector<fm_table_column_patch_t> columns(4, fm_table_column_patch_t{});
  fm_table_patch_t patch = FM_STRUCT_INIT(fm_table_patch_t);
  patch.columns_op = FM_PATCH_OP_SET;
  patch.columns = columns.data();
  patch.columns_count = 4U;
  EXPECT_EQ(fm_sheet_update_table(wb.handle, 0, 0, &patch), FM_STATUS_INDEX_OUT_OF_RANGE);
  // On an added column a calculated formula is refused; its other settings apply.
  patch.range_op = FM_PATCH_OP_SET;
  patch.range = fm_cell_rect_t{0, 0, 4, 3};
  columns[3].calculated_formula_op = FM_PATCH_OP_SET;
  columns[3].calculated_formula = "=[@a]";
  EXPECT_EQ(fm_sheet_update_table(wb.handle, 0, 0, &patch), FM_STATUS_INVALID_ARGUMENT);
  EXPECT_TRUE(RangeIs(wb.handle, kOriginal));
  columns[3] = fm_table_column_patch_t{};
  columns[3].totals_row_label_op = FM_PATCH_OP_SET;
  columns[3].totals_row_label = "n";
  ASSERT_EQ(fm_sheet_update_table(wb.handle, 0, 0, &patch), 0) << fm_get_last_error_message();
  fm_table_column_info_t added = FM_STRUCT_INIT(fm_table_column_info_t);
  ASSERT_EQ(fm_sheet_get_table_column_at(wb.handle, 0, 0, 3, &added), 0);
  EXPECT_STREQ(added.totals_row_label, "n");
  // Narrowed to two columns, entry 2 names a dropped column.
  patch.range = fm_cell_rect_t{0, 0, 4, 1};
  patch.columns_count = 3U;
  columns[2] = fm_table_column_patch_t{};
  EXPECT_EQ(fm_sheet_update_table(wb.handle, 0, 0, &patch), FM_STATUS_INDEX_OUT_OF_RANGE);
}

TEST(FormulonCApiTableResize, DroppingTheFirstColumnPatchesTheKeptColumnsByTheirNewIndex) {
  WorkbookGuard wb;
  BuildTable(wb);
  fm_table_column_patch_t columns[1] = {fm_table_column_patch_t{}};
  columns[0].totals_row_label_op = FM_PATCH_OP_SET;
  columns[0].totals_row_label = "first";
  fm_table_patch_t patch = FM_STRUCT_INIT(fm_table_patch_t);
  patch.range_op = FM_PATCH_OP_SET;
  patch.range = fm_cell_rect_t{0, 1, 4, 2};
  patch.columns_op = FM_PATCH_OP_SET;
  patch.columns = columns;
  patch.columns_count = 1U;
  ASSERT_EQ(fm_sheet_update_table(wb.handle, 0, 0, &patch), 0) << fm_get_last_error_message();
  fm_table_column_info_t first = FM_STRUCT_INIT(fm_table_column_info_t);
  ASSERT_EQ(fm_sheet_get_table_column_at(wb.handle, 0, 0, 0, &first), 0);
  EXPECT_STREQ(first.name, "b");
  EXPECT_STREQ(first.totals_row_label, "first");
}

// --- Row changes with a totals row ----------------------------------------------------------------------------------

/// T with its totals row on: A1:C6, the totals on row 6.
void BuildTotalsTable(WorkbookGuard& wb) {
  BuildTable(wb);
  fm_table_patch_t totals = FM_STRUCT_INIT(fm_table_patch_t);
  totals.totals_row_op = FM_PATCH_OP_SET;
  totals.totals_row = 1;
  ASSERT_EQ(fm_sheet_update_table(wb.handle, 0, 0, &totals), 0) << fm_get_last_error_message();
  ASSERT_TRUE(RangeIs(wb.handle, {0, 0, 5, 2}));
}

std::string Num(double number) {
  return "n:" + std::to_string(number);
}

/// A cell's formula, else its text, else its number as `Num` spells it; empty for a blank cell.
std::string Content(fm_workbook_t* wb, std::uint32_t row, std::uint32_t col) {
  std::string formula = Formula(wb, row, col);
  if (!formula.empty()) {
    return formula;
  }
  const fm_value_t v = Value(wb, row, col);
  if (v.kind == FM_VALUE_KIND_TEXT) {
    return v.u.text;
  }
  return v.kind == FM_VALUE_KIND_NUMBER ? Num(v.u.number) : "";
}

/// Columns A:C of one row.
std::vector<std::string> Row(fm_workbook_t* wb, std::uint32_t row) {
  return {Content(wb, row, 0), Content(wb, row, 1), Content(wb, row, 2)};
}

TEST(FormulonCApiTableResize, AShrinkMovesTheTotalsRowUpAndTheDroppedRowBelowIt) {
  WorkbookGuard wb;
  BuildTotalsTable(wb);
  const std::vector<std::string> totals = Row(wb.handle, 5);
  ASSERT_FALSE(totals[2].empty());
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 5, 4, 9.0), 0);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 7, 0, 7.0), 0);
  ASSERT_EQ(Resize(wb.handle, {0, 0, 4, 2}), 0) << fm_get_last_error_message();
  EXPECT_TRUE(RangeIs(wb.handle, {0, 0, 4, 2}));
  EXPECT_EQ(Row(wb.handle, 3), (std::vector<std::string>{Num(3.0), Num(7.0), ""}));
  EXPECT_EQ(Row(wb.handle, 4), totals);
  EXPECT_EQ(Row(wb.handle, 5), (std::vector<std::string>{Num(4.0), Num(8.0), ""}));
  EXPECT_EQ(Content(wb.handle, 5, 4), Num(9.0));
  EXPECT_EQ(Content(wb.handle, 7, 0), Num(7.0));
}

TEST(FormulonCApiTableResize, ATwoRowShrinkKeepsTheDroppedRowsInOrder) {
  WorkbookGuard wb;
  BuildTotalsTable(wb);
  const std::vector<std::string> totals = Row(wb.handle, 5);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 0, 4, "=B6"), 0);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 1, 4, "=B5"), 0);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 2, 4, "=SUM(B2:B6)"), 0);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 3, 4, "=SUM(B4:B6)"), 0);
  ASSERT_EQ(Resize(wb.handle, {0, 0, 3, 2}), 0) << fm_get_last_error_message();
  EXPECT_EQ(Row(wb.handle, 3), totals);
  EXPECT_EQ(Row(wb.handle, 4), (std::vector<std::string>{Num(3.0), Num(7.0), ""}));
  EXPECT_EQ(Row(wb.handle, 5), (std::vector<std::string>{Num(4.0), Num(8.0), ""}));
  EXPECT_EQ(Formula(wb.handle, 0, 4), "=B4");
  EXPECT_EQ(Formula(wb.handle, 1, 4), "=B6");
  EXPECT_EQ(Formula(wb.handle, 2, 4), "=SUM(B2:B4)");
  EXPECT_EQ(Formula(wb.handle, 3, 4), "=SUM(B4:B4)");
}

TEST(FormulonCApiTableResize, AGrowMovesTheTotalsRowDownAndTheAbsorbedRowUp) {
  WorkbookGuard wb;
  BuildTotalsTable(wb);
  const std::vector<std::string> totals = Row(wb.handle, 5);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 6, 0, 9.0), 0);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 6, 1, 10.0), 0);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 7, 0, 11.0), 0);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 0, 4, "=B6"), 0);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 1, 4, "=B7"), 0);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 2, 4, "=B5"), 0);
  ASSERT_EQ(Resize(wb.handle, {0, 0, 6, 2}), 0) << fm_get_last_error_message();
  EXPECT_TRUE(RangeIs(wb.handle, {0, 0, 6, 2}));
  EXPECT_EQ(Row(wb.handle, 4), (std::vector<std::string>{Num(4.0), Num(8.0), ""}));
  EXPECT_EQ(Row(wb.handle, 5), (std::vector<std::string>{Num(9.0), Num(10.0), ""}));
  EXPECT_EQ(Row(wb.handle, 6), totals);
  EXPECT_EQ(Content(wb.handle, 7, 0), Num(11.0));
  EXPECT_EQ(Formula(wb.handle, 0, 4), "=B7");
  EXPECT_EQ(Formula(wb.handle, 1, 4), "=B6");
  EXPECT_EQ(Formula(wb.handle, 2, 4), "=B5");
}

/// `formula` with its structured reference to column c sent to #REF!.
std::string DroppedC(std::string formula) {
  const std::size_t at = formula.find("[c]");
  EXPECT_NE(at, std::string::npos) << formula;
  return at == std::string::npos ? formula : formula.replace(at, 3U, "#REF!");
}

TEST(FormulonCApiTableResize, ADroppedRightColumnStaysWhileTheKeptColumnsRotate) {
  WorkbookGuard wb;
  BuildTotalsTable(wb);
  const std::vector<std::string> totals = Row(wb.handle, 5);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 4, 2, 9.0), 0);
  ASSERT_EQ(Resize(wb.handle, {0, 0, 4, 1}), 0) << fm_get_last_error_message();
  EXPECT_EQ(Row(wb.handle, 4), (std::vector<std::string>{totals[0], totals[1], Num(9.0)}));
  EXPECT_EQ(Row(wb.handle, 5), (std::vector<std::string>{Num(4.0), Num(8.0), DroppedC(totals[2])}));
}

TEST(FormulonCApiTableResize, ADroppedLeftColumnRotatesUnlessARightColumnDropsToo) {
  {
    WorkbookGuard wb;
    BuildTotalsTable(wb);
    const std::vector<std::string> totals = Row(wb.handle, 5);
    ASSERT_EQ(Value(wb.handle, 5, 0).kind, FM_VALUE_KIND_TEXT);
    ASSERT_EQ(Resize(wb.handle, {0, 1, 4, 2}), 0) << fm_get_last_error_message();
    EXPECT_TRUE(RangeIs(wb.handle, {0, 1, 4, 2}));
    EXPECT_EQ(Row(wb.handle, 4), totals);
    EXPECT_EQ(Row(wb.handle, 5), (std::vector<std::string>{Num(4.0), Num(8.0), ""}));
  }
  {
    WorkbookGuard wb;
    BuildTotalsTable(wb);
    const std::vector<std::string> totals = Row(wb.handle, 5);
    ASSERT_EQ(Value(wb.handle, 5, 0).kind, FM_VALUE_KIND_TEXT);
    ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 4, 2, 9.0), 0);
    ASSERT_EQ(Resize(wb.handle, {0, 1, 4, 1}), 0) << fm_get_last_error_message();
    EXPECT_TRUE(RangeIs(wb.handle, {0, 1, 4, 1}));
    EXPECT_EQ(Row(wb.handle, 4), (std::vector<std::string>{Num(4.0), totals[1], Num(9.0)}));
    EXPECT_EQ(Row(wb.handle, 5), (std::vector<std::string>{totals[0], Num(8.0), DroppedC(totals[2])}));
  }
}

/// Table T over A1:<last>5 with columns h1.. and row r of column c holding r * 10^c; its totals row is then turned on
/// (label in the first column, SUBTOTAL in the last) and column `function_column`, when set, given `function`.
void BuildPowersTable(WorkbookGuard& wb, std::uint32_t width, int function_column, std::int32_t function) {
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::vector<std::string> names;
  for (std::uint32_t c = 0; c < width; ++c) {
    names.push_back("h" + std::to_string(c + 1U));
    ASSERT_EQ(fm_sheet_set_text(wb.handle, 0, 0, c, names.back().c_str()), 0);
  }
  for (std::uint32_t r = 1; r <= 4U; ++r) {
    double value = static_cast<double>(r);
    for (std::uint32_t c = 0; c < width; ++c, value *= 10.0) {
      ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, r, c, value), 0);
    }
  }
  std::vector<const char*> columns;
  for (const std::string& name : names) {
    columns.push_back(name.c_str());
  }
  const fm_cell_rect_t ref{0, 0, 4, width - 1U};
  std::size_t index = 99U;
  ASSERT_EQ(AddTable(wb.handle, 0, &ref, "T", columns.data(), width, "TableStyleMedium2", 1, 0, &index), 0)
      << fm_get_last_error_message();
  fm_table_patch_t totals = FM_STRUCT_INIT(fm_table_patch_t);
  totals.totals_row_op = FM_PATCH_OP_SET;
  totals.totals_row = 1;
  ASSERT_EQ(fm_sheet_update_table(wb.handle, 0, 0, &totals), 0) << fm_get_last_error_message();
  ASSERT_EQ(Value(wb.handle, 5, 0).kind, FM_VALUE_KIND_TEXT);
  ASSERT_FALSE(Formula(wb.handle, 5, width - 1U).empty());
  if (function_column >= 0) {
    ASSERT_EQ(
        UpdateTableColumns(wb.handle, 0, 0,
                           TableColumnsAt(static_cast<std::size_t>(function_column), TableColumnTotals(function))),
        0)
        << fm_get_last_error_message();
  }
}

struct LeftColumnCase {
  const char* label;
  std::uint32_t width;
  int function_column;
  std::int32_t function;
  fm_cell_rect_t range;
  /// Rows 1..6 of A:E after the resize: a cell named where its content came from, `-` empty, `#` the totals formula
  /// of a dropped column with its reference sent to #REF!. Left columns rotate only when no right column drops.
  const char* rows[6];
};

TEST(FormulonCApiTableResize, ADroppedLeftColumnFollowsTheRightEdgeRule) {
  constexpr std::int32_t kSum = FM_TABLE_TOTALS_ROW_FUNCTION_SUM;
  const LeftColumnCase cases[] = {
      {"B1:D4",
       4U,
       -1,
       0,
       {0, 1, 4, 3},
       {"A1 B1 C1 D1 -", "A2 B2 C2 D2 -", "A3 B3 C3 D3 -", "A4 B4 C4 D4 -", "A6 - - D6 -", "A5 B5 C5 D5 -"}},
      {"C1:D3",
       4U,
       2,
       kSum,
       {0, 2, 3, 3},
       {"A1 B1 C1 D1 -", "A2 B2 C2 D2 -", "A3 B3 C3 D3 -", "A6 - C6 D6 -", "A4 B4 C4 D4 -", "A5 B5 C5 D5 -"}},
      {"B1:C4",
       4U,
       1,
       kSum,
       {0, 1, 4, 2},
       {"A1 B1 C1 D1 -", "A2 B2 C2 D2 -", "A3 B3 C3 D3 -", "A4 B4 C4 D4 -", "A5 B6 - D5 -", "A6 B5 C5 # -"}},
      {"C1:C3",
       4U,
       -1,
       0,
       {0, 2, 3, 2},
       {"A1 B1 C1 D1 -", "A2 B2 C2 D2 -", "A3 B3 C3 D3 -", "A4 B4 - D4 -", "A5 B5 C4 D5 -", "A6 - C5 # -"}},
      {"A1:B3 of three",
       3U,
       1,
       kSum,
       {0, 0, 3, 1},
       {"A1 B1 C1 - -", "A2 B2 C2 - -", "A3 B3 C3 - -", "A6 B6 C4 - -", "A4 B4 C5 - -", "A5 B5 # - -"}},
      {"B1:B3 of three",
       3U,
       -1,
       0,
       {0, 1, 3, 1},
       {"A1 B1 C1 - -", "A2 B2 C2 - -", "A3 B3 C3 - -", "A4 - C4 - -", "A5 B4 C5 - -", "A6 B5 # - -"}},
      {"B1:B4 of two",
       2U,
       -1,
       0,
       {0, 1, 4, 1},
       {"A1 B1 - - -", "A2 B2 - - -", "A3 B3 - - -", "A4 B4 - - -", "A6 B6 - - -", "A5 B5 - - -"}},
      {"B1:B4 of two, its totals cell empty",
       2U,
       1,
       FM_TABLE_TOTALS_ROW_FUNCTION_NONE,
       {0, 1, 4, 1},
       {"A1 B1 - - -", "A2 B2 - - -", "A3 B3 - - -", "A4 B4 - - -", "A6 - - - -", "A5 B5 - - -"}},
      {"B1:B4 of three, its totals cell summed",
       3U,
       1,
       kSum,
       {0, 1, 4, 1},
       {"A1 B1 C1 - -", "A2 B2 C2 - -", "A3 B3 C3 - -", "A4 B4 C4 - -", "A5 B6 C5 - -", "A6 B5 # - -"}},
      {"C1:C4 of three",
       3U,
       -1,
       0,
       {0, 2, 4, 2},
       {"A1 B1 C1 - -", "A2 B2 C2 - -", "A3 B3 C3 - -", "A4 B4 C4 - -", "A6 B6 C6 - -", "A5 B5 C5 - -"}},
  };
  for (const LeftColumnCase& tc : cases) {
    SCOPED_TRACE(tc.label);
    WorkbookGuard wb;
    BuildPowersTable(wb, tc.width, tc.function_column, tc.function);
    std::vector<std::vector<std::string>> before;
    for (std::uint32_t row = 0; row < 8U; ++row) {
      std::vector<std::string> cells;
      for (std::uint32_t col = 0; col < 5U; ++col) {
        cells.push_back(Content(wb.handle, row, col));
      }
      before.push_back(cells);
    }
    ASSERT_EQ(Resize(wb.handle, tc.range), 0) << fm_get_last_error_message();
    EXPECT_TRUE(RangeIs(wb.handle, tc.range));
    for (std::uint32_t row = 0; row < 8U; ++row) {
      std::vector<std::string> tokens(5U, "-");
      if (row < 6U) {
        std::size_t at = 0U;
        for (std::string& token : tokens) {
          const std::size_t end = std::string(tc.rows[row]).find(' ', at);
          token = std::string(tc.rows[row]).substr(at, end == std::string::npos ? std::string::npos : end - at);
          at = end + 1U;
        }
      }
      for (std::uint32_t col = 0; col < 5U; ++col) {
        const std::string& token = tokens[col];
        std::string want;
        if (token == "#") {
          want = "=SUBTOTAL(109,#REF!)";
        } else if (token != "-") {
          want = before[static_cast<std::size_t>(token[1] - '1')][static_cast<std::size_t>(token[0] - 'A')];
        }
        EXPECT_EQ(Content(wb.handle, row, col), want) << "row " << row + 1U << " column " << col;
      }
    }
  }
}

TEST(FormulonCApiTableResize, RangesKeepingTheTotalsRowMoveNothing) {
  {
    WorkbookGuard wb;
    BuildTotalsTable(wb);
    const std::vector<std::string> totals = Row(wb.handle, 5);
    ASSERT_EQ(Resize(wb.handle, {0, 0, 5, 2}), 0) << fm_get_last_error_message();
    EXPECT_EQ(Row(wb.handle, 4), (std::vector<std::string>{Num(4.0), Num(8.0), ""}));
    EXPECT_EQ(Row(wb.handle, 5), totals);
  }
  {
    WorkbookGuard wb;
    BuildTotalsTable(wb);
    const std::vector<std::string> totals = Row(wb.handle, 5);
    ASSERT_EQ(Resize(wb.handle, {0, 0, 5, 3}), 0) << fm_get_last_error_message();
    EXPECT_EQ(Row(wb.handle, 4), (std::vector<std::string>{Num(4.0), Num(8.0), ""}));
    EXPECT_EQ(Row(wb.handle, 5), totals);
    for (std::uint32_t row = 1; row <= 5U; ++row) {
      EXPECT_EQ(Content(wb.handle, row, 3), "") << row;
    }
  }
}

TEST(FormulonCApiTableResize, AShrinkWithoutATotalsRowMovesNothing) {
  WorkbookGuard wb;
  BuildTable(wb);
  ASSERT_EQ(Resize(wb.handle, {0, 0, 3, 2}), 0) << fm_get_last_error_message();
  EXPECT_EQ(Row(wb.handle, 3), (std::vector<std::string>{Num(3.0), Num(7.0), ""}));
  EXPECT_EQ(Row(wb.handle, 4), (std::vector<std::string>{Num(4.0), Num(8.0), ""}));
}

}  // namespace
