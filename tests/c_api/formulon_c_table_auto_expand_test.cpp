//
// C ABI tests for table auto-expand on entry: a value or formula entered right of a table or directly below it grows
// the table by that column or row, as Excel does, unless another cell of the added column or row is in use.

#include <cstddef>
#include <cstdint>
#include <functional>
#include <string>
#include <vector>

#include "c_api/formulon_c.h"
#include "c_api/parts/common.h"
#include "formulon_c_out_index.h"
#include "formulon_c_record_arg.h"
#include "formulon_c_setters.h"
#include "formulon_c_test_helpers.h"
#include "gtest/gtest.h"
#include "sheet.h"
#include "sheet_view.h"
#include "workbook.h"

namespace {

using Prepare = std::function<void(fm_workbook_t*)>;

/// Table T over B2:C4 (a = 1, 2; b = 10, 20); `prepare` runs before the table exists. A `profile` builds the book
/// Excel creates for that profile.
void BuildTable(WorkbookGuard& wb, const Prepare& prepare = nullptr, std::int32_t header_row = 1,
                std::int32_t totals_row = 0, const char* profile = nullptr) {
  if (profile != nullptr) {
    ASSERT_EQ(fm_workbook_create_for_profile(profile, &wb.handle), 0) << fm_get_last_error_message();
  } else {
    ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  }
  if (prepare) {
    prepare(wb.handle);
  }
  const std::uint32_t first_data = header_row != 0 ? 2U : 1U;
  if (header_row != 0) {
    ASSERT_EQ(fm_sheet_set_text(wb.handle, 0, 1, 1, "a"), 0);
    ASSERT_EQ(fm_sheet_set_text(wb.handle, 0, 1, 2, "b"), 0);
  }
  for (std::uint32_t i = 0; i < 2U; ++i) {
    ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, first_data + i, 1, 1.0 + i), 0);
    ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, first_data + i, 2, 10.0 * (1.0 + i)), 0);
  }
  const char* columns[] = {"a", "b"};
  const fm_cell_rect_t ref{1, 1, first_data + 1U, 2};
  std::size_t index = 99U;
  ASSERT_EQ(AddTable(wb.handle, 0, &ref, "T", columns, 2, "TableStyleMedium2", header_row, totals_row, &index), 0)
      << fm_get_last_error_message();
}

fm_cell_rect_t Range(fm_workbook_t* wb, std::size_t table = 0U) {
  fm_table_info_t info = FM_STRUCT_INIT(fm_table_info_t);
  EXPECT_EQ(fm_sheet_get_table_at(wb, 0, table, &info), 0);
  return info.range;
}

bool RangeIs(fm_workbook_t* wb, fm_cell_rect_t want, std::size_t table = 0U) {
  const fm_cell_rect_t got = Range(wb, table);
  return got.first_row == want.first_row && got.first_col == want.first_col && got.last_row == want.last_row &&
         got.last_col == want.last_col;
}

constexpr fm_cell_rect_t kOriginal{1, 1, 3, 2};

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

std::string CalculatedFormula(fm_workbook_t* wb, std::size_t column_index) {
  fm_table_column_info_t column = FM_STRUCT_INIT(fm_table_column_info_t);
  EXPECT_EQ(fm_sheet_get_table_column_at(wb, 0, 0, column_index, &column), 0);
  return column.calculated_formula != nullptr ? column.calculated_formula : "";
}

std::string Formula(fm_workbook_t* wb, std::uint32_t row, std::uint32_t col) {
  std::int32_t present = 0;
  const char* text = nullptr;
  EXPECT_EQ(fm_sheet_get_formula(wb, 0, row, col, &present, &text), 0);
  return present != 0 && text != nullptr ? text : "";
}

double Number(fm_workbook_t* wb, std::size_t sheet, std::uint32_t row, std::uint32_t col) {
  fm_value_t v{};
  EXPECT_EQ(fm_sheet_get_value(wb, sheet, row, col, &v), 0);
  return v.kind == FM_VALUE_KIND_NUMBER ? v.u.number : -1.0;
}

fm_status_t Block(fm_workbook_t* wb, fm_cell_rect_t rect, const std::vector<fm_cell_entry_t>& cells) {
  return fm_sheet_set_cell_block(wb, 0, &rect, cells.data(), cells.size());
}

fm_cell_entry_t N(double number) {
  fm_cell_entry_t entry{};
  entry.value.kind = FM_VALUE_KIND_NUMBER;
  entry.value.u.number = number;
  return entry;
}

// --- Growth ---------------------------------------------------------------------------------------------------------

TEST(FormulonCApiTableAutoExpand, EntryRightOfADataRowAddsAColumn) {
  WorkbookGuard wb;
  BuildTable(wb);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 2, 3, 5.0), 0);
  EXPECT_TRUE(RangeIs(wb.handle, {1, 1, 3, 3}));
  EXPECT_EQ(ColumnNames(wb.handle), (std::vector<std::string>{"a", "b", "Column1"}));
  EXPECT_EQ(Number(wb.handle, 0, 2, 3), 5.0);
}

TEST(FormulonCApiTableAutoExpand, HeaderTextNamesTheAddedColumn) {
  WorkbookGuard wb;
  BuildTable(wb);
  ASSERT_EQ(fm_sheet_set_text(wb.handle, 0, 1, 3, "c"), 0);
  EXPECT_TRUE(RangeIs(wb.handle, {1, 1, 3, 3}));
  EXPECT_EQ(ColumnNames(wb.handle), (std::vector<std::string>{"a", "b", "c"}));
}

TEST(FormulonCApiTableAutoExpand, HeaderFormulaNamesTheAddedColumnZero) {
  WorkbookGuard wb;
  BuildTable(wb);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 1, 3, "=1+1"), 0);
  EXPECT_TRUE(RangeIs(wb.handle, {1, 1, 3, 3}));
  EXPECT_EQ(ColumnNames(wb.handle), (std::vector<std::string>{"a", "b", "0"}));
}

TEST(FormulonCApiTableAutoExpand, EntryBelowAddsARow) {
  WorkbookGuard wb;
  BuildTable(wb);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 4, 2, 30.0), 0);
  EXPECT_TRUE(RangeIs(wb.handle, {1, 1, 4, 2}));
  EXPECT_EQ(ColumnNames(wb.handle), (std::vector<std::string>{"a", "b"}));
}

TEST(FormulonCApiTableAutoExpand, EveryNonBlankKindGrows) {
  for (int kind : {0, 1, 2, 3, 4}) {
    WorkbookGuard wb;
    BuildTable(wb);
    fm_value_t value{};
    value.kind = FM_VALUE_KIND_TEXT;
    value.u.text = "x";
    fm_status_t rc = 0;
    switch (kind) {
      case 0:
        rc = fm_sheet_set_bool(wb.handle, 0, 4, 1, 1);
        break;
      case 1:
        rc = fm_sheet_set_error(wb.handle, 0, 4, 1, FM_ERROR_CODE_NA);
        break;
      case 2:
        rc = fm_sheet_set_text(wb.handle, 0, 4, 1, "x");
        break;
      case 3:
        rc = fm_sheet_set_value(wb.handle, 0, 4, 1, &value);
        break;
      default:
        rc = fm_sheet_set_formula(wb.handle, 0, 4, 1, "=1");
        break;
    }
    ASSERT_EQ(rc, 0) << kind;
    EXPECT_TRUE(RangeIs(wb.handle, {1, 1, 4, 2})) << kind;
  }
}

TEST(FormulonCApiTableAutoExpand, BlankWritesNeverGrow) {
  WorkbookGuard wb;
  BuildTable(wb);
  ASSERT_EQ(fm_sheet_set_blank(wb.handle, 0, 4, 1), 0);
  fm_value_t blank{};
  ASSERT_EQ(fm_sheet_set_value(wb.handle, 0, 2, 3, &blank), 0);
  ASSERT_EQ(Block(wb.handle, {4, 1, 4, 2}, {fm_cell_entry_t{}, fm_cell_entry_t{}}), 0);
  EXPECT_TRUE(RangeIs(wb.handle, kOriginal));
}

TEST(FormulonCApiTableAutoExpand, BlockOverTheCornerGrowsBothWays) {
  WorkbookGuard wb;
  BuildTable(wb);
  ASSERT_EQ(Block(wb.handle, {3, 2, 4, 3}, {N(1), N(2), N(3), N(4)}), 0) << fm_get_last_error_message();
  EXPECT_TRUE(RangeIs(wb.handle, {1, 1, 4, 3}));
  EXPECT_EQ(ColumnNames(wb.handle), (std::vector<std::string>{"a", "b", "Column1"}));
}

TEST(FormulonCApiTableAutoExpand, BlockBelowWithABlankCellGrows) {
  WorkbookGuard wb;
  BuildTable(wb);
  ASSERT_EQ(Block(wb.handle, {4, 1, 4, 2}, {N(3), fm_cell_entry_t{}}), 0);
  EXPECT_TRUE(RangeIs(wb.handle, {1, 1, 4, 2}));
}

TEST(FormulonCApiTableAutoExpand, DiagonalCellAloneDoesNotGrow) {
  WorkbookGuard wb;
  BuildTable(wb);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 4, 3, 1.0), 0);
  EXPECT_TRUE(RangeIs(wb.handle, kOriginal));
}

TEST(FormulonCApiTableAutoExpand, BlockOverTheAddedRowAndTheCornerDoesNotGrow) {
  WorkbookGuard wb;
  BuildTable(wb);
  ASSERT_EQ(Block(wb.handle, {4, 1, 4, 3}, {N(1), N(2), N(3)}), 0) << fm_get_last_error_message();
  EXPECT_TRUE(RangeIs(wb.handle, kOriginal));
}

TEST(FormulonCApiTableAutoExpand, BlockOverTheAddedColumnAndTheCornerDoesNotGrow) {
  WorkbookGuard wb;
  BuildTable(wb);
  ASSERT_EQ(Block(wb.handle, {3, 3, 4, 3}, {N(1), N(2)}), 0) << fm_get_last_error_message();
  EXPECT_TRUE(RangeIs(wb.handle, kOriginal));
}

TEST(FormulonCApiTableAutoExpand, BlockReachingPastTheAddedRowGrowsToItsLastRow) {
  WorkbookGuard wb;
  BuildTable(wb);
  ASSERT_EQ(Block(wb.handle, {4, 1, 5, 1}, {N(1), N(2)}), 0);
  EXPECT_TRUE(RangeIs(wb.handle, {1, 1, 5, 2}));
}

TEST(FormulonCApiTableAutoExpand, BlockReachingPastTheAddedColumnGrowsToItsLastColumn) {
  WorkbookGuard wb;
  BuildTable(wb);
  ASSERT_EQ(Block(wb.handle, {1, 3, 3, 5}, {N(1), N(2), N(3), N(4), N(5), N(6), N(7), N(8), N(9)}), 0)
      << fm_get_last_error_message();
  EXPECT_TRUE(RangeIs(wb.handle, {1, 1, 3, 5}));
}

TEST(FormulonCApiTableAutoExpand, DataRowBlockPastTheAddedColumnAddsDefaultNamedColumns) {
  WorkbookGuard wb;
  BuildTable(wb);
  ASSERT_EQ(Block(wb.handle, {2, 3, 2, 5}, {N(1), N(2), N(3)}), 0) << fm_get_last_error_message();
  EXPECT_TRUE(RangeIs(wb.handle, {1, 1, 3, 5}));
  EXPECT_EQ(ColumnNames(wb.handle), (std::vector<std::string>{"a", "b", "Column1", "Column2", "Column3"}));
}

TEST(FormulonCApiTableAutoExpand, DataRowBlockPastTheAddedColumnNamesColumnsWithTheProfileWord) {
  WorkbookGuard wb;
  BuildTable(wb, nullptr, 1, 0, "mac-365-ja_JP");
  ASSERT_EQ(Block(wb.handle, {2, 3, 2, 4}, {N(1), N(2)}), 0) << fm_get_last_error_message();
  EXPECT_TRUE(RangeIs(wb.handle, {1, 1, 3, 4}));
  EXPECT_EQ(ColumnNames(wb.handle), (std::vector<std::string>{"a", "b", "列1", "列2"}));
}

TEST(FormulonCApiTableAutoExpand, BlockMeetingTheTableOnlyAtItsCornerDoesNotGrow) {
  WorkbookGuard wb;
  BuildTable(wb);
  ASSERT_EQ(Block(wb.handle, {4, 3, 5, 4}, {N(1), N(2), N(3), N(4)}), 0) << fm_get_last_error_message();
  EXPECT_TRUE(RangeIs(wb.handle, kOriginal));
}

TEST(FormulonCApiTableAutoExpand, BlockStartingPastTheAddedBandDoesNotGrow) {
  WorkbookGuard wb;
  BuildTable(wb);
  ASSERT_EQ(Block(wb.handle, {2, 4, 2, 5}, {N(1), N(2)}), 0);
  ASSERT_EQ(Block(wb.handle, {5, 1, 5, 2}, {N(1), N(2)}), 0);
  EXPECT_TRUE(RangeIs(wb.handle, kOriginal));
}

// --- Blocked --------------------------------------------------------------------------------------------------------

struct BlockedCase {
  const char* label;
  Prepare prepare;
};

TEST(FormulonCApiTableAutoExpand, OtherContentInTheAddedRowBlocks) {
  const std::vector<BlockedCase> cases = {
      {"number", [](fm_workbook_t* wb) { ASSERT_EQ(fm_sheet_set_number(wb, 0, 4, 2, 9.0), 0); }},
      {"empty text", [](fm_workbook_t* wb) { ASSERT_EQ(fm_sheet_set_text(wb, 0, 4, 2, ""), 0); }},
      {"empty-string formula", [](fm_workbook_t* wb) { ASSERT_EQ(fm_sheet_set_formula(wb, 0, 4, 2, "=\"\""), 0); }},
  };
  for (const BlockedCase& c : cases) {
    WorkbookGuard wb;
    BuildTable(wb, c.prepare);
    ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 4, 1, 3.0), 0) << c.label;
    EXPECT_TRUE(RangeIs(wb.handle, kOriginal)) << c.label;
  }
}

TEST(FormulonCApiTableAutoExpand, SpillOutputInTheAddedRowBlocks) {
  WorkbookGuard wb;
  BuildTable(wb, [](fm_workbook_t* book) {
    ASSERT_EQ(fm_sheet_set_formula(book, 0, 4, 0, "=SEQUENCE(1,2)"), 0);
    ASSERT_EQ(fm_workbook_recalc(book), 0);
  });
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 4, 2, 3.0), 0);
  EXPECT_TRUE(RangeIs(wb.handle, kOriginal));
}

TEST(FormulonCApiTableAutoExpand, HeaderTextOfTheAddedColumnBlocksADataEntry) {
  WorkbookGuard wb;
  BuildTable(wb, [](fm_workbook_t* book) { ASSERT_EQ(fm_sheet_set_text(book, 0, 1, 3, "c"), 0); });
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 2, 3, 5.0), 0);
  EXPECT_TRUE(RangeIs(wb.handle, kOriginal));
}

TEST(FormulonCApiTableAutoExpand, MergeInTheAddedRowBlocks) {
  WorkbookGuard wb;
  BuildTable(wb);
  const fm_cell_rect_t merge{4, 1, 4, 2};
  fm_cell_rect_t out{};
  ASSERT_EQ(fm_sheet_add_merge(wb.handle, 0, &merge, &out), 0);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 4, 1, 3.0), 0);
  EXPECT_TRUE(RangeIs(wb.handle, kOriginal));
}

TEST(FormulonCApiTableAutoExpand, EntryMeetingTwoTablesGrowsNeither) {
  WorkbookGuard wb;
  BuildTable(wb);
  // U over A5:A6 ends left of B5, the cell below T.
  ASSERT_EQ(fm_sheet_set_text(wb.handle, 0, 4, 0, "u"), 0);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 5, 0, 1.0), 0);
  const char* columns[] = {"u"};
  const fm_cell_rect_t ref{4, 0, 5, 0};
  std::size_t index = 0;
  ASSERT_EQ(AddTable(wb.handle, 0, &ref, "U", columns, 1, "TableStyleMedium2", 1, 0, &index), 0)
      << fm_get_last_error_message();
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 4, 1, 3.0), 0);
  EXPECT_TRUE(RangeIs(wb.handle, kOriginal, 0));
  EXPECT_TRUE(RangeIs(wb.handle, {4, 0, 5, 0}, index));
}

// A grown range that reaches past the added column or row blocks on any cell it newly covers outside the block.
TEST(FormulonCApiTableAutoExpand, ContentNewlyCoveredOutsideTheBlockBlocks) {
  const std::vector<BlockedCase> cases = {
      {"number in the far column", [](fm_workbook_t* wb) { ASSERT_EQ(fm_sheet_set_number(wb, 0, 3, 4, 9.0), 0); }},
      {"header text in the far column", [](fm_workbook_t* wb) { ASSERT_EQ(fm_sheet_set_text(wb, 0, 1, 4, "x"), 0); }},
      {"empty-string formula", [](fm_workbook_t* wb) { ASSERT_EQ(fm_sheet_set_formula(wb, 0, 3, 3, "=\"\""), 0); }},
      {"merge",
       [](fm_workbook_t* wb) {
         const fm_cell_rect_t merge{3, 3, 3, 4};
         fm_cell_rect_t out{};
         ASSERT_EQ(fm_sheet_add_merge(wb, 0, &merge, &out), 0);
       }},
  };
  for (const BlockedCase& c : cases) {
    WorkbookGuard wb;
    BuildTable(wb, c.prepare);
    ASSERT_EQ(Block(wb.handle, {2, 3, 2, 4}, {N(1), N(2)}), 0) << c.label;
    EXPECT_TRUE(RangeIs(wb.handle, kOriginal)) << c.label;
  }
  WorkbookGuard below;
  BuildTable(below, [](fm_workbook_t* wb) { ASSERT_EQ(fm_sheet_set_number(wb, 0, 5, 2, 9.0), 0); });
  ASSERT_EQ(Block(below.handle, {4, 1, 6, 1}, {N(1), N(2), N(3)}), 0);
  EXPECT_TRUE(RangeIs(below.handle, kOriginal));
}

TEST(FormulonCApiTableAutoExpand, ContentOutsideTheGrownRangeDoesNotBlockABlock) {
  WorkbookGuard wb;
  BuildTable(wb, [](fm_workbook_t* book) {
    ASSERT_EQ(fm_sheet_set_number(book, 0, 4, 4, 9.0), 0);  // below the grown range
    ASSERT_EQ(fm_sheet_set_number(book, 0, 5, 3, 9.0), 0);
  });
  ASSERT_EQ(fm_sheet_set_row_hidden(wb.handle, 0, 3, 3, 1), 0);
  ASSERT_EQ(Block(wb.handle, {2, 3, 2, 4}, {N(1), N(2)}), 0);
  EXPECT_TRUE(RangeIs(wb.handle, {1, 1, 3, 4}));
}

TEST(FormulonCApiTableAutoExpand, ContentOutsideTheBandAndHiddenRowsDoNotBlock) {
  WorkbookGuard wb;
  BuildTable(wb, [](fm_workbook_t* book) {
    ASSERT_EQ(fm_sheet_set_number(book, 0, 0, 3, 1.0), 0);  // above the header row
    ASSERT_EQ(fm_sheet_set_number(book, 0, 4, 4, 1.0), 0);  // beside the added row
  });
  ASSERT_EQ(fm_sheet_set_row_hidden(wb.handle, 0, 2, 2, 1), 0);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 3, 3, 5.0), 0);
  EXPECT_TRUE(RangeIs(wb.handle, {1, 1, 3, 3}));
}

// --- Shapes that do not grow ----------------------------------------------------------------------------------------

TEST(FormulonCApiTableAutoExpand, TableWithoutAHeaderRowDoesNotGrow) {
  WorkbookGuard wb;
  BuildTable(wb, nullptr, /*header_row=*/0);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 3, 1, 3.0), 0);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 1, 3, 3.0), 0);
  EXPECT_TRUE(RangeIs(wb.handle, {1, 1, 2, 2}));
}

TEST(FormulonCApiTableAutoExpand, TableWithATotalsRowGrowsOnlyByColumns) {
  WorkbookGuard wb;
  BuildTable(wb, nullptr, 1, /*totals_row=*/1);
  const fm_cell_rect_t before = Range(wb.handle);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, before.last_row + 1U, 1, 3.0), 0);
  EXPECT_TRUE(RangeIs(wb.handle, before));
  // Beside the totals row too.
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, before.last_row, before.last_col + 1U, 3.0), 0);
  EXPECT_TRUE(RangeIs(wb.handle, {before.first_row, before.first_col, before.last_row, before.last_col + 1U}));
  ASSERT_EQ(Block(wb.handle, {1, before.last_col + 2U, 2, before.last_col + 2U}, {N(1), N(2)}), 0);
  EXPECT_TRUE(RangeIs(wb.handle, {before.first_row, before.first_col, before.last_row, before.last_col + 2U}));
}

TEST(FormulonCApiTableAutoExpand, ProtectedSheetDoesNotGrow) {
  WorkbookGuard wb;
  BuildTable(wb);
  const fm_sheet_protection_t protection = FM_STRUCT_INIT(fm_sheet_protection_t);
  ASSERT_EQ(fm_sheet_set_sheet_protection(wb.handle, 0, &protection), 0);
  fm_sheet_set_number(wb.handle, 0, 4, 1, 3.0);
  EXPECT_TRUE(RangeIs(wb.handle, kOriginal));
}

// A stored `<sheetProtection>` without `sheet="1"` does not lock the sheet, whichever format it was read from.
TEST(FormulonCApiTableAutoExpand, ProtectionElementWithoutSheetStillGrows) {
  for (const std::int32_t format : {FM_WORKBOOK_FORMAT_XLSX, FM_WORKBOOK_FORMAT_XLSB}) {
    SCOPED_TRACE(format);
    WorkbookGuard wb;
    BuildTable(wb);
    formulon::SheetProtection& p = wb.handle->workbook().sheet(0).mutable_protection();
    p.enabled = true;
    p.legacy_password = "CC1A";
    BufferGuard saved;
    ASSERT_EQ(fm_workbook_save(wb.handle, format, &saved.data, &saved.len), 0);
    WorkbookGuard loaded;
    ASSERT_EQ(fm_workbook_load(saved.data, saved.len, nullptr, &loaded.handle), 0);
    ASSERT_TRUE(loaded.handle->workbook().sheet(0).protection().enabled);
    ASSERT_EQ(fm_sheet_set_number(loaded.handle, 0, 4, 1, 3.0), 0);
    EXPECT_TRUE(RangeIs(loaded.handle, {1, 1, 4, 2}));
  }
}

// --- After growth ---------------------------------------------------------------------------------------------------

TEST(FormulonCApiTableAutoExpand, AddedRowTakesTheCalculatedColumns) {
  WorkbookGuard wb;
  BuildTable(wb);
  ASSERT_EQ(SetTableColumnCalculatedFormula(wb.handle, 0, 0, 1, "=[@a]*2"), 0) << fm_get_last_error_message();
  ASSERT_EQ(CalculatedFormula(wb.handle, 1), "=[@a]*2");
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 4, 1, 7.0), 0);
  EXPECT_TRUE(RangeIs(wb.handle, {1, 1, 4, 2}));
  EXPECT_EQ(Formula(wb.handle, 4, 2), "=[@a]*2");
  EXPECT_EQ(Number(wb.handle, 0, 4, 2), 14.0);
}

TEST(FormulonCApiTableAutoExpand, FormulaInTheAddedColumnMarksItCalculated) {
  WorkbookGuard wb;
  BuildTable(wb);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 2, 3, "=T[@a]+1"), 0) << fm_get_last_error_message();
  EXPECT_TRUE(RangeIs(wb.handle, {1, 1, 3, 3}));
  EXPECT_EQ(CalculatedFormula(wb.handle, 2), "=[@a]+1");
  EXPECT_EQ(Number(wb.handle, 0, 3, 3), 3.0);
}

// The legacy array block at (`row`, `col`), as "<rect> <formula>", or "" when the cell holds none.
std::string ArrayAt(fm_workbook_t* wb, std::uint32_t row, std::uint32_t col) {
  std::int32_t present = 0;
  fm_array_formula_info_t info = FM_STRUCT_INIT(fm_array_formula_info_t);
  EXPECT_EQ(fm_sheet_get_array_formula(wb, 0, row, col, &present, &info), 0);
  if (present == 0) {
    return "";
  }
  return std::to_string(info.rect.first_row) + "," + std::to_string(info.rect.first_col) + ":" +
         std::to_string(info.rect.last_row) + "," + std::to_string(info.rect.last_col) + " " + info.formula;
}

TEST(FormulonCApiTableAutoExpand, OneCellArrayRightOfATableAddsAColumnFilledWithOneCellArrays) {
  WorkbookGuard wb;
  BuildTable(wb);
  ASSERT_EQ(fm_sheet_set_array_formula(wb.handle, 0, record_arg(fm_cell_rect_t{2, 3, 2, 3}), "=B3*2"), 0)
      << fm_get_last_error_message();
  EXPECT_TRUE(RangeIs(wb.handle, {1, 1, 3, 3}));
  EXPECT_EQ(ColumnNames(wb.handle), (std::vector<std::string>{"a", "b", "Column1"}));
  EXPECT_EQ(CalculatedFormula(wb.handle, 2), "=B3*2");
  EXPECT_EQ(ArrayAt(wb.handle, 2, 3), "2,3:2,3 =B3*2");
  EXPECT_EQ(ArrayAt(wb.handle, 3, 3), "3,3:3,3 =B4*2");
  EXPECT_EQ(Number(wb.handle, 0, 3, 3), 4.0);
}

TEST(FormulonCApiTableAutoExpand, OneCellArrayBelowATableAddsARow) {
  WorkbookGuard wb;
  BuildTable(wb);
  ASSERT_EQ(fm_sheet_set_array_formula(wb.handle, 0, record_arg(fm_cell_rect_t{4, 1, 4, 1}), "=1+1"), 0)
      << fm_get_last_error_message();
  EXPECT_TRUE(RangeIs(wb.handle, {1, 1, 4, 2}));
  EXPECT_EQ(ArrayAt(wb.handle, 4, 1), "4,1:4,1 =1+1");
  EXPECT_EQ(CalculatedFormula(wb.handle, 0), "");
}

TEST(FormulonCApiTableAutoExpand, LargerArrayBlockDoesNotGrow) {
  WorkbookGuard wb;
  BuildTable(wb);
  ASSERT_EQ(fm_sheet_set_array_formula(wb.handle, 0, record_arg(fm_cell_rect_t{2, 3, 3, 3}), "=B3:B4*2"), 0)
      << fm_get_last_error_message();
  EXPECT_TRUE(RangeIs(wb.handle, kOriginal));
}

TEST(FormulonCApiTableAutoExpand, SpillEnteredIntoTheAddedColumnIsBlocked) {
  WorkbookGuard wb;
  BuildTable(wb);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 2, 3, "=SEQUENCE(2)"), 0);
  EXPECT_TRUE(RangeIs(wb.handle, {1, 1, 3, 3}));
  fm_value_t v{};
  ASSERT_EQ(fm_sheet_get_value(wb.handle, 0, 2, 3, &v), 0);
  EXPECT_EQ(v.kind, FM_VALUE_KIND_ERROR);
  EXPECT_EQ(v.u.error_code, FM_ERROR_CODE_SPILL);
}

TEST(FormulonCApiTableAutoExpand, ReadersFollowWithoutARecalc) {
  WorkbookGuard wb;
  BuildTable(wb);
  fm_defined_name_t defined = FM_STRUCT_INIT(fm_defined_name_t);
  defined.name = "tn";
  defined.formula = "=T[a]";
  defined.local_sheet_id = FM_DEFINED_NAME_SCOPE_WORKBOOK;
  ASSERT_EQ(fm_workbook_set_defined_name(wb.handle, &defined), 0) << fm_get_last_error_message();
  std::size_t other = 0;
  ASSERT_EQ(fm_workbook_add_sheet(wb.handle, "Other", append_position(wb.handle), &other), 0);
  const char* readers[] = {"=SUM(T[a])", "=ROWS(T)", "=COUNTA(T[#All])", "=SUM(tn)"};
  for (std::uint32_t row = 0; row < 4U; ++row) {
    ASSERT_EQ(fm_sheet_set_formula(wb.handle, other, row, 0, readers[row]), 0);
  }
  const auto values = [&] {
    std::vector<double> out;
    for (std::uint32_t row = 0; row < 4U; ++row) {
      out.push_back(Number(wb.handle, other, row, 0));
    }
    return out;
  };
  EXPECT_EQ(values(), (std::vector<double>{3.0, 2.0, 6.0, 3.0}));
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 4, 1, 4.0), 0);
  EXPECT_EQ(values(), (std::vector<double>{7.0, 3.0, 7.0, 7.0}));
}

// Readers whose box is bounded at run time by a spill (H1 = SEQUENCE(2)) or by a call over a table column follow
// an entry that grows the table inside their box.
TEST(FormulonCApiTableAutoExpand, BoxReadersFollowAGrowthWithoutARecalc) {
  WorkbookGuard wb;
  BuildTable(wb);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 0, 7, "=SEQUENCE(2)"), 0);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 0, 9, "=SUM(H1#:B5)"), 0) << fm_get_last_error_message();
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 1, 9, "=SUM(INDEX(T[a],1):B9)"), 0) << fm_get_last_error_message();
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 2, 9, "=LET(s,H1#,SUM(s:B5))"), 0) << fm_get_last_error_message();
  EXPECT_EQ(Number(wb.handle, 0, 0, 9), 36.0);
  EXPECT_EQ(Number(wb.handle, 0, 1, 9), 3.0);
  EXPECT_EQ(Number(wb.handle, 0, 2, 9), 36.0);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 4, 1, 4.0), 0);
  ASSERT_TRUE(RangeIs(wb.handle, {1, 1, 4, 2}));
  EXPECT_EQ(Number(wb.handle, 0, 0, 9), 40.0);
  EXPECT_EQ(Number(wb.handle, 0, 1, 9), 7.0);
  EXPECT_EQ(Number(wb.handle, 0, 2, 9), 40.0);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 2, 3, 5.0), 0);
  ASSERT_TRUE(RangeIs(wb.handle, {1, 1, 4, 3}));
  EXPECT_EQ(Number(wb.handle, 0, 0, 9), 45.0);
  EXPECT_EQ(Number(wb.handle, 0, 2, 9), 45.0);
}

// A spill-bounded box (D1:H2) that holds only the header the growth writes, not the entered cell, follows it.
TEST(FormulonCApiTableAutoExpand, BoxReaderFollowsTheHeaderAColumnGrowthWrites) {
  WorkbookGuard wb;
  BuildTable(wb);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 0, 7, "=SEQUENCE(2)"), 0);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 0, 9, "=COUNTA(H1#:D1)"), 0) << fm_get_last_error_message();
  EXPECT_EQ(Number(wb.handle, 0, 0, 9), 2.0);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 2, 3, 5.0), 0);
  ASSERT_TRUE(RangeIs(wb.handle, {1, 1, 3, 3}));
  EXPECT_EQ(Number(wb.handle, 0, 0, 9), 3.0);
}

TEST(FormulonCApiTableAutoExpand, GrowthInsideAnEditBatch) {
  WorkbookGuard wb;
  BuildTable(wb);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 0, 5, "=SUM(T[a])"), 0);
  ASSERT_EQ(fm_workbook_begin_edit_batch(wb.handle), 0);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 4, 1, 4.0), 0);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 5, 1, 5.0), 0);
  ASSERT_EQ(fm_workbook_end_edit_batch(wb.handle), 0);
  EXPECT_TRUE(RangeIs(wb.handle, {1, 1, 5, 2}));
  EXPECT_EQ(Number(wb.handle, 0, 0, 5), 12.0);
}

TEST(FormulonCApiTableAutoExpand, ClearingTheAddedCellKeepsTheRange) {
  WorkbookGuard wb;
  BuildTable(wb);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 4, 1, 4.0), 0);
  ASSERT_EQ(fm_sheet_set_blank(wb.handle, 0, 4, 1), 0);
  EXPECT_TRUE(RangeIs(wb.handle, {1, 1, 4, 2}));
}

TEST(FormulonCApiTableAutoExpand, HostUndoesARowGrowthThroughUpdateTable) {
  WorkbookGuard wb;
  BuildTable(wb);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 0, 5, "=SUM(T[a])"), 0);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 4, 1, 4.0), 0);
  ASSERT_EQ(UpdateTableRange(wb.handle, 0, 0, kOriginal), 0) << fm_get_last_error_message();
  ASSERT_EQ(fm_sheet_set_blank(wb.handle, 0, 4, 1), 0);
  EXPECT_TRUE(RangeIs(wb.handle, kOriginal));
  EXPECT_EQ(Number(wb.handle, 0, 0, 5), 3.0);
}

TEST(FormulonCApiTableAutoExpand, HostUndoesAColumnGrowthThroughUpdateTable) {
  WorkbookGuard wb;
  BuildTable(wb);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 0, 5, "=COUNTA(T[#All])"), 0);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 2, 3, 5.0), 0);
  ASSERT_TRUE(RangeIs(wb.handle, {1, 1, 3, 3}));
  ASSERT_EQ(UpdateTableRange(wb.handle, 0, 0, kOriginal), 0) << fm_get_last_error_message();
  ASSERT_EQ(fm_sheet_set_blank(wb.handle, 0, 1, 3), 0);
  ASSERT_EQ(fm_sheet_set_blank(wb.handle, 0, 2, 3), 0);
  EXPECT_TRUE(RangeIs(wb.handle, kOriginal));
  EXPECT_EQ(ColumnNames(wb.handle), (std::vector<std::string>{"a", "b"}));
  EXPECT_EQ(Number(wb.handle, 0, 0, 5), 6.0);
}

TEST(FormulonCApiTableAutoExpand, SaveAndLoadKeepTheGrownRange) {
  WorkbookGuard wb;
  BuildTable(wb);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 4, 1, 4.0), 0);
  BufferGuard saved;
  ASSERT_EQ(fm_workbook_save(wb.handle, FM_WORKBOOK_FORMAT_XLSX, &saved.data, &saved.len), 0);
  WorkbookGuard loaded;
  ASSERT_EQ(fm_workbook_load(saved.data, saved.len, nullptr, &loaded.handle), 0);
  EXPECT_TRUE(RangeIs(loaded.handle, {1, 1, 4, 2}));
}

TEST(FormulonCApiTableAutoExpand, LoadingLeavesAdjacentContentOutside) {
  WorkbookGuard wb;
  BuildTable(wb, [](fm_workbook_t* book) { ASSERT_EQ(fm_sheet_set_number(book, 0, 4, 1, 4.0), 0); });
  BufferGuard saved;
  ASSERT_EQ(fm_workbook_save(wb.handle, FM_WORKBOOK_FORMAT_XLSX, &saved.data, &saved.len), 0);
  WorkbookGuard loaded;
  ASSERT_EQ(fm_workbook_load(saved.data, saved.len, nullptr, &loaded.handle), 0);
  EXPECT_TRUE(RangeIs(loaded.handle, kOriginal));
}

}  // namespace
