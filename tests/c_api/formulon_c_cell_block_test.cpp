//
// C ABI tests for `fm_sheet_set_cell_block`: the calculated-column decision made over the whole block, the single-entry
// fill of a column's only block cell, header cells written last, the refusals and their order, atomicity, the date
// formats, and calculation in manual mode and inside an edit batch.

#include <cmath>
#include <cstddef>
#include <cstdint>
#include <string>
#include <vector>

#include "c_api/formulon_c.h"
#include "c_api/parts/common.h"
#include "cell.h"
#include "formulon_c_setters.h"
#include "formulon_c_test_helpers.h"
#include "gtest/gtest.h"
#include "sheet.h"
#include "styles.h"
#include "table.h"
#include "utils/error.h"
#include "value.h"
#include "workbook.h"

namespace {

constexpr fm_status_t kInvalidArgument = static_cast<fm_status_t>(formulon::FormulonErrorCode::kInvalidArgument);
constexpr fm_status_t kNotFound = static_cast<fm_status_t>(formulon::FormulonErrorCode::kNotFound);
constexpr fm_status_t kPreconditionFailed = static_cast<fm_status_t>(formulon::FormulonErrorCode::kPreconditionFailed);
constexpr fm_status_t kSheetIndexOutOfRange =
    static_cast<fm_status_t>(formulon::FormulonErrorCode::kSheetIndexOutOfRange);
constexpr fm_status_t kBindingNullPointer = static_cast<fm_status_t>(formulon::FormulonErrorCode::kBindingNullPointer);
constexpr fm_status_t kResourceLimit = static_cast<fm_status_t>(formulon::FormulonErrorCode::kSecurityResourceLimit);
constexpr fm_status_t kUtf8Error = static_cast<fm_status_t>(formulon::FormulonErrorCode::kBindingUtf8EncodingError);

fm_cell_entry_t F(const char* formula) {
  fm_cell_entry_t entry{};
  entry.formula = formula;
  return entry;
}

fm_cell_entry_t N(double number, int32_t date_format = FM_CELL_DATE_FORMAT_NONE) {
  fm_cell_entry_t entry{};
  entry.value.kind = FM_VALUE_KIND_NUMBER;
  entry.value.u.number = number;
  entry.date_format = date_format;
  return entry;
}

fm_cell_entry_t S(const char* text) {
  fm_cell_entry_t entry{};
  entry.value.kind = FM_VALUE_KIND_TEXT;
  entry.value.u.text = text;
  return entry;
}

fm_cell_entry_t Blank() {
  return fm_cell_entry_t{};
}

fm_cell_entry_t Kind(int32_t kind) {
  fm_cell_entry_t entry{};
  entry.value.kind = kind;
  return entry;
}

fm_status_t Block(const WorkbookGuard& wb, fm_cell_rect_t rect, const std::vector<fm_cell_entry_t>& cells) {
  return fm_sheet_set_cell_block(wb.handle, 0, &rect, cells.data(), cells.size());
}

bool ContextNames(std::uint32_t row, std::uint32_t col) {
  const std::string context = fm_get_last_error_context();
  return context.find("row=" + std::to_string(row) + " col=" + std::to_string(col)) != std::string::npos;
}

/// Sheet1 with table Tbl over A1:C5 (a, b, c; a = 1..4, b = 5..8, c blank); with `totals` it takes a totals row below.
void BuildTable(WorkbookGuard& wb, bool totals = false) {
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  const char* columns[] = {"a", "b", "c"};
  for (std::uint32_t c = 0; c < 3U; ++c) {
    ASSERT_EQ(fm_sheet_set_text(wb.handle, 0, 0, c, columns[c]), 0);
  }
  for (std::uint32_t i = 0; i < 4U; ++i) {
    ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 1 + i, 0, static_cast<double>(i + 1U)), 0);
    ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 1 + i, 1, static_cast<double>(i + 5U)), 0);
  }
  const fm_cell_rect_t rect{0, 0, 4U + (totals ? 1U : 0U), 2};
  std::size_t index = 0;
  ASSERT_EQ(AddTable(wb.handle, 0, &rect, "Tbl", columns, 3, "", 1, totals ? 1 : 0, &index), 0)
      << fm_get_last_error_message();
}

const formulon::Cell* CellAt(const WorkbookGuard& wb, std::uint32_t row, std::uint32_t col) {
  return wb.handle->workbook().sheet(0).cell_at(row, col);
}

std::string FormulaAt(const WorkbookGuard& wb, std::uint32_t row, std::uint32_t col) {
  const formulon::Cell* cell = CellAt(wb, row, col);
  return cell != nullptr ? cell->formula_text : "";
}

/// Column c's formulas over data rows 1..4, joined with `|`.
std::string ColumnC(const WorkbookGuard& wb) {
  std::string out;
  for (std::uint32_t row = 1; row <= 4U; ++row) {
    out += (row == 1U ? "" : "|") + FormulaAt(wb, row, 2);
  }
  return out;
}

std::string Mark(const WorkbookGuard& wb) {
  return wb.handle->workbook().tables()[0].columns[2].calculated_column_formula;
}

bool IsMember(const WorkbookGuard& wb, std::uint32_t row, std::uint32_t col) {
  const formulon::Cell* cell = CellAt(wb, row, col);
  return cell != nullptr && cell->shared_formula_member;
}

double NumberAt(const WorkbookGuard& wb, std::uint32_t row, std::uint32_t col) {
  fm_value_t value{};
  EXPECT_EQ(fm_sheet_get_value(wb.handle, 0, row, col, &value), 0);
  EXPECT_EQ(value.kind, FM_VALUE_KIND_NUMBER) << row << "," << col;
  return value.u.number;
}

bool IsBlankAt(const WorkbookGuard& wb, std::uint32_t row, std::uint32_t col) {
  fm_value_t value{};
  EXPECT_EQ(fm_sheet_get_value(wb.handle, 0, row, col, &value), 0);
  return value.kind == FM_VALUE_KIND_BLANK;
}

std::uint16_t NumFmtAt(const WorkbookGuard& wb, std::uint32_t row, std::uint32_t col) {
  const formulon::Workbook& book = wb.handle->workbook();
  const formulon::Cell* cell = CellAt(wb, row, col);
  const std::uint32_t xf = cell != nullptr ? cell->xf_index : 0U;
  return xf < book.styles().cell_xfs.size() ? book.styles().cell_xfs[xf].num_fmt_id : 0U;
}

std::vector<fm_cell_entry_t> ColumnOfFormulas(const char* a, const char* b, const char* c, const char* d) {
  return {F(a), F(b), F(c), F(d)};
}

const fm_cell_rect_t kColumnC{1, 2, 4, 2};

// A block that covers every data row of a column and holds one formula there marks the column, and each cell stays an
// individual formula.
TEST(FormulonCApiCellBlock, AFullSpanOfOneFormulaMarksTheColumnWithoutFilling) {
  WorkbookGuard wb;
  BuildTable(wb);
  ASSERT_EQ(Block(wb, kColumnC, ColumnOfFormulas("=A2*10", "=A3*10", "=A4*10", "=A5*10")), 0)
      << fm_get_last_error_message();
  EXPECT_EQ(Mark(wb), "A2*10");
  EXPECT_EQ(ColumnC(wb), "=A2*10|=A3*10|=A4*10|=A5*10");
  EXPECT_TRUE(wb.handle->workbook().sheet(0).shared_formula_groups().empty());
  for (std::uint32_t row = 1; row <= 4U; ++row) {
    EXPECT_FALSE(IsMember(wb, row, 2)) << row;
  }
  EXPECT_EQ(NumberAt(wb, 4, 2), 40.0);
}

TEST(FormulonCApiCellBlock, AFullSpanOfMixedFormulasConstantsOrBlanksClearsTheMark) {
  const std::vector<std::vector<fm_cell_entry_t>> blocks = {
      ColumnOfFormulas("=A2*10", "=A3*10", "=A4*11", "=A5*10"),
      {F("=A2*10"), N(7.0), F("=A4*10"), F("=A5*10")},
      {F("=A2*10"), Blank(), F("=A4*10"), F("=A5*10")},
      {N(1.0), N(2.0), N(3.0), N(4.0)},
  };
  for (std::size_t i = 0; i < blocks.size(); ++i) {
    WorkbookGuard wb;
    BuildTable(wb);
    ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 1, 2, "=A2*10"), 0);
    ASSERT_EQ(Mark(wb), "A2*10");
    ASSERT_EQ(Block(wb, kColumnC, blocks[i]), 0) << i << fm_get_last_error_message();
    EXPECT_EQ(Mark(wb), "") << i;
    for (std::uint32_t row = 1; row <= 4U; ++row) {
      EXPECT_FALSE(IsMember(wb, row, 2)) << i << " " << row;
    }
  }
}

TEST(FormulonCApiCellBlock, APartialSpanKeepsTheMarkAndTheGroupOfTheUntouchedCells) {
  WorkbookGuard wb;
  BuildTable(wb);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 1, 2, "=A2*10"), 0);
  const fm_cell_rect_t top{1, 2, 2, 2};
  ASSERT_EQ(Block(wb, top, {F("=A2*3"), F("=A3*3")}), 0) << fm_get_last_error_message();
  EXPECT_EQ(Mark(wb), "A2*10");
  EXPECT_EQ(ColumnC(wb), "=A2*3|=A3*3|=A4*10|=A5*10");
  EXPECT_FALSE(IsMember(wb, 1, 2));
  EXPECT_FALSE(IsMember(wb, 2, 2));
  EXPECT_TRUE(IsMember(wb, 3, 2));
  EXPECT_TRUE(IsMember(wb, 4, 2));
}

TEST(FormulonCApiCellBlock, TheTotalsRowDoesNotCountAgainstTheSpan) {
  WorkbookGuard wb;
  BuildTable(wb, /*totals=*/true);
  const fm_cell_rect_t with_totals{1, 2, 5, 2};
  ASSERT_EQ(Block(wb, with_totals, {F("=A2*10"), F("=A3*10"), F("=A4*10"), F("=A5*10"), F("=SUM(C2:C5)")}), 0)
      << fm_get_last_error_message();
  EXPECT_EQ(Mark(wb), "A2*10");
  EXPECT_EQ(ColumnC(wb), "=A2*10|=A3*10|=A4*10|=A5*10");
}

TEST(FormulonCApiCellBlock, ABlockReachingPastTheTableGrowsItAndDecidesTheCoveredColumn) {
  WorkbookGuard wb;
  BuildTable(wb);
  // Over the table's last column and two columns past it: the table grows to the block's last column.
  const fm_cell_rect_t beside{1, 2, 4, 4};
  ASSERT_EQ(Block(wb, beside,
                  {F("=A2*10"), N(1.0), N(5.0), F("=A3*10"), N(2.0), N(6.0), F("=A4*10"), N(3.0), N(7.0), F("=A5*10"),
                   N(4.0), N(8.0)}),
            0)
      << fm_get_last_error_message();
  EXPECT_EQ(wb.handle->workbook().tables()[0].ref, "A1:E5");
  EXPECT_EQ(Mark(wb), "A2*10");
  EXPECT_EQ(NumberAt(wb, 3, 3), 3.0);
}

// A formula that is the block's only cell among its column's data rows is entered as a single entry.
TEST(FormulonCApiCellBlock, AColumnsOnlyBlockCellFillsLikeASingleEntry) {
  WorkbookGuard wb;
  BuildTable(wb);
  const fm_cell_rect_t row3{2, 1, 2, 2};
  ASSERT_EQ(Block(wb, row3, {N(9.0), F("=A3*10")}), 0) << fm_get_last_error_message();
  EXPECT_EQ(ColumnC(wb), "=A2*10|=A3*10|=A4*10|=A5*10");
  EXPECT_EQ(Mark(wb), "A2*10");
  EXPECT_EQ(NumberAt(wb, 2, 1), 9.0);
  EXPECT_EQ(NumberAt(wb, 4, 2), 40.0);
}

TEST(FormulonCApiCellBlock, AColumnsOnlyBlockCellRewritesAMarkedColumn) {
  WorkbookGuard wb;
  BuildTable(wb);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 1, 2, "=A2*10"), 0);
  const fm_cell_rect_t cell{2, 2, 2, 2};
  ASSERT_EQ(Block(wb, cell, {F("=B3*20")}), 0) << fm_get_last_error_message();
  EXPECT_EQ(ColumnC(wb), "=B2*20|=B3*20|=B4*20|=B5*20");
  EXPECT_EQ(Mark(wb), "B2*20");
}

TEST(FormulonCApiCellBlock, TwoCellsOfAColumnNeverFill) {
  WorkbookGuard formulas;
  BuildTable(formulas);
  const fm_cell_rect_t top{1, 2, 2, 2};
  ASSERT_EQ(Block(formulas, top, {F("=A2*10"), F("=A3*10")}), 0);
  EXPECT_EQ(ColumnC(formulas), "=A2*10|=A3*10||");
  EXPECT_EQ(Mark(formulas), "");

  WorkbookGuard mixed;
  BuildTable(mixed);
  ASSERT_EQ(Block(mixed, top, {N(5.0), F("=A3*10")}), 0);
  EXPECT_EQ(ColumnC(mixed), "|=A3*10||");
  EXPECT_EQ(Mark(mixed), "");
}

TEST(FormulonCApiCellBlock, HeaderCellsAreWrittenLastSoARenameRewritesTheBlocksFormulas) {
  WorkbookGuard wb;
  BuildTable(wb);
  const fm_cell_rect_t rect{0, 1, 1, 2};
  ASSERT_EQ(Block(wb, rect, {S("x"), S("c"), N(5.0), F("=[@b]*2")}), 0) << fm_get_last_error_message();
  EXPECT_EQ(wb.handle->workbook().tables()[0].columns[1].name, "x");
  for (std::uint32_t row = 1; row <= 4U; ++row) {
    const std::string formula = FormulaAt(wb, row, 2);
    EXPECT_NE(formula.find("[x]"), std::string::npos) << formula;
    EXPECT_EQ(formula.find("[b]"), std::string::npos) << formula;
  }
  EXPECT_EQ(NumberAt(wb, 1, 2), 10.0);
}

// Headers are written left to right, each by the single-write rule: `b` over the first header renames its right-hand
// collider, which the second value then overwrites.
TEST(FormulonCApiCellBlock, HeadersAreWrittenLeftToRightByTheSingleWriteRuleAndAFormulaLeavesZero) {
  WorkbookGuard collide;
  BuildTable(collide);
  const fm_cell_rect_t headers{0, 0, 0, 1};
  ASSERT_EQ(Block(collide, headers, {S("b"), S("x")}), 0) << fm_get_last_error_message();
  const auto& columns = collide.handle->workbook().tables()[0].columns;
  EXPECT_EQ(columns[0].name, "b");
  EXPECT_EQ(columns[1].name, "x");

  WorkbookGuard zero;
  BuildTable(zero);
  ASSERT_EQ(Block(zero, headers, {F("=1+1"), S("b")}), 0) << fm_get_last_error_message();
  EXPECT_EQ(zero.handle->workbook().tables()[0].columns[0].name, "0");
}

TEST(FormulonCApiCellBlock, ASingleSetFormulaStillFills) {
  WorkbookGuard wb;
  BuildTable(wb);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 2, 2, "=A3*10"), 0);
  EXPECT_EQ(ColumnC(wb), "=A2*10|=A3*10|=A4*10|=A5*10");
  EXPECT_EQ(Mark(wb), "A2*10");
}

// ---------------------------------------------------------------------------
// Refusals
// ---------------------------------------------------------------------------

TEST(FormulonCApiCellBlock, ArgumentRefusalsFollowTheDocumentedOrder) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  const fm_cell_rect_t rect{0, 0, 0, 0};
  const fm_cell_entry_t cell = N(1.0);
  EXPECT_EQ(fm_sheet_set_cell_block(nullptr, 0, &rect, &cell, 1), kBindingNullPointer);
  EXPECT_EQ(fm_sheet_set_cell_block(wb.handle, 0, nullptr, &cell, 1), kBindingNullPointer);
  EXPECT_EQ(fm_sheet_set_cell_block(wb.handle, 0, &rect, nullptr, 1), kBindingNullPointer);

  const fm_cell_rect_t inverted{3, 0, 1, 0};
  EXPECT_EQ(fm_sheet_set_cell_block(wb.handle, 9, &inverted, &cell, 1), kSheetIndexOutOfRange);
  EXPECT_EQ(fm_sheet_set_cell_block(wb.handle, 0, &inverted, &cell, 1), kInvalidArgument);
  const fm_cell_rect_t past{0, 0, 1048576U, 0};
  EXPECT_EQ(fm_sheet_set_cell_block(wb.handle, 0, &past, &cell, 1), kInvalidArgument);
  const fm_cell_rect_t two{0, 0, 0, 1};
  EXPECT_EQ(fm_sheet_set_cell_block(wb.handle, 0, &two, &cell, 1), kInvalidArgument);
  EXPECT_EQ(fm_sheet_set_cell_block(wb.handle, 0, &two, &cell, 3), kInvalidArgument);
  const fm_cell_rect_t huge{0, 0, 3999, 2500};
  const std::size_t area = 4000U * 2501U;
  EXPECT_EQ(fm_sheet_set_cell_block(wb.handle, 0, &huge, &cell, area), kResourceLimit);
  EXPECT_TRUE(IsBlankAt(wb, 0, 0));
}

TEST(FormulonCApiCellBlock, EachCellRefusalReturnsItsSetterCodeAndNamesTheCell) {
  const std::string too_long(32768U, 'a');
  struct Case {
    fm_cell_entry_t entry;
    fm_status_t code;
  };
  fm_cell_entry_t bad_error = Kind(FM_VALUE_KIND_ERROR);
  bad_error.value.u.error_code = 99;
  fm_cell_entry_t picture = Kind(FM_VALUE_KIND_PICTURE);
  picture.value.u.picture_id = 12345U;
  fm_cell_entry_t formula_with_date = F("=1+1");
  formula_with_date.date_format = FM_CELL_DATE_FORMAT_DATE;
  fm_cell_entry_t text_with_date = S("t");
  text_with_date.date_format = FM_CELL_DATE_FORMAT_DATE;
  const Case cases[] = {
      {N(std::nan("")), kInvalidArgument},
      {bad_error, kInvalidArgument},
      {Kind(FM_VALUE_KIND_ARRAY), kInvalidArgument},
      {S(nullptr), kBindingNullPointer},
      {S(too_long.c_str()), kInvalidArgument},
      {S("\xff"), kUtf8Error},
      {N(1.0, 4), kInvalidArgument},
      {N(1.0, -1), kInvalidArgument},
      {text_with_date, kInvalidArgument},
      {formula_with_date, kInvalidArgument},
      {picture, kNotFound},
  };
  for (const Case& c : cases) {
    WorkbookGuard wb;
    ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
    const fm_cell_rect_t rect{2, 1, 2, 2};
    EXPECT_EQ(Block(wb, rect, {N(1.0), c.entry}), c.code) << fm_get_last_error_message();
    EXPECT_TRUE(ContextNames(2, 2)) << fm_get_last_error_context();
    EXPECT_TRUE(IsBlankAt(wb, 2, 1));
  }
}

TEST(FormulonCApiCellBlock, AFormulaRefusalNamesTheCellAndWritesNothing) {
  WorkbookGuard wb;
  BuildTable(wb);
  EXPECT_NE(Block(wb, kColumnC, ColumnOfFormulas("=A2*10", "=A3*10", "=A4*10", "=1+")), 0);
  EXPECT_TRUE(ContextNames(4, 2)) << fm_get_last_error_context();
  EXPECT_EQ(ColumnC(wb), "|||");
  EXPECT_EQ(Mark(wb), "");
}

TEST(FormulonCApiCellBlock, ARefusalOnTheLastCellWritesNothing) {
  WorkbookGuard wb;
  BuildTable(wb);
  EXPECT_EQ(Block(wb, kColumnC, {F("=A2*10"), N(2.0), S("t"), N(std::nan(""))}), kInvalidArgument);
  EXPECT_TRUE(ContextNames(4, 2)) << fm_get_last_error_context();
  EXPECT_EQ(ColumnC(wb), "|||");
  EXPECT_TRUE(IsBlankAt(wb, 2, 2));
  EXPECT_EQ(Mark(wb), "");
}

TEST(FormulonCApiCellBlock, TheFirstRefusingCellInRowMajorOrderIsReported) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  const fm_cell_rect_t rect{0, 0, 1, 1};
  fm_cell_entry_t bad_error = Kind(FM_VALUE_KIND_ERROR);
  bad_error.value.u.error_code = 99;
  EXPECT_EQ(Block(wb, rect, {N(1.0), bad_error, N(std::nan("")), N(2.0)}), kInvalidArgument);
  EXPECT_TRUE(ContextNames(0, 1)) << fm_get_last_error_context();
}

TEST(FormulonCApiCellBlock, AnEmptyFormulaReturnsWhatSetFormulaReturnsForIt) {
  WorkbookGuard single;
  ASSERT_EQ(fm_workbook_create_default(&single.handle), 0);
  const fm_status_t expected = fm_sheet_set_formula(single.handle, 0, 0, 0, "");
  WorkbookGuard block;
  ASSERT_EQ(fm_workbook_create_default(&block.handle), 0);
  const fm_cell_rect_t rect{0, 0, 0, 0};
  EXPECT_EQ(Block(block, rect, {F("")}), expected);
}

TEST(FormulonCApiCellBlock, ADataTableCellRefusesTheBlockBeforeAnyCellCheck) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 0, 1, 3.0), 0);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 1, 1, "=B1*B1"), 0);
  for (std::uint32_t i = 0; i < 3U; ++i) {
    ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 2 + i, 0, static_cast<double>(i + 1U)), 0);
  }
  fm_data_table_t spec = FM_STRUCT_INIT(fm_data_table_t);
  spec.rect = {2, 1, 4, 1};
  spec.has_column_input = 1;
  spec.column_input_col = 1;
  ASSERT_EQ(fm_sheet_add_data_table(wb.handle, 0, &spec, nullptr), 0);
  const fm_cell_rect_t rect{1, 0, 2, 1};
  EXPECT_EQ(Block(wb, rect, {N(7.0), N(8.0), N(std::nan("")), N(9.0)}), kPreconditionFailed);
  EXPECT_TRUE(ContextNames(2, 1)) << fm_get_last_error_context();
  EXPECT_TRUE(IsBlankAt(wb, 1, 0));
  EXPECT_EQ(FormulaAt(wb, 1, 1), "=B1*B1");
}

TEST(FormulonCApiCellBlock, AnArrayMemberWhoseAnchorIsOutsideRefusesTheBlock) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  const fm_cell_rect_t array{0, 0, 1, 0};
  ASSERT_EQ(fm_sheet_set_array_formula(wb.handle, 0, &array, "=1+1"), 0);
  ASSERT_EQ(fm_workbook_recalc(wb.handle), 0);
  const fm_cell_rect_t rect{1, 0, 1, 1};
  EXPECT_EQ(Block(wb, rect, {N(1.0), N(2.0)}), kPreconditionFailed);
  EXPECT_TRUE(ContextNames(1, 0)) << fm_get_last_error_context();
  EXPECT_TRUE(IsBlankAt(wb, 1, 1));
  std::int32_t present = 0;
  fm_array_formula_info_t info = FM_STRUCT_INIT(fm_array_formula_info_t);
  ASSERT_EQ(fm_sheet_get_array_formula(wb.handle, 0, 1, 0, &present, &info), 0);
  EXPECT_EQ(present, 1);
}

TEST(FormulonCApiCellBlock, AnArrayAnchorInsideTheBlockReplacesItsBlock) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  const fm_cell_rect_t array{1, 1, 2, 1};
  ASSERT_EQ(fm_sheet_set_array_formula(wb.handle, 0, &array, "=1+1"), 0);
  const fm_cell_rect_t rect{1, 0, 3, 2};
  std::vector<fm_cell_entry_t> cells;
  for (int i = 0; i < 9; ++i) {
    cells.push_back(N(static_cast<double>(i + 1)));
  }
  ASSERT_EQ(Block(wb, rect, cells), 0) << fm_get_last_error_message();
  std::int32_t present = 1;
  fm_array_formula_info_t info = FM_STRUCT_INIT(fm_array_formula_info_t);
  ASSERT_EQ(fm_sheet_get_array_formula(wb.handle, 0, 1, 1, &present, &info), 0);
  EXPECT_EQ(present, 0);
  EXPECT_EQ(NumberAt(wb, 1, 1), 2.0);
  EXPECT_EQ(NumberAt(wb, 2, 1), 5.0);
}

// ---------------------------------------------------------------------------
// Dates, calculation
// ---------------------------------------------------------------------------

TEST(FormulonCApiCellBlock, ADateFormatIsTakenByAGeneralCellAndReadByALaterFormula) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  const fm_cell_rect_t row{0, 0, 0, 3};
  ASSERT_EQ(Block(wb, row,
                  {N(45000.0, FM_CELL_DATE_FORMAT_DATE), F("=A1+1"), N(45000.5, FM_CELL_DATE_FORMAT_DATE_TIME),
                   N(0.5, FM_CELL_DATE_FORMAT_TIME)}),
            0)
      << fm_get_last_error_message();
  EXPECT_EQ(NumFmtAt(wb, 0, 0), 14);
  EXPECT_EQ(NumFmtAt(wb, 0, 1), 14);
  EXPECT_EQ(NumFmtAt(wb, 0, 2), 22);
  EXPECT_EQ(NumFmtAt(wb, 0, 3), 21);
  EXPECT_EQ(NumberAt(wb, 0, 1), 45001.0);

  // A cell that no longer shows General keeps its format.
  const fm_cell_rect_t first{0, 0, 0, 0};
  ASSERT_EQ(Block(wb, first, {N(2.0, FM_CELL_DATE_FORMAT_DATE_TIME)}), 0);
  EXPECT_EQ(NumFmtAt(wb, 0, 0), 14);
}

TEST(FormulonCApiCellBlock, ACycleBetweenTwoCellsOfTheBlockReportsAsTheSingleEntriesDo) {
  WorkbookGuard single;
  ASSERT_EQ(fm_workbook_create_default(&single.handle), 0);
  ASSERT_EQ(fm_sheet_set_formula(single.handle, 0, 0, 0, "=B1+1"), 0);
  const fm_status_t expected = fm_sheet_set_formula(single.handle, 0, 0, 1, "=A1+1");

  WorkbookGuard block;
  ASSERT_EQ(fm_workbook_create_default(&block.handle), 0);
  const fm_cell_rect_t row{0, 0, 0, 1};
  EXPECT_EQ(Block(block, row, {F("=B1+1"), F("=A1+1")}), expected);
  EXPECT_EQ(FormulaAt(block, 0, 0), "=B1+1");
  EXPECT_EQ(FormulaAt(block, 0, 1), "=A1+1");
}

TEST(FormulonCApiCellBlock, ManualCalculationEvaluatesEachBlockFormulaOnce) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  ASSERT_EQ(fm_workbook_set_calc_mode(wb.handle, FM_CALC_MODE_MANUAL), 0);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 0, 0, 2.0), 0);
  const fm_cell_rect_t column{0, 1, 1, 1};
  ASSERT_EQ(Block(wb, column, {F("=A1*10"), F("=A1*20")}), 0) << fm_get_last_error_message();
  EXPECT_EQ(NumberAt(wb, 0, 1), 20.0);
  EXPECT_EQ(NumberAt(wb, 1, 1), 40.0);
}

TEST(FormulonCApiCellBlock, AnEditBatchAdmitsTheBlockAndCalculatesAtItsEnd) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  ASSERT_EQ(fm_workbook_begin_edit_batch(wb.handle), 0);
  const fm_cell_rect_t column{0, 0, 2, 0};
  ASSERT_EQ(Block(wb, column, {N(2.0), F("=A1*10"), F("=A2+1")}), 0) << fm_get_last_error_message();
  ASSERT_EQ(fm_workbook_end_edit_batch(wb.handle), 0) << fm_get_last_error_message();
  EXPECT_EQ(NumberAt(wb, 1, 0), 20.0);
  EXPECT_EQ(NumberAt(wb, 2, 0), 21.0);
}

}  // namespace
