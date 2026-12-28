// PIVOTBY tests grouped by output layout and argument surface.

#include <array>
#include <cstdint>
#include <string>
#include <string_view>
#include <vector>

#include "builtins_pivotby_test_helpers.h"
#include "excel_profile.h"
#include "groupby_pivotby_excel_parity_helpers.h"
#include "util/test_log_recorder.h"

namespace formulon {
namespace eval {
namespace {
using namespace pivotby_test_helpers;

TEST(PivotBy, BasicTwoByTwoLambdaAggregatorSum) {
  // Row groups: A, B. Col groups: X, Y.
  // Body: (A,X)=1, (A,Y)=2, (B,X)=3, (B,Y)=4.
  // The default field_headers detects the text header row and does not show
  // it, so the corner is blank; row_total_depth=1, col_total_depth=1:
  //   col-key row, 2 body rows, then bottom grand-total row.
  const Value v = EvalSrc(
      "=PIVOTBY({\"R\";\"A\";\"A\";\"B\";\"B\"}, {\"C\";\"X\";\"Y\";\"X\";\"Y\"},"
      "         {\"V\";1;2;3;4}, LAMBDA(v, SUM(v)))");
  ASSERT_TRUE(v.is_array()) << v.debug_to_string();
  // Layout: header row + 2 body rows + bottom grand-total row = 4 rows.
  // Cols: row label + 2 col keys + grand-total = 4 cols.
  EXPECT_EQ(v.as_array_rows(), 4U);
  EXPECT_EQ(v.as_array_cols(), 4U);
  // Col-key row: [blank, "X", "Y", "合計"].
  EXPECT_TRUE(IsPlaceholder(Cell(v, 0, 0)));
  EXPECT_EQ(std::string(Cell(v, 0, 1).as_text()), "X");
  EXPECT_EQ(std::string(Cell(v, 0, 2).as_text()), "Y");
  EXPECT_EQ(std::string(Cell(v, 0, 3).as_text()), "合計");
  // A row: [A, 1, 2, 3].
  EXPECT_EQ(std::string(Cell(v, 1, 0).as_text()), "A");
  EXPECT_EQ(Cell(v, 1, 1).as_number(), 1.0);
  EXPECT_EQ(Cell(v, 1, 2).as_number(), 2.0);
  EXPECT_EQ(Cell(v, 1, 3).as_number(), 3.0);
  // B row: [B, 3, 4, 7].
  EXPECT_EQ(std::string(Cell(v, 2, 0).as_text()), "B");
  EXPECT_EQ(Cell(v, 2, 1).as_number(), 3.0);
  EXPECT_EQ(Cell(v, 2, 2).as_number(), 4.0);
  EXPECT_EQ(Cell(v, 2, 3).as_number(), 7.0);
  // Bottom grand total row: ["合計", X-total=4, Y-total=6, total=10].
  EXPECT_EQ(std::string(Cell(v, 3, 0).as_text()), "合計");
  EXPECT_EQ(Cell(v, 3, 1).as_number(), 4.0);
  EXPECT_EQ(Cell(v, 3, 2).as_number(), 6.0);
  EXPECT_EQ(Cell(v, 3, 3).as_number(), 10.0);
}

TEST(PivotBy, BodyPastTheArrayCellCapIsNumErrorWithoutBuildingIt) {
  // 20000 row groups x 20000 column groups is far past the derived-array cap.
  const Value v = EvalSrc("=PIVOTBY(SEQUENCE(20000), SEQUENCE(20000), SEQUENCE(20000), LAMBDA(v, SUM(v)), 0)");
  ASSERT_TRUE(v.is_error()) << v.debug_to_string();
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(PivotBy, BadSortOrderOutranksTheArrayCellCap) {
  const Value v = EvalSrc("=PIVOTBY(SEQUENCE(20000), SEQUENCE(20000), SEQUENCE(20000), LAMBDA(v, SUM(v)), 0, 1, 5)");
  ASSERT_TRUE(v.is_error()) << v.debug_to_string();
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(PivotBy, FieldHeadersZeroNoHeaders) {
  // No header row in the inputs and no row_fields header label emitted,
  // but the col-axis label row (which carries the pivot's column keys)
  // still renders with a blank corner cell -- Mac Excel always shows it,
  // independent of field_headers.
  const Value v = EvalSrc(
      "=PIVOTBY({\"A\";\"A\";\"B\";\"B\"}, {\"X\";\"Y\";\"X\";\"Y\"},"
      "         {1;2;3;4}, SUM, 0, 0,, 0)");
  ASSERT_TRUE(v.is_array()) << v.debug_to_string();
  // Row 0 is the col-axis label row; its corner cell is blank.
  EXPECT_TRUE(IsPlaceholder(Cell(v, 0, 0)));
  // First body row (row 1) carries the row key.
  EXPECT_EQ(std::string(Cell(v, 1, 0).as_text()), "A");
}

TEST(PivotBy, ZeroFieldHeadersAndZeroColTotalDepthStillEmitsColAxisRow) {
  const Value v = EvalSrc("=PIVOTBY({\"A\";\"B\"}, {\"X\";\"Y\"}, {1;2}, SUM, 0, 0, , 0)");
  ASSERT_TRUE(v.is_array()) << v.debug_to_string();
  EXPECT_EQ(v.as_array_rows(), 3U);
  EXPECT_EQ(v.as_array_cols(), 3U);
  // Row 0: blank corner, "X", "Y".
  EXPECT_TRUE(IsPlaceholder(Cell(v, 0, 0)));
  EXPECT_EQ(std::string(Cell(v, 0, 1).as_text()), "X");
  EXPECT_EQ(std::string(Cell(v, 0, 2).as_text()), "Y");
  // Row 1: "A", 1, blank (no B/X data point).
  EXPECT_EQ(std::string(Cell(v, 1, 0).as_text()), "A");
  EXPECT_EQ(Cell(v, 1, 1).as_number(), 1.0);
  EXPECT_TRUE(IsPlaceholder(Cell(v, 1, 2)));
  // Row 2: "B", blank (no A/Y data point), 2.
  EXPECT_EQ(std::string(Cell(v, 2, 0).as_text()), "B");
  EXPECT_TRUE(IsPlaceholder(Cell(v, 2, 1)));
  EXPECT_EQ(Cell(v, 2, 2).as_number(), 2.0);
}

TEST(PivotBy, ZeroFieldHeadersAndZeroColTotalDepthLambdaAggregator) {
  // LAMBDA-form counterpart of the case above (oracle case
  // `pivotby_lambda_sum`); same shape as the bare-name case.
  const Value v = EvalSrc("=PIVOTBY({\"A\";\"B\"}, {\"X\";\"Y\"}, {1;2}, LAMBDA(v, SUM(v)), 0, 0, , 0)");
  ASSERT_TRUE(v.is_array()) << v.debug_to_string();
  EXPECT_EQ(v.as_array_rows(), 3U);
  EXPECT_EQ(v.as_array_cols(), 3U);
  EXPECT_TRUE(IsPlaceholder(Cell(v, 0, 0)));
  EXPECT_EQ(std::string(Cell(v, 0, 1).as_text()), "X");
  EXPECT_EQ(std::string(Cell(v, 0, 2).as_text()), "Y");
  EXPECT_EQ(std::string(Cell(v, 1, 0).as_text()), "A");
  EXPECT_EQ(Cell(v, 1, 1).as_number(), 1.0);
  EXPECT_TRUE(IsPlaceholder(Cell(v, 1, 2)));
  EXPECT_EQ(std::string(Cell(v, 2, 0).as_text()), "B");
  EXPECT_TRUE(IsPlaceholder(Cell(v, 2, 1)));
  EXPECT_EQ(Cell(v, 2, 2).as_number(), 2.0);
}

TEST(PivotBy, FieldHeadersOneConsumesInputHeadersWithoutShowingThem) {
  // Inputs have a header row; the output shows none, so the corner is blank.
  const Value v = EvalSrc(
      "=PIVOTBY({\"Row\";\"A\";\"A\";\"B\";\"B\"}, {\"Col\";\"X\";\"Y\";\"X\";\"Y\"},"
      "         {\"V\";1;2;3;4}, SUM, 1, 0,, 0)");
  ASSERT_TRUE(v.is_array()) << v.debug_to_string();
  EXPECT_TRUE(IsPlaceholder(Cell(v, 0, 0)));
  EXPECT_EQ(std::string(Cell(v, 0, 1).as_text()), "X");
  EXPECT_EQ(std::string(Cell(v, 0, 2).as_text()), "Y");
}

TEST(PivotBy, FieldHeadersTwoSynthesizesDefaults) {
  // Inputs have no header row; output emits generated labels, with the
  // col-field label on top and the row-field and value labels above the body.
  const Value v = EvalSrc("=PIVOTBY({\"A\";\"B\"}, {\"X\";\"Y\"}, {1;2}, SUM, 2, 0,, 0)");
  ASSERT_TRUE(v.is_array()) << v.debug_to_string();
  EXPECT_EQ(std::string(Cell(v, 0, 1).as_text()), "列フィールド 1");
  EXPECT_EQ(std::string(Cell(v, 2, 0).as_text()), "行フィールド 1");
  EXPECT_EQ(std::string(Cell(v, 2, 1).as_text()), "値 1");
}

TEST(PivotByProfile, GeneratedLabelsFollowWorkbookProfile) {
  struct ProfileCase {
    ExcelProfile profile;
    const char* id;
    const char* row_field;
    const char* column_field;
    const char* value;
    const char* grand_total;
    const char* hierarchy_grand_total;
  };
  constexpr std::array<ProfileCase, 4> profiles = {{
      {mac_365_ja_jp_profile(), "mac-365-ja_JP", "行フィールド 1", "列フィールド 1", "値 1", "合計", "総計"},
      {win_365_ja_jp_profile(), "win-365-ja_JP", "行フィールド 1", "列フィールド 1", "値 1", "合計", "総計"},
      {mac_365_en_us_profile(), "mac-365-en_US", "Row Field 1", "Column Field 1", "Value 1", "Total", "Grand Total"},
      {win_365_en_us_profile(), "win-365-en_US", "Row Field 1", "Column Field 1", "Value 1", "Total", "Grand Total"},
  }};
  for (const ProfileCase& test_case : profiles) {
    SCOPED_TRACE(test_case.id);
    const Value v = EvalSrcWithProfile(
        "=PIVOTBY({\"A\",\"x\";\"A\",\"y\";\"B\",\"x\"},{\"X\";\"Y\";\"X\"},"
        "{10;20;30},SUM,2,2,,1)",
        test_case.profile);
    ASSERT_TRUE(v.is_array()) << v.debug_to_string();
    ASSERT_EQ(v.as_array_rows(), 9U);
    ASSERT_EQ(v.as_array_cols(), 5U);
    EXPECT_EQ(std::string(Cell(v, 0, 2).as_text()), test_case.column_field);
    EXPECT_EQ(std::string(Cell(v, 1, 4).as_text()), test_case.grand_total);
    EXPECT_EQ(std::string(Cell(v, 2, 0).as_text()), test_case.row_field);
    EXPECT_EQ(std::string(Cell(v, 2, 2).as_text()), test_case.value);
    EXPECT_EQ(std::string(Cell(v, 8, 0).as_text()), test_case.hierarchy_grand_total);
  }
}

TEST(PivotBy, FieldHeadersThreeBothInputsHaveAndOutputEmits) {
  const Value v = EvalSrc(
      "=PIVOTBY({\"R\";\"A\";\"B\"}, {\"C\";\"X\";\"Y\"},"
      "         {\"V\";1;2}, SUM, 3, 0,, 0)");
  ASSERT_TRUE(v.is_array()) << v.debug_to_string();
  EXPECT_EQ(std::string(Cell(v, 0, 1).as_text()), "C");
  EXPECT_EQ(std::string(Cell(v, 2, 0).as_text()), "R");
  EXPECT_EQ(std::string(Cell(v, 2, 1).as_text()), "V");
}

TEST(PivotBy, FieldHeadersOutOfRangeYieldsValueError) {
  const Value v = EvalSrc("=PIVOTBY({\"A\"}, {\"X\"}, {1}, SUM, 5, 0,, 0)");
  ASSERT_TRUE(v.is_error()) << v.debug_to_string();
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(PivotBy, RowTotalDepthZeroNoColumnTotals) {
  // No "column totals" row anywhere.
  const Value v = EvalSrc(
      "=PIVOTBY({\"A\";\"A\";\"B\";\"B\"}, {\"X\";\"Y\";\"X\";\"Y\"},"
      "         {1;2;3;4}, SUM, 0, 0,, 0)");
  ASSERT_TRUE(v.is_array()) << v.debug_to_string();
  // Col-axis row + 2 body rows, no totals row.
  EXPECT_EQ(v.as_array_rows(), 3U);
}

TEST(PivotBy, RowTotalDepthPositiveOneColumnTotalsAtBottom) {
  const Value v = EvalSrc(
      "=PIVOTBY({\"A\";\"A\";\"B\";\"B\"}, {\"X\";\"Y\";\"X\";\"Y\"},"
      "         {1;2;3;4}, SUM, 0, 1,, 0)");
  ASSERT_TRUE(v.is_array()) << v.debug_to_string();
  EXPECT_EQ(v.as_array_rows(), 4U);
  // Last row is the totals row: ["合計", X-total=4, Y-total=6].
  EXPECT_EQ(std::string(Cell(v, 3, 0).as_text()), "合計");
  EXPECT_EQ(Cell(v, 3, 1).as_number(), 4.0);
  EXPECT_EQ(Cell(v, 3, 2).as_number(), 6.0);
}

TEST(PivotBy, RowTotalDepthNegativeOneColumnTotalsAtTop) {
  const Value v = EvalSrc(
      "=PIVOTBY({\"A\";\"A\";\"B\";\"B\"}, {\"X\";\"Y\";\"X\";\"Y\"},"
      "         {1;2;3;4}, SUM, 0, -1,, 0)");
  ASSERT_TRUE(v.is_array()) << v.debug_to_string();
  EXPECT_EQ(v.as_array_rows(), 4U);
  EXPECT_EQ(std::string(Cell(v, 1, 0).as_text()), "合計");
  EXPECT_EQ(Cell(v, 1, 1).as_number(), 4.0);
  EXPECT_EQ(Cell(v, 1, 2).as_number(), 6.0);
}

TEST(PivotBy, RowTotalDepthOutOfRangeYieldsValueError) {
  const Value v = EvalSrc("=PIVOTBY({\"A\"}, {\"X\"}, {1}, SUM, 0, 99,, 0)");
  ASSERT_TRUE(v.is_error()) << v.debug_to_string();
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(PivotBy, ColTotalDepthZeroNoRowTotals) {
  const Value v = EvalSrc(
      "=PIVOTBY({\"A\";\"A\";\"B\";\"B\"}, {\"X\";\"Y\";\"X\";\"Y\"},"
      "         {1;2;3;4}, SUM, 0, 0,, 0)");
  ASSERT_TRUE(v.is_array()) << v.debug_to_string();
  // No row-totals column.
  EXPECT_EQ(v.as_array_cols(), 3U);
}

TEST(PivotBy, ColTotalDepthPositiveOneRowTotalsOnRight) {
  const Value v = EvalSrc(
      "=PIVOTBY({\"A\";\"A\";\"B\";\"B\"}, {\"X\";\"Y\";\"X\";\"Y\"},"
      "         {1;2;3;4}, SUM, 0, 0,, 1)");
  ASSERT_TRUE(v.is_array()) << v.debug_to_string();
  EXPECT_EQ(v.as_array_cols(), 4U);
  // Last column on each body row is the row-total: A->3, B->7 (row 0 is
  // the col-axis label row).
  EXPECT_EQ(Cell(v, 1, 3).as_number(), 3.0);
  EXPECT_EQ(Cell(v, 2, 3).as_number(), 7.0);
}

TEST(PivotBy, ColTotalDepthNegativeOneRowTotalsOnLeft) {
  // col_total_depth=-1 => row totals appear immediately to the right of
  // the row label column.
  const Value v = EvalSrc(
      "=PIVOTBY({\"A\";\"A\";\"B\";\"B\"}, {\"X\";\"Y\";\"X\";\"Y\"},"
      "         {1;2;3;4}, SUM, 0, 0,, -1)");
  ASSERT_TRUE(v.is_array()) << v.debug_to_string();
  EXPECT_EQ(v.as_array_cols(), 4U);
  // Col layout: [row_label, row_total, X, Y]. Row 0 is the col-axis
  // label row; row 1 is the first body row (A).
  EXPECT_EQ(std::string(Cell(v, 1, 0).as_text()), "A");
  EXPECT_EQ(Cell(v, 1, 1).as_number(), 3.0);
  EXPECT_EQ(Cell(v, 1, 2).as_number(), 1.0);
  EXPECT_EQ(Cell(v, 1, 3).as_number(), 2.0);
}

TEST(PivotBy, ColTotalDepthOutOfRangeYieldsValueError) {
  const Value v = EvalSrc("=PIVOTBY({\"A\"}, {\"X\"}, {1}, SUM, 0, 0,, 99)");
  ASSERT_TRUE(v.is_error()) << v.debug_to_string();
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(PivotBy, OmittedRowSortOrderSortsKeysAscending) {
  // Row groups in input order: B, A, C. With the slot left out they come out
  // A, B, C. Row 0 is the col-axis label row.
  const Value v = EvalSrc(
      "=PIVOTBY({\"B\";\"A\";\"C\";\"A\"}, {\"X\";\"X\";\"X\";\"Y\"},"
      "         {1;2;3;4}, SUM, 0, 0,, 0)");
  ASSERT_TRUE(v.is_array()) << v.debug_to_string();
  EXPECT_EQ(std::string(Cell(v, 1, 0).as_text()), "A");
  EXPECT_EQ(std::string(Cell(v, 2, 0).as_text()), "B");
  EXPECT_EQ(std::string(Cell(v, 3, 0).as_text()), "C");
}

// A sort order numbers its axis's key columns first, then the value columns,
// which order the groups by their axis totals.
TEST(PivotBy, RowSortOrderPositiveAscendingByRowTotal) {
  // Row totals: A=2+4=6, B=1, C=3. Ascending row-total: B, C, A. Row 0 is
  // the col-axis label row.
  const Value v = EvalSrc(
      "=PIVOTBY({\"B\";\"A\";\"C\";\"A\"}, {\"X\";\"X\";\"X\";\"Y\"},"
      "         {1;2;3;4}, SUM, 0, 0, 2, 1)");
  ASSERT_TRUE(v.is_array()) << v.debug_to_string();
  EXPECT_EQ(std::string(Cell(v, 1, 0).as_text()), "B");
  EXPECT_EQ(std::string(Cell(v, 2, 0).as_text()), "C");
  EXPECT_EQ(std::string(Cell(v, 3, 0).as_text()), "A");
}

TEST(PivotBy, RowSortOrderNegativeDescendingByRowTotal) {
  // Row 0 is the col-axis label row.
  const Value v = EvalSrc(
      "=PIVOTBY({\"B\";\"A\";\"C\";\"A\"}, {\"X\";\"X\";\"X\";\"Y\"},"
      "         {1;2;3;4}, SUM, 0, 0, -2, 1)");
  ASSERT_TRUE(v.is_array()) << v.debug_to_string();
  EXPECT_EQ(std::string(Cell(v, 1, 0).as_text()), "A");
  EXPECT_EQ(std::string(Cell(v, 2, 0).as_text()), "C");
  EXPECT_EQ(std::string(Cell(v, 3, 0).as_text()), "B");
}

// A key-column vector sets each row key's direction; the first key stays
// outermost: x/b, x/a, y/b, y/a.
TEST(PivotBy, RowSortOrderVectorSetsKeyDirections) {
  const Value v = EvalSrc(
      "=PIVOTBY({\"x\",\"b\";\"y\",\"a\";\"x\",\"a\";\"y\",\"b\"}, {\"p\";\"q\";\"p\";\"q\"},"
      "         {1;2;3;4}, SUM, 0, 1, {1,-2})");
  ASSERT_TRUE(v.is_array()) << v.debug_to_string();
  ASSERT_EQ(v.as_array_rows(), 6U);
  const char* want[4][2] = {{"x", "b"}, {"x", "a"}, {"y", "b"}, {"y", "a"}};
  for (std::uint32_t r = 0; r < 4U; ++r) {
    EXPECT_EQ(std::string(Cell(v, r + 1U, 0).as_text()), want[r][0]) << r;
    EXPECT_EQ(std::string(Cell(v, r + 1U, 1).as_text()), want[r][1]) << r;
  }
}

TEST(PivotBy, RowSortOrderKeyColumnSortsTheKeys) {
  const Value v = EvalSrc("=PIVOTBY({\"b\";\"a\";\"c\";\"a\"}, {\"p\";\"q\";\"p\";\"q\"}, {1;5;3;4}, SUM, 0, 1, -1)");
  ASSERT_TRUE(v.is_array()) << v.debug_to_string();
  EXPECT_EQ(std::string(Cell(v, 1, 0).as_text()), "c");
  EXPECT_EQ(std::string(Cell(v, 2, 0).as_text()), "b");
  EXPECT_EQ(std::string(Cell(v, 3, 0).as_text()), "a");
}

TEST(PivotBy, SuppliedRowSortOrderZeroYieldsValueError) {
  const Value v = EvalSrc("=PIVOTBY({\"A\";\"B\"}, {\"X\";\"Y\"}, {1;2}, SUM, 0, 0, 0)");
  ASSERT_TRUE(v.is_error()) << v.debug_to_string();
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(PivotBy, SuppliedColSortOrderZeroYieldsValueError) {
  const Value v = EvalSrc("=PIVOTBY({\"A\";\"B\"}, {\"X\";\"Y\"}, {1;2}, SUM, 0, 0, , 1, 0)");
  ASSERT_TRUE(v.is_error()) << v.debug_to_string();
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(PivotBy, OmittedColSortOrderSortsKeysAscending) {
  // Col groups in input order: Y, X, Z; they come out X, Y, Z.
  const Value v = EvalSrc(
      "=PIVOTBY({\"A\";\"A\";\"A\";\"A\"}, {\"Y\";\"X\";\"Z\";\"X\"},"
      "         {1;2;3;4}, SUM, 0, 0,, 0)");
  ASSERT_TRUE(v.is_array()) << v.debug_to_string();
  // Col layout: row_label | X | Y | Z. Row 0 is the col-axis label row;
  // row 1 is the single "A" body row.
  EXPECT_EQ(Cell(v, 1, 1).as_number(), 6.0);  // X = 2+4
  EXPECT_EQ(Cell(v, 1, 2).as_number(), 1.0);  // Y
  EXPECT_EQ(Cell(v, 1, 3).as_number(), 3.0);  // Z
}

TEST(PivotBy, ColSortOrderPositiveAscendingByColTotal) {
  // Col totals: Y=1, X=6, Z=3. Ascending col-total: Y(1), Z(3), X(6).
  const Value v = EvalSrc(
      "=PIVOTBY({\"A\";\"A\";\"A\";\"A\"}, {\"Y\";\"X\";\"Z\";\"X\"},"
      "         {1;2;3;4}, SUM, 0, 1,, 0, 2)");
  ASSERT_TRUE(v.is_array()) << v.debug_to_string();
  // Layout: col-axis row (row 0, always emitted), the single "A" body
  // row (row 1), then the bottom totals row (row_total_depth=1, row 2).
  // col_total_depth=0 means no row-totals column. Cols sorted ascending:
  // row_label | Y | Z | X.
  EXPECT_EQ(Cell(v, 1, 1).as_number(), 1.0);  // Y
  EXPECT_EQ(Cell(v, 1, 2).as_number(), 3.0);  // Z
  EXPECT_EQ(Cell(v, 1, 3).as_number(), 6.0);  // X
}

TEST(PivotBy, ColSortOrderNegativeDescendingByColTotal) {
  // Descending: X(6), Z(3), Y(1). Row 0 is the col-axis label row.
  const Value v = EvalSrc(
      "=PIVOTBY({\"A\";\"A\";\"A\";\"A\"}, {\"Y\";\"X\";\"Z\";\"X\"},"
      "         {1;2;3;4}, SUM, 0, 1,, 0, -2)");
  ASSERT_TRUE(v.is_array()) << v.debug_to_string();
  EXPECT_EQ(Cell(v, 1, 1).as_number(), 6.0);  // X
  EXPECT_EQ(Cell(v, 1, 2).as_number(), 3.0);  // Z
  EXPECT_EQ(Cell(v, 1, 3).as_number(), 1.0);  // Y
}

TEST(PivotBy, FilterArrayBasicIncludeExclude) {
  // Mask drops the second row (B, X, 3); only A rows and (B, Y, 4) survive.
  const Value v = EvalSrc(
      "=PIVOTBY({\"A\";\"B\";\"A\";\"B\"}, {\"X\";\"X\";\"Y\";\"Y\"},"
      "         {1;3;2;4}, SUM, 0, 0,, 0,,"
      "         {TRUE;FALSE;TRUE;TRUE})");
  ASSERT_TRUE(v.is_array()) << v.debug_to_string();
  EXPECT_EQ(v.as_array_rows(), 3U);
  EXPECT_EQ(v.as_array_cols(), 3U);
  // (A, X) = 1, (A, Y) = 2, (B, Y) = 4. (B, X) row was masked out -> Blank.
  EXPECT_EQ(std::string(Cell(v, 1, 0).as_text()), "A");
  EXPECT_EQ(Cell(v, 1, 1).as_number(), 1.0);
  EXPECT_EQ(Cell(v, 1, 2).as_number(), 2.0);
  EXPECT_EQ(std::string(Cell(v, 2, 0).as_text()), "B");
  // (B, X) has no surviving rows -> Blank cell.
  EXPECT_TRUE(IsPlaceholder(Cell(v, 2, 1))) << Cell(v, 2, 1).debug_to_string();
  EXPECT_FALSE(Cell(v, 2, 1).blank_projects_to_zero());
  EXPECT_FALSE(Cell(v, 2, 1).blank_counts_for_counta());
  EXPECT_EQ(Cell(v, 2, 2).as_number(), 4.0);
}

TEST(PivotBy, FilterArrayLengthMismatchYieldsValueError) {
  const Value v = EvalSrc(
      "=PIVOTBY({\"A\";\"B\"}, {\"X\";\"Y\"}, {1;2}, SUM, 0, 0,, 0,,"
      "         {TRUE;FALSE;TRUE})");
  ASSERT_TRUE(v.is_error()) << v.debug_to_string();
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(PivotBy, FilterArrayAllExcludedYieldsValueError) {
  const Value v = EvalSrc(
      "=PIVOTBY({\"A\";\"B\"}, {\"X\";\"Y\"}, {1;2}, SUM, 0, 0,, 0,,"
      "         {FALSE;FALSE})");
  ASSERT_TRUE(v.is_error()) << v.debug_to_string();
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(PivotBy, PerCellErrorIsolation) {
  // The aggregator divides 1 by the cell sum. (A, X) sums to 0 -> #DIV/0!
  // for that cell only; (A, Y) and (B, Y) sums are non-zero and produce
  // valid numbers.
  const Value v = EvalSrc(
      "=PIVOTBY({\"A\";\"A\";\"B\"}, {\"X\";\"Y\";\"Y\"},"
      "         {0;5;4}, LAMBDA(v, 1/SUM(v)), 0, 0,, 0)");
  ASSERT_TRUE(v.is_array()) << v.debug_to_string();
  EXPECT_EQ(v.as_array_rows(), 3U);
  EXPECT_EQ(v.as_array_cols(), 3U);
  // (A, X) errored.
  ASSERT_TRUE(Cell(v, 1, 1).is_error());
  EXPECT_EQ(Cell(v, 1, 1).as_error(), ErrorCode::Div0);
  // (A, Y) = 1/5 = 0.2.
  EXPECT_EQ(Cell(v, 1, 2).as_number(), 0.2);
  // (B, X) is empty -> Blank, no aggregator call.
  EXPECT_TRUE(IsPlaceholder(Cell(v, 2, 1)));
  // (B, Y) = 1/4 = 0.25.
  EXPECT_EQ(Cell(v, 2, 2).as_number(), 0.25);
}

TEST(PivotBy, JapaneseFoldingAppliesToRowAndColKeys) {
  // Half-width "ｱ" (U+FF71) and full-width "ア" (U+30A2) fold to the same
  // key. The pivot collapses both rows into a single (row_group, col_group)
  // cell totalling 30. Same applies to the col-key axis, where two
  // half-width katakana col-keys also fold together.
  const Value v = EvalSrc(
      "=PIVOTBY({\"\xef\xbd\xb1\";\"\xe3\x82\xa2\"},"
      "         {\"\xef\xbd\xb6\";\"\xe3\x82\xab\"},"  // ｶ folds to カ
      "         {10;20}, SUM, 0, 0,, 0)");
  ASSERT_TRUE(v.is_array()) << v.debug_to_string();
  EXPECT_EQ(v.as_array_rows(), 2U);
  EXPECT_EQ(v.as_array_cols(), 2U);
  EXPECT_EQ(Cell(v, 1, 1).as_number(), 30.0);
}

TEST(PivotBy, RowSortOrderPastTheLastColumnYieldsValueError) {
  // One key column and one value column: 3 names no column.
  const Value v = EvalSrc("=PIVOTBY({\"A\";\"B\"}, {\"X\";\"Y\"}, {1;2}, SUM, 0, 0, 3, 0)");
  ASSERT_TRUE(v.is_error()) << v.debug_to_string();
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(PivotBy, ColSortOrderPastTheLastColumnYieldsValueError) {
  const Value v = EvalSrc("=PIVOTBY({\"A\";\"B\"}, {\"X\";\"Y\"}, {1;2}, SUM, 0, 0,, 0, -3)");
  ASSERT_TRUE(v.is_error()) << v.debug_to_string();
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(PivotBy, TooFewArgsYieldsValueError) {
  // Fewer than 4 args is grammatically invalid (PIVOTBY requires the
  // first 4: row_fields, col_fields, values, function).
  const Value v = EvalSrc("=PIVOTBY({\"A\"}, {\"X\"}, {1})");
  ASSERT_TRUE(v.is_error()) << v.debug_to_string();
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(PivotBy, OmittedDefaultsDetectHeaderRowAndSortKeysAscending) {
  const Value v = EvalSrc("=PIVOTBY({\"r\";\"x\";\"y\";\"x\"}, {\"c\";\"p\";\"q\";\"q\"}, {\"v\";1;2;3}, SUM)");
  ASSERT_TRUE(v.is_array()) << v.debug_to_string();
  EXPECT_EQ(v.as_array_rows(), 4U);
  EXPECT_EQ(v.as_array_cols(), 4U);
  EXPECT_TRUE(IsPlaceholder(Cell(v, 0, 0)));
  EXPECT_EQ(std::string(Cell(v, 0, 1).as_text()), "p");
  EXPECT_EQ(std::string(Cell(v, 0, 2).as_text()), "q");
  EXPECT_EQ(std::string(Cell(v, 1, 0).as_text()), "x");
  EXPECT_EQ(Cell(v, 1, 1).as_number(), 1.0);
  EXPECT_EQ(Cell(v, 1, 2).as_number(), 3.0);
  EXPECT_EQ(Cell(v, 1, 3).as_number(), 4.0);
  EXPECT_EQ(std::string(Cell(v, 2, 0).as_text()), "y");
  EXPECT_EQ(Cell(v, 3, 2).as_number(), 5.0);
  EXPECT_EQ(Cell(v, 3, 3).as_number(), 6.0);
}

TEST(PivotBy, SortOrdersOmittedSortBothAxesAscending) {
  const Value v = EvalSrc("=PIVOTBY({\"y\";\"x\";\"y\"}, {\"q\";\"p\";\"p\"}, {1;2;3}, SUM, 0, 0,, 0)");
  ASSERT_TRUE(v.is_array()) << v.debug_to_string();
  EXPECT_EQ(std::string(Cell(v, 0, 1).as_text()), "p");
  EXPECT_EQ(std::string(Cell(v, 0, 2).as_text()), "q");
  EXPECT_EQ(std::string(Cell(v, 1, 0).as_text()), "x");
  EXPECT_EQ(Cell(v, 1, 1).as_number(), 2.0);
  EXPECT_TRUE(IsPlaceholder(Cell(v, 1, 2)) || (Cell(v, 1, 2).is_text() && Cell(v, 1, 2).as_text().empty()));
  EXPECT_EQ(std::string(Cell(v, 2, 0).as_text()), "y");
  EXPECT_EQ(Cell(v, 2, 1).as_number(), 3.0);
  EXPECT_EQ(Cell(v, 2, 2).as_number(), 1.0);
}

using excel_parity::ExactCell;

// relative_to picks the rows a two-argument aggregator's second argument
// covers: column, row, grand, parent column or parent row total.
TEST(PivotByRelativeTo, TwoArgumentAggregatorsMatchExcel) {
  const std::vector<excel_parity::ExactCase> cases = {
      {"PIVOTBY({\"x\",\"p\";\"x\",\"q\";\"y\",\"p\";\"y\",\"q\";\"x\",\"p\"},{\"c\";\"d\";\"c\";\"c\";\"d\"},{1;2;3;4;"
       "5},PERCENTOF,0,2,,1,,,)",
       8,
       5,
       {ExactCell(""),
        ExactCell(""),
        ExactCell("c"),
        ExactCell("d"),
        ExactCell("合計"),
        ExactCell("x"),
        ExactCell("p"),
        ExactCell(0.125),
        ExactCell(0.7142857142857143),
        ExactCell(0.4),
        ExactCell("x"),
        ExactCell("q"),
        ExactCell(""),
        ExactCell(0.2857142857142857),
        ExactCell(0.13333333333333333),
        ExactCell("x"),
        ExactCell(""),
        ExactCell(0.125),
        ExactCell(1.0),
        ExactCell(0.5333333333333333),
        ExactCell("y"),
        ExactCell("p"),
        ExactCell(0.375),
        ExactCell(""),
        ExactCell(0.2),
        ExactCell("y"),
        ExactCell("q"),
        ExactCell(0.5),
        ExactCell(""),
        ExactCell(0.26666666666666666),
        ExactCell("y"),
        ExactCell(""),
        ExactCell(0.875),
        ExactCell(""),
        ExactCell(0.4666666666666667),
        ExactCell("総計"),
        ExactCell(""),
        ExactCell(1.0),
        ExactCell(1.0),
        ExactCell(1.0)}},
      {"PIVOTBY({\"x\",\"p\";\"x\",\"q\";\"y\",\"p\";\"y\",\"q\";\"x\",\"p\"},{\"c\";\"d\";\"c\";\"c\";\"d\"},{1;2;3;4;"
       "5},PERCENTOF,0,2,,1,,,0)",
       8,
       5,
       {ExactCell(""),
        ExactCell(""),
        ExactCell("c"),
        ExactCell("d"),
        ExactCell("合計"),
        ExactCell("x"),
        ExactCell("p"),
        ExactCell(0.125),
        ExactCell(0.7142857142857143),
        ExactCell(0.4),
        ExactCell("x"),
        ExactCell("q"),
        ExactCell(""),
        ExactCell(0.2857142857142857),
        ExactCell(0.13333333333333333),
        ExactCell("x"),
        ExactCell(""),
        ExactCell(0.125),
        ExactCell(1.0),
        ExactCell(0.5333333333333333),
        ExactCell("y"),
        ExactCell("p"),
        ExactCell(0.375),
        ExactCell(""),
        ExactCell(0.2),
        ExactCell("y"),
        ExactCell("q"),
        ExactCell(0.5),
        ExactCell(""),
        ExactCell(0.26666666666666666),
        ExactCell("y"),
        ExactCell(""),
        ExactCell(0.875),
        ExactCell(""),
        ExactCell(0.4666666666666667),
        ExactCell("総計"),
        ExactCell(""),
        ExactCell(1.0),
        ExactCell(1.0),
        ExactCell(1.0)}},
      {"PIVOTBY({\"x\",\"p\";\"x\",\"q\";\"y\",\"p\";\"y\",\"q\";\"x\",\"p\"},{\"c\";\"d\";\"c\";\"c\";\"d\"},{1;2;3;4;"
       "5},PERCENTOF,0,2,,1,,,1)",
       8,
       5,
       {ExactCell(""),
        ExactCell(""),
        ExactCell("c"),
        ExactCell("d"),
        ExactCell("合計"),
        ExactCell("x"),
        ExactCell("p"),
        ExactCell(0.16666666666666666),
        ExactCell(0.8333333333333334),
        ExactCell(1.0),
        ExactCell("x"),
        ExactCell("q"),
        ExactCell(""),
        ExactCell(1.0),
        ExactCell(1.0),
        ExactCell("x"),
        ExactCell(""),
        ExactCell(0.125),
        ExactCell(0.875),
        ExactCell(1.0),
        ExactCell("y"),
        ExactCell("p"),
        ExactCell(1.0),
        ExactCell(""),
        ExactCell(1.0),
        ExactCell("y"),
        ExactCell("q"),
        ExactCell(1.0),
        ExactCell(""),
        ExactCell(1.0),
        ExactCell("y"),
        ExactCell(""),
        ExactCell(1.0),
        ExactCell(""),
        ExactCell(1.0),
        ExactCell("総計"),
        ExactCell(""),
        ExactCell(0.5333333333333333),
        ExactCell(0.4666666666666667),
        ExactCell(1.0)}},
      {"PIVOTBY({\"x\",\"p\";\"x\",\"q\";\"y\",\"p\";\"y\",\"q\";\"x\",\"p\"},{\"c\";\"d\";\"c\";\"c\";\"d\"},{1;2;3;4;"
       "5},PERCENTOF,0,2,,1,,,2)",
       8,
       5,
       {ExactCell(""),
        ExactCell(""),
        ExactCell("c"),
        ExactCell("d"),
        ExactCell("合計"),
        ExactCell("x"),
        ExactCell("p"),
        ExactCell(0.06666666666666667),
        ExactCell(0.3333333333333333),
        ExactCell(0.4),
        ExactCell("x"),
        ExactCell("q"),
        ExactCell(""),
        ExactCell(0.13333333333333333),
        ExactCell(0.13333333333333333),
        ExactCell("x"),
        ExactCell(""),
        ExactCell(0.06666666666666667),
        ExactCell(0.4666666666666667),
        ExactCell(0.5333333333333333),
        ExactCell("y"),
        ExactCell("p"),
        ExactCell(0.2),
        ExactCell(""),
        ExactCell(0.2),
        ExactCell("y"),
        ExactCell("q"),
        ExactCell(0.26666666666666666),
        ExactCell(""),
        ExactCell(0.26666666666666666),
        ExactCell("y"),
        ExactCell(""),
        ExactCell(0.4666666666666667),
        ExactCell(""),
        ExactCell(0.4666666666666667),
        ExactCell("総計"),
        ExactCell(""),
        ExactCell(0.5333333333333333),
        ExactCell(0.4666666666666667),
        ExactCell(1.0)}},
      {"PIVOTBY({\"x\",\"p\";\"x\",\"q\";\"y\",\"p\";\"y\",\"q\";\"x\",\"p\"},{\"c\";\"d\";\"c\";\"c\";\"d\"},{1;2;3;4;"
       "5},PERCENTOF,0,2,,1,,,3)",
       8,
       5,
       {ExactCell(""),
        ExactCell(""),
        ExactCell("c"),
        ExactCell("d"),
        ExactCell("合計"),
        ExactCell("x"),
        ExactCell("p"),
        ExactCell(0.16666666666666666),
        ExactCell(0.8333333333333334),
        ExactCell(1.0),
        ExactCell("x"),
        ExactCell("q"),
        ExactCell(""),
        ExactCell(1.0),
        ExactCell(1.0),
        ExactCell("x"),
        ExactCell(""),
        ExactCell(0.125),
        ExactCell(0.875),
        ExactCell(1.0),
        ExactCell("y"),
        ExactCell("p"),
        ExactCell(1.0),
        ExactCell(""),
        ExactCell(1.0),
        ExactCell("y"),
        ExactCell("q"),
        ExactCell(1.0),
        ExactCell(""),
        ExactCell(1.0),
        ExactCell("y"),
        ExactCell(""),
        ExactCell(1.0),
        ExactCell(""),
        ExactCell(1.0),
        ExactCell("総計"),
        ExactCell(""),
        ExactCell(0.5333333333333333),
        ExactCell(0.4666666666666667),
        ExactCell(1.0)}},
      {"PIVOTBY({\"x\",\"p\";\"x\",\"q\";\"y\",\"p\";\"y\",\"q\";\"x\",\"p\"},{\"c\";\"d\";\"c\";\"c\";\"d\"},{1;2;3;4;"
       "5},PERCENTOF,0,2,,1,,,4)",
       8,
       5,
       {ExactCell(""),
        ExactCell(""),
        ExactCell("c"),
        ExactCell("d"),
        ExactCell("合計"),
        ExactCell("x"),
        ExactCell("p"),
        ExactCell(1.0),
        ExactCell(0.7142857142857143),
        ExactCell(0.75),
        ExactCell("x"),
        ExactCell("q"),
        ExactCell(""),
        ExactCell(0.2857142857142857),
        ExactCell(0.25),
        ExactCell("x"),
        ExactCell(""),
        ExactCell(0.125),
        ExactCell(1.0),
        ExactCell(0.5333333333333333),
        ExactCell("y"),
        ExactCell("p"),
        ExactCell(0.42857142857142855),
        ExactCell(""),
        ExactCell(0.42857142857142855),
        ExactCell("y"),
        ExactCell("q"),
        ExactCell(0.5714285714285714),
        ExactCell(""),
        ExactCell(0.5714285714285714),
        ExactCell("y"),
        ExactCell(""),
        ExactCell(0.875),
        ExactCell(""),
        ExactCell(0.4666666666666667),
        ExactCell("総計"),
        ExactCell(""),
        ExactCell(1.0),
        ExactCell(1.0),
        ExactCell(1.0)}},
      {"PIVOTBY({\"x\",\"p\";\"x\",\"q\";\"y\",\"p\";\"y\",\"q\";\"x\",\"p\"},{\"c\";\"d\";\"c\";\"c\";\"d\"},{1;2;3;4;"
       "5},PERCENTOF,0,2,,1,,,TRUE)",
       8,
       5,
       {ExactCell(""),
        ExactCell(""),
        ExactCell("c"),
        ExactCell("d"),
        ExactCell("合計"),
        ExactCell("x"),
        ExactCell("p"),
        ExactCell(0.16666666666666666),
        ExactCell(0.8333333333333334),
        ExactCell(1.0),
        ExactCell("x"),
        ExactCell("q"),
        ExactCell(""),
        ExactCell(1.0),
        ExactCell(1.0),
        ExactCell("x"),
        ExactCell(""),
        ExactCell(0.125),
        ExactCell(0.875),
        ExactCell(1.0),
        ExactCell("y"),
        ExactCell("p"),
        ExactCell(1.0),
        ExactCell(""),
        ExactCell(1.0),
        ExactCell("y"),
        ExactCell("q"),
        ExactCell(1.0),
        ExactCell(""),
        ExactCell(1.0),
        ExactCell("y"),
        ExactCell(""),
        ExactCell(1.0),
        ExactCell(""),
        ExactCell(1.0),
        ExactCell("総計"),
        ExactCell(""),
        ExactCell(0.5333333333333333),
        ExactCell(0.4666666666666667),
        ExactCell(1.0)}},
      {"PIVOTBY({\"x\",\"p\";\"x\",\"q\";\"y\",\"p\";\"y\",\"q\";\"x\",\"p\"},{\"c\",\"m\";\"d\",\"m\";\"c\",\"n\";"
       "\"c\",\"n\";\"d\",\"m\"},{1;2;3;4;5},PERCENTOF,0,2,,2,,,0)",
       9,
       8,
       {ExactCell(""),
        ExactCell(""),
        ExactCell("c"),
        ExactCell("c"),
        ExactCell("c"),
        ExactCell("d"),
        ExactCell("d"),
        ExactCell("総計"),
        ExactCell(""),
        ExactCell(""),
        ExactCell("m"),
        ExactCell("n"),
        ExactCell(""),
        ExactCell("m"),
        ExactCell(""),
        ExactCell(""),
        ExactCell("x"),
        ExactCell("p"),
        ExactCell(1.0),
        ExactCell(""),
        ExactCell(0.125),
        ExactCell(0.7142857142857143),
        ExactCell(0.7142857142857143),
        ExactCell(0.4),
        ExactCell("x"),
        ExactCell("q"),
        ExactCell(""),
        ExactCell(""),
        ExactCell(""),
        ExactCell(0.2857142857142857),
        ExactCell(0.2857142857142857),
        ExactCell(0.13333333333333333),
        ExactCell("x"),
        ExactCell(""),
        ExactCell(1.0),
        ExactCell(""),
        ExactCell(0.125),
        ExactCell(1.0),
        ExactCell(1.0),
        ExactCell(0.5333333333333333),
        ExactCell("y"),
        ExactCell("p"),
        ExactCell(""),
        ExactCell(0.42857142857142855),
        ExactCell(0.375),
        ExactCell(""),
        ExactCell(""),
        ExactCell(0.2),
        ExactCell("y"),
        ExactCell("q"),
        ExactCell(""),
        ExactCell(0.5714285714285714),
        ExactCell(0.5),
        ExactCell(""),
        ExactCell(""),
        ExactCell(0.26666666666666666),
        ExactCell("y"),
        ExactCell(""),
        ExactCell(""),
        ExactCell(1.0),
        ExactCell(0.875),
        ExactCell(""),
        ExactCell(""),
        ExactCell(0.4666666666666667),
        ExactCell("総計"),
        ExactCell(""),
        ExactCell(1.0),
        ExactCell(1.0),
        ExactCell(1.0),
        ExactCell(1.0),
        ExactCell(1.0),
        ExactCell(1.0)}},
      {"PIVOTBY({\"x\",\"p\";\"x\",\"q\";\"y\",\"p\";\"y\",\"q\";\"x\",\"p\"},{\"c\";\"d\";\"c\";\"c\";\"d\"},{1;2;3;4;"
       "5},LAMBDA(a,b,SUM(a)/SUM(b)),0,2,,1,,,0)",
       8,
       5,
       {ExactCell(""),
        ExactCell(""),
        ExactCell("c"),
        ExactCell("d"),
        ExactCell("合計"),
        ExactCell("x"),
        ExactCell("p"),
        ExactCell(0.125),
        ExactCell(0.7142857142857143),
        ExactCell(0.4),
        ExactCell("x"),
        ExactCell("q"),
        ExactCell(""),
        ExactCell(0.2857142857142857),
        ExactCell(0.13333333333333333),
        ExactCell("x"),
        ExactCell(""),
        ExactCell(0.125),
        ExactCell(1.0),
        ExactCell(0.5333333333333333),
        ExactCell("y"),
        ExactCell("p"),
        ExactCell(0.375),
        ExactCell(""),
        ExactCell(0.2),
        ExactCell("y"),
        ExactCell("q"),
        ExactCell(0.5),
        ExactCell(""),
        ExactCell(0.26666666666666666),
        ExactCell("y"),
        ExactCell(""),
        ExactCell(0.875),
        ExactCell(""),
        ExactCell(0.4666666666666667),
        ExactCell("総計"),
        ExactCell(""),
        ExactCell(1.0),
        ExactCell(1.0),
        ExactCell(1.0)}},
      {"PIVOTBY({\"x\",\"p\";\"x\",\"q\";\"y\",\"p\";\"y\",\"q\";\"x\",\"p\"},{\"c\";\"d\";\"c\";\"c\";\"d\"},{1;2;3;4;"
       "5},LAMBDA(a,b,ROWS(b)),0,2,,1,,,0)",
       8,
       5,
       {ExactCell(""),  ExactCell(""),  ExactCell("c"), ExactCell("d"), ExactCell("合計"), ExactCell("x"),
        ExactCell("p"), ExactCell(3.0), ExactCell(2.0), ExactCell(5.0), ExactCell("x"),    ExactCell("q"),
        ExactCell(""),  ExactCell(2.0), ExactCell(5.0), ExactCell("x"), ExactCell(""),     ExactCell(3.0),
        ExactCell(2.0), ExactCell(5.0), ExactCell("y"), ExactCell("p"), ExactCell(3.0),    ExactCell(""),
        ExactCell(5.0), ExactCell("y"), ExactCell("q"), ExactCell(3.0), ExactCell(""),     ExactCell(5.0),
        ExactCell("y"), ExactCell(""),  ExactCell(3.0), ExactCell(""),  ExactCell(5.0),    ExactCell("総計"),
        ExactCell(""),  ExactCell(3.0), ExactCell(2.0), ExactCell(5.0)}},
      {"PIVOTBY({\"x\",\"p\";\"x\",\"q\";\"y\",\"p\";\"y\",\"q\";\"x\",\"p\"},{\"c\",\"m\";\"d\",\"m\";\"c\",\"n\";"
       "\"c\",\"n\";\"d\",\"m\"},{1;2;3;4;5},PERCENTOF,0,2,,2,,,1)",
       9,
       8,
       {ExactCell(""),
        ExactCell(""),
        ExactCell("c"),
        ExactCell("c"),
        ExactCell("c"),
        ExactCell("d"),
        ExactCell("d"),
        ExactCell("総計"),
        ExactCell(""),
        ExactCell(""),
        ExactCell("m"),
        ExactCell("n"),
        ExactCell(""),
        ExactCell("m"),
        ExactCell(""),
        ExactCell(""),
        ExactCell("x"),
        ExactCell("p"),
        ExactCell(0.16666666666666666),
        ExactCell(""),
        ExactCell(0.16666666666666666),
        ExactCell(0.8333333333333334),
        ExactCell(0.8333333333333334),
        ExactCell(1.0),
        ExactCell("x"),
        ExactCell("q"),
        ExactCell(""),
        ExactCell(""),
        ExactCell(""),
        ExactCell(1.0),
        ExactCell(1.0),
        ExactCell(1.0),
        ExactCell("x"),
        ExactCell(""),
        ExactCell(0.125),
        ExactCell(""),
        ExactCell(0.125),
        ExactCell(0.875),
        ExactCell(0.875),
        ExactCell(1.0),
        ExactCell("y"),
        ExactCell("p"),
        ExactCell(""),
        ExactCell(1.0),
        ExactCell(1.0),
        ExactCell(""),
        ExactCell(""),
        ExactCell(1.0),
        ExactCell("y"),
        ExactCell("q"),
        ExactCell(""),
        ExactCell(1.0),
        ExactCell(1.0),
        ExactCell(""),
        ExactCell(""),
        ExactCell(1.0),
        ExactCell("y"),
        ExactCell(""),
        ExactCell(""),
        ExactCell(1.0),
        ExactCell(1.0),
        ExactCell(""),
        ExactCell(""),
        ExactCell(1.0),
        ExactCell("総計"),
        ExactCell(""),
        ExactCell(0.06666666666666667),
        ExactCell(0.4666666666666667),
        ExactCell(0.5333333333333333),
        ExactCell(0.4666666666666667),
        ExactCell(0.4666666666666667),
        ExactCell(1.0)}},
      {"PIVOTBY({\"x\",\"p\";\"x\",\"q\";\"y\",\"p\";\"y\",\"q\";\"x\",\"p\"},{\"c\";\"d\";\"c\";\"c\";\"d\"},{1;2;3;4;"
       "5},LAMBDA(a,b,SUM(a)/SUM(b)),0,2,,1,,,1)",
       8,
       5,
       {ExactCell(""),
        ExactCell(""),
        ExactCell("c"),
        ExactCell("d"),
        ExactCell("合計"),
        ExactCell("x"),
        ExactCell("p"),
        ExactCell(0.16666666666666666),
        ExactCell(0.8333333333333334),
        ExactCell(1.0),
        ExactCell("x"),
        ExactCell("q"),
        ExactCell(""),
        ExactCell(1.0),
        ExactCell(1.0),
        ExactCell("x"),
        ExactCell(""),
        ExactCell(0.125),
        ExactCell(0.875),
        ExactCell(1.0),
        ExactCell("y"),
        ExactCell("p"),
        ExactCell(1.0),
        ExactCell(""),
        ExactCell(1.0),
        ExactCell("y"),
        ExactCell("q"),
        ExactCell(1.0),
        ExactCell(""),
        ExactCell(1.0),
        ExactCell("y"),
        ExactCell(""),
        ExactCell(1.0),
        ExactCell(""),
        ExactCell(1.0),
        ExactCell("総計"),
        ExactCell(""),
        ExactCell(0.5333333333333333),
        ExactCell(0.4666666666666667),
        ExactCell(1.0)}},
      {"PIVOTBY({\"x\",\"p\";\"x\",\"q\";\"y\",\"p\";\"y\",\"q\";\"x\",\"p\"},{\"c\";\"d\";\"c\";\"c\";\"d\"},{1;2;3;4;"
       "5},LAMBDA(a,b,ROWS(b)),0,2,,1,,,1)",
       8,
       5,
       {ExactCell(""),  ExactCell(""),  ExactCell("c"), ExactCell("d"), ExactCell("合計"), ExactCell("x"),
        ExactCell("p"), ExactCell(2.0), ExactCell(2.0), ExactCell(2.0), ExactCell("x"),    ExactCell("q"),
        ExactCell(""),  ExactCell(1.0), ExactCell(1.0), ExactCell("x"), ExactCell(""),     ExactCell(3.0),
        ExactCell(3.0), ExactCell(3.0), ExactCell("y"), ExactCell("p"), ExactCell(1.0),    ExactCell(""),
        ExactCell(1.0), ExactCell("y"), ExactCell("q"), ExactCell(1.0), ExactCell(""),     ExactCell(1.0),
        ExactCell("y"), ExactCell(""),  ExactCell(2.0), ExactCell(""),  ExactCell(2.0),    ExactCell("総計"),
        ExactCell(""),  ExactCell(5.0), ExactCell(5.0), ExactCell(5.0)}},
      {"PIVOTBY({\"x\",\"p\";\"x\",\"q\";\"y\",\"p\";\"y\",\"q\";\"x\",\"p\"},{\"c\",\"m\";\"d\",\"m\";\"c\",\"n\";"
       "\"c\",\"n\";\"d\",\"m\"},{1;2;3;4;5},PERCENTOF,0,2,,2,,,2)",
       9,
       8,
       {ExactCell(""),
        ExactCell(""),
        ExactCell("c"),
        ExactCell("c"),
        ExactCell("c"),
        ExactCell("d"),
        ExactCell("d"),
        ExactCell("総計"),
        ExactCell(""),
        ExactCell(""),
        ExactCell("m"),
        ExactCell("n"),
        ExactCell(""),
        ExactCell("m"),
        ExactCell(""),
        ExactCell(""),
        ExactCell("x"),
        ExactCell("p"),
        ExactCell(0.06666666666666667),
        ExactCell(""),
        ExactCell(0.06666666666666667),
        ExactCell(0.3333333333333333),
        ExactCell(0.3333333333333333),
        ExactCell(0.4),
        ExactCell("x"),
        ExactCell("q"),
        ExactCell(""),
        ExactCell(""),
        ExactCell(""),
        ExactCell(0.13333333333333333),
        ExactCell(0.13333333333333333),
        ExactCell(0.13333333333333333),
        ExactCell("x"),
        ExactCell(""),
        ExactCell(0.06666666666666667),
        ExactCell(""),
        ExactCell(0.06666666666666667),
        ExactCell(0.4666666666666667),
        ExactCell(0.4666666666666667),
        ExactCell(0.5333333333333333),
        ExactCell("y"),
        ExactCell("p"),
        ExactCell(""),
        ExactCell(0.2),
        ExactCell(0.2),
        ExactCell(""),
        ExactCell(""),
        ExactCell(0.2),
        ExactCell("y"),
        ExactCell("q"),
        ExactCell(""),
        ExactCell(0.26666666666666666),
        ExactCell(0.26666666666666666),
        ExactCell(""),
        ExactCell(""),
        ExactCell(0.26666666666666666),
        ExactCell("y"),
        ExactCell(""),
        ExactCell(""),
        ExactCell(0.4666666666666667),
        ExactCell(0.4666666666666667),
        ExactCell(""),
        ExactCell(""),
        ExactCell(0.4666666666666667),
        ExactCell("総計"),
        ExactCell(""),
        ExactCell(0.06666666666666667),
        ExactCell(0.4666666666666667),
        ExactCell(0.5333333333333333),
        ExactCell(0.4666666666666667),
        ExactCell(0.4666666666666667),
        ExactCell(1.0)}},
      {"PIVOTBY({\"x\",\"p\";\"x\",\"q\";\"y\",\"p\";\"y\",\"q\";\"x\",\"p\"},{\"c\";\"d\";\"c\";\"c\";\"d\"},{1;2;3;4;"
       "5},LAMBDA(a,b,SUM(a)/SUM(b)),0,2,,1,,,2)",
       8,
       5,
       {ExactCell(""),
        ExactCell(""),
        ExactCell("c"),
        ExactCell("d"),
        ExactCell("合計"),
        ExactCell("x"),
        ExactCell("p"),
        ExactCell(0.06666666666666667),
        ExactCell(0.3333333333333333),
        ExactCell(0.4),
        ExactCell("x"),
        ExactCell("q"),
        ExactCell(""),
        ExactCell(0.13333333333333333),
        ExactCell(0.13333333333333333),
        ExactCell("x"),
        ExactCell(""),
        ExactCell(0.06666666666666667),
        ExactCell(0.4666666666666667),
        ExactCell(0.5333333333333333),
        ExactCell("y"),
        ExactCell("p"),
        ExactCell(0.2),
        ExactCell(""),
        ExactCell(0.2),
        ExactCell("y"),
        ExactCell("q"),
        ExactCell(0.26666666666666666),
        ExactCell(""),
        ExactCell(0.26666666666666666),
        ExactCell("y"),
        ExactCell(""),
        ExactCell(0.4666666666666667),
        ExactCell(""),
        ExactCell(0.4666666666666667),
        ExactCell("総計"),
        ExactCell(""),
        ExactCell(0.5333333333333333),
        ExactCell(0.4666666666666667),
        ExactCell(1.0)}},
      {"PIVOTBY({\"x\",\"p\";\"x\",\"q\";\"y\",\"p\";\"y\",\"q\";\"x\",\"p\"},{\"c\";\"d\";\"c\";\"c\";\"d\"},{1;2;3;4;"
       "5},LAMBDA(a,b,ROWS(b)),0,2,,1,,,2)",
       8,
       5,
       {ExactCell(""),  ExactCell(""),  ExactCell("c"), ExactCell("d"), ExactCell("合計"), ExactCell("x"),
        ExactCell("p"), ExactCell(5.0), ExactCell(5.0), ExactCell(5.0), ExactCell("x"),    ExactCell("q"),
        ExactCell(""),  ExactCell(5.0), ExactCell(5.0), ExactCell("x"), ExactCell(""),     ExactCell(5.0),
        ExactCell(5.0), ExactCell(5.0), ExactCell("y"), ExactCell("p"), ExactCell(5.0),    ExactCell(""),
        ExactCell(5.0), ExactCell("y"), ExactCell("q"), ExactCell(5.0), ExactCell(""),     ExactCell(5.0),
        ExactCell("y"), ExactCell(""),  ExactCell(5.0), ExactCell(""),  ExactCell(5.0),    ExactCell("総計"),
        ExactCell(""),  ExactCell(5.0), ExactCell(5.0), ExactCell(5.0)}},
      {"PIVOTBY({\"x\",\"p\";\"x\",\"q\";\"y\",\"p\";\"y\",\"q\";\"x\",\"p\"},{\"c\",\"m\";\"d\",\"m\";\"c\",\"n\";"
       "\"c\",\"n\";\"d\",\"m\"},{1;2;3;4;5},PERCENTOF,0,2,,2,,,3)",
       9,
       8,
       {ExactCell(""),
        ExactCell(""),
        ExactCell("c"),
        ExactCell("c"),
        ExactCell("c"),
        ExactCell("d"),
        ExactCell("d"),
        ExactCell("総計"),
        ExactCell(""),
        ExactCell(""),
        ExactCell("m"),
        ExactCell("n"),
        ExactCell(""),
        ExactCell("m"),
        ExactCell(""),
        ExactCell(""),
        ExactCell("x"),
        ExactCell("p"),
        ExactCell(1.0),
        ExactCell(""),
        ExactCell(0.16666666666666666),
        ExactCell(1.0),
        ExactCell(0.8333333333333334),
        ExactCell(1.0),
        ExactCell("x"),
        ExactCell("q"),
        ExactCell(""),
        ExactCell(""),
        ExactCell(""),
        ExactCell(1.0),
        ExactCell(1.0),
        ExactCell(1.0),
        ExactCell("x"),
        ExactCell(""),
        ExactCell(1.0),
        ExactCell(""),
        ExactCell(0.125),
        ExactCell(1.0),
        ExactCell(0.875),
        ExactCell(1.0),
        ExactCell("y"),
        ExactCell("p"),
        ExactCell(""),
        ExactCell(1.0),
        ExactCell(1.0),
        ExactCell(""),
        ExactCell(""),
        ExactCell(1.0),
        ExactCell("y"),
        ExactCell("q"),
        ExactCell(""),
        ExactCell(1.0),
        ExactCell(1.0),
        ExactCell(""),
        ExactCell(""),
        ExactCell(1.0),
        ExactCell("y"),
        ExactCell(""),
        ExactCell(""),
        ExactCell(1.0),
        ExactCell(1.0),
        ExactCell(""),
        ExactCell(""),
        ExactCell(1.0),
        ExactCell("総計"),
        ExactCell(""),
        ExactCell(0.125),
        ExactCell(0.875),
        ExactCell(0.5333333333333333),
        ExactCell(1.0),
        ExactCell(0.4666666666666667),
        ExactCell(1.0)}},
      {"PIVOTBY({\"x\",\"p\";\"x\",\"q\";\"y\",\"p\";\"y\",\"q\";\"x\",\"p\"},{\"c\";\"d\";\"c\";\"c\";\"d\"},{1;2;3;4;"
       "5},LAMBDA(a,b,SUM(a)/SUM(b)),0,2,,1,,,3)",
       8,
       5,
       {ExactCell(""),
        ExactCell(""),
        ExactCell("c"),
        ExactCell("d"),
        ExactCell("合計"),
        ExactCell("x"),
        ExactCell("p"),
        ExactCell(0.16666666666666666),
        ExactCell(0.8333333333333334),
        ExactCell(1.0),
        ExactCell("x"),
        ExactCell("q"),
        ExactCell(""),
        ExactCell(1.0),
        ExactCell(1.0),
        ExactCell("x"),
        ExactCell(""),
        ExactCell(0.125),
        ExactCell(0.875),
        ExactCell(1.0),
        ExactCell("y"),
        ExactCell("p"),
        ExactCell(1.0),
        ExactCell(""),
        ExactCell(1.0),
        ExactCell("y"),
        ExactCell("q"),
        ExactCell(1.0),
        ExactCell(""),
        ExactCell(1.0),
        ExactCell("y"),
        ExactCell(""),
        ExactCell(1.0),
        ExactCell(""),
        ExactCell(1.0),
        ExactCell("総計"),
        ExactCell(""),
        ExactCell(0.5333333333333333),
        ExactCell(0.4666666666666667),
        ExactCell(1.0)}},
      {"PIVOTBY({\"x\",\"p\";\"x\",\"q\";\"y\",\"p\";\"y\",\"q\";\"x\",\"p\"},{\"c\";\"d\";\"c\";\"c\";\"d\"},{1;2;3;4;"
       "5},LAMBDA(a,b,ROWS(b)),0,2,,1,,,3)",
       8,
       5,
       {ExactCell(""),  ExactCell(""),  ExactCell("c"), ExactCell("d"), ExactCell("合計"), ExactCell("x"),
        ExactCell("p"), ExactCell(2.0), ExactCell(2.0), ExactCell(2.0), ExactCell("x"),    ExactCell("q"),
        ExactCell(""),  ExactCell(1.0), ExactCell(1.0), ExactCell("x"), ExactCell(""),     ExactCell(3.0),
        ExactCell(3.0), ExactCell(3.0), ExactCell("y"), ExactCell("p"), ExactCell(1.0),    ExactCell(""),
        ExactCell(1.0), ExactCell("y"), ExactCell("q"), ExactCell(1.0), ExactCell(""),     ExactCell(1.0),
        ExactCell("y"), ExactCell(""),  ExactCell(2.0), ExactCell(""),  ExactCell(2.0),    ExactCell("総計"),
        ExactCell(""),  ExactCell(5.0), ExactCell(5.0), ExactCell(5.0)}},
      {"PIVOTBY({\"x\",\"p\";\"x\",\"q\";\"y\",\"p\";\"y\",\"q\";\"x\",\"p\"},{\"c\",\"m\";\"d\",\"m\";\"c\",\"n\";"
       "\"c\",\"n\";\"d\",\"m\"},{1;2;3;4;5},PERCENTOF,0,2,,2,,,4)",
       9,
       8,
       {ExactCell(""),
        ExactCell(""),
        ExactCell("c"),
        ExactCell("c"),
        ExactCell("c"),
        ExactCell("d"),
        ExactCell("d"),
        ExactCell("総計"),
        ExactCell(""),
        ExactCell(""),
        ExactCell("m"),
        ExactCell("n"),
        ExactCell(""),
        ExactCell("m"),
        ExactCell(""),
        ExactCell(""),
        ExactCell("x"),
        ExactCell("p"),
        ExactCell(1.0),
        ExactCell(""),
        ExactCell(1.0),
        ExactCell(0.7142857142857143),
        ExactCell(0.7142857142857143),
        ExactCell(0.75),
        ExactCell("x"),
        ExactCell("q"),
        ExactCell(""),
        ExactCell(""),
        ExactCell(""),
        ExactCell(0.2857142857142857),
        ExactCell(0.2857142857142857),
        ExactCell(0.25),
        ExactCell("x"),
        ExactCell(""),
        ExactCell(1.0),
        ExactCell(""),
        ExactCell(0.125),
        ExactCell(1.0),
        ExactCell(1.0),
        ExactCell(0.5333333333333333),
        ExactCell("y"),
        ExactCell("p"),
        ExactCell(""),
        ExactCell(0.42857142857142855),
        ExactCell(0.42857142857142855),
        ExactCell(""),
        ExactCell(""),
        ExactCell(0.42857142857142855),
        ExactCell("y"),
        ExactCell("q"),
        ExactCell(""),
        ExactCell(0.5714285714285714),
        ExactCell(0.5714285714285714),
        ExactCell(""),
        ExactCell(""),
        ExactCell(0.5714285714285714),
        ExactCell("y"),
        ExactCell(""),
        ExactCell(""),
        ExactCell(1.0),
        ExactCell(0.875),
        ExactCell(""),
        ExactCell(""),
        ExactCell(0.4666666666666667),
        ExactCell("総計"),
        ExactCell(""),
        ExactCell(1.0),
        ExactCell(1.0),
        ExactCell(1.0),
        ExactCell(1.0),
        ExactCell(1.0),
        ExactCell(1.0)}},
      {"PIVOTBY({\"x\",\"p\";\"x\",\"q\";\"y\",\"p\";\"y\",\"q\";\"x\",\"p\"},{\"c\";\"d\";\"c\";\"c\";\"d\"},{1;2;3;4;"
       "5},LAMBDA(a,b,SUM(a)/SUM(b)),0,2,,1,,,4)",
       8,
       5,
       {ExactCell(""),
        ExactCell(""),
        ExactCell("c"),
        ExactCell("d"),
        ExactCell("合計"),
        ExactCell("x"),
        ExactCell("p"),
        ExactCell(1.0),
        ExactCell(0.7142857142857143),
        ExactCell(0.75),
        ExactCell("x"),
        ExactCell("q"),
        ExactCell(""),
        ExactCell(0.2857142857142857),
        ExactCell(0.25),
        ExactCell("x"),
        ExactCell(""),
        ExactCell(0.125),
        ExactCell(1.0),
        ExactCell(0.5333333333333333),
        ExactCell("y"),
        ExactCell("p"),
        ExactCell(0.42857142857142855),
        ExactCell(""),
        ExactCell(0.42857142857142855),
        ExactCell("y"),
        ExactCell("q"),
        ExactCell(0.5714285714285714),
        ExactCell(""),
        ExactCell(0.5714285714285714),
        ExactCell("y"),
        ExactCell(""),
        ExactCell(0.875),
        ExactCell(""),
        ExactCell(0.4666666666666667),
        ExactCell("総計"),
        ExactCell(""),
        ExactCell(1.0),
        ExactCell(1.0),
        ExactCell(1.0)}},
      {"PIVOTBY({\"x\",\"p\";\"x\",\"q\";\"y\",\"p\";\"y\",\"q\";\"x\",\"p\"},{\"c\";\"d\";\"c\";\"c\";\"d\"},{1;2;3;4;"
       "5},LAMBDA(a,b,ROWS(b)),0,2,,1,,,4)",
       8,
       5,
       {ExactCell(""),  ExactCell(""),  ExactCell("c"), ExactCell("d"), ExactCell("合計"), ExactCell("x"),
        ExactCell("p"), ExactCell(1.0), ExactCell(2.0), ExactCell(3.0), ExactCell("x"),    ExactCell("q"),
        ExactCell(""),  ExactCell(2.0), ExactCell(3.0), ExactCell("x"), ExactCell(""),     ExactCell(3.0),
        ExactCell(2.0), ExactCell(5.0), ExactCell("y"), ExactCell("p"), ExactCell(2.0),    ExactCell(""),
        ExactCell(2.0), ExactCell("y"), ExactCell("q"), ExactCell(2.0), ExactCell(""),     ExactCell(2.0),
        ExactCell("y"), ExactCell(""),  ExactCell(3.0), ExactCell(""),  ExactCell(5.0),    ExactCell("総計"),
        ExactCell(""),  ExactCell(3.0), ExactCell(2.0), ExactCell(5.0)}},
  };
  for (const excel_parity::ExactCase& c : cases) {
    SCOPED_TRACE(c.formula);
    excel_parity::ExpectExactCells(EvalSrc(c.formula), c);
  }
}

// A one-argument aggregator never sees relative_to.
TEST(PivotByRelativeTo, OneArgumentLayoutsMatchExcel) {
  const std::vector<excel_parity::ExactCase> cases = {
      {"PIVOTBY({\"x\",\"p\";\"x\",\"q\";\"y\",\"p\";\"y\",\"q\";\"x\",\"p\"},{\"c\";\"d\";\"c\";\"c\";\"d\"},{1;2;3;4;"
       "5},SUM,0,2,,1,,,0)",
       8,
       5,
       {ExactCell(""),  ExactCell(""),  ExactCell("c"), ExactCell("d"), ExactCell("合計"), ExactCell("x"),
        ExactCell("p"), ExactCell(1.0), ExactCell(5.0), ExactCell(6.0), ExactCell("x"),    ExactCell("q"),
        ExactCell(""),  ExactCell(2.0), ExactCell(2.0), ExactCell("x"), ExactCell(""),     ExactCell(1.0),
        ExactCell(7.0), ExactCell(8.0), ExactCell("y"), ExactCell("p"), ExactCell(3.0),    ExactCell(""),
        ExactCell(3.0), ExactCell("y"), ExactCell("q"), ExactCell(4.0), ExactCell(""),     ExactCell(4.0),
        ExactCell("y"), ExactCell(""),  ExactCell(7.0), ExactCell(""),  ExactCell(7.0),    ExactCell("総計"),
        ExactCell(""),  ExactCell(8.0), ExactCell(7.0), ExactCell(15.0)}},
      {"PIVOTBY({\"x\",\"p\";\"x\",\"q\";\"y\",\"p\";\"y\",\"q\";\"x\",\"p\"},{\"c\";\"d\";\"c\";\"c\";\"d\"},{1;2;3;4;"
       "5},SUM,0,2,,1,,,1)",
       8,
       5,
       {ExactCell(""),  ExactCell(""),  ExactCell("c"), ExactCell("d"), ExactCell("合計"), ExactCell("x"),
        ExactCell("p"), ExactCell(1.0), ExactCell(5.0), ExactCell(6.0), ExactCell("x"),    ExactCell("q"),
        ExactCell(""),  ExactCell(2.0), ExactCell(2.0), ExactCell("x"), ExactCell(""),     ExactCell(1.0),
        ExactCell(7.0), ExactCell(8.0), ExactCell("y"), ExactCell("p"), ExactCell(3.0),    ExactCell(""),
        ExactCell(3.0), ExactCell("y"), ExactCell("q"), ExactCell(4.0), ExactCell(""),     ExactCell(4.0),
        ExactCell("y"), ExactCell(""),  ExactCell(7.0), ExactCell(""),  ExactCell(7.0),    ExactCell("総計"),
        ExactCell(""),  ExactCell(8.0), ExactCell(7.0), ExactCell(15.0)}},
      {"PIVOTBY({\"x\",\"p\";\"x\",\"q\";\"y\",\"p\";\"y\",\"q\";\"x\",\"p\"},{\"c\";\"d\";\"c\";\"c\";\"d\"},{1;2;3;4;"
       "5},SUM,0,2,,1,,,2)",
       8,
       5,
       {ExactCell(""),  ExactCell(""),  ExactCell("c"), ExactCell("d"), ExactCell("合計"), ExactCell("x"),
        ExactCell("p"), ExactCell(1.0), ExactCell(5.0), ExactCell(6.0), ExactCell("x"),    ExactCell("q"),
        ExactCell(""),  ExactCell(2.0), ExactCell(2.0), ExactCell("x"), ExactCell(""),     ExactCell(1.0),
        ExactCell(7.0), ExactCell(8.0), ExactCell("y"), ExactCell("p"), ExactCell(3.0),    ExactCell(""),
        ExactCell(3.0), ExactCell("y"), ExactCell("q"), ExactCell(4.0), ExactCell(""),     ExactCell(4.0),
        ExactCell("y"), ExactCell(""),  ExactCell(7.0), ExactCell(""),  ExactCell(7.0),    ExactCell("総計"),
        ExactCell(""),  ExactCell(8.0), ExactCell(7.0), ExactCell(15.0)}},
      {"PIVOTBY({\"x\",\"p\";\"x\",\"q\";\"y\",\"p\";\"y\",\"q\";\"x\",\"p\"},{\"c\";\"d\";\"c\";\"c\";\"d\"},{1;2;3;4;"
       "5},SUM,0,2,,1,,,3)",
       8,
       5,
       {ExactCell(""),  ExactCell(""),  ExactCell("c"), ExactCell("d"), ExactCell("合計"), ExactCell("x"),
        ExactCell("p"), ExactCell(1.0), ExactCell(5.0), ExactCell(6.0), ExactCell("x"),    ExactCell("q"),
        ExactCell(""),  ExactCell(2.0), ExactCell(2.0), ExactCell("x"), ExactCell(""),     ExactCell(1.0),
        ExactCell(7.0), ExactCell(8.0), ExactCell("y"), ExactCell("p"), ExactCell(3.0),    ExactCell(""),
        ExactCell(3.0), ExactCell("y"), ExactCell("q"), ExactCell(4.0), ExactCell(""),     ExactCell(4.0),
        ExactCell("y"), ExactCell(""),  ExactCell(7.0), ExactCell(""),  ExactCell(7.0),    ExactCell("総計"),
        ExactCell(""),  ExactCell(8.0), ExactCell(7.0), ExactCell(15.0)}},
      {"PIVOTBY({\"x\",\"p\";\"x\",\"q\";\"y\",\"p\";\"y\",\"q\";\"x\",\"p\"},{\"c\";\"d\";\"c\";\"c\";\"d\"},{1;2;3;4;"
       "5},SUM,0,2,,1,,,4)",
       8,
       5,
       {ExactCell(""),  ExactCell(""),  ExactCell("c"), ExactCell("d"), ExactCell("合計"), ExactCell("x"),
        ExactCell("p"), ExactCell(1.0), ExactCell(5.0), ExactCell(6.0), ExactCell("x"),    ExactCell("q"),
        ExactCell(""),  ExactCell(2.0), ExactCell(2.0), ExactCell("x"), ExactCell(""),     ExactCell(1.0),
        ExactCell(7.0), ExactCell(8.0), ExactCell("y"), ExactCell("p"), ExactCell(3.0),    ExactCell(""),
        ExactCell(3.0), ExactCell("y"), ExactCell("q"), ExactCell(4.0), ExactCell(""),     ExactCell(4.0),
        ExactCell("y"), ExactCell(""),  ExactCell(7.0), ExactCell(""),  ExactCell(7.0),    ExactCell("総計"),
        ExactCell(""),  ExactCell(8.0), ExactCell(7.0), ExactCell(15.0)}},
      {"PIVOTBY({\"b\",\"p\";\"a\",\"q\";\"b\",\"a\";\"a\",\"z\";\"b\",\"q\"},{\"c\";\"d\";\"c\";\"d\";\"c\"},{5;2;3;4;"
       "1},SUM,0,1,2,1,,,0)",
       7,
       5,
       {ExactCell(""),     ExactCell(""),  ExactCell("c"), ExactCell("d"), ExactCell("合計"), ExactCell("a"),
        ExactCell("q"),    ExactCell(""),  ExactCell(2.0), ExactCell(2.0), ExactCell("a"),    ExactCell("z"),
        ExactCell(""),     ExactCell(4.0), ExactCell(4.0), ExactCell("b"), ExactCell("a"),    ExactCell(3.0),
        ExactCell(""),     ExactCell(3.0), ExactCell("b"), ExactCell("p"), ExactCell(5.0),    ExactCell(""),
        ExactCell(5.0),    ExactCell("b"), ExactCell("q"), ExactCell(1.0), ExactCell(""),     ExactCell(1.0),
        ExactCell("合計"), ExactCell(""),  ExactCell(9.0), ExactCell(6.0), ExactCell(15.0)}},
      {"PIVOTBY({\"b\",\"p\";\"a\",\"q\";\"b\",\"a\";\"a\",\"z\";\"b\",\"q\"},{\"c\";\"d\";\"c\";\"d\";\"c\"},{5;2;3;4;"
       "1},SUM,0,2,,1,,,0)",
       9,
       5,
       {ExactCell(""),  ExactCell(""),  ExactCell("c"), ExactCell("d"), ExactCell("合計"), ExactCell("a"),
        ExactCell("q"), ExactCell(""),  ExactCell(2.0), ExactCell(2.0), ExactCell("a"),    ExactCell("z"),
        ExactCell(""),  ExactCell(4.0), ExactCell(4.0), ExactCell("a"), ExactCell(""),     ExactCell(""),
        ExactCell(6.0), ExactCell(6.0), ExactCell("b"), ExactCell("a"), ExactCell(3.0),    ExactCell(""),
        ExactCell(3.0), ExactCell("b"), ExactCell("p"), ExactCell(5.0), ExactCell(""),     ExactCell(5.0),
        ExactCell("b"), ExactCell("q"), ExactCell(1.0), ExactCell(""),  ExactCell(1.0),    ExactCell("b"),
        ExactCell(""),  ExactCell(9.0), ExactCell(""),  ExactCell(9.0), ExactCell("総計"), ExactCell(""),
        ExactCell(9.0), ExactCell(6.0), ExactCell(15.0)}},
      {"PIVOTBY({\"b\",\"p\";\"a\",\"q\";\"b\",\"a\";\"a\",\"z\";\"b\",\"q\"},{\"c\";\"d\";\"c\";\"d\";\"c\"},{5;2;3;4;"
       "1},SUM,0,-2,,1,,,0)",
       9,
       5,
       {ExactCell(""),  ExactCell(""),  ExactCell("c"), ExactCell("d"),  ExactCell("合計"), ExactCell("総計"),
        ExactCell(""),  ExactCell(9.0), ExactCell(6.0), ExactCell(15.0), ExactCell("a"),    ExactCell(""),
        ExactCell(""),  ExactCell(6.0), ExactCell(6.0), ExactCell("a"),  ExactCell("q"),    ExactCell(""),
        ExactCell(2.0), ExactCell(2.0), ExactCell("a"), ExactCell("z"),  ExactCell(""),     ExactCell(4.0),
        ExactCell(4.0), ExactCell("b"), ExactCell(""),  ExactCell(9.0),  ExactCell(""),     ExactCell(9.0),
        ExactCell("b"), ExactCell("a"), ExactCell(3.0), ExactCell(""),   ExactCell(3.0),    ExactCell("b"),
        ExactCell("p"), ExactCell(5.0), ExactCell(""),  ExactCell(5.0),  ExactCell("b"),    ExactCell("q"),
        ExactCell(1.0), ExactCell(""),  ExactCell(1.0)}},
      {"PIVOTBY({\"c\";\"d\";\"c\";\"d\";\"c\"},{\"b\",\"p\";\"a\",\"q\";\"b\",\"a\";\"a\",\"z\";\"b\",\"q\"},{5;2;3;4;"
       "1},SUM,0,1,,2,,,0)",
       5,
       9,
       {ExactCell(""),     ExactCell("a"), ExactCell("a"),    ExactCell("a"), ExactCell("b"), ExactCell("b"),
        ExactCell("b"),    ExactCell("b"), ExactCell("総計"), ExactCell(""),  ExactCell("q"), ExactCell("z"),
        ExactCell(""),     ExactCell("a"), ExactCell("p"),    ExactCell("q"), ExactCell(""),  ExactCell(""),
        ExactCell("c"),    ExactCell(""),  ExactCell(""),     ExactCell(""),  ExactCell(3.0), ExactCell(5.0),
        ExactCell(1.0),    ExactCell(9.0), ExactCell(9.0),    ExactCell("d"), ExactCell(2.0), ExactCell(4.0),
        ExactCell(6.0),    ExactCell(""),  ExactCell(""),     ExactCell(""),  ExactCell(""),  ExactCell(6.0),
        ExactCell("合計"), ExactCell(2.0), ExactCell(4.0),    ExactCell(6.0), ExactCell(3.0), ExactCell(5.0),
        ExactCell(1.0),    ExactCell(9.0), ExactCell(15.0)}},
      {"PIVOTBY({\"c\";\"d\";\"c\";\"d\";\"c\"},{\"b\",\"p\";\"a\",\"q\";\"b\",\"a\";\"a\",\"z\";\"b\",\"q\"},{5;2;3;4;"
       "1},SUM,0,1,,1,2,,0)",
       5,
       7,
       {ExactCell(""),     ExactCell("a"), ExactCell("a"), ExactCell("b"), ExactCell("b"),    ExactCell("b"),
        ExactCell("合計"), ExactCell(""),  ExactCell("q"), ExactCell("z"), ExactCell("a"),    ExactCell("p"),
        ExactCell("q"),    ExactCell(""),  ExactCell("c"), ExactCell(""),  ExactCell(""),     ExactCell(3.0),
        ExactCell(5.0),    ExactCell(1.0), ExactCell(9.0), ExactCell("d"), ExactCell(2.0),    ExactCell(4.0),
        ExactCell(""),     ExactCell(""),  ExactCell(""),  ExactCell(6.0), ExactCell("合計"), ExactCell(2.0),
        ExactCell(4.0),    ExactCell(3.0), ExactCell(5.0), ExactCell(1.0), ExactCell(15.0)}},
      {"PIVOTBY({\"b\",\"p\";\"a\",\"q\";\"b\",\"a\";\"a\",\"z\";\"b\",\"q\"},{\"c\";\"d\";\"c\";\"d\";\"c\"},{5;2;3;4;"
       "1},SUM,0,1,2,1,,,1)",
       7,
       5,
       {ExactCell(""),     ExactCell(""),  ExactCell("c"), ExactCell("d"), ExactCell("合計"), ExactCell("a"),
        ExactCell("q"),    ExactCell(""),  ExactCell(2.0), ExactCell(2.0), ExactCell("a"),    ExactCell("z"),
        ExactCell(""),     ExactCell(4.0), ExactCell(4.0), ExactCell("b"), ExactCell("a"),    ExactCell(3.0),
        ExactCell(""),     ExactCell(3.0), ExactCell("b"), ExactCell("p"), ExactCell(5.0),    ExactCell(""),
        ExactCell(5.0),    ExactCell("b"), ExactCell("q"), ExactCell(1.0), ExactCell(""),     ExactCell(1.0),
        ExactCell("合計"), ExactCell(""),  ExactCell(9.0), ExactCell(6.0), ExactCell(15.0)}},
      {"PIVOTBY({\"b\",\"p\";\"a\",\"q\";\"b\",\"a\";\"a\",\"z\";\"b\",\"q\"},{\"c\";\"d\";\"c\";\"d\";\"c\"},{5;2;3;4;"
       "1},SUM,0,2,,1,,,1)",
       9,
       5,
       {ExactCell(""),  ExactCell(""),  ExactCell("c"), ExactCell("d"), ExactCell("合計"), ExactCell("a"),
        ExactCell("q"), ExactCell(""),  ExactCell(2.0), ExactCell(2.0), ExactCell("a"),    ExactCell("z"),
        ExactCell(""),  ExactCell(4.0), ExactCell(4.0), ExactCell("a"), ExactCell(""),     ExactCell(""),
        ExactCell(6.0), ExactCell(6.0), ExactCell("b"), ExactCell("a"), ExactCell(3.0),    ExactCell(""),
        ExactCell(3.0), ExactCell("b"), ExactCell("p"), ExactCell(5.0), ExactCell(""),     ExactCell(5.0),
        ExactCell("b"), ExactCell("q"), ExactCell(1.0), ExactCell(""),  ExactCell(1.0),    ExactCell("b"),
        ExactCell(""),  ExactCell(9.0), ExactCell(""),  ExactCell(9.0), ExactCell("総計"), ExactCell(""),
        ExactCell(9.0), ExactCell(6.0), ExactCell(15.0)}},
      {"PIVOTBY({\"b\",\"p\";\"a\",\"q\";\"b\",\"a\";\"a\",\"z\";\"b\",\"q\"},{\"c\";\"d\";\"c\";\"d\";\"c\"},{5;2;3;4;"
       "1},SUM,0,-2,,1,,,1)",
       9,
       5,
       {ExactCell(""),  ExactCell(""),  ExactCell("c"), ExactCell("d"),  ExactCell("合計"), ExactCell("総計"),
        ExactCell(""),  ExactCell(9.0), ExactCell(6.0), ExactCell(15.0), ExactCell("a"),    ExactCell(""),
        ExactCell(""),  ExactCell(6.0), ExactCell(6.0), ExactCell("a"),  ExactCell("q"),    ExactCell(""),
        ExactCell(2.0), ExactCell(2.0), ExactCell("a"), ExactCell("z"),  ExactCell(""),     ExactCell(4.0),
        ExactCell(4.0), ExactCell("b"), ExactCell(""),  ExactCell(9.0),  ExactCell(""),     ExactCell(9.0),
        ExactCell("b"), ExactCell("a"), ExactCell(3.0), ExactCell(""),   ExactCell(3.0),    ExactCell("b"),
        ExactCell("p"), ExactCell(5.0), ExactCell(""),  ExactCell(5.0),  ExactCell("b"),    ExactCell("q"),
        ExactCell(1.0), ExactCell(""),  ExactCell(1.0)}},
      {"PIVOTBY({\"c\";\"d\";\"c\";\"d\";\"c\"},{\"b\",\"p\";\"a\",\"q\";\"b\",\"a\";\"a\",\"z\";\"b\",\"q\"},{5;2;3;4;"
       "1},SUM,0,1,,2,,,1)",
       5,
       9,
       {ExactCell(""),     ExactCell("a"), ExactCell("a"),    ExactCell("a"), ExactCell("b"), ExactCell("b"),
        ExactCell("b"),    ExactCell("b"), ExactCell("総計"), ExactCell(""),  ExactCell("q"), ExactCell("z"),
        ExactCell(""),     ExactCell("a"), ExactCell("p"),    ExactCell("q"), ExactCell(""),  ExactCell(""),
        ExactCell("c"),    ExactCell(""),  ExactCell(""),     ExactCell(""),  ExactCell(3.0), ExactCell(5.0),
        ExactCell(1.0),    ExactCell(9.0), ExactCell(9.0),    ExactCell("d"), ExactCell(2.0), ExactCell(4.0),
        ExactCell(6.0),    ExactCell(""),  ExactCell(""),     ExactCell(""),  ExactCell(""),  ExactCell(6.0),
        ExactCell("合計"), ExactCell(2.0), ExactCell(4.0),    ExactCell(6.0), ExactCell(3.0), ExactCell(5.0),
        ExactCell(1.0),    ExactCell(9.0), ExactCell(15.0)}},
      {"PIVOTBY({\"c\";\"d\";\"c\";\"d\";\"c\"},{\"b\",\"p\";\"a\",\"q\";\"b\",\"a\";\"a\",\"z\";\"b\",\"q\"},{5;2;3;4;"
       "1},SUM,0,1,,1,2,,1)",
       5,
       7,
       {ExactCell(""),     ExactCell("a"), ExactCell("a"), ExactCell("b"), ExactCell("b"),    ExactCell("b"),
        ExactCell("合計"), ExactCell(""),  ExactCell("q"), ExactCell("z"), ExactCell("a"),    ExactCell("p"),
        ExactCell("q"),    ExactCell(""),  ExactCell("c"), ExactCell(""),  ExactCell(""),     ExactCell(3.0),
        ExactCell(5.0),    ExactCell(1.0), ExactCell(9.0), ExactCell("d"), ExactCell(2.0),    ExactCell(4.0),
        ExactCell(""),     ExactCell(""),  ExactCell(""),  ExactCell(6.0), ExactCell("合計"), ExactCell(2.0),
        ExactCell(4.0),    ExactCell(3.0), ExactCell(5.0), ExactCell(1.0), ExactCell(15.0)}},
      {"PIVOTBY({\"b\",\"p\";\"a\",\"q\";\"b\",\"a\";\"a\",\"z\";\"b\",\"q\"},{\"c\";\"d\";\"c\";\"d\";\"c\"},{5;2;3;4;"
       "1},SUM,0,1,,1,,,2)",
       7,
       5,
       {ExactCell(""),     ExactCell(""),  ExactCell("c"), ExactCell("d"), ExactCell("合計"), ExactCell("a"),
        ExactCell("q"),    ExactCell(""),  ExactCell(2.0), ExactCell(2.0), ExactCell("a"),    ExactCell("z"),
        ExactCell(""),     ExactCell(4.0), ExactCell(4.0), ExactCell("b"), ExactCell("a"),    ExactCell(3.0),
        ExactCell(""),     ExactCell(3.0), ExactCell("b"), ExactCell("p"), ExactCell(5.0),    ExactCell(""),
        ExactCell(5.0),    ExactCell("b"), ExactCell("q"), ExactCell(1.0), ExactCell(""),     ExactCell(1.0),
        ExactCell("合計"), ExactCell(""),  ExactCell(9.0), ExactCell(6.0), ExactCell(15.0)}},
      {"PIVOTBY({\"A\";\"B\";\"A\"},{\"x\";\"x\";\"y\"},{1;2;3},SUM,0,0,,0,,,0)",
       3,
       3,
       {ExactCell(""), ExactCell("x"), ExactCell("y"), ExactCell("A"), ExactCell(1.0), ExactCell(3.0), ExactCell("B"),
        ExactCell(2.0), ExactCell("")}},
      {"PIVOTBY({\"A\";\"B\";\"A\"},{\"x\";\"x\";\"y\"},{1;2;3},SUM,0,0,,0,,,1)",
       3,
       3,
       {ExactCell(""), ExactCell("x"), ExactCell("y"), ExactCell("A"), ExactCell(1.0), ExactCell(3.0), ExactCell("B"),
        ExactCell(2.0), ExactCell("")}},
      {"PIVOTBY({\"x\",\"p\";\"y\",\"q\";\"x\",\"q\"},{\"c\";\"c\";\"d\"},{1;2;3},SUM,0,2,,0,,,1)",
       7,
       4,
       {ExactCell(""),     ExactCell(""), ExactCell("c"), ExactCell("d"), ExactCell("x"), ExactCell("p"),
        ExactCell(1.0),    ExactCell(""), ExactCell("x"), ExactCell("q"), ExactCell(""),  ExactCell(3.0),
        ExactCell("x"),    ExactCell(""), ExactCell(1.0), ExactCell(3.0), ExactCell("y"), ExactCell("q"),
        ExactCell(2.0),    ExactCell(""), ExactCell("y"), ExactCell(""),  ExactCell(2.0), ExactCell(""),
        ExactCell("総計"), ExactCell(""), ExactCell(3.0), ExactCell(3.0)}},
      {"PIVOTBY({\"x\",\"p\";\"y\",\"q\";\"x\",\"q\"},{\"c\";\"c\";\"d\"},{1;2;3},SUM,0,2,,0,,,0)",
       7,
       4,
       {ExactCell(""),     ExactCell(""), ExactCell("c"), ExactCell("d"), ExactCell("x"), ExactCell("p"),
        ExactCell(1.0),    ExactCell(""), ExactCell("x"), ExactCell("q"), ExactCell(""),  ExactCell(3.0),
        ExactCell("x"),    ExactCell(""), ExactCell(1.0), ExactCell(3.0), ExactCell("y"), ExactCell("q"),
        ExactCell(2.0),    ExactCell(""), ExactCell("y"), ExactCell(""),  ExactCell(2.0), ExactCell(""),
        ExactCell("総計"), ExactCell(""), ExactCell(3.0), ExactCell(3.0)}},
      {"PIVOTBY({\"A\";\"B\";\"A\"},{\"x\";\"x\";\"y\"},{1;2;3},SUM,0,0,,0,,)",
       3,
       3,
       {ExactCell(""), ExactCell("x"), ExactCell("y"), ExactCell("A"), ExactCell(1.0), ExactCell(3.0), ExactCell("B"),
        ExactCell(2.0), ExactCell("")}},
  };
  for (const excel_parity::ExactCase& c : cases) {
    SCOPED_TRACE(c.formula);
    excel_parity::ExpectExactCells(EvalSrc(c.formula), c);
  }
}

// A value sort on a two-level row axis ranks each outer group by its total and
// orders the leaves within it.
TEST(PivotBySort, RowValueSortRanksOuterGroupsByTheirTotals) {
  const std::vector<excel_parity::ExactCase> cases = {
      {"PIVOTBY({\"x\",\"p\";\"x\",\"q\";\"y\",\"p\";\"y\",\"q\";\"x\",\"p\"},{\"c\";\"d\";\"c\";\"c\";\"d\"},{1;2;3;4;"
       "5},SUM,0,0,3,1)",
       5,
       5,
       {ExactCell(""),  ExactCell(""),  ExactCell("c"), ExactCell("d"), ExactCell("合計"),
        ExactCell("y"), ExactCell("p"), ExactCell(3.0), ExactCell(""),  ExactCell(3.0),
        ExactCell("y"), ExactCell("q"), ExactCell(4.0), ExactCell(""),  ExactCell(4.0),
        ExactCell("x"), ExactCell("q"), ExactCell(""),  ExactCell(2.0), ExactCell(2.0),
        ExactCell("x"), ExactCell("p"), ExactCell(1.0), ExactCell(5.0), ExactCell(6.0)}},
      {"PIVOTBY({\"x\",\"p\";\"x\",\"q\";\"y\",\"p\";\"y\",\"q\";\"x\",\"p\"},{\"c\";\"d\";\"c\";\"c\";\"d\"},{1;2;3;4;"
       "5},SUM,0,0,-3,1)",
       5,
       5,
       {ExactCell(""),  ExactCell(""),  ExactCell("c"), ExactCell("d"), ExactCell("合計"),
        ExactCell("x"), ExactCell("p"), ExactCell(1.0), ExactCell(5.0), ExactCell(6.0),
        ExactCell("x"), ExactCell("q"), ExactCell(""),  ExactCell(2.0), ExactCell(2.0),
        ExactCell("y"), ExactCell("q"), ExactCell(4.0), ExactCell(""),  ExactCell(4.0),
        ExactCell("y"), ExactCell("p"), ExactCell(3.0), ExactCell(""),  ExactCell(3.0)}},
      {"PIVOTBY({\"x\",\"p\";\"x\",\"q\";\"y\",\"p\";\"y\",\"q\";\"x\",\"p\"},{\"c\";\"d\";\"c\";\"c\";\"d\"},{1;2;3;4;"
       "5},SUM,0,2,3,1)",
       8,
       5,
       {ExactCell(""),  ExactCell(""),  ExactCell("c"), ExactCell("d"), ExactCell("合計"), ExactCell("y"),
        ExactCell("p"), ExactCell(3.0), ExactCell(""),  ExactCell(3.0), ExactCell("y"),    ExactCell("q"),
        ExactCell(4.0), ExactCell(""),  ExactCell(4.0), ExactCell("y"), ExactCell(""),     ExactCell(7.0),
        ExactCell(""),  ExactCell(7.0), ExactCell("x"), ExactCell("q"), ExactCell(""),     ExactCell(2.0),
        ExactCell(2.0), ExactCell("x"), ExactCell("p"), ExactCell(1.0), ExactCell(5.0),    ExactCell(6.0),
        ExactCell("x"), ExactCell(""),  ExactCell(1.0), ExactCell(7.0), ExactCell(8.0),    ExactCell("総計"),
        ExactCell(""),  ExactCell(8.0), ExactCell(7.0), ExactCell(15.0)}},
  };
  for (const excel_parity::ExactCase& c : cases) {
    SCOPED_TRACE(c.formula);
    excel_parity::ExpectExactCells(EvalSrc(c.formula), c);
  }
}

// A value sort on a two-level column axis keeps the outer keys ascending under
// either sign and orders only the innermost keys by value.
TEST(PivotBySort, ColValueSortKeepsOuterKeysAscending) {
  struct Case {
    const char* formula;
    const char* inner[4];
    double value[4];
    std::uint32_t body_row;
  };
  const Case cases[] = {
      {"PIVOTBY({\"k\";\"k\";\"k\";\"k\"},{\"p\",\"a\";\"p\",\"b\";\"q\",\"c\";\"q\",\"d\"},"
       "{2;1;5;7},SUM,0,0,,0,-3)",
       {"a", "b", "d", "c"},
       {2.0, 1.0, 7.0, 5.0},
       2U},
      {"PIVOTBY({\"k\";\"k\";\"k\";\"k\"},{\"p\",\"a\";\"p\",\"b\";\"q\",\"c\";\"q\",\"d\"},"
       "{2;1;5;7},SUM,0,1,,0,-3)",
       {"a", "b", "d", "c"},
       {2.0, 1.0, 7.0, 5.0},
       2U},
      {"PIVOTBY({\"k\";\"k\";\"k\";\"k\"},{\"p\",\"a\";\"p\",\"b\";\"q\",\"c\";\"q\",\"d\"},"
       "{2;1;5;7},SUM,0,-1,,0,-3)",
       {"a", "b", "d", "c"},
       {2.0, 1.0, 7.0, 5.0},
       3U},
      {"PIVOTBY({\"k\";\"k\";\"k\";\"k\"},{\"p\",\"a\";\"p\",\"b\";\"q\",\"c\";\"q\",\"d\"},"
       "{2;1;5;7},SUM,0,0,,0,3)",
       {"b", "a", "c", "d"},
       {1.0, 2.0, 5.0, 7.0},
       2U},
      {"PIVOTBY({\"k\";\"k\";\"k\";\"k\"},{\"p\",\"a\";\"p\",\"b\";\"q\",\"c\";\"q\",\"d\"},"
       "{2;1;5;7},SUM,0,1,,0,3)",
       {"b", "a", "c", "d"},
       {1.0, 2.0, 5.0, 7.0},
       2U},
      {"PIVOTBY({\"k\";\"k\";\"k\";\"k\"},{\"p\",\"a\";\"p\",\"b\";\"q\",\"c\";\"q\",\"d\"},"
       "{2;1;5;7},SUM,0,-1,,0,3)",
       {"b", "a", "c", "d"},
       {1.0, 2.0, 5.0, 7.0},
       3U},
  };
  const char* const outer[] = {"p", "p", "q", "q"};
  for (const Case& c : cases) {
    SCOPED_TRACE(c.formula);
    const Value v = EvalSrc(c.formula);
    ASSERT_TRUE(v.is_array()) << v.debug_to_string();
    ASSERT_EQ(v.as_array_cols(), 5U);
    for (std::uint32_t i = 0; i < 4U; ++i) {
      SCOPED_TRACE(i);
      ASSERT_TRUE(Cell(v, 0, i + 1U).is_text());
      ASSERT_TRUE(Cell(v, 1, i + 1U).is_text());
      ASSERT_TRUE(Cell(v, c.body_row, i + 1U).is_number());
      EXPECT_EQ(Cell(v, 0, i + 1U).as_text(), outer[i]);
      EXPECT_EQ(Cell(v, 1, i + 1U).as_text(), c.inner[i]);
      EXPECT_EQ(Cell(v, c.body_row, i + 1U).as_number(), c.value[i]);
    }
  }
}

TEST(PivotByRelativeTo, RejectsValuesOutsideZeroToFour) {
  const char* const formulas[] = {
      "PIVOTBY({\"x\",\"p\";\"x\",\"q\";\"y\",\"p\";\"y\",\"q\";\"x\",\"p\"},{\"c\";\"d\";\"c\";\"c\";\"d\"},{1;2;3;4;"
      "5},PERCENTOF,0,2,,1,,,5)",
      "PIVOTBY({\"x\",\"p\";\"x\",\"q\";\"y\",\"p\";\"y\",\"q\";\"x\",\"p\"},{\"c\";\"d\";\"c\";\"c\";\"d\"},{1;2;3;4;"
      "5},PERCENTOF,0,2,,1,,,-1)",
      "PIVOTBY({\"x\",\"p\";\"x\",\"q\";\"y\",\"p\";\"y\",\"q\";\"x\",\"p\"},{\"c\";\"d\";\"c\";\"c\";\"d\"},{1;2;3;4;"
      "5},PERCENTOF,0,2,,1,,,\"x\")",
  };
  for (const char* formula : formulas) {
    const Value v = EvalSrc(formula);
    ASSERT_TRUE(v.is_error()) << formula << ": " << v.debug_to_string();
    EXPECT_EQ(v.as_error(), ErrorCode::Value) << formula;
  }
}

TEST(PivotByRelativeTo, OmittedSlotEqualsTenArgumentForm) {
  const char* const base =
      "PIVOTBY({\"x\",\"p\";\"x\",\"q\";\"y\",\"p\"},{\"c\";\"d\";\"c\"},{1;2;3},PERCENTOF,0,2,,1,,";
  const Value ten = EvalSrc(std::string(base) + ")");
  ASSERT_TRUE(ten.is_array()) << ten.debug_to_string();
  const std::string ten_text = ten.debug_to_string();
  const Value eleven = EvalSrc(std::string(base) + ",)");
  EXPECT_EQ(eleven.debug_to_string(), ten_text);
}

TEST(PivotBy, TotalDepthBeyondTheKeyColumnsIsValueError) {
  const char* const formulas[] = {
      // Two row keys: depth 3 does not fit.
      "=PIVOTBY({\"A\",\"a\";\"B\",\"b\"}, {\"X\";\"Y\"}, {1;2}, SUM, 0, 3)",
      // Three column keys fit depth 3 but not 4.
      "=PIVOTBY({\"A\";\"B\"}, {\"c\",\"m\",\"u\";\"c\",\"m\",\"v\"}, {1;2}, SUM, 0, 0,, 4)",
      "=PIVOTBY({\"A\";\"B\"}, {\"X\";\"Y\"}, {1;2}, SUM, 0, 2.5)",
  };
  for (const char* formula : formulas) {
    const Value v = EvalSrc(formula);
    ASSERT_TRUE(v.is_error()) << formula << ": " << v.debug_to_string();
    EXPECT_EQ(v.as_error(), ErrorCode::Value) << formula;
  }
}

TEST(PivotBy, ColTotalDepthThreeNestsPrefixSubtotalColumns) {
  const Value v = EvalSrc(
      "=PIVOTBY({\"A\";\"A\";\"B\"}, {\"c\",\"m\",\"u\";\"c\",\"m\",\"v\";\"d\",\"n\",\"u\"}, {1;2;4}, SUM, 0, 0,, 3)");
  ASSERT_TRUE(v.is_array()) << v.debug_to_string();
  ASSERT_EQ(v.as_array_rows(), 5U);  // three header rows + two body rows
  ASSERT_EQ(v.as_array_cols(), 9U);  // key + 7 column nodes + grand total
  const char* const headers[3][8] = {{"c", "c", "c", "c", "d", "d", "d", "総計"},
                                     {"m", "m", "m", "", "n", "n", "", ""},
                                     {"u", "v", "", "", "u", "", "", ""}};
  for (std::uint32_t r = 0; r < 3U; ++r) {
    for (std::uint32_t c = 0; c < 8U; ++c) {
      EXPECT_EQ(std::string(Cell(v, r, c + 1U).as_text()), headers[r][c]) << "header " << r << "," << c;
    }
  }
  const double a_row[8] = {1, 2, 3, 3, -1, -1, -1, 3};
  const double b_row[8] = {-1, -1, -1, -1, 4, 4, 4, 4};
  for (std::uint32_t c = 0; c < 8U; ++c) {
    if (a_row[c] < 0) {
      EXPECT_TRUE(IsPlaceholder(Cell(v, 3, c + 1U))) << "A col " << c;
    } else {
      EXPECT_EQ(Cell(v, 3, c + 1U).as_number(), a_row[c]) << "A col " << c;
    }
    if (b_row[c] < 0) {
      EXPECT_TRUE(IsPlaceholder(Cell(v, 4, c + 1U))) << "B col " << c;
    } else {
      EXPECT_EQ(Cell(v, 4, c + 1U).as_number(), b_row[c]) << "B col " << c;
    }
  }
}

TEST(PivotByRelativeTo, ParentRowOfALeafIsTheNextShorterPrefix) {
  // Three row keys at depth 1: the parent of leaf (x,p,m) is (x,p), not (x).
  const Value v = EvalSrc(
      "=PIVOTBY({\"x\",\"p\",\"m\";\"x\",\"p\",\"n\";\"x\",\"q\",\"m\"}, {\"c\";\"c\";\"c\"}, {1;3;4}, "
      "PERCENTOF, 0, 1,,,,, 4)");
  ASSERT_TRUE(v.is_array()) << v.debug_to_string();
  ASSERT_EQ(v.as_array_rows(), 5U);  // col-axis row + 3 body rows + grand total
  EXPECT_EQ(Cell(v, 1, 3).as_number(), 0.25);
  EXPECT_EQ(Cell(v, 2, 3).as_number(), 0.75);
  EXPECT_EQ(Cell(v, 3, 3).as_number(), 1.0);
}

// With three column fields a key column ranks by its total only when that total is a shown subtotal.
TEST(PivotBySort, ColValueSortRanksOnlySubtotalledKeysByTheirTotals) {
  struct Case {
    const char* tail;
    std::vector<std::string> middle;
    std::vector<double> value;
  };
  const Case cases[] = {
      {"0,4)", {"a", "a", "b", "b", "a", "a", "b"}, {4, 5, 1, 3, 1, 2, 1}},
      {"2,4)", {"a", "a", "b", "", "a", "a", "b", "b", "", ""}, {1, 2, 1, 4, 4, 5, 1, 3, 13, 17}},
      {"-2,4)", {"", "", "a", "a", "b", "", "a", "a", "b", "b"}, {17, 4, 1, 2, 1, 13, 4, 5, 1, 3}},
      {"3,4)",
       {"b", "b", "a", "a", "a", "", "b", "b", "b", "a", "a", "a", "", ""},
       {1, 1, 1, 2, 3, 4, 1, 3, 4, 4, 5, 9, 13, 17}},
  };
  const std::string head =
      "PIVOTBY({\"k\";\"k\";\"k\";\"k\";\"k\";\"k\";\"k\"},{\"p\",\"a\",\"x\";\"p\",\"a\",\"y\";\"p\",\"b\",\"x\";"
      "\"p\",\"b\",\"y\";\"q\",\"a\",\"x\";\"q\",\"a\",\"y\";\"q\",\"b\",\"x\"},{5;4;3;1;2;1;1},SUM,0,0,,";
  for (const Case& c : cases) {
    SCOPED_TRACE(c.tail);
    const std::string formula = head + c.tail;
    const Value v = EvalSrc(formula);
    ASSERT_TRUE(v.is_array()) << v.debug_to_string();
    ASSERT_EQ(v.as_array_cols(), c.value.size() + 1U);
    for (std::uint32_t i = 0; i < c.value.size(); ++i) {
      SCOPED_TRACE(i);
      const Value& middle = Cell(v, 1, i + 1U);
      EXPECT_EQ(middle.is_text() ? std::string(middle.as_text()) : std::string(), c.middle[i]);
      ASSERT_TRUE(Cell(v, 3, i + 1U).is_number());
      EXPECT_EQ(Cell(v, 3, i + 1U).as_number(), c.value[i]);
    }
  }
}

// The rows sort by a value column only where the report shows their totals.
TEST(PivotBy, RowValueSortNeedsTheRowTotals) {
  const struct {
    const char* sort;
    const char* depth;
    const char* expected;
  } cases[] = {{"-2", "0", "abcd"}, {"2", "0", "abcd"},   {"-2", "1", "dcab"},
               {"2", "1", "bacd"},  {"-2", "-1", "dcab"}, {"2", "-1", "bacd"}};
  for (const auto& c : cases) {
    const std::string formula =
        std::string("=PIVOTBY({\"a\";\"b\";\"c\";\"d\"},{\"k\";\"k\";\"k\";\"k\"},{2;1;5;7},SUM,0,0,") + c.sort + "," +
        c.depth + ")";
    const Value v = EvalSrc(formula);
    ASSERT_TRUE(v.is_array()) << formula;
    ASSERT_EQ(v.as_array_rows(), 5U) << formula;
    std::string order;
    for (std::uint32_t r = 1; r < 5U; ++r) {
      order += Cell(v, r, 0).as_text();
    }
    EXPECT_EQ(order, c.expected) << formula;
  }
}

}  // namespace
}  // namespace eval
}  // namespace formulon
