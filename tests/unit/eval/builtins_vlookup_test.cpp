//
// End-to-end tests for the lazy-dispatched VLOOKUP and HLOOKUP functions.
// Both share a `lookup_scan` helper in `tree_walker.cpp` that walks the
// first column (VLOOKUP) or first row (HLOOKUP) of the table_array and
// returns a cell offset by the caller-supplied column / row index.

#include <cstdint>
#include <string>
#include <string_view>
#include <utility>

#include "eval/eval_context.h"
#include "eval/eval_profile_scope.h"
#include "eval/eval_state.h"
#include "eval/function_registry.h"
#include "eval/host_call.h"
#include "eval/host_functions.h"
#include "eval/tree_walker.h"
#include "excel_profile.h"
#include "gtest/gtest.h"
#include "parser/ast.h"
#include "parser/parser.h"
#include "sheet.h"
#include "util/test_eval_helpers.h"
#include "utils/arena.h"
#include "utils/error.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace eval {
namespace {

using formulon::test::EvalSource;
using formulon::test::EvalSourceIn;

void ExpectArrayShape(const Value& value, std::uint32_t rows, std::uint32_t cols) {
  ASSERT_TRUE(value.is_array()) << value.debug_to_string();
  EXPECT_EQ(value.as_array_rows(), rows);
  EXPECT_EQ(value.as_array_cols(), cols);
}

// ---------------------------------------------------------------------------
// VLOOKUP
// ---------------------------------------------------------------------------

TEST(BuiltinsVLookup, ExactNumericFirstColumn) {
  // First column is {10, 20, 30, 20}. Exact match (range_lookup=FALSE) on
  // 20 returns row 2's second column value.
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(10.0));
  wb.sheet(0).set_cell_value(0, 1, Value::text("ten"));
  wb.sheet(0).set_cell_value(1, 0, Value::number(20.0));
  wb.sheet(0).set_cell_value(1, 1, Value::text("twenty"));
  wb.sheet(0).set_cell_value(2, 0, Value::number(30.0));
  wb.sheet(0).set_cell_value(2, 1, Value::text("thirty"));
  wb.sheet(0).set_cell_value(3, 0, Value::number(20.0));  // duplicate, ignored
  wb.sheet(0).set_cell_value(3, 1, Value::text("other twenty"));
  const Value v = EvalSourceIn("=VLOOKUP(20, A1:B4, 2, FALSE)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_text()) << "kind=" << static_cast<int>(v.kind());
  EXPECT_EQ(v.as_text(), "twenty");
}

TEST(BuiltinsVLookup, ArrayLiteralTablePreservesTwoDimensions) {
  const Value v = EvalSource("=VLOOKUP(2,{1,\"a\";2,\"b\"},2,FALSE)");
  ASSERT_TRUE(v.is_text()) << v.debug_to_string();
  EXPECT_EQ(v.as_text(), "b");
}

TEST(BuiltinsVLookup, ExactFullwidthDigitsFollowHostFolding) {
  struct ProfileCase {
    ExcelProfile profile;
    bool folds_fullwidth_digits;
  };
  const ProfileCase cases[] = {
      {mac_365_ja_jp_profile(), true},
      {mac_365_en_us_profile(), true},
      {win_365_ja_jp_profile(), false},
      {win_365_en_us_profile(), false},
  };

  for (const ProfileCase& test_case : cases) {
    SCOPED_TRACE(excel_profile_id(test_case.profile));
    Workbook wb = Workbook::create();
    wb.set_excel_profile(test_case.profile);
    const Value v = EvalSourceIn("=VLOOKUP(\"１２３\",{\"123\",\"hit\";\"456\",\"miss\"},2,FALSE)", wb, wb.sheet(0));
    if (test_case.folds_fullwidth_digits) {
      ASSERT_TRUE(v.is_text());
      EXPECT_EQ(v.as_text(), "hit");
    } else {
      ASSERT_TRUE(v.is_error());
      EXPECT_EQ(v.as_error(), ErrorCode::NA);
    }
  }
}

TEST(BuiltinsVLookup, ArrayLookupValueExactPreservesShapeAndErrors) {
  const Value v = EvalSource("=VLOOKUP({20,99;#DIV/0!,10},{10,\"ten\";20,\"twenty\";30,\"thirty\"},2,FALSE)");
  ExpectArrayShape(v, 2U, 2U);
  const Value* cells = v.as_array_cells();
  ASSERT_TRUE(cells[0].is_text());
  EXPECT_EQ(cells[0].as_text(), "twenty");
  ASSERT_TRUE(cells[1].is_error());
  EXPECT_EQ(cells[1].as_error(), ErrorCode::NA);
  ASSERT_TRUE(cells[2].is_error());
  EXPECT_EQ(cells[2].as_error(), ErrorCode::Div0);
  ASSERT_TRUE(cells[3].is_text());
  EXPECT_EQ(cells[3].as_text(), "ten");
}

TEST(BuiltinsVLookup, ArrayLookupValueNestedSequenceMapsOnce) {
  const Value v = EvalSource("=VLOOKUP(SEQUENCE(3,1,20,-10),{10,\"ten\";20,\"twenty\";30,\"thirty\"},2,FALSE)");
  ExpectArrayShape(v, 3U, 1U);
  const Value* cells = v.as_array_cells();
  ASSERT_TRUE(cells[0].is_text());
  EXPECT_EQ(cells[0].as_text(), "twenty");
  ASSERT_TRUE(cells[1].is_text());
  EXPECT_EQ(cells[1].as_text(), "ten");
  ASSERT_TRUE(cells[2].is_error());
  EXPECT_EQ(cells[2].as_error(), ErrorCode::NA);
}

TEST(BuiltinsVLookup, ExactTextCaseInsensitive) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::text("apple"));
  wb.sheet(0).set_cell_value(0, 1, Value::number(1.0));
  wb.sheet(0).set_cell_value(1, 0, Value::text("Banana"));
  wb.sheet(0).set_cell_value(1, 1, Value::number(2.0));
  wb.sheet(0).set_cell_value(2, 0, Value::text("CHERRY"));
  wb.sheet(0).set_cell_value(2, 1, Value::number(3.0));
  const Value v = EvalSourceIn("=VLOOKUP(\"banana\", A1:B3, 2, FALSE)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 2.0);
}

TEST(BuiltinsVLookup, ExactWildcardStar) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::text("Banana"));
  wb.sheet(0).set_cell_value(0, 1, Value::number(100.0));
  wb.sheet(0).set_cell_value(1, 0, Value::text("Apple"));
  wb.sheet(0).set_cell_value(1, 1, Value::number(200.0));
  wb.sheet(0).set_cell_value(2, 0, Value::text("Apricot"));
  wb.sheet(0).set_cell_value(2, 1, Value::number(300.0));
  // "A*" matches "Apple" first.
  const Value v = EvalSourceIn("=VLOOKUP(\"A*\", A1:B3, 2, FALSE)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 200.0);
}

TEST(BuiltinsVLookup, ExactWildcardQuestion) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::text("cab"));
  wb.sheet(0).set_cell_value(0, 1, Value::number(1.0));
  wb.sheet(0).set_cell_value(1, 0, Value::text("ab"));
  wb.sheet(0).set_cell_value(1, 1, Value::number(2.0));
  wb.sheet(0).set_cell_value(2, 0, Value::text("abc"));
  wb.sheet(0).set_cell_value(2, 1, Value::number(3.0));
  // "?b" matches exactly a 2-byte string whose 2nd char is 'b' -> "ab".
  const Value v = EvalSourceIn("=VLOOKUP(\"?b\", A1:B3, 2, FALSE)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 2.0);
}

TEST(BuiltinsVLookup, ExactWildcardEscape) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::text("foo"));
  wb.sheet(0).set_cell_value(0, 1, Value::number(1.0));
  wb.sheet(0).set_cell_value(1, 0, Value::text("*"));
  wb.sheet(0).set_cell_value(1, 1, Value::number(2.0));
  wb.sheet(0).set_cell_value(2, 0, Value::text("bar"));
  wb.sheet(0).set_cell_value(2, 1, Value::number(3.0));
  // "~*" is the literal asterisk.
  const Value v = EvalSourceIn("=VLOOKUP(\"~*\", A1:B3, 2, FALSE)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 2.0);
}

TEST(BuiltinsVLookup, ExactNoMatchIsNa) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(1.0));
  wb.sheet(0).set_cell_value(0, 1, Value::number(10.0));
  wb.sheet(0).set_cell_value(1, 0, Value::number(2.0));
  wb.sheet(0).set_cell_value(1, 1, Value::number(20.0));
  const Value v = EvalSourceIn("=VLOOKUP(99, A1:B2, 2, FALSE)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::NA);
}

TEST(BuiltinsVLookup, ApproximateMiddleHit) {
  // Ascending first column; target 7 -> last row with value <= 7 is row 2
  // (value 5), and we pull the 2nd column there.
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(1.0));
  wb.sheet(0).set_cell_value(0, 1, Value::text("one"));
  wb.sheet(0).set_cell_value(1, 0, Value::number(5.0));
  wb.sheet(0).set_cell_value(1, 1, Value::text("five"));
  wb.sheet(0).set_cell_value(2, 0, Value::number(10.0));
  wb.sheet(0).set_cell_value(2, 1, Value::text("ten"));
  const Value v = EvalSourceIn("=VLOOKUP(7, A1:B3, 2, TRUE)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "five");
}

TEST(BuiltinsVLookup, ApproximateSmallerThanFirstIsNa) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(5.0));
  wb.sheet(0).set_cell_value(0, 1, Value::text("five"));
  wb.sheet(0).set_cell_value(1, 0, Value::number(10.0));
  wb.sheet(0).set_cell_value(1, 1, Value::text("ten"));
  const Value v = EvalSourceIn("=VLOOKUP(1, A1:B2, 2, TRUE)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::NA);
}

TEST(BuiltinsVLookup, ApproximateBetweenCellsPicksSmaller) {
  // Target 7 falls between 5 and 10 -> picks 5 (last row with value <= 7).
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(1.0));
  wb.sheet(0).set_cell_value(0, 1, Value::number(100.0));
  wb.sheet(0).set_cell_value(1, 0, Value::number(5.0));
  wb.sheet(0).set_cell_value(1, 1, Value::number(500.0));
  wb.sheet(0).set_cell_value(2, 0, Value::number(10.0));
  wb.sheet(0).set_cell_value(2, 1, Value::number(1000.0));
  const Value v = EvalSourceIn("=VLOOKUP(7, A1:B3, 2, TRUE)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 500.0);
}

TEST(BuiltinsVLookup, ApproximateLargerThanAllPicksLast) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(1.0));
  wb.sheet(0).set_cell_value(0, 1, Value::text("one"));
  wb.sheet(0).set_cell_value(1, 0, Value::number(5.0));
  wb.sheet(0).set_cell_value(1, 1, Value::text("five"));
  wb.sheet(0).set_cell_value(2, 0, Value::number(10.0));
  wb.sheet(0).set_cell_value(2, 1, Value::text("ten"));
  const Value v = EvalSourceIn("=VLOOKUP(999, A1:B3, 2, TRUE)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "ten");
}

TEST(BuiltinsVLookup, OmittedRangeLookupDefaultsToTrue) {
  // Omit the 4th arg: should behave identically to range_lookup=TRUE
  // (approximate match).
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(1.0));
  wb.sheet(0).set_cell_value(0, 1, Value::number(100.0));
  wb.sheet(0).set_cell_value(1, 0, Value::number(5.0));
  wb.sheet(0).set_cell_value(1, 1, Value::number(500.0));
  wb.sheet(0).set_cell_value(2, 0, Value::number(10.0));
  wb.sheet(0).set_cell_value(2, 1, Value::number(1000.0));
  const Value v = EvalSourceIn("=VLOOKUP(7, A1:B3, 2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 500.0);
}

TEST(BuiltinsVLookup, ColIndexLessThanOneIsValueError) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(1.0));
  wb.sheet(0).set_cell_value(0, 1, Value::number(10.0));
  const Value v = EvalSourceIn("=VLOOKUP(1, A1:B1, 0, FALSE)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsVLookup, ColIndexBeyondColumnsIsRefError) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(1.0));
  wb.sheet(0).set_cell_value(0, 1, Value::number(10.0));
  const Value v = EvalSourceIn("=VLOOKUP(1, A1:B1, 5, FALSE)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Ref);
}

TEST(BuiltinsVLookup, LookupValueErrorPropagates) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(1.0));
  wb.sheet(0).set_cell_value(0, 1, Value::number(10.0));
  const Value v = EvalSourceIn("=VLOOKUP(#DIV/0!, A1:B1, 2, FALSE)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Div0);
}

TEST(BuiltinsVLookup, SingleColumnRange) {
  // cols == 1, col_index_num = 1 -> returns the first-column cell itself.
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(10.0));
  wb.sheet(0).set_cell_value(1, 0, Value::number(20.0));
  wb.sheet(0).set_cell_value(2, 0, Value::number(30.0));
  const Value v = EvalSourceIn("=VLOOKUP(20, A1:A3, 1, FALSE)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 20.0);
}

TEST(BuiltinsVLookup, CrossSheetTableArray) {
  Workbook wb = Workbook::create();
  wb.add_sheet("Data");
  wb.sheet(1).set_cell_value(0, 0, Value::text("alpha"));
  wb.sheet(1).set_cell_value(0, 1, Value::number(1.0));
  wb.sheet(1).set_cell_value(1, 0, Value::text("beta"));
  wb.sheet(1).set_cell_value(1, 1, Value::number(2.0));
  wb.sheet(1).set_cell_value(2, 0, Value::text("gamma"));
  wb.sheet(1).set_cell_value(2, 1, Value::number(3.0));
  const Value v = EvalSourceIn("=VLOOKUP(\"beta\", Data!A1:B3, 2, FALSE)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 2.0);
}

TEST(BuiltinsVLookup, TwoDimensionalMixedColumns) {
  // Mixed text / numeric columns; return a text column using a numeric
  // first-column lookup.
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(1.0));
  wb.sheet(0).set_cell_value(0, 1, Value::text("alpha"));
  wb.sheet(0).set_cell_value(0, 2, Value::number(100.0));
  wb.sheet(0).set_cell_value(1, 0, Value::number(2.0));
  wb.sheet(0).set_cell_value(1, 1, Value::text("beta"));
  wb.sheet(0).set_cell_value(1, 2, Value::number(200.0));
  wb.sheet(0).set_cell_value(2, 0, Value::number(3.0));
  wb.sheet(0).set_cell_value(2, 1, Value::text("gamma"));
  wb.sheet(0).set_cell_value(2, 2, Value::number(300.0));
  const Value v = EvalSourceIn("=VLOOKUP(2, A1:C3, 2, FALSE)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "beta");
}

TEST(BuiltinsVLookup, WrongArityIsValueError) {
  EXPECT_EQ(EvalSource("=VLOOKUP(1)").as_error(), ErrorCode::Value);
  EXPECT_EQ(EvalSource("=VLOOKUP(1, 2)").as_error(), ErrorCode::Value);
}

// ---------------------------------------------------------------------------
// HLOOKUP
// ---------------------------------------------------------------------------

TEST(BuiltinsHLookup, ExactNumericFirstRow) {
  // First row {10, 20, 30}; row_index_num=2 returns the cell directly
  // below the matched column.
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(10.0));
  wb.sheet(0).set_cell_value(0, 1, Value::number(20.0));
  wb.sheet(0).set_cell_value(0, 2, Value::number(30.0));
  wb.sheet(0).set_cell_value(1, 0, Value::text("ten"));
  wb.sheet(0).set_cell_value(1, 1, Value::text("twenty"));
  wb.sheet(0).set_cell_value(1, 2, Value::text("thirty"));
  const Value v = EvalSourceIn("=HLOOKUP(20, A1:C2, 2, FALSE)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "twenty");
}

TEST(BuiltinsHLookup, ArrayLookupValueExactPreservesShapeAndErrors) {
  const Value v = EvalSource("=HLOOKUP({20,99;#DIV/0!,10},{10,20,30;\"ten\",\"twenty\",\"thirty\"},2,FALSE)");
  ExpectArrayShape(v, 2U, 2U);
  const Value* cells = v.as_array_cells();
  ASSERT_TRUE(cells[0].is_text());
  EXPECT_EQ(cells[0].as_text(), "twenty");
  ASSERT_TRUE(cells[1].is_error());
  EXPECT_EQ(cells[1].as_error(), ErrorCode::NA);
  ASSERT_TRUE(cells[2].is_error());
  EXPECT_EQ(cells[2].as_error(), ErrorCode::Div0);
  ASSERT_TRUE(cells[3].is_text());
  EXPECT_EQ(cells[3].as_text(), "ten");
}

TEST(BuiltinsHLookup, ArrayLookupValueNestedSequenceMapsOnce) {
  const Value v = EvalSource("=HLOOKUP(SEQUENCE(1,3,25,-20),{10,20,30;\"low\",\"mid\",\"high\"},2,TRUE)");
  ExpectArrayShape(v, 1U, 3U);
  const Value* cells = v.as_array_cells();
  ASSERT_TRUE(cells[0].is_text());
  EXPECT_EQ(cells[0].as_text(), "mid");
  ASSERT_TRUE(cells[1].is_error());
  EXPECT_EQ(cells[1].as_error(), ErrorCode::NA);
  ASSERT_TRUE(cells[2].is_error());
  EXPECT_EQ(cells[2].as_error(), ErrorCode::NA);
}

TEST(BuiltinsLookup, ArrayLookupReferenceBlankPromotionForVAndHLookup) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 3, Value::number(1.0));  // D1
  wb.sheet(0).set_cell_value(1, 3, Value::number(2.0));  // D2
  wb.sheet(0).set_cell_value(2, 3, Value::number(3.0));  // D3
  wb.sheet(0).set_cell_value(0, 4, Value::number(2.0));  // E1
  // E2 intentionally remains blank.
  wb.sheet(0).set_cell_value(2, 4, Value::number(1.0));  // E3

  const Value vlookup_counta = EvalSourceIn("=COUNTA(VLOOKUP(SEQUENCE(3),D1:E3,2,FALSE))", wb, wb.sheet(0));
  ASSERT_TRUE(vlookup_counta.is_number());
  EXPECT_EQ(vlookup_counta.as_number(), 3.0);
  const Value vlookup_count = EvalSourceIn("=COUNT(VLOOKUP(SEQUENCE(3),D1:E3,2,FALSE))", wb, wb.sheet(0));
  ASSERT_TRUE(vlookup_count.is_number());
  EXPECT_EQ(vlookup_count.as_number(), 2.0);
  const Value vlookup_blank = EvalSourceIn("=ISBLANK(INDEX(VLOOKUP(SEQUENCE(3),D1:E3,2,FALSE),2,1))", wb, wb.sheet(0));
  ASSERT_TRUE(vlookup_blank.is_boolean());
  EXPECT_TRUE(vlookup_blank.as_boolean());
  const Value vlookup_scalar_counta = EvalSourceIn("=COUNTA(VLOOKUP(2,D1:E3,2,FALSE))", wb, wb.sheet(0));
  ASSERT_TRUE(vlookup_scalar_counta.is_number());
  EXPECT_EQ(vlookup_scalar_counta.as_number(), 0.0);

  wb.sheet(0).set_cell_value(0, 6, Value::number(1.0));  // G1
  wb.sheet(0).set_cell_value(0, 7, Value::number(2.0));  // H1
  wb.sheet(0).set_cell_value(0, 8, Value::number(3.0));  // I1
  wb.sheet(0).set_cell_value(1, 6, Value::number(2.0));  // G2
  // H2 intentionally remains blank.
  wb.sheet(0).set_cell_value(1, 8, Value::number(1.0));  // I2

  const Value hlookup_counta = EvalSourceIn("=COUNTA(HLOOKUP(SEQUENCE(3),G1:I2,2,FALSE))", wb, wb.sheet(0));
  ASSERT_TRUE(hlookup_counta.is_number());
  EXPECT_EQ(hlookup_counta.as_number(), 3.0);
  const Value hlookup_count = EvalSourceIn("=COUNT(HLOOKUP(SEQUENCE(3),G1:I2,2,FALSE))", wb, wb.sheet(0));
  ASSERT_TRUE(hlookup_count.is_number());
  EXPECT_EQ(hlookup_count.as_number(), 2.0);
  const Value hlookup_blank = EvalSourceIn("=ISBLANK(INDEX(HLOOKUP(SEQUENCE(3),G1:I2,2,FALSE),2,1))", wb, wb.sheet(0));
  ASSERT_TRUE(hlookup_blank.is_boolean());
  EXPECT_TRUE(hlookup_blank.as_boolean());
  const Value hlookup_scalar_counta = EvalSourceIn("=COUNTA(HLOOKUP(H1,G1:I2,2,FALSE))", wb, wb.sheet(0));
  ASSERT_TRUE(hlookup_scalar_counta.is_number());
  EXPECT_EQ(hlookup_scalar_counta.as_number(), 0.0);
}

TEST(BuiltinsHLookup, ExactWildcardStar) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::text("Banana"));
  wb.sheet(0).set_cell_value(0, 1, Value::text("Apple"));
  wb.sheet(0).set_cell_value(0, 2, Value::text("Apricot"));
  wb.sheet(0).set_cell_value(1, 0, Value::number(100.0));
  wb.sheet(0).set_cell_value(1, 1, Value::number(200.0));
  wb.sheet(0).set_cell_value(1, 2, Value::number(300.0));
  const Value v = EvalSourceIn("=HLOOKUP(\"A*\", A1:C2, 2, FALSE)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 200.0);  // "Apple" is the first A* hit.
}

TEST(BuiltinsHLookup, ApproximateBetweenCellsPicksSmaller) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(1.0));
  wb.sheet(0).set_cell_value(0, 1, Value::number(5.0));
  wb.sheet(0).set_cell_value(0, 2, Value::number(10.0));
  wb.sheet(0).set_cell_value(1, 0, Value::number(100.0));
  wb.sheet(0).set_cell_value(1, 1, Value::number(500.0));
  wb.sheet(0).set_cell_value(1, 2, Value::number(1000.0));
  const Value v = EvalSourceIn("=HLOOKUP(7, A1:C2, 2, TRUE)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 500.0);
}

TEST(BuiltinsHLookup, ApproximateSmallerThanFirstIsNa) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(5.0));
  wb.sheet(0).set_cell_value(0, 1, Value::number(10.0));
  wb.sheet(0).set_cell_value(1, 0, Value::text("five"));
  wb.sheet(0).set_cell_value(1, 1, Value::text("ten"));
  const Value v = EvalSourceIn("=HLOOKUP(1, A1:B2, 2, TRUE)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::NA);
}

TEST(BuiltinsHLookup, OmittedRangeLookupDefaultsToTrue) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(1.0));
  wb.sheet(0).set_cell_value(0, 1, Value::number(5.0));
  wb.sheet(0).set_cell_value(0, 2, Value::number(10.0));
  wb.sheet(0).set_cell_value(1, 0, Value::number(100.0));
  wb.sheet(0).set_cell_value(1, 1, Value::number(500.0));
  wb.sheet(0).set_cell_value(1, 2, Value::number(1000.0));
  const Value v = EvalSourceIn("=HLOOKUP(7, A1:C2, 2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 500.0);
}

TEST(BuiltinsHLookup, RowIndexBeyondRowsIsRefError) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(1.0));
  wb.sheet(0).set_cell_value(0, 1, Value::number(2.0));
  wb.sheet(0).set_cell_value(1, 0, Value::number(10.0));
  wb.sheet(0).set_cell_value(1, 1, Value::number(20.0));
  const Value v = EvalSourceIn("=HLOOKUP(1, A1:B2, 5, FALSE)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Ref);
}

TEST(BuiltinsHLookup, LookupValueErrorPropagates) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(1.0));
  wb.sheet(0).set_cell_value(1, 0, Value::number(10.0));
  const Value v = EvalSourceIn("=HLOOKUP(#N/A, A1:A2, 2, FALSE)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::NA);
}

TEST(BuiltinsHLookup, CrossSheetTableArray) {
  Workbook wb = Workbook::create();
  wb.add_sheet("Data");
  wb.sheet(1).set_cell_value(0, 0, Value::text("alpha"));
  wb.sheet(1).set_cell_value(0, 1, Value::text("beta"));
  wb.sheet(1).set_cell_value(0, 2, Value::text("gamma"));
  wb.sheet(1).set_cell_value(1, 0, Value::number(1.0));
  wb.sheet(1).set_cell_value(1, 1, Value::number(2.0));
  wb.sheet(1).set_cell_value(1, 2, Value::number(3.0));
  const Value v = EvalSourceIn("=HLOOKUP(\"beta\", Data!A1:C2, 2, FALSE)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 2.0);
}

TEST(BuiltinsHLookup, WrongArityIsValueError) {
  EXPECT_EQ(EvalSource("=HLOOKUP(1)").as_error(), ErrorCode::Value);
  EXPECT_EQ(EvalSource("=HLOOKUP(1, 2, 3, TRUE, 5)").as_error(), ErrorCode::Value);
}

// ---- text collation ----

Value EvalWithProfile(const std::string& formula, ExcelProfile profile) {
  Workbook wb = Workbook::create();
  wb.set_excel_profile(profile);
  return EvalSourceIn(formula, wb, wb.sheet(0));
}

// `want` is the 1-based hit (2) or 0 for #N/A.
::testing::AssertionResult ExpectHit(const Value& v, int want) {
  if (want == 0) {
    if (v.is_error() && v.as_error() == ErrorCode::NA) {
      return ::testing::AssertionSuccess();
    }
    return ::testing::AssertionFailure() << "expected #N/A, got " << v.debug_to_string();
  }
  if (v.is_number() && v.as_number() == static_cast<double>(want)) {
    return ::testing::AssertionSuccess();
  }
  return ::testing::AssertionFailure() << "expected " << want << ", got " << v.debug_to_string();
}

TEST(BuiltinsLookupTextScanParity, SharedCasesAcrossFunctionsAndProfiles) {
  struct ProfileCase {
    ExcelProfile profile;
  };
  const ProfileCase profiles[] = {{mac_365_ja_jp_profile()}, {win_365_ja_jp_profile()}};

  struct HitCase {
    const char* formula;
    bool returns_match_position;
  };
  const HitCase hits[] = {
      {R"(=VLOOKUP("~*",{1,"skip";"*","first";"*","second"},2,FALSE))", false},
      {R"(=HLOOKUP("~*",{"before",1,"*","*";"x",0,"first","second"},2,FALSE))", false},
      {R"(=MATCH("~*",{1;"*";"*"},0))", true},
      {R"(=VLOOKUP("A*",{1,"skip";"Alpha","first";"Atom","second"},2,FALSE))", false},
      {R"(=HLOOKUP("A*",{"before",1,"Alpha","Atom";"x",0,"first","second"},2,FALSE))", false},
      {R"(=MATCH("A*",{1;"Alpha";"Atom"},0))", true},
  };
  const char* misses[] = {
      R"(=VLOOKUP("Missing",{1,"skip";"Alpha","first"},2,FALSE))",
      R"(=HLOOKUP("Missing",{"before",1,"Alpha";"x",0,"first"},2,FALSE))",
      R"(=MATCH("Missing",{1;"Alpha"},0))",
      R"(=VLOOKUP("Z*",{1,"skip";"Alpha","first"},2,FALSE))",
      R"(=HLOOKUP("Z*",{"before",1,"Alpha";"x",0,"first"},2,FALSE))",
      R"(=MATCH("Z*",{1;"Alpha"},0))",
  };

  for (const ProfileCase& profile_case : profiles) {
    const ExcelProfile profile = profile_case.profile;
    ScopedEvalProfile scope(profile);
    SCOPED_TRACE(excel_profile_id(profile));

    for (const HitCase& hit : hits) {
      const Value result = EvalWithProfile(hit.formula, profile);
      if (hit.returns_match_position) {
        ASSERT_TRUE(result.is_number()) << hit.formula << ": " << result.debug_to_string();
        EXPECT_EQ(result.as_number(), 2.0) << hit.formula;
      } else {
        ASSERT_TRUE(result.is_text()) << hit.formula << ": " << result.debug_to_string();
        EXPECT_EQ(result.as_text(), "first") << hit.formula;
      }
    }

    for (const char* formula : misses) {
      const Value result = EvalWithProfile(formula, profile);
      ASSERT_TRUE(result.is_error()) << formula << ": " << result.debug_to_string();
      EXPECT_EQ(result.as_error(), ErrorCode::NA) << formula;
    }
  }
}

struct VLookupRow {
  const char* a;
  const char* b;
  int want;
};

const VLookupRow kVLookupMacJa[] = {
    {"ß", "ss", 0},      {"ĳ", "ij", 0},  {"①", "1", 2},   {"²", "2", 2},   {"Ａ", "A", 2},      {"ａ", "A", 2},
    {"ｱ", "ア", 2},      {"ぁ", "あ", 2}, {"ア", "あ", 2}, {"ヴ", "ゔ", 2}, {"かー", "かあ", 2}, {"Ⅰ", "i", 2},
    {"Ä", "ä", 2},       {"A", "a", 2},   {"ｶﾞ", "ガ", 0}, {"１", "1", 2},  {"　", " ", 2},      {"ゝ", "ヽ", 2},
    {"ё", "Ё", 2},       {"ς", "σ", 2},   {"ä", "a", 0},   {"æ", "ae", 0},  {"ss", "ß", 0},      {"เก", "กา", 0},
    {"かゝ", "かか", 2}, {"ガ", "ｶﾞ", 0},
};

const VLookupRow kVLookupMacEn[] = {
    {"ß", "ss", 0},      {"ĳ", "ij", 0},  {"①", "1", 2},   {"²", "2", 2},   {"Ａ", "A", 2},      {"ａ", "A", 2},
    {"ｱ", "ア", 2},      {"ぁ", "あ", 2}, {"ア", "あ", 2}, {"ヴ", "ゔ", 2}, {"かー", "かあ", 0}, {"Ⅰ", "i", 2},
    {"Ä", "ä", 2},       {"A", "a", 2},   {"ｶﾞ", "ガ", 0}, {"１", "1", 2},  {"　", " ", 2},      {"ゝ", "ヽ", 0},
    {"ё", "Ё", 2},       {"ς", "σ", 2},   {"ä", "a", 0},   {"æ", "ae", 0},  {"ss", "ß", 0},      {"เก", "กา", 0},
    {"かゝ", "かか", 0}, {"ガ", "ｶﾞ", 0},
};

const VLookupRow kVLookupMacZhCn[] = {
    {"ß", "ss", 0},      {"ĳ", "ij", 0},  {"①", "1", 0},   {"²", "2", 0},   {"Ａ", "A", 0},      {"ａ", "A", 0},
    {"ｱ", "ア", 0},      {"ぁ", "あ", 0}, {"ア", "あ", 0}, {"ヴ", "ゔ", 0}, {"かー", "かあ", 0}, {"Ⅰ", "i", 0},
    {"Ä", "ä", 2},       {"A", "a", 2},   {"ｶﾞ", "ガ", 0}, {"１", "1", 0},  {"　", " ", 0},      {"ゝ", "ヽ", 2},
    {"ё", "Ё", 2},       {"ς", "σ", 2},   {"ä", "a", 0},   {"æ", "ae", 0},  {"ss", "ß", 0},      {"เก", "กา", 0},
    {"かゝ", "かか", 0}, {"ガ", "ｶﾞ", 0},
};

TEST(BuiltinsVLookupCollation, MacJaFixture) {
  const ExcelProfile profile = mac_365_ja_jp_profile();
  ScopedEvalProfile scope(profile);
  for (const VLookupRow& r : kVLookupMacJa) {
    const Value v = EvalWithProfile(
        std::string("=VLOOKUP(\"" + std::string(r.a) + "\",{\"zz\",1;\"" + std::string(r.b) + "\",2},2,FALSE)"),
        profile);
    ExpectHit(v, r.want) << r.a << " vs " << r.b;
  }
}

TEST(BuiltinsVLookupCollation, MacEnFixture) {
  const ExcelProfile profile = mac_365_en_us_profile();
  ScopedEvalProfile scope(profile);
  for (const VLookupRow& r : kVLookupMacEn) {
    const Value v = EvalWithProfile(
        std::string("=VLOOKUP(\"" + std::string(r.a) + "\",{\"zz\",1;\"" + std::string(r.b) + "\",2},2,FALSE)"),
        profile);
    ExpectHit(v, r.want) << r.a << " vs " << r.b;
  }
}

TEST(BuiltinsVLookupCollation, MacZhCnFixture) {
  const ExcelProfile profile = ExcelProfile{ExcelHost::kMac365, ExcelLocale::kZhCN};
  ScopedEvalProfile scope(profile);
  for (const VLookupRow& r : kVLookupMacZhCn) {
    const Value v = EvalWithProfile(
        std::string("=VLOOKUP(\"" + std::string(r.a) + "\",{\"zz\",1;\"" + std::string(r.b) + "\",2},2,FALSE)"),
        profile);
    ExpectHit(v, r.want) << r.a << " vs " << r.b;
  }
}

struct HLookupRow {
  const char* a;
  const char* b;
  int want;
};

const HLookupRow kHLookupMacJa[] = {
    {"ß", "ss", 0},      {"ĳ", "ij", 0},  {"①", "1", 2},   {"²", "2", 2},   {"Ａ", "A", 2},      {"ａ", "A", 2},
    {"ｱ", "ア", 2},      {"ぁ", "あ", 2}, {"ア", "あ", 2}, {"ヴ", "ゔ", 2}, {"かー", "かあ", 2}, {"Ⅰ", "i", 2},
    {"Ä", "ä", 2},       {"A", "a", 2},   {"ｶﾞ", "ガ", 0}, {"１", "1", 2},  {"　", " ", 2},      {"ゝ", "ヽ", 2},
    {"ё", "Ё", 2},       {"ς", "σ", 2},   {"ä", "a", 0},   {"æ", "ae", 0},  {"ss", "ß", 0},      {"เก", "กา", 0},
    {"かゝ", "かか", 2}, {"ガ", "ｶﾞ", 0},
};

const HLookupRow kHLookupMacEn[] = {
    {"ß", "ss", 0},      {"ĳ", "ij", 0},  {"①", "1", 2},   {"²", "2", 2},   {"Ａ", "A", 2},      {"ａ", "A", 2},
    {"ｱ", "ア", 2},      {"ぁ", "あ", 2}, {"ア", "あ", 2}, {"ヴ", "ゔ", 2}, {"かー", "かあ", 0}, {"Ⅰ", "i", 2},
    {"Ä", "ä", 2},       {"A", "a", 2},   {"ｶﾞ", "ガ", 0}, {"１", "1", 2},  {"　", " ", 2},      {"ゝ", "ヽ", 0},
    {"ё", "Ё", 2},       {"ς", "σ", 2},   {"ä", "a", 0},   {"æ", "ae", 0},  {"ss", "ß", 0},      {"เก", "กา", 0},
    {"かゝ", "かか", 0}, {"ガ", "ｶﾞ", 0},
};

const HLookupRow kHLookupMacZhCn[] = {
    {"ß", "ss", 0},      {"ĳ", "ij", 0},  {"①", "1", 0},   {"²", "2", 0},   {"Ａ", "A", 0},      {"ａ", "A", 0},
    {"ｱ", "ア", 0},      {"ぁ", "あ", 0}, {"ア", "あ", 0}, {"ヴ", "ゔ", 0}, {"かー", "かあ", 0}, {"Ⅰ", "i", 0},
    {"Ä", "ä", 2},       {"A", "a", 2},   {"ｶﾞ", "ガ", 0}, {"１", "1", 0},  {"　", " ", 0},      {"ゝ", "ヽ", 2},
    {"ё", "Ё", 2},       {"ς", "σ", 2},   {"ä", "a", 0},   {"æ", "ae", 0},  {"ss", "ß", 0},      {"เก", "กา", 0},
    {"かゝ", "かか", 0}, {"ガ", "ｶﾞ", 0},
};

TEST(BuiltinsHLookupCollation, MacJaFixture) {
  const ExcelProfile profile = mac_365_ja_jp_profile();
  ScopedEvalProfile scope(profile);
  for (const HLookupRow& r : kHLookupMacJa) {
    const Value v = EvalWithProfile(
        std::string("=HLOOKUP(\"" + std::string(r.a) + "\",{\"zz\",\"" + std::string(r.b) + "\";1,2},2,FALSE)"),
        profile);
    ExpectHit(v, r.want) << r.a << " vs " << r.b;
  }
}

TEST(BuiltinsHLookupCollation, MacEnFixture) {
  const ExcelProfile profile = mac_365_en_us_profile();
  ScopedEvalProfile scope(profile);
  for (const HLookupRow& r : kHLookupMacEn) {
    const Value v = EvalWithProfile(
        std::string("=HLOOKUP(\"" + std::string(r.a) + "\",{\"zz\",\"" + std::string(r.b) + "\";1,2},2,FALSE)"),
        profile);
    ExpectHit(v, r.want) << r.a << " vs " << r.b;
  }
}

TEST(BuiltinsHLookupCollation, MacZhCnFixture) {
  const ExcelProfile profile = ExcelProfile{ExcelHost::kMac365, ExcelLocale::kZhCN};
  ScopedEvalProfile scope(profile);
  for (const HLookupRow& r : kHLookupMacZhCn) {
    const Value v = EvalWithProfile(
        std::string("=HLOOKUP(\"" + std::string(r.a) + "\",{\"zz\",\"" + std::string(r.b) + "\";1,2},2,FALSE)"),
        profile);
    ExpectHit(v, r.want) << r.a << " vs " << r.b;
  }
}

TEST(BuiltinsVLookupCollation, WindowsJaFixture) {
  {
    const ExcelProfile p = win_365_ja_jp_profile();
    ScopedEvalProfile scope(p);
    const Value v = EvalWithProfile(R"(=VLOOKUP("ｶﾞ",{"zz",1;"ガ",2},2,FALSE))", p);
    EXPECT_TRUE(ExpectHit(v, 0)) << R"(=VLOOKUP("ｶﾞ",{"zz",1;"ガ",2},2,FALSE))";
  }
  {
    const ExcelProfile p = win_365_ja_jp_profile();
    ScopedEvalProfile scope(p);
    const Value v = EvalWithProfile(R"(=VLOOKUP("Ä",{"zz",1;"ä",2},2,FALSE))", p);
    EXPECT_TRUE(ExpectHit(v, 2)) << R"(=VLOOKUP("Ä",{"zz",1;"ä",2},2,FALSE))";
  }
  {
    const ExcelProfile p = win_365_ja_jp_profile();
    ScopedEvalProfile scope(p);
    const Value v = EvalWithProfile(R"(=VLOOKUP("Ａ",{"zz",1;"A",2},2,FALSE))", p);
    EXPECT_TRUE(ExpectHit(v, 0)) << R"(=VLOOKUP("Ａ",{"zz",1;"A",2},2,FALSE))";
  }
}

TEST(BuiltinsVLookupCollation, WildcardsKeepFoldedPath) {
  {
    const ExcelProfile p = mac_365_ja_jp_profile();
    ScopedEvalProfile scope(p);
    const Value v = EvalWithProfile(R"(=VLOOKUP("a*",{"zz",1;"ABC",2},2,FALSE))", p);
    EXPECT_TRUE(ExpectHit(v, 2)) << R"(=VLOOKUP("a*",{"zz",1;"ABC",2},2,FALSE))";
  }
  {
    const ExcelProfile p = mac_365_ja_jp_profile();
    ScopedEvalProfile scope(p);
    const Value v = EvalWithProfile(R"(=VLOOKUP("a~*",{"zz",1;"A*",2},2,FALSE))", p);
    EXPECT_TRUE(ExpectHit(v, 2)) << R"(=VLOOKUP("a~*",{"zz",1;"A*",2},2,FALSE))";
  }
}

TEST(BuiltinsHLookupCollation, WindowsJaFixture) {
  {
    const ExcelProfile p = win_365_ja_jp_profile();
    ScopedEvalProfile scope(p);
    const Value v = EvalWithProfile(R"(=HLOOKUP("ｶﾞ",{"zz","ガ";1,2},2,FALSE))", p);
    EXPECT_TRUE(ExpectHit(v, 0)) << R"(=HLOOKUP("ｶﾞ",{"zz","ガ";1,2},2,FALSE))";
  }
  {
    const ExcelProfile p = win_365_ja_jp_profile();
    ScopedEvalProfile scope(p);
    const Value v = EvalWithProfile(R"(=HLOOKUP("Ä",{"zz","ä";1,2},2,FALSE))", p);
    EXPECT_TRUE(ExpectHit(v, 2)) << R"(=HLOOKUP("Ä",{"zz","ä";1,2},2,FALSE))";
  }
  {
    const ExcelProfile p = win_365_ja_jp_profile();
    ScopedEvalProfile scope(p);
    const Value v = EvalWithProfile(R"(=HLOOKUP("Ａ",{"zz","A";1,2},2,FALSE))", p);
    EXPECT_TRUE(ExpectHit(v, 0)) << R"(=HLOOKUP("Ａ",{"zz","A";1,2},2,FALSE))";
  }
}

TEST(BuiltinsHLookupCollation, WildcardsKeepFoldedPath) {
  {
    const ExcelProfile p = mac_365_ja_jp_profile();
    ScopedEvalProfile scope(p);
    const Value v = EvalWithProfile(R"(=HLOOKUP("a*",{"zz","ABC";1,2},2,FALSE))", p);
    EXPECT_TRUE(ExpectHit(v, 2)) << R"(=HLOOKUP("a*",{"zz","ABC";1,2},2,FALSE))";
  }
  {
    const ExcelProfile p = mac_365_ja_jp_profile();
    ScopedEvalProfile scope(p);
    const Value v = EvalWithProfile(R"(=HLOOKUP("a~*",{"zz","A*";1,2},2,FALSE))", p);
    EXPECT_TRUE(ExpectHit(v, 2)) << R"(=HLOOKUP("a~*",{"zz","A*";1,2},2,FALSE))";
  }
}

// A table argument read for an array lookup value broadcast with an array range_lookup is read once for every lane:
// the table comes from a host function that counts its calls.
HostCallOutcome CountedTable(HostCall& call, void* data) {
  ++*static_cast<int*>(data);
  const Value cells[6] = {Value::number(1.0),  Value::number(10.0), Value::number(2.0),
                          Value::number(20.0), Value::number(3.0),  Value::number(30.0)};
  return call.set_result_array(3U, 2U, cells) ? HostCallOutcome::kOk : HostCallOutcome::kFailed;
}

TEST(VlookupRangeLookupArray, ReadsTheTableOnceForEveryLane) {
  struct Row {
    const char* formula;
    std::uint32_t rows;
    std::uint32_t cols;
  };
  const Row rows[] = {
      {"=VLOOKUP({1.5,2.5},TBL(),2,{1;0})", 2U, 2U},
      {"=HLOOKUP({1.5,2.5},TRANSPOSE(TBL()),2,{1;0})", 2U, 2U},
  };
  for (const Row& row : rows) {
    SCOPED_TRACE(row.formula);
    int calls = 0;
    Workbook wb = Workbook::create();
    HostFunctionSpec spec;
    spec.name = "TBL";
    spec.callback = &CountedTable;
    spec.user_data = &calls;
    ASSERT_TRUE(wb.add_host_function(std::move(spec)).has_value());
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, row.formula)));
    ASSERT_TRUE(static_cast<bool>(wb.ensure_calculated(default_registry())));
    EXPECT_EQ(calls, 1);
    const Sheet& sheet = wb.sheet(0U);
    EXPECT_EQ(sheet.resolve_cell_value(0U, 0U).as_number(), 10.0);
    EXPECT_EQ(sheet.resolve_cell_value(0U, 1U).as_number(), 20.0);
    for (std::uint32_t col = 0; col < row.cols; ++col) {
      const Value na = sheet.resolve_cell_value(1U, col);
      EXPECT_TRUE(na.is_error() && na.as_error() == ErrorCode::NA) << na.debug_to_string();
    }
  }
}

}  // namespace
}  // namespace eval
}  // namespace formulon
