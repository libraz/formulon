// Lookup builtin tests grouped by function.

#include <cstdint>
#include <string>
#include <string_view>

#include "builtins_lookup_test_helpers.h"
#include "eval/builtins.h"
#include "test_eval_helpers.h"
#include "util/test_eval_helpers.h"

namespace formulon {
namespace eval {
namespace {
using formulon::test::EvalSource;
using formulon::test::EvalSourceIn;
using namespace lookup_test_helpers;

TEST(BuiltinsIndex, ColumnRangeRowSelects) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(10.0));
  wb.sheet(0).set_cell_value(1, 0, Value::number(20.0));
  wb.sheet(0).set_cell_value(2, 0, Value::number(30.0));
  wb.sheet(0).set_cell_value(3, 0, Value::number(40.0));
  wb.sheet(0).set_cell_value(4, 0, Value::number(50.0));
  const Value v = EvalSourceIn("=INDEX(A1:A5, 3)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 30.0);
}

TEST(BuiltinsIndex, RowRangeSoleIndexPicksColumn) {
  // 1-D row vector A1:E1 with two args (sole index = column).
  Workbook wb = Workbook::create();
  for (std::uint32_t c = 0; c < 5; ++c) {
    wb.sheet(0).set_cell_value(0, c, Value::number(10.0 * static_cast<double>(c + 1)));
  }
  const Value v = EvalSourceIn("=INDEX(A1:E1, 4)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 40.0);
}

TEST(BuiltinsIndex, TwoDimensionalRowAndColumn) {
  Workbook wb = Workbook::create();
  // Populate A1:C3 with distinct values 1..9 row-major.
  for (std::uint32_t r = 0; r < 3; ++r) {
    for (std::uint32_t c = 0; c < 3; ++c) {
      wb.sheet(0).set_cell_value(r, c, Value::number(static_cast<double>(r * 3 + c + 1)));
    }
  }
  const Value v = EvalSourceIn("=INDEX(A1:C3, 2, 3)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 6.0);  // row 2, col 3 -> cell (1,2) -> 1*3+2+1 = 6
}

TEST(BuiltinsIndex, ArrayLiteralUsesSharedRangeMaterialization) {
  const Value v = EvalSource("=INDEX({1,2;3,4},2,1)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 3.0);
}

TEST(BuiltinsIndex, OutOfBoundsRowIsRefError) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(1.0));
  wb.sheet(0).set_cell_value(1, 0, Value::number(2.0));
  const Value v = EvalSourceIn("=INDEX(A1:A2, 5)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Ref);
}

TEST(BuiltinsIndex, OutOfBoundsColumnIsRefError) {
  Workbook wb = Workbook::create();
  for (std::uint32_t r = 0; r < 2; ++r) {
    for (std::uint32_t c = 0; c < 2; ++c) {
      wb.sheet(0).set_cell_value(r, c, Value::number(1.0));
    }
  }
  const Value v = EvalSourceIn("=INDEX(A1:B2, 1, 5)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Ref);
}

TEST(BuiltinsIndex, NegativeIndexIsValueError) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(1.0));
  const Value v = EvalSourceIn("=INDEX(A1:A1, -1)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsIndex, ZeroRowOn2DRangeSpillsColumn) {
  // INDEX(A1:C3, 0, 2) spills the whole column 2 as a vertical array.
  Workbook wb = Workbook::create();
  for (std::uint32_t r = 0; r < 3; ++r) {
    for (std::uint32_t c = 0; c < 3; ++c) {
      wb.sheet(0).set_cell_value(r, c, Value::number(static_cast<double>(r * 3 + c + 1)));
    }
  }
  const Value v = EvalSourceIn("=INDEX(A1:C3, 0, 2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_array());
  EXPECT_EQ(v.as_array_rows(), 3U);
  EXPECT_EQ(v.as_array_cols(), 1U);
  const Value* cells = v.as_array_cells();
  EXPECT_EQ(cells[0].as_number(), 2.0);  // (0,1)
  EXPECT_EQ(cells[1].as_number(), 5.0);  // (1,1)
  EXPECT_EQ(cells[2].as_number(), 8.0);  // (2,1)
}

TEST(BuiltinsIndex, ZeroColOn2DRangeSpillsRow) {
  // INDEX(A1:C3, 2, 0) spills the whole row 2 as a horizontal array. The
  // silent-divergence form INDEX(A1:C3, 2, 0) used to return only the
  // row's first cell.
  Workbook wb = Workbook::create();
  for (std::uint32_t r = 0; r < 3; ++r) {
    for (std::uint32_t c = 0; c < 3; ++c) {
      wb.sheet(0).set_cell_value(r, c, Value::number(static_cast<double>(r * 3 + c + 1)));
    }
  }
  const Value v = EvalSourceIn("=INDEX(A1:C3, 2, 0)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_array());
  EXPECT_EQ(v.as_array_rows(), 1U);
  EXPECT_EQ(v.as_array_cols(), 3U);
  const Value* cells = v.as_array_cells();
  EXPECT_EQ(cells[0].as_number(), 4.0);  // (1,0)
  EXPECT_EQ(cells[1].as_number(), 5.0);  // (1,1)
  EXPECT_EQ(cells[2].as_number(), 6.0);  // (1,2)
}

TEST(BuiltinsIndex, TwoArg2DReferenceRowOnlyIsRefError) {
  // The reference form needs both indices on a 2-D area: Excel 365 gives
  // `INDEX(A1:B2,1)` #REF!.
  Workbook wb = Workbook::create();
  for (std::uint32_t r = 0; r < 3; ++r) {
    for (std::uint32_t c = 0; c < 3; ++c) {
      wb.sheet(0).set_cell_value(r, c, Value::number(static_cast<double>(r * 3 + c + 1)));
    }
  }
  const Value v = EvalSourceIn("=INDEX(A1:C3, 3)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Ref);
}

TEST(BuiltinsIndex, ZeroBothOn2DRangeSpillsWholeArray) {
  Workbook wb = Workbook::create();
  for (std::uint32_t r = 0; r < 2; ++r) {
    for (std::uint32_t c = 0; c < 2; ++c) {
      wb.sheet(0).set_cell_value(r, c, Value::number(static_cast<double>(r * 2 + c + 1)));
    }
  }
  const Value v = EvalSourceIn("=INDEX(A1:B2, 0, 0)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_array());
  EXPECT_EQ(v.as_array_rows(), 2U);
  EXPECT_EQ(v.as_array_cols(), 2U);
  const Value* cells = v.as_array_cells();
  EXPECT_EQ(cells[0].as_number(), 1.0);
  EXPECT_EQ(cells[3].as_number(), 4.0);
}

TEST(BuiltinsIndex, ZeroRowWithColumnOmittedSpillsAnArrayButNotAReference) {
  // Excel 365: `INDEX(Sheet2!A1:C2,0)` is #REF! like any row-only 2-D
  // reference, while the array form spills the whole array.
  Workbook wb = Workbook::create();
  for (std::uint32_t r = 0; r < 2; ++r) {
    for (std::uint32_t c = 0; c < 2; ++c) {
      wb.sheet(0).set_cell_value(r, c, Value::number(static_cast<double>(r * 2 + c + 1)));
    }
  }
  const Value two_arg = EvalSourceIn("=INDEX(A1:B2, 0)", wb, wb.sheet(0));
  ASSERT_TRUE(two_arg.is_error());
  EXPECT_EQ(two_arg.as_error(), ErrorCode::Ref);

  const Value array_literal = EvalSource("=INDEX({1,2;3,4},0)");
  ASSERT_TRUE(array_literal.is_array());
  EXPECT_EQ(array_literal.as_array_rows(), 2U);
  EXPECT_EQ(array_literal.as_array_cols(), 2U);
  EXPECT_EQ(array_literal.as_array_cells()[3].as_number(), 4.0);
}

TEST(BuiltinsIndex, ZeroColOutOfRangeColumnIsRefError) {
  // INDEX(A1:C3, 0, 5): whole column requested but col index out of range.
  Workbook wb = Workbook::create();
  for (std::uint32_t r = 0; r < 3; ++r) {
    for (std::uint32_t c = 0; c < 3; ++c) {
      wb.sheet(0).set_cell_value(r, c, Value::number(1.0));
    }
  }
  const Value v = EvalSourceIn("=INDEX(A1:C3, 0, 5)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Ref);
}

TEST(BuiltinsIndex, ColumnVectorZeroSpillsVector) {
  // 2-arg INDEX(A1:A3, 0) on a column vector spills the whole column.
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(10.0));
  wb.sheet(0).set_cell_value(1, 0, Value::number(20.0));
  wb.sheet(0).set_cell_value(2, 0, Value::number(30.0));
  const Value v = EvalSourceIn("=INDEX(A1:A3, 0)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_array());
  EXPECT_EQ(v.as_array_rows(), 3U);
  EXPECT_EQ(v.as_array_cols(), 1U);
  const Value* cells = v.as_array_cells();
  EXPECT_EQ(cells[0].as_number(), 10.0);
  EXPECT_EQ(cells[2].as_number(), 30.0);
}

TEST(BuiltinsIndex, SingleCellRefAsArray) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::text("hello"));
  const Value hit = EvalSourceIn("=INDEX(A1, 1, 1)", wb, wb.sheet(0));
  ASSERT_TRUE(hit.is_text());
  EXPECT_EQ(hit.as_text(), "hello");
  // Out of bounds on a single-cell Ref.
  const Value miss = EvalSourceIn("=INDEX(A1, 2, 1)", wb, wb.sheet(0));
  ASSERT_TRUE(miss.is_error());
  EXPECT_EQ(miss.as_error(), ErrorCode::Ref);
}

TEST(BuiltinsIndex, CrossSheetTwoDimensionalRange) {
  Workbook wb = Workbook::create();
  wb.add_sheet("Data");
  for (std::uint32_t r = 0; r < 3; ++r) {
    for (std::uint32_t c = 0; c < 3; ++c) {
      wb.sheet(1).set_cell_value(r, c, Value::number(static_cast<double>((r + 1) * 10 + (c + 1))));
    }
  }
  const Value v = EvalSourceIn("=INDEX(Data!A1:C3, 3, 2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 32.0);
}

TEST(BuiltinsIndex, NonCoercibleIndexIsValueError) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(1.0));
  const Value v = EvalSourceIn("=INDEX(A1:A1, \"not a number\")", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsIndex, WrongArityIsValueError) {
  EXPECT_EQ(EvalSource("=INDEX()").as_error(), ErrorCode::Value);
  EXPECT_EQ(EvalSource("=INDEX(1)").as_error(), ErrorCode::Value);
}

TEST(BuiltinsIndex, ArrayRowSelectorWithScalarColumn) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(1.0));
  wb.sheet(0).set_cell_value(1, 0, Value::number(3.0));
  wb.sheet(0).set_cell_value(0, 3, Value::number(11.0));
  wb.sheet(0).set_cell_value(0, 4, Value::number(12.0));
  wb.sheet(0).set_cell_value(1, 3, Value::number(21.0));
  wb.sheet(0).set_cell_value(1, 4, Value::number(22.0));
  wb.sheet(0).set_cell_value(2, 3, Value::number(31.0));
  wb.sheet(0).set_cell_value(2, 4, Value::number(32.0));
  const Value v = EvalSourceIn("=INDEX(D1:E3,A1:A2,2)", wb, wb.sheet(0));
  ExpectArrayShape(v, 2U, 1U);
  EXPECT_EQ(v.as_array_cells()[0].as_number(), 12.0);
  EXPECT_EQ(v.as_array_cells()[1].as_number(), 32.0);
}

TEST(BuiltinsIndex, ScalarRowWithArrayColumnSelector) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(1.0));
  wb.sheet(0).set_cell_value(0, 1, Value::number(2.0));
  wb.sheet(0).set_cell_value(0, 3, Value::number(11.0));
  wb.sheet(0).set_cell_value(0, 4, Value::number(12.0));
  wb.sheet(0).set_cell_value(1, 3, Value::number(21.0));
  wb.sheet(0).set_cell_value(1, 4, Value::number(22.0));
  wb.sheet(0).set_cell_value(2, 3, Value::number(31.0));
  wb.sheet(0).set_cell_value(2, 4, Value::number(32.0));
  const Value v = EvalSourceIn("=INDEX(D1:E3,2,A1:B1)", wb, wb.sheet(0));
  ExpectArrayShape(v, 1U, 2U);
  EXPECT_EQ(v.as_array_cells()[0].as_number(), 21.0);
  EXPECT_EQ(v.as_array_cells()[1].as_number(), 22.0);
}

TEST(BuiltinsIndex, ArrayRowAndColumnSelectorsBroadcastOuter) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(1.0));
  wb.sheet(0).set_cell_value(1, 0, Value::number(2.0));
  wb.sheet(0).set_cell_value(2, 0, Value::number(3.0));
  wb.sheet(0).set_cell_value(0, 1, Value::number(1.0));
  wb.sheet(0).set_cell_value(0, 2, Value::number(2.0));
  wb.sheet(0).set_cell_value(0, 4, Value::number(11.0));
  wb.sheet(0).set_cell_value(0, 5, Value::number(12.0));
  wb.sheet(0).set_cell_value(1, 4, Value::number(21.0));
  wb.sheet(0).set_cell_value(1, 5, Value::number(22.0));
  wb.sheet(0).set_cell_value(2, 4, Value::number(31.0));
  wb.sheet(0).set_cell_value(2, 5, Value::number(32.0));
  const Value v = EvalSourceIn("=INDEX(E1:F3,A1:A3,B1:C1)", wb, wb.sheet(0));
  ExpectArrayShape(v, 3U, 2U);
  const Value* cells = v.as_array_cells();
  EXPECT_EQ(cells[0].as_number(), 11.0);
  EXPECT_EQ(cells[1].as_number(), 12.0);
  EXPECT_EQ(cells[2].as_number(), 21.0);
  EXPECT_EQ(cells[3].as_number(), 22.0);
  EXPECT_EQ(cells[4].as_number(), 31.0);
  EXPECT_EQ(cells[5].as_number(), 32.0);
}

TEST(BuiltinsIndex, UnequalVerticalSelectorsFillNA) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(1.0));
  wb.sheet(0).set_cell_value(1, 0, Value::number(2.0));
  wb.sheet(0).set_cell_value(2, 0, Value::number(3.0));
  wb.sheet(0).set_cell_value(0, 1, Value::number(1.0));
  wb.sheet(0).set_cell_value(1, 1, Value::number(2.0));
  wb.sheet(0).set_cell_value(0, 4, Value::number(11.0));
  wb.sheet(0).set_cell_value(0, 5, Value::number(12.0));
  wb.sheet(0).set_cell_value(1, 4, Value::number(21.0));
  wb.sheet(0).set_cell_value(1, 5, Value::number(22.0));
  wb.sheet(0).set_cell_value(2, 4, Value::number(31.0));
  wb.sheet(0).set_cell_value(2, 5, Value::number(32.0));
  const Value v = EvalSourceIn("=INDEX(E1:F3,A1:A3,B1:B2)", wb, wb.sheet(0));
  ExpectArrayShape(v, 3U, 1U);
  EXPECT_EQ(v.as_array_cells()[0].as_number(), 11.0);
  EXPECT_EQ(v.as_array_cells()[1].as_number(), 22.0);
  ASSERT_TRUE(v.as_array_cells()[2].is_error());
  EXPECT_EQ(v.as_array_cells()[2].as_error(), ErrorCode::NA);
}

TEST(BuiltinsIndex, ArraySelectorBoundsAndErrorAreLaneLocal) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(1.0));
  wb.sheet(0).set_cell_value(1, 0, Value::number(9.0));
  wb.sheet(0).set_cell_formula(2, 0, "=NA()");
  wb.sheet(0).set_cell_value(0, 3, Value::number(11.0));
  wb.sheet(0).set_cell_value(0, 4, Value::number(12.0));
  wb.sheet(0).set_cell_value(1, 3, Value::number(21.0));
  wb.sheet(0).set_cell_value(1, 4, Value::number(22.0));
  wb.sheet(0).set_cell_value(2, 3, Value::number(31.0));
  wb.sheet(0).set_cell_value(2, 4, Value::number(32.0));
  const Value v = EvalSourceIn("=INDEX(D1:E3,A1:A3,1)", wb, wb.sheet(0));
  ExpectArrayShape(v, 3U, 1U);
  EXPECT_EQ(v.as_array_cells()[0].as_number(), 11.0);
  ASSERT_TRUE(v.as_array_cells()[1].is_error());
  EXPECT_EQ(v.as_array_cells()[1].as_error(), ErrorCode::Ref);
  ASSERT_TRUE(v.as_array_cells()[2].is_error());
  EXPECT_EQ(v.as_array_cells()[2].as_error(), ErrorCode::NA);
}

TEST(BuiltinsIndex, ArrayRowZeroSelectsTheFirstRow) {
  const Value v = EvalSource("=INDEX({11,12;21,22},{0;2},1)");
  ExpectArrayShape(v, 2U, 1U);
  EXPECT_EQ(v.as_array_cells()[0].as_number(), 11.0);
  EXPECT_EQ(v.as_array_cells()[1].as_number(), 21.0);
}

TEST(BuiltinsIndex, ArrayColumnZeroSelectsTheFirstColumn) {
  const Value v = EvalSource("=INDEX({11,12;21,22},1,{0,2})");
  ExpectArrayShape(v, 1U, 2U);
  EXPECT_EQ(v.as_array_cells()[0].as_number(), 11.0);
  EXPECT_EQ(v.as_array_cells()[1].as_number(), 12.0);
}

// Two-argument INDEX over a single cell selects that cell for a lifted 0 as
// for a 1 (Excel 365).
TEST(BuiltinsIndex, LiftedZeroOnASingleCellArraySelectsTheCell) {
  const Value v = EvalSource("=INDEX({5},{0,1})");
  ExpectArrayShape(v, 1U, 2U);
  EXPECT_EQ(v.as_array_cells()[0].as_number(), 5.0);
  EXPECT_EQ(v.as_array_cells()[1].as_number(), 5.0);
}

TEST(BuiltinsIndex, LiftedZeroOnASingleCellReferenceSelectsTheCell) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(5.0));
  const Value across = EvalSourceIn("=INDEX(A1,{0,1})", wb, wb.sheet(0));
  ExpectArrayShape(across, 1U, 2U);
  EXPECT_EQ(across.as_array_cells()[0].as_number(), 5.0);
  EXPECT_EQ(across.as_array_cells()[1].as_number(), 5.0);
  const Value down = EvalSourceIn("=INDEX(A1,{0;1})", wb, wb.sheet(0));
  ExpectArrayShape(down, 2U, 1U);
  EXPECT_EQ(down.as_array_cells()[0].as_number(), 5.0);
  EXPECT_EQ(down.as_array_cells()[1].as_number(), 5.0);
}

// Row vector D1:G1 = 10..40 and block D3:G5 holding 10 * row + column.
Workbook IndexZeroSelectorBook() {
  Workbook wb = Workbook::create();
  for (std::uint32_t c = 0; c < 4U; ++c) {
    wb.sheet(0).set_cell_value(0, 3U + c, Value::number(10.0 * (c + 1U)));
    for (std::uint32_t r = 0; r < 3U; ++r) {
      wb.sheet(0).set_cell_value(2U + r, 3U + c, Value::number(10.0 * (r + 1U) + (c + 1U)));
    }
  }
  return wb;
}

TEST(BuiltinsIndex, LiftedZeroRowOnRowVectorSelectsTheCell) {
  Workbook wb = IndexZeroSelectorBook();
  const Value v = EvalSourceIn("=INDEX(D1:G1,{0},2)", wb, wb.sheet(0));
  ExpectArrayShape(v, 1U, 1U);
  EXPECT_EQ(v.as_array_cells()[0].as_number(), 20.0);
}

TEST(BuiltinsIndex, TwoArgumentLiftedZeroOnRowVectorSelectsTheFirstCell) {
  Workbook wb = IndexZeroSelectorBook();
  const Value v = EvalSourceIn("=INDEX(D1:G1,{2,0})", wb, wb.sheet(0));
  ExpectArrayShape(v, 1U, 2U);
  EXPECT_EQ(v.as_array_cells()[0].as_number(), 20.0);
  EXPECT_EQ(v.as_array_cells()[1].as_number(), 10.0);
}

TEST(BuiltinsIndex, LiftedZeroRowWithColumnArrayOnRowVector) {
  Workbook wb = IndexZeroSelectorBook();
  const Value v = EvalSourceIn("=INDEX(D1:G1,{0},{2,3})", wb, wb.sheet(0));
  ExpectArrayShape(v, 1U, 2U);
  EXPECT_EQ(v.as_array_cells()[0].as_number(), 20.0);
  EXPECT_EQ(v.as_array_cells()[1].as_number(), 30.0);
}

TEST(BuiltinsIndex, LiftedZeroOnBlockSelectsOneAndStaysOneByOne) {
  Workbook wb = IndexZeroSelectorBook();
  const Value row = EvalSourceIn("=INDEX(D3:G5,{0},2)", wb, wb.sheet(0));
  ExpectArrayShape(row, 1U, 1U);
  EXPECT_EQ(row.as_array_cells()[0].as_number(), 12.0);
  const Value col = EvalSourceIn("=INDEX(D3:G5,2,{0})", wb, wb.sheet(0));
  ExpectArrayShape(col, 1U, 1U);
  EXPECT_EQ(col.as_array_cells()[0].as_number(), 21.0);
}

TEST(BuiltinsIndex, LiftedZeroAndOneRowsOnBlockAgree) {
  Workbook wb = IndexZeroSelectorBook();
  const Value v = EvalSourceIn("=INDEX(D3:G5,{0;1},{2})", wb, wb.sheet(0));
  ExpectArrayShape(v, 2U, 1U);
  EXPECT_EQ(v.as_array_cells()[0].as_number(), 12.0);
  EXPECT_EQ(v.as_array_cells()[1].as_number(), 12.0);
}

TEST(BuiltinsIndex, ArraySelectorErrorPrecedesColumnErrorPerLane) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_formula(0, 0, "=NA()");
  wb.sheet(0).set_cell_value(1, 0, Value::number(2.0));
  wb.sheet(0).set_cell_value(0, 3, Value::number(11.0));
  wb.sheet(0).set_cell_value(0, 4, Value::number(12.0));
  wb.sheet(0).set_cell_value(1, 3, Value::number(21.0));
  wb.sheet(0).set_cell_value(1, 4, Value::number(22.0));
  const Value v = EvalSourceIn("=INDEX(D1:E2,A1:A2,#REF!)", wb, wb.sheet(0));
  ExpectArrayShape(v, 2U, 1U);
  ASSERT_TRUE(v.as_array_cells()[0].is_error());
  EXPECT_EQ(v.as_array_cells()[0].as_error(), ErrorCode::NA);
  ASSERT_TRUE(v.as_array_cells()[1].is_error());
  EXPECT_EQ(v.as_array_cells()[1].as_error(), ErrorCode::Ref);
}

TEST(BuiltinsIndex, ArraySelectorPreservesSourceErrorShape) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(1.0));
  wb.sheet(0).set_cell_value(1, 0, Value::number(2.0));
  const Value v = EvalSourceIn("=INDEX(#REF!,A1:A2,1)", wb, wb.sheet(0));
  ExpectArrayShape(v, 2U, 1U);
  ASSERT_TRUE(v.as_array_cells()[0].is_error());
  EXPECT_EQ(v.as_array_cells()[0].as_error(), ErrorCode::Ref);
  ASSERT_TRUE(v.as_array_cells()[1].is_error());
  EXPECT_EQ(v.as_array_cells()[1].as_error(), ErrorCode::Ref);
}

TEST(BuiltinsIndex, ArraySelectorReferenceBlankCountsInCountA) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(2.0));
  wb.sheet(0).set_cell_value(2, 0, Value::number(1.0));
  wb.sheet(0).set_cell_value(0, 3, Value::number(1.0));
  wb.sheet(0).set_cell_value(1, 3, Value::number(2.0));
  wb.sheet(0).set_cell_value(2, 3, Value::number(3.0));
  const Value v = EvalSourceIn("=COUNTA(INDEX(A1:A3,D1:D3))", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 3.0);
}

// Excel near-integer snap, sub-integer index handling, array index
// arguments, implicit-intersection CELL and 3-D conditional aggregates.

Workbook SnapWorkbook() {
  Workbook wb = Workbook::create();
  for (std::uint32_t c = 0; c < 3; ++c) {
    wb.sheet(0).set_cell_value(0, c, Value::number(10.0 * static_cast<double>(c + 1)));
  }
  return wb;
}

double EvalNumber(std::string_view src, const Workbook& wb) {
  const Value v = EvalSourceIn(src, wb, wb.sheet(0));
  EXPECT_TRUE(v.is_number()) << src << " -> " << v.debug_to_string();
  return v.is_number() ? v.as_number() : 0.0;
}

ErrorCode EvalError(std::string_view src, const Workbook& wb) {
  const Value v = EvalSourceIn(src, wb, wb.sheet(0));
  EXPECT_TRUE(v.is_error()) << src << " -> " << v.debug_to_string();
  return v.is_error() ? v.as_error() : ErrorCode::Value;
}

// A single-cell pick from a whole-column reference reads the cell by its
// declared position without walking the populated extent; row, column and
// array selections still span the walked extent. Every result matches the
// bounded reference.
TEST(BuiltinsIndex, WholeColumnPicksMatchTheBoundedReference) {
  Workbook wb = Workbook::create();
  for (std::uint32_t r = 0; r < 3; ++r) {
    wb.sheet(0).set_cell_value(r, 0, Value::number(static_cast<double>(r + 1)));
    wb.sheet(0).set_cell_value(r, 1, Value::number(10.0 * static_cast<double>(r + 1)));
  }
  EXPECT_EQ(EvalNumber("=INDEX(A:B,2,2)", wb), 20.0);
  EXPECT_EQ(EvalNumber("=INDEX(A:A,3)", wb), 3.0);
  const Value beyond = EvalSourceIn("=ISBLANK(INDEX(A:A,500))", wb, wb.sheet(0));
  ASSERT_TRUE(beyond.is_boolean()) << beyond.debug_to_string();
  EXPECT_TRUE(beyond.as_boolean());

  // A picked whole column reads as the spelled column does.
  Value v = EvalSourceIn("=INDEX(A:B,0,2)", wb, wb.sheet(0));
  ExpectArrayShape(v, 1048576U, 1U);
  EXPECT_EQ(v.as_array_cells()[2].as_number(), 30.0);
  v = EvalSourceIn("=B:B", wb, wb.sheet(0));
  ExpectArrayShape(v, 1048576U, 1U);
  v = EvalSourceIn("=INDEX(A:B,3,0)", wb, wb.sheet(0));
  ExpectArrayShape(v, 1U, 2U);
  EXPECT_EQ(v.as_array_cells()[1].as_number(), 30.0);
  v = EvalSourceIn("=INDEX(A:A,{1;3})", wb, wb.sheet(0));
  ExpectArrayShape(v, 2U, 1U);
  EXPECT_EQ(v.as_array_cells()[1].as_number(), 3.0);
}

// A row number alone over a column array that is not a reference picks a 1x1 array (TYPE 64); a row
// vector, an explicit column or a range source picks a cell.
TEST(BuiltinsIndex, RowAloneOverAColumnArrayIsAOneCellArray) {
  Workbook wb = Workbook::create();
  for (std::uint32_t r = 0; r < 3; ++r) {
    wb.sheet(0).set_cell_value(r, 0, Value::number(static_cast<double>(r + 1)));
  }
  const struct {
    const char* source;
    double type;
  } cases[] = {
      {"=TYPE(INDEX({1;2;3},2))", 64.0},       {"=TYPE(INDEX(SEQUENCE(3),2))", 64.0},
      {"=TYPE(INDEX(UNIQUE(A1:A3),2))", 64.0}, {"=TYPE(INDEX({1;2;3},2,1))", 1.0},
      {"=TYPE(INDEX(SEQUENCE(1,3),2))", 1.0},  {"=TYPE(INDEX(A1:A3,2))", 1.0},
      {"=ROWS(INDEX(SEQUENCE(3),2))", 1.0},
  };
  for (const auto& c : cases) {
    const Value v = EvalSourceIn(c.source, wb, wb.sheet(0));
    ASSERT_TRUE(v.is_number()) << c.source << ": " << v.debug_to_string();
    EXPECT_EQ(v.as_number(), c.type) << c.source;
  }
  const Value ref = EvalSourceIn("=ISREF(INDEX(SEQUENCE(3),2))", wb, wb.sheet(0));
  ASSERT_TRUE(ref.is_boolean());
  EXPECT_FALSE(ref.as_boolean());
  const Value picked = EvalSourceIn("=INDEX({1;2;3},2)", wb, wb.sheet(0));
  ExpectArrayShape(picked, 1U, 1U);
  EXPECT_EQ(picked.as_array_cells()[0].as_number(), 2.0);
}

TEST(BuiltinsIndex, ColumnSnapsNearIntegerUp) {
  const Workbook wb = SnapWorkbook();
  EXPECT_EQ(EvalNumber("=INDEX(A1:C1,1,1.9999999)", wb), 20.0);
  EXPECT_EQ(EvalNumber("=INDEX(A1:C1,1,1.99999977)", wb), 20.0);
  EXPECT_EQ(EvalNumber("=INDEX(A1:C1,1,1.999999761)", wb), 10.0);
  EXPECT_EQ(EvalNumber("=INDEX(A1:C1,1,1.5)", wb), 10.0);
  EXPECT_EQ(EvalNumber("=INDEX({1;2;3},1.9999999,1)", wb), 2.0);
}

TEST(BuiltinsIndex, TinyColumnSelectsWholeRow) {
  const Workbook wb = SnapWorkbook();
  Value v = EvalSourceIn("=INDEX({1,2,3},1,0.0000001)", wb, wb.sheet(0));
  ExpectArrayShape(v, 1U, 3U);
  v = EvalSourceIn("=INDEX({1,2,3},1,0.4)", wb, wb.sheet(0));
  ExpectArrayShape(v, 1U, 3U);
  v = EvalSourceIn("=INDEX({1,2,3},1,0.999999)", wb, wb.sheet(0));
  ExpectArrayShape(v, 1U, 3U);
  EXPECT_EQ(EvalNumber("=INDEX({1,2,3},1,0.9999999)", wb), 1.0);
  v = EvalSourceIn("=INDEX({1,2,3},-0.0000001,1)", wb, wb.sheet(0));
  EXPECT_TRUE(v.is_array() || v.is_number());
  EXPECT_EQ(EvalError("=INDEX({1,2,3},1,-1)", wb), ErrorCode::Value);
}

Workbook BoundsWorkbook() {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 3, Value::number(2.0));  // D1
  wb.sheet(0).set_cell_value(1, 3, Value::number(3.0));  // D2
  wb.sheet(0).set_cell_value(0, 4, Value::number(1.0));  // E1
  wb.sheet(0).set_cell_value(1, 4, Value::number(4.0));  // E2
  return wb;
}

TEST(BuiltinsIndex, ANegativeIndexOutranksOneBeyondTheBounds) {
  const Workbook wb = BoundsWorkbook();
  EXPECT_EQ(EvalError("=INDEX(D1:D2,10000000000,-1)", wb), ErrorCode::Value);
  EXPECT_EQ(EvalError("=INDEX(D1:E2,10000000000,-1)", wb), ErrorCode::Value);
  EXPECT_EQ(EvalError("=INDEX(OFFSET(D1,{0;1},0),10000000000,-1)", wb), ErrorCode::Value);
  EXPECT_EQ(EvalError("=INDEX(D1:D2,10000000000)", wb), ErrorCode::Ref);
  EXPECT_EQ(EvalError("=INDEX(D1:D2,10000000000,1)", wb), ErrorCode::Ref);
  EXPECT_EQ(EvalError("=INDEX(D1:D2,10000000000,0)", wb), ErrorCode::Ref);
  EXPECT_EQ(EvalError("=INDEX(D1:D2,3,-1)", wb), ErrorCode::Value);
}

TEST(BuiltinsIndex, AnEmptyAreaSlotIsAreaZero) {
  const Workbook wb = BoundsWorkbook();
  EXPECT_EQ(EvalError("=SUM(INDEX(D1:D2,2,1,))", wb), ErrorCode::Value);
  EXPECT_EQ(EvalError("=SUM(INDEX((D1:D2,E1:E2),2,1,))", wb), ErrorCode::Value);
  EXPECT_EQ(EvalError("=SUM(INDEX(OFFSET(D1,{0;1},0),2,1,))", wb), ErrorCode::Value);
  EXPECT_EQ(EvalError("=SUM(INDEX(OFFSET(D1,{0;1},0),2,,))", wb), ErrorCode::Value);
  EXPECT_EQ(EvalNumber("=SUM(INDEX(D1:D2,2,))", wb), 3.0);
  EXPECT_EQ(EvalNumber("=SUM(INDEX(OFFSET(D1,{0;1},0),2,1,1))", wb), 3.0);
  EXPECT_EQ(EvalNumber("=SUM(INDEX((D1:D2,E1:E2),2,1,2))", wb), 4.0);
}

TEST(BuiltinsVlookup, IndexSnapsNearIntegerUp) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(1.0));
  wb.sheet(0).set_cell_value(0, 1, Value::number(5.0));
  wb.sheet(0).set_cell_value(0, 2, Value::number(7.0));
  EXPECT_EQ(EvalNumber("=VLOOKUP(1,A1:C1,2.9999999,FALSE)", wb), 7.0);
  EXPECT_EQ(EvalNumber("=VLOOKUP(1,A1:C1,2.999999,FALSE)", wb), 5.0);
  EXPECT_EQ(EvalError("=HLOOKUP(1,A1:C1,1.9999999,FALSE)", wb), ErrorCode::Ref);
  EXPECT_EQ(EvalNumber("=HLOOKUP(1,A1:C1,1.999999,FALSE)", wb), 1.0);
  EXPECT_EQ(EvalError("=VLOOKUP(1,A1:C1,3.9999999,FALSE)", wb), ErrorCode::Ref);
}

// A lone value table is #N/A once the index and range_lookup pass: a
// reference or array index is not read, text must read as a number.
TEST(BuiltinsVlookup, LoneValueTableIsNotAvailable) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(1.0));
  wb.sheet(0).set_cell_value(1, 0, Value::number(2.0));
  wb.sheet(0).set_cell_value(3, 0, Value::text("x"));
  wb.sheet(0).set_cell_value(2, 3, Value::error(ErrorCode::Div0));
  EXPECT_EQ(EvalError("=VLOOKUP(1,1,1)", wb), ErrorCode::NA);
  EXPECT_EQ(EvalError("=VLOOKUP(1,1,5)", wb), ErrorCode::NA);
  EXPECT_EQ(EvalError("=VLOOKUP(1,1,0)", wb), ErrorCode::NA);
  EXPECT_EQ(EvalError("=HLOOKUP(1,TRUE,D3)", wb), ErrorCode::NA);
  EXPECT_EQ(EvalError("=VLOOKUP(1,TRUE,A4)", wb), ErrorCode::NA);
  EXPECT_EQ(EvalError("=VLOOKUP(1,\"1\",A1:A2)", wb), ErrorCode::NA);
  EXPECT_EQ(EvalError("=VLOOKUP(1,\" 1\",1)", wb), ErrorCode::NA);
  EXPECT_EQ(EvalError("=VLOOKUP(1,1,\"a\")", wb), ErrorCode::Value);
  EXPECT_EQ(EvalError("=VLOOKUP(1,1,1/0,\"zz\")", wb), ErrorCode::Div0);
  EXPECT_EQ(EvalError("=VLOOKUP(1,1,1,D3)", wb), ErrorCode::Div0);
  EXPECT_EQ(EvalError("=VLOOKUP(1,1,1,\"zz\")", wb), ErrorCode::Value);
  EXPECT_EQ(EvalError("=VLOOKUP(1,\"x\",1)", wb), ErrorCode::Value);
  EXPECT_EQ(EvalError("=VLOOKUP(1,\"TRUE\",1/0)", wb), ErrorCode::Value);
  EXPECT_EQ(EvalError("=VLOOKUP(1,1/0,\"a\")", wb), ErrorCode::Div0);
  // A one-cell table holding an error checks the same arguments first.
  EXPECT_EQ(EvalError("=HLOOKUP(1,D3,\"a\")", wb), ErrorCode::Value);
  EXPECT_EQ(EvalError("=VLOOKUP(1,D3,1,\"zz\")", wb), ErrorCode::Value);
  EXPECT_EQ(EvalError("=VLOOKUP(1,D3,A4)", wb), ErrorCode::NA);
}

TEST(BuiltinsVlookup, LoneValueTableLiftsOverAnArrayFlag) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(1.0));
  wb.sheet(0).set_cell_value(1, 0, Value::number(2.0));
  for (const char* formula : {"=VLOOKUP(1,1,1,A1:A2)", "=VLOOKUP(1,\"1\",1,{1;0})", "=VLOOKUP({1;2},TRUE,1)"}) {
    const Value v = EvalSourceIn(formula, wb, wb.sheet(0));
    ExpectArrayShape(v, 2U, 1U);
    for (std::uint32_t i = 0; i < 2U; ++i) {
      EXPECT_TRUE(v.as_array_cells()[i].is_error() && v.as_array_cells()[i].as_error() == ErrorCode::NA) << formula;
    }
  }
}

TEST(BuiltinsDatabase, FieldSnapsNearIntegerUp) {
  Workbook wb = Workbook::create();
  Sheet& sh = wb.sheet(0);
  sh.set_cell_value(0, 0, Value::text("a"));
  sh.set_cell_value(0, 1, Value::text("b"));
  sh.set_cell_value(1, 0, Value::number(1.0));
  sh.set_cell_value(1, 1, Value::number(100.0));
  sh.set_cell_value(0, 3, Value::text("a"));
  sh.set_cell_value(1, 3, Value::number(1.0));
  EXPECT_EQ(EvalNumber("=DSUM(A1:B2,1.9999999,D1:D2)", wb), 100.0);
  EXPECT_EQ(EvalNumber("=DSUM(A1:B2,1.999999,D1:D2)", wb), 1.0);
}

TEST(BuiltinsStatsOrder, LargeSnapsAndSmallTruncates) {
  const Workbook wb = SnapWorkbook();
  EXPECT_EQ(EvalNumber("=LARGE(A1:C1,1.9999999)", wb), 20.0);
  EXPECT_EQ(EvalNumber("=SMALL(A1:C1,1.9999999)", wb), 10.0);
  EXPECT_EQ(EvalError("=LARGE(A1:C1,0.9999999)", wb), ErrorCode::Num);
}

TEST(BuiltinsChooseLanes, ArrayIndexArguments) {
  const Workbook wb = SnapWorkbook();
  Value v = EvalSourceIn("=CHOOSECOLS({1,2,3},{2})", wb, wb.sheet(0));
  ExpectArrayShape(v, 1U, 1U);
  EXPECT_EQ(v.as_array_cells()[0].as_number(), 2.0);
  v = EvalSourceIn("=CHOOSECOLS({1,2,3},{1,3})", wb, wb.sheet(0));
  ExpectArrayShape(v, 1U, 2U);
  EXPECT_EQ(v.as_array_cells()[1].as_number(), 3.0);
  v = EvalSourceIn("=CHOOSECOLS({1,2,3},{2;3})", wb, wb.sheet(0));
  ExpectArrayShape(v, 1U, 2U);
  EXPECT_EQ(v.as_array_cells()[0].as_number(), 2.0);
  v = EvalSourceIn("=CHOOSECOLS({1,2,3},{-1,1})", wb, wb.sheet(0));
  ExpectArrayShape(v, 1U, 2U);
  EXPECT_EQ(v.as_array_cells()[0].as_number(), 3.0);
  EXPECT_EQ(v.as_array_cells()[1].as_number(), 1.0);
  v = EvalSourceIn("=CHOOSECOLS({1,2,3},1,{2,3})", wb, wb.sheet(0));
  ExpectArrayShape(v, 1U, 3U);
  v = EvalSourceIn("=CHOOSEROWS({1;2;3},{1,3})", wb, wb.sheet(0));
  ExpectArrayShape(v, 2U, 1U);
  EXPECT_EQ(v.as_array_cells()[1].as_number(), 3.0);
  EXPECT_EQ(EvalNumber("=SUM(-CHOOSECOLS(A1:C1,{1,2}))", wb), -30.0);
  EXPECT_EQ(EvalError("=CHOOSECOLS({1,2,3},{1,2;2,3})", wb), ErrorCode::Value);
  EXPECT_EQ(EvalError("=CHOOSECOLS({1,2,3},{1,4})", wb), ErrorCode::Value);
}

TEST(BuiltinsCell, ImplicitIntersectionArgumentKeepsTheReference) {
  Workbook wb = Workbook::create();
  Sheet& sh = wb.sheet(0);
  for (std::uint32_t r = 0; r < 4; ++r) {
    sh.set_cell_value(r, 5, Value::number(100.0 + static_cast<double>(r)));
  }
  const auto at_g2 = [&wb](std::string_view src) {
    static thread_local Arena parse_arena;
    static thread_local Arena eval_arena;
    parse_arena.reset();
    eval_arena.reset();
    parser::Parser p(src, parse_arena);
    parser::AstNode* root = p.parse();
    EXPECT_NE(root, nullptr) << src;
    EvalState state;
    const EvalContext ctx = test::workbook_context(wb, wb.sheet(0), state).with_formula_cell(1, 6);
    return evaluate(*root, eval_arena, default_registry(), ctx);
  };
  for (const char* wrap : {"@F1:F4", "SINGLE(F1:F4)"}) {
    const std::string arg(wrap);
    Value v = at_g2("=CELL(\"contents\"," + arg + ")");
    ASSERT_TRUE(v.is_number()) << arg << " " << v.debug_to_string();
    EXPECT_EQ(v.as_number(), 101.0);
    v = at_g2("=CELL(\"row\"," + arg + ")");
    ASSERT_TRUE(v.is_number()) << arg;
    EXPECT_EQ(v.as_number(), 2.0);
    v = at_g2("=CELL(\"address\"," + arg + ")");
    ASSERT_TRUE(v.is_text()) << arg;
    EXPECT_EQ(v.as_text(), "$F$2");
    v = at_g2("=CELL(\"type\"," + arg + ")");
    ASSERT_TRUE(v.is_text()) << arg;
    EXPECT_EQ(v.as_text(), "v");
  }
}

TEST(BuiltinsCountif, ThreeDimensionalReferenceIsValueError) {
  Workbook wb = Workbook::create();
  wb.add_sheet("Sheet2");
  wb.add_sheet("Sheet3");
  EXPECT_EQ(EvalError("=COUNTIF(Sheet1:Sheet3!A1,1)", wb), ErrorCode::Value);
  EXPECT_EQ(EvalError("=SUMIF(Sheet1:Sheet3!A1,1)", wb), ErrorCode::Value);
  EXPECT_EQ(EvalError("=COUNTIFS(Sheet1:Sheet3!A1,1)", wb), ErrorCode::Value);
}

// One element taken from a row, a column, a single cell or a 2x2 block, each as an array and as a reference:
// INDEX picks a scalar with both indices or with a sole index over a one-row array, keeps an array slice for a
// sole index over a taller array or for an empty index, and keeps a reference over a reference; CHOOSEROWS and
// CHOOSECOLS build an array even over a reference; TAKE and DROP keep a reference over a reference. A sole index
// over a 2x2 reference is #REF!.
TEST(BuiltinsIndex, OneElementTakenFromAnArrayOrAReference) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(2U, 15U, Value::number(1.0));
  wb.sheet(0).set_cell_value(3U, 15U, Value::number(2.0));
  wb.sheet(0).set_cell_value(2U, 16U, Value::number(3.0));
  wb.sheet(0).set_cell_value(3U, 16U, Value::number(4.0));
  const struct {
    const char* argument;
    double type;
    bool is_ref;
  } cases[] = {
      {"INDEX(HSTACK(P3,Q3),1)", 1, false},
      {"INDEX(HSTACK(P3,Q3),1,1)", 1, false},
      {"INDEX(HSTACK(P3,Q3),1,)", 64, false},
      {"INDEX(HSTACK(P3,Q3),,1)", 64, false},
      {"CHOOSEROWS(HSTACK(P3,Q3),1)", 64, false},
      {"CHOOSECOLS(HSTACK(P3,Q3),1)", 64, false},
      {"TAKE(HSTACK(P3,Q3),1,1)", 64, false},
      {"DROP(HSTACK(P3,Q3),0,1)", 64, false},
      {"INDEX(VSTACK(P3,P4),1)", 64, false},
      {"INDEX(VSTACK(P3,P4),1,1)", 1, false},
      {"INDEX(VSTACK(P3,P4),1,)", 64, false},
      {"INDEX(VSTACK(P3,P4),,1)", 64, false},
      {"CHOOSEROWS(VSTACK(P3,P4),1)", 64, false},
      {"CHOOSECOLS(VSTACK(P3,P4),1)", 64, false},
      {"TAKE(VSTACK(P3,P4),1,1)", 64, false},
      {"DROP(VSTACK(P3,P4),1,0)", 64, false},
      {"INDEX(VSTACK(P3),1)", 1, false},
      {"INDEX(VSTACK(P3),1,1)", 1, false},
      {"INDEX(VSTACK(P3),1,)", 64, false},
      {"INDEX(VSTACK(P3),,1)", 64, false},
      {"CHOOSEROWS(VSTACK(P3),1)", 64, false},
      {"CHOOSECOLS(VSTACK(P3),1)", 64, false},
      {"TAKE(VSTACK(P3),1,1)", 64, false},
      {"DROP(VSTACK(P3),0,0)", 64, false},
      {"INDEX(HSTACK(VSTACK(P3,P4),VSTACK(Q3,Q4)),1)", 64, false},
      {"INDEX(HSTACK(VSTACK(P3,P4),VSTACK(Q3,Q4)),1,1)", 1, false},
      {"INDEX(HSTACK(VSTACK(P3,P4),VSTACK(Q3,Q4)),1,)", 64, false},
      {"INDEX(HSTACK(VSTACK(P3,P4),VSTACK(Q3,Q4)),,1)", 64, false},
      {"CHOOSEROWS(HSTACK(VSTACK(P3,P4),VSTACK(Q3,Q4)),1)", 64, false},
      {"CHOOSECOLS(HSTACK(VSTACK(P3,P4),VSTACK(Q3,Q4)),1)", 64, false},
      {"TAKE(HSTACK(VSTACK(P3,P4),VSTACK(Q3,Q4)),1,1)", 64, false},
      {"DROP(HSTACK(VSTACK(P3,P4),VSTACK(Q3,Q4)),1,1)", 64, false},
      {"INDEX(P3:Q3,1)", 1, true},
      {"INDEX(P3:Q3,1,1)", 1, true},
      {"INDEX(P3:Q3,1,)", 64, true},
      {"INDEX(P3:Q3,,1)", 1, true},
      {"CHOOSEROWS(P3:Q3,1)", 64, false},
      {"CHOOSECOLS(P3:Q3,1)", 64, false},
      {"TAKE(P3:Q3,1,1)", 1, true},
      {"DROP(P3:Q3,0,1)", 1, true},
      {"INDEX(P3:P4,1)", 1, true},
      {"INDEX(P3:P4,1,1)", 1, true},
      {"INDEX(P3:P4,1,)", 1, true},
      {"INDEX(P3:P4,,1)", 64, true},
      {"CHOOSEROWS(P3:P4,1)", 64, false},
      {"CHOOSECOLS(P3:P4,1)", 64, false},
      {"TAKE(P3:P4,1,1)", 1, true},
      {"DROP(P3:P4,1,0)", 1, true},
      {"INDEX(P3:P3,1)", 1, true},
      {"INDEX(P3:P3,1,1)", 1, true},
      {"INDEX(P3:P3,1,)", 1, true},
      {"INDEX(P3:P3,,1)", 1, true},
      {"CHOOSEROWS(P3:P3,1)", 64, false},
      {"CHOOSECOLS(P3:P3,1)", 64, false},
      {"TAKE(P3:P3,1,1)", 1, true},
      {"DROP(P3:P3,0,0)", 1, true},
      {"INDEX(P3:Q4,1)", 16, false},
      {"INDEX(P3:Q4,1,1)", 1, true},
      {"INDEX(P3:Q4,1,)", 64, true},
      {"INDEX(P3:Q4,,1)", 64, true},
      {"CHOOSEROWS(P3:Q4,1)", 64, false},
      {"CHOOSECOLS(P3:Q4,1)", 64, false},
      {"TAKE(P3:Q4,1,1)", 1, true},
      {"DROP(P3:Q4,1,1)", 1, true},
  };
  for (const auto& c : cases) {
    const std::string type_formula = std::string("=TYPE(") + c.argument + ")";
    const Value type = EvalSourceIn(type_formula, wb, wb.sheet(0));
    ASSERT_TRUE(type.is_number()) << type_formula << ": " << type.debug_to_string();
    EXPECT_EQ(type.as_number(), c.type) << type_formula;
    const std::string ref_formula = std::string("=ISREF(") + c.argument + ")";
    const Value ref = EvalSourceIn(ref_formula, wb, wb.sheet(0));
    ASSERT_TRUE(ref.is_boolean()) << ref_formula << ": " << ref.debug_to_string();
    EXPECT_EQ(ref.as_boolean(), c.is_ref) << ref_formula;
  }
}

}  // namespace
}  // namespace eval
}  // namespace formulon
