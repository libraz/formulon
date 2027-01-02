//
// End-to-end tests for SUBTOTAL — the multi-mode aggregator that dispatches
// on a numeric function code (1..11 / 101..111). Tests pin:
//   * Each of the 11 modes returns the right scalar.
//   * The 100+ "ignore-hidden" codes drop range cells sitting on a hidden
//     row, and agree with 1..11 when the range holds no hidden row.
//   * Code 3 (COUNTA) sees Bool / Text / Error cells inside a range and
//     counts them, while every other code skips non-numeric range cells.
//   * Out-of-range or non-finite codes surface `#VALUE!`.
//   * Truncating dispatch: 9.7 -> SUM, 109.4 -> SUM (matches Excel).

#include <cmath>
#include <cstdint>
#include <optional>
#include <string>
#include <string_view>

#include "eval/eval_context.h"
#include "eval/eval_state.h"
#include "eval/function_registry.h"
#include "eval/recalc_engine.h"
#include "eval/tree_walker.h"
#include "gtest/gtest.h"
#include "parser/ast.h"
#include "parser/parser.h"
#include "sheet.h"
#include "sheet_metadata.h"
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

// Seeds A1:A5 with 10, 20, 30, 40, 50 and returns a workbook bound to that
// sheet so the parameterized tests below can assert against a known column.
Workbook MakeNumericRange() {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(10.0));
  wb.sheet(0).set_cell_value(1, 0, Value::number(20.0));
  wb.sheet(0).set_cell_value(2, 0, Value::number(30.0));
  wb.sheet(0).set_cell_value(3, 0, Value::number(40.0));
  wb.sheet(0).set_cell_value(4, 0, Value::number(50.0));
  return wb;
}

// Marks `row` (0-based) hidden on `sheet`, the same shape the OOXML reader
// and `fm_sheet_set_row_hidden` produce.
void HideRow(Sheet& sheet, std::uint32_t row) {
  RowLayout layout;
  layout.row = row;
  layout.hidden = true;
  sheet.mutable_layout().row_overrides.push_back(layout);
}

// ---------------------------------------------------------------------------
// Registry
// ---------------------------------------------------------------------------

TEST(BuiltinsSubtotalRegistry, Registered) {
  const FunctionDef* def = default_registry().lookup("SUBTOTAL");
  ASSERT_NE(def, nullptr);
  EXPECT_TRUE(def->accepts_ranges);
  EXPECT_FALSE(def->propagate_errors);  // COUNTA must see error cells.
  EXPECT_FALSE(def->range_filter_numeric_only);
  EXPECT_EQ(def->min_arity, 2u);
}

// ---------------------------------------------------------------------------
// Mode dispatch
// ---------------------------------------------------------------------------

TEST(BuiltinsSubtotal, Code1IsAverage) {
  Workbook wb = MakeNumericRange();
  const Value v = EvalSourceIn("=SUBTOTAL(1,A1:A5)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 30.0);
}

TEST(BuiltinsSubtotal, Code2IsCount) {
  Workbook wb = MakeNumericRange();
  // Add a non-numeric cell to A6 to confirm COUNT skips it.
  wb.sheet(0).set_cell_value(5, 0, Value::text("text"));
  const Value v = EvalSourceIn("=SUBTOTAL(2,A1:A6)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 5.0);
}

TEST(BuiltinsSubtotal, Code3IsCountA) {
  Workbook wb = MakeNumericRange();
  // Mix of types: 5 numbers + 1 text + 1 bool + 1 blank should yield 7.
  wb.sheet(0).set_cell_value(5, 0, Value::text("text"));
  wb.sheet(0).set_cell_value(6, 0, Value::boolean(true));
  // Row 8 (index 7) intentionally left blank; COUNTA must skip it.
  const Value v = EvalSourceIn("=SUBTOTAL(3,A1:A8)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 7.0);
}

TEST(BuiltinsSubtotal, Code4IsMax) {
  Workbook wb = MakeNumericRange();
  const Value v = EvalSourceIn("=SUBTOTAL(4,A1:A5)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 50.0);
}

TEST(BuiltinsSubtotal, Code5IsMin) {
  Workbook wb = MakeNumericRange();
  const Value v = EvalSourceIn("=SUBTOTAL(5,A1:A5)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 10.0);
}

TEST(BuiltinsSubtotal, Code6IsProduct) {
  // Use a smaller range to keep the product representable as an exact int.
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(2.0));
  wb.sheet(0).set_cell_value(1, 0, Value::number(3.0));
  wb.sheet(0).set_cell_value(2, 0, Value::number(4.0));
  const Value v = EvalSourceIn("=SUBTOTAL(6,A1:A3)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 24.0);
}

TEST(BuiltinsSubtotal, Code9IsSum) {
  Workbook wb = MakeNumericRange();
  const Value v = EvalSourceIn("=SUBTOTAL(9,A1:A5)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 150.0);
}

// VAR / VARP / STDEV / STDEVP — small symmetric range so the expected values
// are easy to verify by hand. Sample variance of {1, 2, 3, 4, 5} = 2.5;
// population variance = 2.0.
TEST(BuiltinsSubtotal, Code10IsVarSample) {
  Workbook wb = Workbook::create();
  for (uint32_t i = 0; i < 5; ++i) {
    wb.sheet(0).set_cell_value(i, 0, Value::number(static_cast<double>(i + 1)));
  }
  const Value v = EvalSourceIn("=SUBTOTAL(10,A1:A5)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 2.5);
}

TEST(BuiltinsSubtotal, Code11IsVarPopulation) {
  Workbook wb = Workbook::create();
  for (uint32_t i = 0; i < 5; ++i) {
    wb.sheet(0).set_cell_value(i, 0, Value::number(static_cast<double>(i + 1)));
  }
  const Value v = EvalSourceIn("=SUBTOTAL(11,A1:A5)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 2.0);
}

TEST(BuiltinsSubtotal, Code7IsStdevSample) {
  Workbook wb = Workbook::create();
  for (uint32_t i = 0; i < 5; ++i) {
    wb.sheet(0).set_cell_value(i, 0, Value::number(static_cast<double>(i + 1)));
  }
  const Value v = EvalSourceIn("=SUBTOTAL(7,A1:A5)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), std::sqrt(2.5));
}

TEST(BuiltinsSubtotal, Code8IsStdevPopulation) {
  Workbook wb = Workbook::create();
  for (uint32_t i = 0; i < 5; ++i) {
    wb.sheet(0).set_cell_value(i, 0, Value::number(static_cast<double>(i + 1)));
  }
  const Value v = EvalSourceIn("=SUBTOTAL(8,A1:A5)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), std::sqrt(2.0));
}

// ---------------------------------------------------------------------------
// 100+ ignore-hidden codes agree with 1..11 when nothing is hidden.
// ---------------------------------------------------------------------------

TEST(BuiltinsSubtotal, Code109EqualsCode9) {
  Workbook wb = MakeNumericRange();
  const Value v9 = EvalSourceIn("=SUBTOTAL(9,A1:A5)", wb, wb.sheet(0));
  const Value v109 = EvalSourceIn("=SUBTOTAL(109,A1:A5)", wb, wb.sheet(0));
  ASSERT_TRUE(v9.is_number());
  ASSERT_TRUE(v109.is_number());
  EXPECT_EQ(v9.as_number(), v109.as_number());
}

TEST(BuiltinsSubtotal, Code103EqualsCode3) {
  Workbook wb = MakeNumericRange();
  wb.sheet(0).set_cell_value(5, 0, Value::text("foo"));
  const Value v3 = EvalSourceIn("=SUBTOTAL(3,A1:A6)", wb, wb.sheet(0));
  const Value v103 = EvalSourceIn("=SUBTOTAL(103,A1:A6)", wb, wb.sheet(0));
  ASSERT_TRUE(v3.is_number());
  ASSERT_TRUE(v103.is_number());
  EXPECT_EQ(v3.as_number(), v103.as_number());
}

// ---------------------------------------------------------------------------
// 100+ codes exclude cells sitting on a hidden row; 1..11 include them.
// ---------------------------------------------------------------------------

TEST(BuiltinsSubtotal, Code109ExcludesHiddenRows) {
  Workbook wb = MakeNumericRange();
  HideRow(wb.sheet(0), 1);  // A2 = 20
  HideRow(wb.sheet(0), 3);  // A4 = 40
  const Value v9 = EvalSourceIn("=SUBTOTAL(9,A1:A5)", wb, wb.sheet(0));
  const Value v109 = EvalSourceIn("=SUBTOTAL(109,A1:A5)", wb, wb.sheet(0));
  ASSERT_TRUE(v9.is_number());
  ASSERT_TRUE(v109.is_number());
  EXPECT_EQ(v9.as_number(), 150.0);
  EXPECT_EQ(v109.as_number(), 90.0);
  EXPECT_NE(v9.as_number(), v109.as_number());
}

TEST(BuiltinsSubtotal, ReturnedReferenceExcludesHiddenRows) {
  Workbook wb = MakeNumericRange();
  HideRow(wb.sheet(0), 1);  // A2 = 20
  HideRow(wb.sheet(0), 3);  // A4 = 40
  const struct {
    const char* formula;
    double expected;
  } cases[] = {
      {"=SUBTOTAL(9,OFFSET(A1,0,0,5))", 150.0},     {"=SUBTOTAL(109,OFFSET(A1,0,0,5))", 90.0},
      {"=SUBTOTAL(109,OFFSET(A1,0,0,5,2))", 90.0},  {"=SUBTOTAL(109,INDIRECT(\"A1:A5\"))", 90.0},
      {"=SUBTOTAL(109,INDEX(A1:A5,0))", 90.0},      {"=SUBTOTAL(109,A1:OFFSET(A1,4,0))", 90.0},
      {"=SUBTOTAL(109,OFFSET(A1,1,0,3))", 30.0},    {"=SUBTOTAL(109,INDEX(A1:A5,2))", 0.0},
      {"=SUBTOTAL(109,A1:A5 A1:B5)", 90.0},         {"=SUBTOTAL(9,A1:A5 A1:B5)", 150.0},
      {"=LET(u,(A1:A3,A5),SUBTOTAL(109,u))", 90.0}, {"=LET(u,(A1:A3,A5),SUBTOTAL(9,u))", 110.0},
      {"=LET(u,(A1:A3,A5),SUBTOTAL(2,u))", 4.0},    {"=AGGREGATE(9,5,OFFSET(A1,0,0,5))", 90.0},
      {"=AGGREGATE(9,4,OFFSET(A1,0,0,5))", 150.0},
  };
  for (const auto& c : cases) {
    const Value v = EvalSourceIn(c.formula, wb, wb.sheet(0));
    ASSERT_TRUE(v.is_number()) << c.formula << " -> " << v.debug_to_string();
    EXPECT_EQ(v.as_number(), c.expected) << c.formula;
  }
}

TEST(BuiltinsSubtotal, ReturnedReferenceCountsAsTheCellsItNamesWhenTheCellHoldsAnError) {
  Workbook wb = MakeNumericRange();
  wb.sheet(0).set_cell_value(1, 0, Value::error(ErrorCode::Div0));
  HideRow(wb.sheet(0), 1);
  const struct {
    const char* formula;
    double expected;
  } hidden[] = {
      {"=SUBTOTAL(109,A2)", 0.0},
      {"=SUBTOTAL(109,OFFSET(A1,1,0))", 0.0},
      {"=SUBTOTAL(109,INDEX(A1:A5,2))", 0.0},
      {"=SUBTOTAL(109,CHOOSE(1,A2))", 0.0},
      {"=SUBTOTAL(109,INDIRECT(\"A2\"))", 0.0},
      {"=AGGREGATE(9,5,OFFSET(A1,1,0))", 0.0},
      {"=SUBTOTAL(109,OFFSET(A1,0,0,5))", 130.0},
  };
  for (const auto& c : hidden) {
    const Value v = EvalSourceIn(c.formula, wb, wb.sheet(0));
    ASSERT_TRUE(v.is_number()) << c.formula << " -> " << v.debug_to_string();
    EXPECT_EQ(v.as_number(), c.expected) << c.formula;
  }
  for (const char* formula :
       {"=SUBTOTAL(9,A2)", "=SUBTOTAL(9,OFFSET(A1,1,0))", "=SUBTOTAL(9,INDEX(A1:A5,2))", "=SUBTOTAL(9,CHOOSE(1,A2))"}) {
    const Value v = EvalSourceIn(formula, wb, wb.sheet(0));
    ASSERT_TRUE(v.is_error()) << formula << " -> " << v.debug_to_string();
    EXPECT_EQ(v.as_error(), ErrorCode::Div0) << formula;
  }
}

TEST(BuiltinsSubtotal, Code101AveragesVisibleRowsOnly) {
  Workbook wb = MakeNumericRange();
  HideRow(wb.sheet(0), 0);  // A1 = 10
  const Value v = EvalSourceIn("=SUBTOTAL(101,A1:A5)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 35.0);  // (20+30+40+50)/4
}

TEST(BuiltinsSubtotal, Code104MaxSkipsHiddenExtreme) {
  Workbook wb = MakeNumericRange();
  HideRow(wb.sheet(0), 4);  // A5 = 50, the maximum
  const Value v = EvalSourceIn("=SUBTOTAL(104,A1:A5)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 40.0);
}

TEST(BuiltinsSubtotal, Code103CountAExcludesHiddenRows) {
  Workbook wb = MakeNumericRange();
  wb.sheet(0).set_cell_value(5, 0, Value::text("foo"));
  HideRow(wb.sheet(0), 5);
  const Value v3 = EvalSourceIn("=SUBTOTAL(3,A1:A6)", wb, wb.sheet(0));
  const Value v103 = EvalSourceIn("=SUBTOTAL(103,A1:A6)", wb, wb.sheet(0));
  ASSERT_TRUE(v3.is_number());
  ASSERT_TRUE(v103.is_number());
  EXPECT_EQ(v3.as_number(), 6.0);
  EXPECT_EQ(v103.as_number(), 5.0);
}

TEST(BuiltinsSubtotal, HiddenErrorCellNoLongerPropagates) {
  // The hidden-row filter runs before the mode dispatch, so an error on a
  // hidden row cannot short-circuit the numeric branch.
  Workbook wb = MakeNumericRange();
  wb.sheet(0).set_cell_value(2, 0, Value::error(ErrorCode::NA));
  HideRow(wb.sheet(0), 2);
  const Value v9 = EvalSourceIn("=SUBTOTAL(9,A1:A5)", wb, wb.sheet(0));
  const Value v109 = EvalSourceIn("=SUBTOTAL(109,A1:A5)", wb, wb.sheet(0));
  ASSERT_TRUE(v9.is_error());
  EXPECT_EQ(v9.as_error(), ErrorCode::NA);
  ASSERT_TRUE(v109.is_number());
  EXPECT_EQ(v109.as_number(), 120.0);
}

TEST(BuiltinsSubtotal, HiddenRowOutsideRangeDoesNotShiftFilter) {
  // The flag is matched against the range's own top row, so a hidden row
  // below the rectangle must not drop the cell at the same offset.
  Workbook wb = MakeNumericRange();
  HideRow(wb.sheet(0), 8);
  const Value v = EvalSourceIn("=SUBTOTAL(109,A1:A5)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 150.0);
}

TEST(BuiltinsSubtotal, HiddenRowHonoredForRangeNotStartingAtRowOne) {
  Workbook wb = MakeNumericRange();
  HideRow(wb.sheet(0), 3);  // A4 = 40
  const Value v = EvalSourceIn("=SUBTOTAL(109,A3:A5)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 80.0);  // 30 + 50
}

TEST(BuiltinsSubtotal, HiddenRowHonoredForWholeColumnReference) {
  // A whole-column reference keeps its origin at row 0, so the offsets line
  // up with the sheet's own row numbering.
  Workbook wb = MakeNumericRange();
  HideRow(wb.sheet(0), 1);  // A2 = 20
  const Value v = EvalSourceIn("=SUBTOTAL(109,A:A)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 130.0);
}

TEST(BuiltinsSubtotal, HiddenRowHonoredForTwoDimensionalRange) {
  Workbook wb = Workbook::create();
  for (std::uint32_t r = 0; r < 3; ++r) {
    wb.sheet(0).set_cell_value(r, 0, Value::number(static_cast<double>(r + 1)));
    wb.sheet(0).set_cell_value(r, 1, Value::number(static_cast<double>(10 * (r + 1))));
  }
  HideRow(wb.sheet(0), 1);  // drops both cells of the middle row
  const Value v = EvalSourceIn("=SUBTOTAL(109,A1:B3)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 44.0);  // 1 + 10 + 3 + 30
}

TEST(BuiltinsSubtotal, HiddenRowHonoredAcrossSheetQualifier) {
  Workbook wb = Workbook::create();
  Sheet& data = wb.sheet(wb.add_sheet("Data"));
  for (std::uint32_t r = 0; r < 3; ++r) {
    data.set_cell_value(r, 0, Value::number(static_cast<double>(r + 1)));
  }
  HideRow(data, 0);
  const Value v = EvalSourceIn("=SUBTOTAL(109,Data!A1:A3)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 5.0);  // 2 + 3
}

TEST(BuiltinsSubtotal, HiddenRowHonoredWhenOnlyRightEndpointIsQualified) {
  // `A1:Data!A3` lies on Data only when the formula does; the visibility lookup reads that sheet.
  Workbook wb = Workbook::create();
  Sheet& data = wb.sheet(wb.add_sheet("Data"));
  for (std::uint32_t r = 0; r < 3; ++r) {
    data.set_cell_value(r, 0, Value::number(static_cast<double>(r + 1)));
    wb.sheet(0).set_cell_value(r, 0, Value::number(100.0));
  }
  HideRow(data, 2);
  const Value v = EvalSourceIn("=SUBTOTAL(109,A1:Data!A3)", wb, data);
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 3.0);  // 1 + 2, the Data sheet's rows
  // From another sheet the bare left end stays on that sheet, so the range spans two sheets.
  const Value other = EvalSourceIn("=SUBTOTAL(109,A1:Data!A3)", wb, wb.sheet(0));
  ASSERT_TRUE(other.is_error());
  EXPECT_EQ(other.as_error(), ErrorCode::Value);
}

TEST(BuiltinsSubtotal, ArrayLiteralIgnoresRowVisibility) {
  // A literal array has no sheet row behind it, so every element counts
  // regardless of what the current sheet hides.
  Workbook wb = MakeNumericRange();
  HideRow(wb.sheet(0), 0);
  HideRow(wb.sheet(0), 1);
  const Value v = EvalSourceIn("=SUBTOTAL(109,{1;2;3})", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 6.0);
}

TEST(BuiltinsSubtotal, DirectScalarArgsIgnoreRowVisibility) {
  Workbook wb = MakeNumericRange();
  HideRow(wb.sheet(0), 0);
  const Value v = EvalSourceIn("=SUBTOTAL(109,1,2,3,4)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 10.0);
}

TEST(BuiltinsSubtotal, HiddenRowIgnoredByFractionalHundredCode) {
  // 109.4 truncates to the hidden-skipping SUM, same as 109.
  Workbook wb = MakeNumericRange();
  HideRow(wb.sheet(0), 1);
  const Value v = EvalSourceIn("=SUBTOTAL(109.4,A1:A5)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 130.0);
}

TEST(BuiltinsSubtotal, MultipleRangeArgsFilterIndependently) {
  Workbook wb = MakeNumericRange();
  HideRow(wb.sheet(0), 0);  // A1 = 10
  HideRow(wb.sheet(0), 4);  // A5 = 50
  const Value v = EvalSourceIn("=SUBTOTAL(109,A1:A2,A4:A5)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 60.0);  // 20 + 40
}

// ---------------------------------------------------------------------------
// Truncating code (matches Excel's TRUNC-before-dispatch rule).
// ---------------------------------------------------------------------------

TEST(BuiltinsSubtotal, FractionalCodeTruncatesToSum) {
  Workbook wb = MakeNumericRange();
  const Value v = EvalSourceIn("=SUBTOTAL(9.7,A1:A5)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 150.0);
}

// ---------------------------------------------------------------------------
// Bad codes
// ---------------------------------------------------------------------------

TEST(BuiltinsSubtotal, ZeroCodeRejected) {
  Workbook wb = MakeNumericRange();
  const Value v = EvalSourceIn("=SUBTOTAL(0,A1:A5)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsSubtotal, OutOfRangeCodeRejected) {
  Workbook wb = MakeNumericRange();
  const Value v = EvalSourceIn("=SUBTOTAL(12,A1:A5)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsSubtotal, BetweenBlockCodeRejected) {
  // Codes 12..100 fall in the gap between the two valid blocks.
  Workbook wb = MakeNumericRange();
  const Value v = EvalSourceIn("=SUBTOTAL(50,A1:A5)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsSubtotal, AboveHiddenBlockCodeRejected) {
  Workbook wb = MakeNumericRange();
  const Value v = EvalSourceIn("=SUBTOTAL(112,A1:A5)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

// ---------------------------------------------------------------------------
// Provenance: range cells of non-numeric kind are skipped (numeric modes)
// or counted (COUNTA mode). Errors propagate in numeric modes; COUNTA
// counts them.
// ---------------------------------------------------------------------------

TEST(BuiltinsSubtotal, SumSkipsNonNumericInRange) {
  Workbook wb = MakeNumericRange();
  wb.sheet(0).set_cell_value(5, 0, Value::text("nope"));
  wb.sheet(0).set_cell_value(6, 0, Value::boolean(true));
  // Blank at row 8 (index 7) silently skipped.
  const Value v = EvalSourceIn("=SUBTOTAL(9,A1:A8)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 150.0);
}

TEST(BuiltinsSubtotal, CountASkipsBlankButCountsErrors) {
  Workbook wb = MakeNumericRange();
  wb.sheet(0).set_cell_value(5, 0, Value::error(ErrorCode::NA));
  // Row 7 blank.
  const Value v = EvalSourceIn("=SUBTOTAL(3,A1:A7)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  // 5 numbers + 1 error = 6; the blank at A7 is the only skipped cell.
  EXPECT_EQ(v.as_number(), 6.0);
}

TEST(BuiltinsSubtotal, SumPropagatesErrorInRange) {
  Workbook wb = MakeNumericRange();
  wb.sheet(0).set_cell_value(2, 0, Value::error(ErrorCode::NA));
  const Value v = EvalSourceIn("=SUBTOTAL(9,A1:A5)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::NA);
}

// ---------------------------------------------------------------------------
// Empty / degenerate ranges
// ---------------------------------------------------------------------------

TEST(BuiltinsSubtotal, AverageOverEmptyRangeIsDiv0) {
  Workbook wb = Workbook::create();
  // A1:A3 entirely blank -> SUBTOTAL(1, A1:A3) sees no numerics.
  const Value v = EvalSourceIn("=SUBTOTAL(1,A1:A3)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Div0);
}

TEST(BuiltinsSubtotal, MinOverEmptyRangeIsZero) {
  Workbook wb = Workbook::create();
  const Value v = EvalSourceIn("=SUBTOTAL(5,A1:A3)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 0.0);
}

TEST(BuiltinsSubtotal, VarSingleSampleIsDiv0) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(42.0));
  const Value v = EvalSourceIn("=SUBTOTAL(10,A1:A1)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Div0);
}

// ---------------------------------------------------------------------------
// Direct (literal) arguments
// ---------------------------------------------------------------------------

TEST(BuiltinsSubtotal, DirectArgsSum) {
  // Mac Excel 365 accepts direct numeric literals as inputs to SUBTOTAL.
  // Our impl drops non-Number direct values silently (matching the range
  // rule); for purely numeric direct args the behaviour matches Mac.
  const Value v = EvalSource("=SUBTOTAL(9,1,2,3,4)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 10.0);
}

TEST(BuiltinsSubtotal, MissingRangeRejected) {
  // Single-arg form is rejected by min_arity = 2 (no implicit empty data).
  const Value v = EvalSource("=SUBTOTAL(9)");
  ASSERT_TRUE(v.is_error());
}

// ---------------------------------------------------------------------------
// Nested SUBTOTAL / AGGREGATE exclusion
// ---------------------------------------------------------------------------

namespace {

void SetFormula(Workbook& wb, std::uint32_t row, std::uint32_t col, const char* text) {
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, row, col, text))) << text;
}

void Recalc(Workbook& wb) {
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
}

double NumberAt(const Workbook& wb, std::uint32_t row, std::uint32_t col) {
  const Cell* cell = wb.sheet(0).cell_at(row, col);
  EXPECT_TRUE(cell != nullptr);
  if (cell == nullptr || !cell->cached_value.is_number()) {
    ADD_FAILURE() << "row " << row << " col " << col << " "
                  << (cell != nullptr ? cell->cached_value.debug_to_string() : "");
    return -1.0;
  }
  return cell->cached_value.as_number();
}

// Report block in A1:A7: 100, 200, 300, subtotal of the first three, 400, 500,
// subtotal of the last two.
void FillReportBlock(Workbook& wb) {
  wb.sheet(0).set_cell_value(0, 0, Value::number(100.0));
  wb.sheet(0).set_cell_value(1, 0, Value::number(200.0));
  wb.sheet(0).set_cell_value(2, 0, Value::number(300.0));
  SetFormula(wb, 3U, 0U, "=SUBTOTAL(9,A1:A3)");
  wb.sheet(0).set_cell_value(4, 0, Value::number(400.0));
  wb.sheet(0).set_cell_value(5, 0, Value::number(500.0));
  SetFormula(wb, 6U, 0U, "=SUBTOTAL(9,A5:A6)");
}

}  // namespace

TEST(SubtotalNested, FeedbackWorkbookAverage) {
  Workbook wb = Workbook::create();
  FillReportBlock(wb);
  SetFormula(wb, 0U, 2U, "=SUBTOTAL(9,A1:A7)");
  SetFormula(wb, 1U, 2U, "=SUBTOTAL(1,A1:A7)");
  SetFormula(wb, 2U, 2U, "=SUBTOTAL(2,A1:A7)");
  SetFormula(wb, 3U, 2U, "=SUBTOTAL(3,A1:A7)");
  SetFormula(wb, 4U, 2U, "=SUBTOTAL(109,A1:A7)");
  SetFormula(wb, 5U, 2U, "=SUBTOTAL(101,A1:A7)");
  SetFormula(wb, 6U, 2U, "=SUBTOTAL(1,A:A)");
  Recalc(wb);
  EXPECT_EQ(NumberAt(wb, 0U, 2U), 1500.0);
  EXPECT_EQ(NumberAt(wb, 1U, 2U), 300.0);
  EXPECT_EQ(NumberAt(wb, 2U, 2U), 5.0);
  EXPECT_EQ(NumberAt(wb, 3U, 2U), 5.0);
  EXPECT_EQ(NumberAt(wb, 4U, 2U), 1500.0);
  EXPECT_EQ(NumberAt(wb, 5U, 2U), 300.0);
  EXPECT_EQ(NumberAt(wb, 6U, 2U), 300.0);
}

TEST(SubtotalNested, SurvivesRowInsertDelete) {
  Workbook wb = Workbook::create();
  FillReportBlock(wb);
  SetFormula(wb, 20U, 2U, "=SUBTOTAL(9,A1:A7)");
  SetFormula(wb, 21U, 2U, "=SUBTOTAL(1,A1:A7)");
  SetFormula(wb, 22U, 2U, "=SUBTOTAL(2,A1:A7)");
  Recalc(wb);
  ASSERT_EQ(NumberAt(wb, 20U, 2U), 1500.0);

  // A blank row inside the range shifts the outer formulas down one row and
  // widens their ranges; the results do not change.
  ASSERT_TRUE(static_cast<bool>(wb.insert_rows(0U, 2U, 1U)));
  Recalc(wb);
  EXPECT_EQ(NumberAt(wb, 21U, 2U), 1500.0);
  EXPECT_EQ(NumberAt(wb, 22U, 2U), 300.0);
  EXPECT_EQ(NumberAt(wb, 23U, 2U), 5.0);

  // Deleting the same row restores the original layout and results.
  ASSERT_TRUE(static_cast<bool>(wb.delete_rows(0U, 2U, 1U)));
  Recalc(wb);
  EXPECT_EQ(NumberAt(wb, 20U, 2U), 1500.0);
  EXPECT_EQ(NumberAt(wb, 21U, 2U), 300.0);
  EXPECT_EQ(NumberAt(wb, 22U, 2U), 5.0);
}

TEST(SubtotalNested, CandidateCellShapes) {
  // One candidate cell per outer call; 0 means the cell is excluded. A defined
  // name, a pointer cell and INDIRECT are not subtotal calls and stay in.
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("NmSub", "SUBTOTAL(9,$Z$3)")));
  wb.sheet(0).set_cell_value(0, 25, Value::number(1.0));  // Z1
  wb.sheet(0).set_cell_value(2, 25, Value::number(8.0));  // Z3
  struct Candidate {
    const char* formula;
    double expected;
  };
  static constexpr Candidate kCandidates[] = {
      {"=SUBTOTAL(9,Z1)", 0.0},
      {"=LET(x,SUBTOTAL(9,Z1),x)", 0.0},
      {"=LET(x,NmSub,x)+0", 8.0},
      {"=NmSub*2", 16.0},
      {"=LAMBDA(r,SUBTOTAL(9,r))(Z1)", 0.0},
      {"=subtotal(9,Z1)", 0.0},
      {"=SUBTOTAL(109,Z1)", 0.0},
      {"=SUMPRODUCT(SUBTOTAL(9,OFFSET(Z1,0,0,1,1)))", 0.0},
      {"=AGGREGATE(9,0,Z1)", 0.0},
      {"=AGGREGATE(9,4,Z1)", 0.0},
      {"=IF(TRUE,64,\"SUBTOTAL(9)\")", 64.0},
      {"=IF(1,256,AGGREGATE(9,0,Z1))", 0.0},
      {"=A1*1024", 1024.0},  // only points at the SUBTOTAL(9,Z1) cell in A1
      {"=INDIRECT(\"A1\")*1024", 1024.0},
  };
  SetFormula(wb, 0U, 0U, "=SUBTOTAL(9,Z1)");
  std::uint32_t row = 1;
  for (const Candidate& c : kCandidates) {
    SetFormula(wb, row, 0U, c.formula);
    SetFormula(wb, row, 2U, (std::string("=SUBTOTAL(9,A") + std::to_string(row + 1U) + ")").c_str());
    ++row;
  }
  Recalc(wb);
  row = 1;
  for (const Candidate& c : kCandidates) {
    EXPECT_EQ(NumberAt(wb, row, 2U), c.expected) << c.formula;
    ++row;
  }
}

TEST(SubtotalNested, InvalidQualifiedBuiltinCellPropagatesToOuterSubtotal) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(1U, 0U, Value::number(4.0));  // A2
  SetFormula(wb, 0U, 1U, "=Sheet1!SUM(SUBTOTAL(9,A2))");   // B1 is entry-invalid.
  SetFormula(wb, 0U, 2U, "=SUBTOTAL(9,B1)");
  Recalc(wb);

  const Cell* invalid = wb.sheet(0).cell_at(0U, 1U);
  ASSERT_NE(invalid, nullptr);
  ASSERT_TRUE(invalid->cached_value.is_error()) << invalid->cached_value.debug_to_string();
  EXPECT_EQ(invalid->cached_value.as_error(), ErrorCode::Name);

  const Cell* outer = wb.sheet(0).cell_at(0U, 2U);
  ASSERT_NE(outer, nullptr);
  ASSERT_TRUE(outer->cached_value.is_error()) << outer->cached_value.debug_to_string();
  EXPECT_EQ(outer->cached_value.as_error(), ErrorCode::Name);
}

TEST(SubtotalNested, ReturnedReferenceSkipsNestedSubtotals) {
  Workbook wb = Workbook::create();
  FillReportBlock(wb);
  SetFormula(wb, 0U, 2U, "=SUBTOTAL(9,OFFSET(A1,0,0,7))");
  SetFormula(wb, 1U, 2U, "=AGGREGATE(9,0,INDIRECT(\"A1:A7\"))");
  SetFormula(wb, 2U, 2U, "=SUBTOTAL(9,A1:INDEX(A1:A7,7))");
  SetFormula(wb, 3U, 2U, "=AGGREGATE(9,4,OFFSET(A1,0,0,7))");
  Recalc(wb);
  EXPECT_EQ(NumberAt(wb, 0U, 2U), 1500.0);
  EXPECT_EQ(NumberAt(wb, 1U, 2U), 1500.0);
  EXPECT_EQ(NumberAt(wb, 2U, 2U), 1500.0);
  EXPECT_EQ(NumberAt(wb, 3U, 2U), 3000.0);
}

TEST(SubtotalNested, ReturnedReferenceCountsAsTheCellsItNamesWhenTheSubtotalHoldsAnError) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(1, 0, Value::error(ErrorCode::Div0));
  SetFormula(wb, 4U, 2U, "=SUBTOTAL(9,A2)");
  SetFormula(wb, 0U, 4U, "=SUBTOTAL(109,OFFSET(C4,1,0))");
  SetFormula(wb, 1U, 4U, "=SUBTOTAL(109,INDEX(C1:C5,5))");
  SetFormula(wb, 2U, 4U, "=SUBTOTAL(109,C5)");
  Recalc(wb);
  EXPECT_EQ(NumberAt(wb, 0U, 4U), 0.0);
  EXPECT_EQ(NumberAt(wb, 1U, 4U), 0.0);
  EXPECT_EQ(NumberAt(wb, 2U, 4U), 0.0);
}

// A range whose filled part has more cells than one read takes is read by its filled cells, each with the row it sits
// on and the formula it holds.
TEST(SubtotalNested, FilledCellsOfALargeRangeKeepTheirRowsAndNesting) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0U, 0U, Value::number(1.0));
  wb.sheet(0).set_cell_value(1U, 1U, Value::number(2.0));
  wb.sheet(0).set_cell_value(2U, 1U, Value::number(4.0));
  SetFormula(wb, 2U, 3U, "=SUBTOTAL(9,A1)");
  wb.sheet(0).set_cell_value(2U, 4U, Value::number(8.0));
  wb.sheet(0).set_cell_value(999U, Sheet::kMaxCols - 1U, Value::number(16.0));
  HideRow(wb.sheet(0), 1U);
  const struct {
    const char* formula;
    double expected;
  } rows[] = {
      {"=SUBTOTAL(9,1:1000)", 31.0},
      {"=SUBTOTAL(109,1:1000)", 29.0},
      {"=SUBTOTAL(103,1:1000)", 4.0},
      {"=SUBTOTAL(109,INDIRECT(\"1:1000\"))", 29.0},
      {"=SUBTOTAL(2,OFFSET(1:1000,0,0))", 5.0},
      {"=AGGREGATE(9,5,1:1000)", 30.0},
      {"=AGGREGATE(9,1,1:1000)", 29.0},
  };
  std::uint32_t row = 1999U;
  for (const auto& r : rows) {
    SetFormula(wb, row++, 0U, r.formula);
  }
  Recalc(wb);
  row = 1999U;
  for (const auto& r : rows) {
    EXPECT_EQ(NumberAt(wb, row++, 0U), r.expected) << r.formula;
  }
}

// A range from inside the grid to its last row or column has more cells than one read takes, but all behind the last
// filled one are blank: it is read as a whole column or row is, written out or returned by a call.
TEST(SubtotalNested, RangeToTheGridEdgeReadsItsFilledPartHoweverItIsGiven) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(1U, 0U, Value::number(1.0));
  wb.sheet(0).set_cell_value(4U, 10U, Value::number(2.0));
  const char* const formulas[] = {
      "=SUBTOTAL(9,A2:K1048576)",
      "=SUBTOTAL(9,INDIRECT(\"A2:K1048576\"))",
      "=AGGREGATE(9,6,A2:K1048576)",
      "=AGGREGATE(9,6,INDIRECT(\"A2:K1048576\"))",
  };
  std::uint32_t col = 0U;
  for (const char* formula : formulas) {
    SetFormula(wb, 0U, col++, formula);
  }
  Recalc(wb);
  for (std::uint32_t c = 0U; c < col; ++c) {
    EXPECT_EQ(NumberAt(wb, 0U, c), 3.0) << formulas[c];
  }
}

TEST(SubtotalNested, SpillCellsFollowTheAnchorFormula) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 25, Value::number(512.0));  // Z1
  SetFormula(wb, 0U, 2U, "=SUBTOTAL(9,Z1)+SEQUENCE(3)*0");
  SetFormula(wb, 0U, 4U, "=SUBTOTAL(9,C1:C3)");
  SetFormula(wb, 1U, 4U, "=SUBTOTAL(109,C1:C3)");
  SetFormula(wb, 2U, 4U, "=AGGREGATE(9,0,C1:C3)");
  SetFormula(wb, 3U, 4U, "=AGGREGATE(9,4,C1:C3)");
  Recalc(wb);
  EXPECT_EQ(NumberAt(wb, 0U, 4U), 0.0);
  EXPECT_EQ(NumberAt(wb, 1U, 4U), 0.0);
  EXPECT_EQ(NumberAt(wb, 2U, 4U), 0.0);
  EXPECT_EQ(NumberAt(wb, 3U, 4U), 1536.0);
}

// F11# spills over F11:F13 with row 12 hidden by hand, F21# over F21:F23 with row 22 hidden by an AutoFilter on
// F20:G23 that keeps "a" in its second column. The filter carries a criterion, so every hidden row of the sheet
// counts as filtered: a spilled-range argument skips both rows under SUBTOTAL 1..11, 101..111 and AGGREGATE's
// hidden option, exactly as the typed ranges do.
TEST(SubtotalHidden, SpilledRangeSkipsHiddenRowsAsTheTypedRangeDoes) {
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  SetFormula(wb, 10U, 5U, "=SEQUENCE(3)");  // F11
  SetFormula(wb, 20U, 5U, "=SEQUENCE(3)");  // F21
  sheet.set_cell_value(19U, 5U, Value::text("h"));
  sheet.set_cell_value(19U, 6U, Value::text("k"));
  sheet.set_cell_value(20U, 6U, Value::text("a"));
  sheet.set_cell_value(21U, 6U, Value::text("x"));
  sheet.set_cell_value(22U, 6U, Value::text("a"));
  HideRow(sheet, 11U);
  HideRow(sheet, 21U);
  AutoFilter filter;
  filter.range = MergeRange{19U, 5U, 22U, 6U};
  FilterColumn column;
  column.col_id = 1U;
  column.kind = FilterKind::kValues;
  column.values.values = {"a"};
  filter.columns.push_back(column);
  ASSERT_TRUE(static_cast<bool>(wb.set_sheet_auto_filter(0, filter)));
  struct Case {
    const char* formula;
    double want;
  };
  const Case cases[] = {
      {"=SUBTOTAL(109,F11:F13)", 4.0}, {"=SUBTOTAL(103,F11:F13)", 2.0}, {"=SUBTOTAL(109,F21:F23)", 4.0},
      {"=SUBTOTAL(9,F21:F23)", 4.0},   {"=SUBTOTAL(109,F11#)", 4.0},    {"=SUBTOTAL(103,F11#)", 2.0},
      {"=SUBTOTAL(9,F11#)", 4.0},      {"=SUBTOTAL(109,F21#)", 4.0},    {"=SUBTOTAL(103,F21#)", 2.0},
      {"=SUBTOTAL(9,F21#)", 4.0},      {"=AGGREGATE(9,5,F11#)", 4.0},   {"=LET(s,F11#,SUBTOTAL(109,s))", 4.0},
      {"=SUBTOTAL(3,F21#)", 2.0},
  };
  std::uint32_t row = 29U;
  for (const Case& c : cases) {
    SetFormula(wb, row++, 18U, c.formula);
  }
  Recalc(wb);
  row = 29U;
  for (const Case& c : cases) {
    EXPECT_EQ(NumberAt(wb, row++, 18U), c.want) << c.formula;
  }
}

// A data reference that fails to resolve answers ahead of an out-of-range function number.
TEST(AggregateArgumentOrder, AFailingDataReferenceOutranksTheFunctionNumber) {
  Workbook wb = MakeNumericRange();
  for (const char* formula : {"=SUBTOTAL(12,A1:INDIRECT(\"x\"))", "=AGGREGATE(0,0,A1:INDIRECT(\"x\"))",
                              "=AGGREGATE(20,0,A1:INDIRECT(\"x\"))", "=AGGREGATE(20,0,A1:A3,A1:INDIRECT(\"x\"))"}) {
    const Value v = EvalSourceIn(formula, wb, wb.sheet(0));
    ASSERT_TRUE(v.is_error()) << formula;
    EXPECT_EQ(v.as_error(), ErrorCode::Ref) << formula;
  }
  const Value plain = EvalSourceIn("=AGGREGATE(20,0,A1:A3)", wb, wb.sheet(0));
  ASSERT_TRUE(plain.is_error());
  EXPECT_EQ(plain.as_error(), ErrorCode::Value);
}

// An out-of-range option waits for the data reference too; an option that is no number answers first.
TEST(AggregateArgumentOrder, OptionsAreReadBeforeTheFunctionNumberIsChecked) {
  struct Case {
    const char* formula;
    ErrorCode want;
  };
  Workbook wb = MakeNumericRange();
  const Case cases[] = {
      {"=AGGREGATE(9,9,A1:INDIRECT(\"x\"))", ErrorCode::Ref},
      {"=AGGREGATE(20,9,A1:INDIRECT(\"x\"))", ErrorCode::Ref},
      {"=AGGREGATE(20,\"x\",A1:INDIRECT(\"x\"))", ErrorCode::Value},
      {"=AGGREGATE(9,\"x\",A1:A3)", ErrorCode::Value},
      {"=AGGREGATE(9,9,A1:A3)", ErrorCode::Value},
  };
  for (const Case& c : cases) {
    const Value v = EvalSourceIn(c.formula, wb, wb.sheet(0));
    ASSERT_TRUE(v.is_error()) << c.formula;
    EXPECT_EQ(v.as_error(), c.want) << c.formula;
  }
}

struct ReceivedErrorCell {
  const char* formula;
  std::uint32_t row;    // rows below the formula's cell
  std::uint32_t fn_id;  // function id saved with the error; 0 for none
};

TEST(SubtotalReceivedError, KeepsTheReceivedDetail) {
  // C1 is a #VALUE! from GROUPBY; C1:C2, C4:C5 and the D1# spill hold it beside a 1.
  Workbook wb = Workbook::create();
  for (std::uint32_t r = 0; r < 3U; ++r) {
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, r, 0U, Value::number(r + 1.0))));
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, r, 1U, Value::number(10.0 * (r + 1.0)))));
  }
  for (std::uint32_t r : {0U, 4U}) {
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, r, 2U, "=GROUPBY(A1:A3,B1:B3,1)")));
  }
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 1U, 2U, Value::number(1.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 3U, 2U, Value::number(1.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 3U, "=IF(SEQUENCE(2)=1,C1,1)")));
  // A data argument passes the error on as received; a function_num range lifts the call, which stamps it.
  const ReceivedErrorCell cells[] = {
      {"=SUBTOTAL(1,C1)", 0U, 0U},
      {"=SUBTOTAL(1,C1:C2)", 0U, 0U},
      {"=SUBTOTAL(1,C4:C5)", 0U, 0U},
      {"=SUBTOTAL(1,D1#)", 0U, 0U},
      {"=SUBTOTAL(A1,A1,C1)", 0U, 0U},
      {"=SUBTOTAL(A1,A1,C1:C2)", 0U, 0U},
      {"=SUBTOTAL(A1,A1,A1,A1,A1,D1#)", 0U, 0U},
      {"=SUBTOTAL(C1:C2,A1)", 0U, 344U},
      {"=SUBTOTAL(C4:C5,A1)", 1U, 344U},
  };
  std::uint32_t row = 0U;
  for (const auto& c : cells) {
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, row, 6U, c.formula))) << c.formula;
    row += 3U;
  }
  ASSERT_TRUE(static_cast<bool>(wb.ensure_calculated(default_registry())));
  row = 0U;
  for (const auto& c : cells) {
    SCOPED_TRACE(c.formula);
    const Value v = wb.sheet(0U).resolve_cell_value(row + c.row, 6U);
    ASSERT_TRUE(v.is_error());
    EXPECT_EQ(v.as_error(), ErrorCode::Value);
    const std::optional<CellErrorDetail> detail =
        c.row == 0U ? wb.sheet(0U).error_detail_at(row, 6U) : wb.sheet(0U).spill_element_detail_at(row + c.row, 6U);
    row += 3U;
    EXPECT_TRUE(detail.has_value());
    if (detail.has_value()) {
      EXPECT_EQ(detail->shape, CellErrorDetail::Shape::kPropagated);
      EXPECT_EQ(detail->iftab, c.fn_id);
    }
  }
}

TEST(BuiltinsSubtotal, AFunctionCodeFarOutsideTheListIsValue) {
  const Workbook wb = MakeNumericRange();
  for (const char* src : {"=SUBTOTAL(1E300,A1:A3)", "=SUBTOTAL(-1E300,A1:A3)", "=SUBTOTAL(4294967305,A1:A3)",
                          "=SUBTOTAL(0.9,A1:A3)", "=SUBTOTAL(12,A1:A3)"}) {
    const Value v = EvalSourceIn(src, wb, wb.sheet(0));
    ASSERT_TRUE(v.is_error()) << src;
    EXPECT_EQ(v.as_error(), ErrorCode::Value) << src;
  }
}

}  // namespace
}  // namespace eval
}  // namespace formulon
