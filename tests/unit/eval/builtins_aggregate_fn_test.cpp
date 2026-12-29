//
// End-to-end tests for AGGREGATE — the multi-mode aggregator that dispatches
// on a leading numeric `function_num` (1..19) plus a 0..7 options byte.
// Tests pin:
//   * Each of the 13 SUBTOTAL-aligned modes (1..13) returns the right scalar
//     on a simple {1, 2, 3, 4, 5} range.
//   * Each of the 6 k-arg modes (14..19) returns the right scalar with a
//     sensible k.
//   * The error-ignore bit (mask 2 of `options`) toggles "propagate vs
//     drop" for range-sourced errors.
//   * The hidden-row bit (mask 1 of `options`) toggles whether range cells
//     sitting on a hidden row reach the aggregator, independently of the
//     nested-call bit (mask 4).
//   * function_num truncation: 9.7 -> SUM, etc.
//   * function_num / options out-of-range surface `#VALUE!`.
//   * k-arg constraints: PERCENTILE.EXC with too-small p, QUARTILE.* with
//     bad quart, LARGE/SMALL with k > count -> `#NUM!`.
//   * MODE.SNGL with no duplicates -> `#N/A`.
//   * Mixed numeric / blank / text range cells: numeric branches drop
//     non-numerics; COUNTA counts non-blanks.

#include <cmath>
#include <cstddef>
#include <cstdint>
#include <iterator>
#include <string>
#include <string_view>

#include "auto_filter.h"
#include "eval/eval_context.h"
#include "eval/eval_state.h"
#include "eval/function_registry.h"
#include "eval/recalc_engine.h"
#include "eval/tree_walker.h"
#include "gtest/gtest.h"
#include "parser/ast.h"
#include "parser/parser.h"
#include "sheet.h"
#include "style_region.h"
#include "util/test_eval_helpers.h"
#include "utils/arena.h"
#include "utils/error.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace eval {
namespace {

using formulon::test::EvalSourceIn;

// Seeds A1:A5 with 1, 2, 3, 4, 5.
Workbook MakeOneToFive() {
  Workbook wb = Workbook::create();
  for (uint32_t i = 0; i < 5; ++i) {
    wb.sheet(0).set_cell_value(i, 0, Value::number(static_cast<double>(i + 1)));
  }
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
// Lazy dispatch routing
// ---------------------------------------------------------------------------

TEST(BuiltinsAggregateFn, NotInEagerRegistry) {
  // AGGREGATE is wired through `kLazyDispatch` in `tree_walker.cpp`, not
  // through `default_registry().register_function`. The eager dispatcher
  // can't preserve where the data range ends and the trailing `k` begins
  // for codes 14..19, so a lazy registration is required.
  const FunctionDef* def = default_registry().lookup("AGGREGATE");
  EXPECT_EQ(def, nullptr);
}

// ---------------------------------------------------------------------------
// Codes 1..13 over {1, 2, 3, 4, 5}
// ---------------------------------------------------------------------------

TEST(BuiltinsAggregateFn, Code1IsAverage) {
  Workbook wb = MakeOneToFive();
  const Value v = EvalSourceIn("=AGGREGATE(1,0,A1:A5)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 3.0);
}

TEST(BuiltinsAggregateFn, Code2IsCount) {
  Workbook wb = MakeOneToFive();
  // Add a non-numeric cell to A6 to confirm COUNT skips it.
  wb.sheet(0).set_cell_value(5, 0, Value::text("text"));
  const Value v = EvalSourceIn("=AGGREGATE(2,0,A1:A6)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 5.0);
}

TEST(BuiltinsAggregateFn, Code3IsCountA) {
  Workbook wb = MakeOneToFive();
  wb.sheet(0).set_cell_value(5, 0, Value::text("text"));
  wb.sheet(0).set_cell_value(6, 0, Value::boolean(true));
  // Row 8 (index 7) blank -> COUNTA must skip it.
  const Value v = EvalSourceIn("=AGGREGATE(3,0,A1:A8)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 7.0);
}

TEST(BuiltinsAggregateFn, Code4IsMax) {
  Workbook wb = MakeOneToFive();
  const Value v = EvalSourceIn("=AGGREGATE(4,0,A1:A5)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 5.0);
}

TEST(BuiltinsAggregateFn, Code5IsMin) {
  Workbook wb = MakeOneToFive();
  const Value v = EvalSourceIn("=AGGREGATE(5,0,A1:A5)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 1.0);
}

TEST(BuiltinsAggregateFn, Code6IsProduct) {
  Workbook wb = MakeOneToFive();
  const Value v = EvalSourceIn("=AGGREGATE(6,0,A1:A5)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 120.0);  // 1*2*3*4*5
}

TEST(BuiltinsAggregateFn, Code7IsStdevSample) {
  Workbook wb = MakeOneToFive();
  const Value v = EvalSourceIn("=AGGREGATE(7,0,A1:A5)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), std::sqrt(2.5));
}

TEST(BuiltinsAggregateFn, Code8IsStdevPopulation) {
  Workbook wb = MakeOneToFive();
  const Value v = EvalSourceIn("=AGGREGATE(8,0,A1:A5)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), std::sqrt(2.0));
}

TEST(BuiltinsAggregateFn, Code9IsSum) {
  Workbook wb = MakeOneToFive();
  const Value v = EvalSourceIn("=AGGREGATE(9,0,A1:A5)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 15.0);
}

TEST(BuiltinsAggregateFn, Code10IsVarSample) {
  Workbook wb = MakeOneToFive();
  const Value v = EvalSourceIn("=AGGREGATE(10,0,A1:A5)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 2.5);
}

TEST(BuiltinsAggregateFn, Code11IsVarPopulation) {
  Workbook wb = MakeOneToFive();
  const Value v = EvalSourceIn("=AGGREGATE(11,0,A1:A5)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 2.0);
}

TEST(BuiltinsAggregateFn, ExtremeMomentOverflowIsNumError) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(1.0e308));
  wb.sheet(0).set_cell_value(1, 0, Value::number(1.0e308));

  for (const char* formula :
       {"=AGGREGATE(1,0,A1:A2)", "=AGGREGATE(7,0,A1:A2)", "=AGGREGATE(8,0,A1:A2)", "=AGGREGATE(10,0,A1:A2)",
        "=AGGREGATE(11,0,A1:A2)", "=SUBTOTAL(1,A1:A2)", "=SUBTOTAL(7,A1:A2)", "=SUBTOTAL(8,A1:A2)",
        "=SUBTOTAL(10,A1:A2)", "=SUBTOTAL(11,A1:A2)"}) {
    const Value result = EvalSourceIn(formula, wb, wb.sheet(0));
    ASSERT_TRUE(result.is_error()) << formula << ": " << result.debug_to_string();
    EXPECT_EQ(result.as_error(), ErrorCode::Num) << formula;
  }
}

TEST(BuiltinsAggregateFn, Code12IsMedian) {
  Workbook wb = MakeOneToFive();
  const Value v = EvalSourceIn("=AGGREGATE(12,0,A1:A5)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 3.0);
}

TEST(BuiltinsAggregateFn, Code12MedianEvenCount) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(1.0));
  wb.sheet(0).set_cell_value(1, 0, Value::number(2.0));
  wb.sheet(0).set_cell_value(2, 0, Value::number(3.0));
  wb.sheet(0).set_cell_value(3, 0, Value::number(4.0));
  const Value v = EvalSourceIn("=AGGREGATE(12,0,A1:A4)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 2.5);
}

TEST(BuiltinsAggregateFn, Code13IsModeSngl) {
  // {1, 2, 2, 3, 4} -> mode is 2.
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(1.0));
  wb.sheet(0).set_cell_value(1, 0, Value::number(2.0));
  wb.sheet(0).set_cell_value(2, 0, Value::number(2.0));
  wb.sheet(0).set_cell_value(3, 0, Value::number(3.0));
  wb.sheet(0).set_cell_value(4, 0, Value::number(4.0));
  const Value v = EvalSourceIn("=AGGREGATE(13,0,A1:A5)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 2.0);
}

TEST(BuiltinsAggregateFn, Code13ModeSnglNoDuplicateIsNA) {
  Workbook wb = MakeOneToFive();
  const Value v = EvalSourceIn("=AGGREGATE(13,0,A1:A5)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::NA);
}

TEST(BuiltinsAggregateFn, Code13ModeSnglTieResolvesToFirstOccurrence) {
  // Two values tied for the highest frequency: {3, 3, 2, 2}. Excel's
  // MODE.SNGL returns the one that appears first in the data, i.e. 3 (not
  // the smallest, which would be 2). AGGREGATE(13) must agree with
  // MODE.SNGL on this tie; both now route through the same first-occurrence
  // kernel.
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(3.0));
  wb.sheet(0).set_cell_value(1, 0, Value::number(3.0));
  wb.sheet(0).set_cell_value(2, 0, Value::number(2.0));
  wb.sheet(0).set_cell_value(3, 0, Value::number(2.0));

  const Value aggregate = EvalSourceIn("=AGGREGATE(13,0,A1:A4)", wb, wb.sheet(0));
  ASSERT_TRUE(aggregate.is_number());
  EXPECT_EQ(aggregate.as_number(), 3.0);

  const Value mode = EvalSourceIn("=MODE.SNGL(3,3,2,2)", wb, wb.sheet(0));
  ASSERT_TRUE(mode.is_number());
  EXPECT_EQ(mode.as_number(), 3.0);

  // The two surfaces must agree on the tie.
  EXPECT_EQ(aggregate.as_number(), mode.as_number());
}

// ---------------------------------------------------------------------------
// Codes 14..19 (k-arg modes)
// ---------------------------------------------------------------------------

TEST(BuiltinsAggregateFn, Code14LargeSecond) {
  Workbook wb = MakeOneToFive();
  const Value v = EvalSourceIn("=AGGREGATE(14,0,A1:A5,2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 4.0);  // 2nd-largest of {1..5}
}

TEST(BuiltinsAggregateFn, Code15SmallSecond) {
  Workbook wb = MakeOneToFive();
  const Value v = EvalSourceIn("=AGGREGATE(15,0,A1:A5,2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 2.0);  // 2nd-smallest of {1..5}
}

TEST(BuiltinsAggregateFn, Code16PercentileIncMedian) {
  Workbook wb = MakeOneToFive();
  // PERCENTILE.INC at 0.5 -> median = 3.
  const Value v = EvalSourceIn("=AGGREGATE(16,0,A1:A5,0.5)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 3.0);
}

TEST(BuiltinsAggregateFn, Code16PercentileIncQuarter) {
  Workbook wb = MakeOneToFive();
  // PERCENTILE.INC at 0.25 — Excel: position = 1 + 0.25*4 = 2.0 -> xs[1] = 2.
  const Value v = EvalSourceIn("=AGGREGATE(16,0,A1:A5,0.25)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 2.0);
}

TEST(BuiltinsAggregateFn, Code17QuartileIncSecond) {
  Workbook wb = MakeOneToFive();
  // QUARTILE.INC quart = 2 -> median = 3.
  const Value v = EvalSourceIn("=AGGREGATE(17,0,A1:A5,2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 3.0);
}

TEST(BuiltinsAggregateFn, Code18PercentileExcMedian) {
  Workbook wb = MakeOneToFive();
  // PERCENTILE.EXC at 0.5 — position = 0.5*6 = 3.0 -> xs[2] = 3.
  const Value v = EvalSourceIn("=AGGREGATE(18,0,A1:A5,0.5)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 3.0);
}

TEST(BuiltinsAggregateFn, Code19QuartileExcSecond) {
  Workbook wb = MakeOneToFive();
  // QUARTILE.EXC quart = 2 -> PERCENTILE.EXC at 0.5 = 3.
  const Value v = EvalSourceIn("=AGGREGATE(19,0,A1:A5,2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 3.0);
}

// ---------------------------------------------------------------------------
// Error-ignore bit (mask 2)
// ---------------------------------------------------------------------------

TEST(BuiltinsAggregateFn, OptionsZeroPropagatesError) {
  Workbook wb = MakeOneToFive();
  wb.sheet(0).set_cell_value(2, 0, Value::error(ErrorCode::Div0));
  const Value v = EvalSourceIn("=AGGREGATE(9,0,A1:A5)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Div0);
}

TEST(BuiltinsAggregateFn, OptionsSixIgnoresError) {
  Workbook wb = MakeOneToFive();
  wb.sheet(0).set_cell_value(2, 0, Value::error(ErrorCode::Div0));
  // Options 6 (mask 2 set) drops the #DIV/0! cell silently; SUM of the
  // remaining 1+2+4+5 = 12.
  const Value v = EvalSourceIn("=AGGREGATE(9,6,A1:A5)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 12.0);
}

TEST(BuiltinsAggregateFn, OptionsTwoIgnoresErrorMatchesSix) {
  Workbook wb = MakeOneToFive();
  wb.sheet(0).set_cell_value(2, 0, Value::error(ErrorCode::Div0));
  const Value v2 = EvalSourceIn("=AGGREGATE(9,2,A1:A5)", wb, wb.sheet(0));
  const Value v6 = EvalSourceIn("=AGGREGATE(9,6,A1:A5)", wb, wb.sheet(0));
  ASSERT_TRUE(v2.is_number());
  ASSERT_TRUE(v6.is_number());
  // The nested-call bit is unobservable in Formulon today, so 2 and 6
  // collapse to identical behaviour.
  EXPECT_EQ(v2.as_number(), v6.as_number());
}

// ---------------------------------------------------------------------------
// function_num truncation
// ---------------------------------------------------------------------------

TEST(BuiltinsAggregateFn, FractionalCodeTruncatesToSum) {
  Workbook wb = MakeOneToFive();
  const Value v = EvalSourceIn("=AGGREGATE(9.7,0,A1:A5)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 15.0);
}

// ---------------------------------------------------------------------------
// Bad function_num / options
// ---------------------------------------------------------------------------

TEST(BuiltinsAggregateFn, ZeroFunctionNumRejected) {
  Workbook wb = MakeOneToFive();
  const Value v = EvalSourceIn("=AGGREGATE(0,0,A1:A5)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsAggregateFn, OutOfRangeFunctionNumRejected) {
  Workbook wb = MakeOneToFive();
  const Value v = EvalSourceIn("=AGGREGATE(20,0,A1:A5)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsAggregateFn, HugeFunctionNumRejectedWithoutNarrowing) {
  Workbook wb = MakeOneToFive();
  const Value v = EvalSourceIn("=AGGREGATE(1E100,0,A1:A5)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsAggregateFn, OutOfRangeOptionsRejected) {
  Workbook wb = MakeOneToFive();
  const Value v = EvalSourceIn("=AGGREGATE(9,8,A1:A5)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsAggregateFn, HugeOptionsRejectedWithoutNarrowing) {
  Workbook wb = MakeOneToFive();
  const Value v = EvalSourceIn("=AGGREGATE(9,1E100,A1:A5)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsAggregateFn, NegativeOptionsRejected) {
  Workbook wb = MakeOneToFive();
  const Value v = EvalSourceIn("=AGGREGATE(9,-1,A1:A5)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

// ---------------------------------------------------------------------------
// k-arg constraints
// ---------------------------------------------------------------------------

TEST(BuiltinsAggregateFn, PercentileExcTooSmallProbability) {
  Workbook wb = MakeOneToFive();
  // n = 5, p = 0.01 -> position = 0.01*6 = 0.06 < 1 -> #NUM!.
  const Value v = EvalSourceIn("=AGGREGATE(18,0,A1:A5,0.01)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(BuiltinsAggregateFn, QuartileIncBadQuart) {
  Workbook wb = MakeOneToFive();
  const Value v = EvalSourceIn("=AGGREGATE(17,0,A1:A5,5)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(BuiltinsAggregateFn, QuartileIncRefusesANegativeFractionAsQuartileDoes) {
  Workbook wb = MakeOneToFive();
  for (const char* formula : {"=AGGREGATE(17,6,A1:A5,-0.5)", "=QUARTILE.INC(A1:A5,-0.5)"}) {
    const Value v = EvalSourceIn(formula, wb, wb.sheet(0));
    ASSERT_TRUE(v.is_error()) << formula;
    EXPECT_EQ(v.as_error(), ErrorCode::Num) << formula;
  }
}

TEST(BuiltinsAggregateFn, QuartileExcQuartZeroRejected) {
  Workbook wb = MakeOneToFive();
  const Value v = EvalSourceIn("=AGGREGATE(19,0,A1:A5,0)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(BuiltinsAggregateFn, QuartileExcQuartFourRejected) {
  Workbook wb = MakeOneToFive();
  const Value v = EvalSourceIn("=AGGREGATE(19,0,A1:A5,4)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(BuiltinsAggregateFn, LargeKExceedsCount) {
  Workbook wb = MakeOneToFive();
  const Value v = EvalSourceIn("=AGGREGATE(14,0,A1:A5,6)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(BuiltinsAggregateFn, SmallKZeroRejected) {
  Workbook wb = MakeOneToFive();
  const Value v = EvalSourceIn("=AGGREGATE(15,0,A1:A5,0)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(BuiltinsAggregateFn, KArgCodeRequiresExactArity) {
  // AGGREGATE(14, options, data, k) — extra args are rejected.
  Workbook wb = MakeOneToFive();
  const Value v = EvalSourceIn("=AGGREGATE(14,0,A1:A5,A1:A5,2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

// ---------------------------------------------------------------------------
// Provenance: range-sourced non-numerics are dropped (numeric branches);
// COUNTA counts non-blanks.
// ---------------------------------------------------------------------------

TEST(BuiltinsAggregateFn, SumSkipsNonNumericInRange) {
  Workbook wb = MakeOneToFive();
  wb.sheet(0).set_cell_value(5, 0, Value::text("nope"));
  wb.sheet(0).set_cell_value(6, 0, Value::boolean(true));
  // Row 8 (index 7) blank.
  const Value v = EvalSourceIn("=AGGREGATE(9,0,A1:A8)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 15.0);  // 1+2+3+4+5
}

TEST(BuiltinsAggregateFn, CountASkipsBlankCountsRest) {
  Workbook wb = MakeOneToFive();
  wb.sheet(0).set_cell_value(5, 0, Value::text("text"));
  wb.sheet(0).set_cell_value(6, 0, Value::boolean(true));
  // Row 8 (index 7) blank.
  const Value v = EvalSourceIn("=AGGREGATE(3,0,A1:A8)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 7.0);
}

// ---------------------------------------------------------------------------
// Empty / degenerate ranges
// ---------------------------------------------------------------------------

TEST(BuiltinsAggregateFn, AverageOverEmptyRangeIsDiv0) {
  Workbook wb = Workbook::create();
  const Value v = EvalSourceIn("=AGGREGATE(1,0,A1:A3)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Div0);
}

TEST(BuiltinsAggregateFn, MinOverEmptyRangeIsZero) {
  Workbook wb = Workbook::create();
  const Value v = EvalSourceIn("=AGGREGATE(5,0,A1:A3)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 0.0);
}

TEST(BuiltinsAggregateFn, ProductOverEmptyRangeIsZero) {
  Workbook wb = Workbook::create();
  const Value v = EvalSourceIn("=AGGREGATE(6,0,A1:A3)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 0.0);
}

TEST(BuiltinsAggregateFn, LargeOverEmptyRangeIsNum) {
  Workbook wb = Workbook::create();
  const Value v = EvalSourceIn("=AGGREGATE(14,0,A1:A3,1)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

// Excel treats `AGGREGATE(code, ...)` and its standalone twin as two
// spellings of one aggregate, so the pair has to agree on every input —
// including on which error code an empty slice produces, which is the thing
// an `IFERROR` / `ERROR.TYPE` branch reads. Comparing the two results
// against each other rather than against a hand-written expectation table
// is what makes the assertion the invariant itself.
TEST(BuiltinsAggregateFn, EmptySliceAgreesWithStandaloneTwin) {
  struct Twin {
    std::uint32_t code;
    std::string_view standalone;
  };
  static constexpr Twin kTwins[] = {
      {1u, "AVERAGE"}, {2u, "COUNT"},   {3u, "COUNTA"},     {4u, "MAX"}, {5u, "MIN"},
      {6u, "PRODUCT"}, {7u, "STDEV.S"}, {8u, "STDEV.P"},    {9u, "SUM"}, {10u, "VAR.S"},
      {11u, "VAR.P"},  {12u, "MEDIAN"}, {13u, "MODE.SNGL"},
  };
  for (const Twin& twin : kTwins) {
    Workbook wb = Workbook::create();
    const std::string aggregate_src = "=AGGREGATE(" + std::to_string(twin.code) + ",0,A1:A3)";
    const std::string standalone_src = "=" + std::string(twin.standalone) + "(A1:A3)";
    const Value from_aggregate = EvalSourceIn(aggregate_src, wb, wb.sheet(0));
    const Value from_standalone = EvalSourceIn(standalone_src, wb, wb.sheet(0));
    EXPECT_EQ(from_aggregate, from_standalone) << aggregate_src << " vs " << standalone_src;
  }
}

TEST(BuiltinsAggregateFn, MedianOverEmptyRangeIsNum) {
  Workbook wb = Workbook::create();
  const Value from_aggregate = EvalSourceIn("=AGGREGATE(12,0,A1:A3)", wb, wb.sheet(0));
  ASSERT_TRUE(from_aggregate.is_error());
  EXPECT_EQ(from_aggregate.as_error(), ErrorCode::Num);

  const Value from_standalone = EvalSourceIn("=MEDIAN(A1:A3)", wb, wb.sheet(0));
  ASSERT_TRUE(from_standalone.is_error());
  EXPECT_EQ(from_standalone.as_error(), ErrorCode::Num);
}

// ---------------------------------------------------------------------------
// Hidden-row bit (mask 1)
// ---------------------------------------------------------------------------

TEST(BuiltinsAggregateFn, OptionsOneExcludesHiddenRows) {
  Workbook wb = MakeOneToFive();
  HideRow(wb.sheet(0), 1);  // A2 = 2
  HideRow(wb.sheet(0), 3);  // A4 = 4
  const Value included = EvalSourceIn("=AGGREGATE(9,0,A1:A5)", wb, wb.sheet(0));
  const Value excluded = EvalSourceIn("=AGGREGATE(9,1,A1:A5)", wb, wb.sheet(0));
  ASSERT_TRUE(included.is_number());
  ASSERT_TRUE(excluded.is_number());
  EXPECT_EQ(included.as_number(), 15.0);
  EXPECT_EQ(excluded.as_number(), 9.0);  // 1 + 3 + 5
}

TEST(BuiltinsAggregateFn, HiddenRowBitIsIndependentOfNestedCallBit) {
  // The public encoding pairs (0,4), (1,5), (2,6), (3,7); only the low two
  // bits are observable, so each pair must agree on row visibility.
  Workbook wb = MakeOneToFive();
  HideRow(wb.sheet(0), 0);  // A1 = 1
  struct Case {
    const char* source;
    double expected;
  };
  static constexpr Case kCases[] = {
      {"=AGGREGATE(9,0,A1:A5)", 15.0}, {"=AGGREGATE(9,4,A1:A5)", 15.0}, {"=AGGREGATE(9,1,A1:A5)", 14.0},
      {"=AGGREGATE(9,5,A1:A5)", 14.0}, {"=AGGREGATE(9,2,A1:A5)", 15.0}, {"=AGGREGATE(9,6,A1:A5)", 15.0},
      {"=AGGREGATE(9,3,A1:A5)", 14.0}, {"=AGGREGATE(9,7,A1:A5)", 14.0},
  };
  for (const Case& c : kCases) {
    const Value v = EvalSourceIn(c.source, wb, wb.sheet(0));
    ASSERT_TRUE(v.is_number()) << c.source;
    EXPECT_EQ(v.as_number(), c.expected) << c.source;
  }
}

TEST(BuiltinsAggregateFn, ZeroHeightRowsAffectOnlyScopesThatSkipAllHiddenRows) {
  Workbook wb = MakeOneToFive();
  wb.sheet(0).mutable_format_defaults().zero_height = true;
  RowLayout visible;
  visible.row = 1U;
  visible.hidden = false;
  RowLayout hidden;
  hidden.row = 3U;
  hidden.hidden = true;
  wb.sheet(0).mutable_layout().row_overrides = {visible, hidden};

  const Value all_rows = EvalSourceIn("=AGGREGATE(9,0,A1:A5)", wb, wb.sheet(0));
  const Value visible_rows = EvalSourceIn("=AGGREGATE(9,1,A1:A5)", wb, wb.sheet(0));
  const Value all_hidden_rows_subtotal = EvalSourceIn("=SUBTOTAL(109,A1:A5)", wb, wb.sheet(0));
  const Value filter_only_subtotal = EvalSourceIn("=SUBTOTAL(9,A1:A5)", wb, wb.sheet(0));
  ASSERT_TRUE(all_rows.is_number());
  ASSERT_TRUE(visible_rows.is_number());
  ASSERT_TRUE(all_hidden_rows_subtotal.is_number());
  ASSERT_TRUE(filter_only_subtotal.is_number());
  EXPECT_EQ(all_rows.as_number(), 15.0);
  EXPECT_EQ(visible_rows.as_number(), 2.0);
  EXPECT_EQ(all_hidden_rows_subtotal.as_number(), 2.0);
  EXPECT_EQ(filter_only_subtotal.as_number(), 15.0);
}

TEST(BuiltinsAggregateFn, FilteredSubtotalKeepsZeroHeightAfterStyleMaterialization) {
  Workbook wb = MakeOneToFive();
  Sheet& sheet = wb.sheet(0);
  sheet.mutable_format_defaults().zero_height = true;

  AutoFilter filter;
  filter.range = MergeRange{0U, 0U, 4U, 0U};
  FilterColumn criterion;
  criterion.kind = FilterKind::kValues;
  criterion.values.values.push_back("1");
  filter.columns.push_back(criterion);
  sheet.set_auto_filter(filter);
  ASSERT_TRUE(sheet_has_filter_criteria(&wb, sheet));

  const Value before_style = EvalSourceIn("=SUBTOTAL(9,A1:A5)", wb, sheet);
  ASSERT_TRUE(before_style.is_number());
  EXPECT_EQ(before_style.as_number(), 0.0);

  // A style-only row override inherits the hidden default and must not make
  // the other implicit rows look visible to the filter-only SUBTOTAL scope.
  set_row_style_span(sheet.mutable_layout(), 0U, 0U, 1U, true);
  ASSERT_EQ(sheet.layout().row_overrides.size(), 1U);
  EXPECT_TRUE(sheet.layout().row_overrides[0].hidden);
  const Value after_style = EvalSourceIn("=SUBTOTAL(9,A1:A5)", wb, sheet);
  ASSERT_TRUE(after_style.is_number());
  EXPECT_EQ(after_style.as_number(), 0.0);

  RowLayout visible;
  visible.row = 1U;
  sheet.mutable_layout().row_overrides.push_back(visible);
  const Value after_visible_override = EvalSourceIn("=SUBTOTAL(9,A1:A5)", wb, sheet);
  ASSERT_TRUE(after_visible_override.is_number());
  EXPECT_EQ(after_visible_override.as_number(), 2.0);
}

TEST(BuiltinsAggregateFn, HiddenErrorCellDroppedWithoutErrorBit) {
  // The hidden-row filter runs before the error filter, so options=1 alone
  // is enough to keep an error on a hidden row from short-circuiting.
  Workbook wb = MakeOneToFive();
  wb.sheet(0).set_cell_value(2, 0, Value::error(ErrorCode::NA));
  HideRow(wb.sheet(0), 2);
  const Value propagated = EvalSourceIn("=AGGREGATE(9,0,A1:A5)", wb, wb.sheet(0));
  const Value filtered = EvalSourceIn("=AGGREGATE(9,1,A1:A5)", wb, wb.sheet(0));
  ASSERT_TRUE(propagated.is_error());
  EXPECT_EQ(propagated.as_error(), ErrorCode::NA);
  ASSERT_TRUE(filtered.is_number());
  EXPECT_EQ(filtered.as_number(), 12.0);  // 1 + 2 + 4 + 5
}

TEST(BuiltinsAggregateFn, HiddenRowBitAppliesToKArgCodes) {
  Workbook wb = MakeOneToFive();
  HideRow(wb.sheet(0), 4);  // A5 = 5, the largest
  const Value included = EvalSourceIn("=AGGREGATE(14,0,A1:A5,1)", wb, wb.sheet(0));
  const Value excluded = EvalSourceIn("=AGGREGATE(14,1,A1:A5,1)", wb, wb.sheet(0));
  ASSERT_TRUE(included.is_number());
  ASSERT_TRUE(excluded.is_number());
  EXPECT_EQ(included.as_number(), 5.0);
  EXPECT_EQ(excluded.as_number(), 4.0);
}

TEST(BuiltinsAggregateFn, HiddenRowBitShrinksKArgDomain) {
  // Dropping a hidden cell shrinks n, so a k that was in range becomes
  // #NUM! — the filter really runs before the k bound check.
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(1.0));
  wb.sheet(0).set_cell_value(1, 0, Value::number(2.0));
  HideRow(wb.sheet(0), 1);
  const Value included = EvalSourceIn("=AGGREGATE(15,0,A1:A2,2)", wb, wb.sheet(0));
  const Value excluded = EvalSourceIn("=AGGREGATE(15,1,A1:A2,2)", wb, wb.sheet(0));
  ASSERT_TRUE(included.is_number());
  EXPECT_EQ(included.as_number(), 2.0);
  ASSERT_TRUE(excluded.is_error());
  EXPECT_EQ(excluded.as_error(), ErrorCode::Num);
}

// Functions 1..13 take references only (Mac Excel 365): a literal, an array or
// a computed array is #VALUE!, while a reference-returning call, a union and a
// LET-bound range are references.
TEST(BuiltinsAggregateFn, ReferenceFormRejectsValueArguments) {
  Workbook wb = MakeOneToFive();
  for (const char* source :
       {"=AGGREGATE(9,1,{1;2;3})", "=AGGREGATE(9,4,1,2)", "=AGGREGATE(9,4,A1:A3*1)",
        "=AGGREGATE(3,0,EXPAND({2;1},3,1,))", "=AGGREGATE(9,4,A1:A3,1)", "=LET(r,{1,2},AGGREGATE(9,4,r))"}) {
    const Value v = EvalSourceIn(source, wb, wb.sheet(0));
    ASSERT_TRUE(v.is_error()) << source << ": " << v.debug_to_string();
    EXPECT_EQ(v.as_error(), ErrorCode::Value) << source;
  }
  for (const char* source : {"=AGGREGATE(9,4,OFFSET(A1,0,0,3))", "=AGGREGATE(9,4,INDEX(A1:A3,0,1))",
                             "=AGGREGATE(9,4,(A1,A2,A3))", "=LET(r,A1:A3,AGGREGATE(9,4,r))"}) {
    const Value v = EvalSourceIn(source, wb, wb.sheet(0));
    ASSERT_TRUE(v.is_number()) << source << ": " << v.debug_to_string();
    EXPECT_EQ(v.as_number(), 6.0) << source;
  }
}

TEST(BuiltinsAggregateFn, ArrayFourthArgumentEvaluatesPerElement) {
  Workbook wb = MakeOneToFive();
  const Value k = EvalSourceIn("=AGGREGATE(14,4,A1:A5,{1,2})", wb, wb.sheet(0));
  ASSERT_TRUE(k.is_array()) << k.debug_to_string();
  ASSERT_EQ(k.as_array()->cols, 2U);
  EXPECT_EQ(k.as_array()->cells[0].as_number(), 5.0);
  EXPECT_EQ(k.as_array()->cells[1].as_number(), 4.0);
  const Value ref_form = EvalSourceIn("=AGGREGATE(9,4,A1,{1,2})", wb, wb.sheet(0));
  ASSERT_TRUE(ref_form.is_array()) << ref_form.debug_to_string();
  EXPECT_EQ(ref_form.as_array()->cells[0].as_error(), ErrorCode::Value);
  EXPECT_EQ(ref_form.as_array()->cells[1].as_error(), ErrorCode::Value);
}

// ---------------------------------------------------------------------------
// Arity
// ---------------------------------------------------------------------------

TEST(BuiltinsAggregateFn, MissingDataRangeRejected) {
  Workbook wb = MakeOneToFive();
  const Value v = EvalSourceIn("=AGGREGATE(9,0)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
}

// ---------------------------------------------------------------------------
// Nested SUBTOTAL / AGGREGATE bit (options 0..3 exclude, 4..7 keep)
// ---------------------------------------------------------------------------

TEST(AggregateNested, Options4To7KeepNested) {
  // A1 = 1000 and A2 = 2000 are plain; A3:A11 hold 1, 2, 4, ..., 256. A3, A4,
  // A6, A7, A10 and A11 contain a SUBTOTAL / AGGREGATE call; A5 goes through
  // a defined name, A8 only points at a subtotal cell and A9 has the text in
  // a string literal, so those three stay in even for options 0..3.
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  const auto set_formula = [&wb](std::uint32_t row, std::uint32_t col, const char* text) {
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, row, col, text))) << text;
  };
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("NmSub", "SUBTOTAL(9,$Z$3)")));
  sheet.set_cell_value(0, 0, Value::number(1000.0));
  sheet.set_cell_value(1, 0, Value::number(2000.0));
  sheet.set_cell_value(0, 25, Value::number(1.0));    // Z1
  sheet.set_cell_value(1, 25, Value::number(2.0));    // Z2
  sheet.set_cell_value(2, 25, Value::number(4.0));    // Z3
  sheet.set_cell_value(3, 25, Value::number(8.0));    // Z4
  sheet.set_cell_value(4, 25, Value::number(16.0));   // Z5
  sheet.set_cell_value(7, 25, Value::number(128.0));  // Z8
  sheet.set_cell_value(8, 25, Value::number(256.0));  // Z9
  set_formula(2U, 0U, "=SUBTOTAL(9,Z1)");
  set_formula(3U, 0U, "=0+SUBTOTAL(9,Z2)");
  set_formula(4U, 0U, "=NmSub");
  set_formula(5U, 0U, "=LET(x,SUBTOTAL(9,Z4),x)");
  set_formula(6U, 0U, "=AGGREGATE(9,0,Z5)");
  set_formula(7U, 0U, "=A3*32");
  set_formula(8U, 0U, "=IF(1,64,\"SUBTOTAL(9)\")");
  set_formula(9U, 0U, "=IF(TRUE,SUBTOTAL(9,Z8),0)");
  set_formula(10U, 0U, "=IF(1,256,AGGREGATE(9,0,Z9))");
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));

  struct Case {
    const char* source;
    double expected;
  };
  static constexpr Case kCases[] = {
      {"=SUBTOTAL(9,A1:A11)", 3100.0},    {"=SUBTOTAL(109,A1:A11)", 3100.0},   {"=SUBTOTAL(1,A1:A11)", 620.0},
      {"=SUBTOTAL(101,A1:A11)", 620.0},   {"=SUBTOTAL(2,A1:A11)", 5.0},        {"=SUBTOTAL(3,A1:A11)", 5.0},
      {"=AGGREGATE(9,0,A1:A11)", 3100.0}, {"=AGGREGATE(9,1,A1:A11)", 3100.0},  {"=AGGREGATE(9,2,A1:A11)", 3100.0},
      {"=AGGREGATE(9,3,A1:A11)", 3100.0}, {"=AGGREGATE(9,4,A1:A11)", 3511.0},  {"=AGGREGATE(9,5,A1:A11)", 3511.0},
      {"=AGGREGATE(9,6,A1:A11)", 3511.0}, {"=AGGREGATE(9,7,A1:A11)", 3511.0},  {"=AGGREGATE(1,0,A1:A11)", 620.0},
      {"=AGGREGATE(1,3,A1:A11)", 620.0},  {"=AGGREGATE(4,0,A1:A11)", 2000.0},  {"=AGGREGATE(4,7,A1:A11)", 2000.0},
      {"=AGGREGATE(15,0,A1:A11,1)", 4.0}, {"=AGGREGATE(15,3,A1:A11,2)", 32.0}, {"=AGGREGATE(15,4,A1:A11,1)", 1.0},
      {"=AGGREGATE(15,7,A1:A11,2)", 2.0},
  };
  for (const Case& c : kCases) {
    const Value v = EvalSourceIn(c.source, wb, wb.sheet(0));
    ASSERT_TRUE(v.is_number()) << c.source;
    EXPECT_EQ(v.as_number(), c.expected) << c.source;
  }
  for (const char* source :
       {"=AGGREGATE(1,4,A1:A11)", "=AGGREGATE(1,5,A1:A11)", "=AGGREGATE(1,6,A1:A11)", "=AGGREGATE(1,7,A1:A11)"}) {
    const Value v = EvalSourceIn(source, wb, wb.sheet(0));
    ASSERT_TRUE(v.is_number()) << source;
    EXPECT_NEAR(v.as_number(), 319.181818, 1e-6) << source;
  }
}

TEST(AggregateNested, SubtotalCellsExcludedFromAggregateAndBack) {
  // A subtotal row inside an AGGREGATE range, and an AGGREGATE row inside a
  // SUBTOTAL range, are both excluded; the "ignore none" options keep them.
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(100.0));
  wb.sheet(0).set_cell_value(1, 0, Value::number(200.0));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 2U, 0U, "=SUBTOTAL(9,A1:A2)")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 3U, 0U, "=AGGREGATE(9,0,A1:A2)")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(EvalSourceIn("=AGGREGATE(9,0,A1:A4)", wb, wb.sheet(0)).as_number(), 300.0);
  EXPECT_EQ(EvalSourceIn("=AGGREGATE(9,4,A1:A4)", wb, wb.sheet(0)).as_number(), 900.0);
  EXPECT_EQ(EvalSourceIn("=SUBTOTAL(9,A1:A4)", wb, wb.sheet(0)).as_number(), 300.0);
}

TEST(BuiltinsAggregateFn, PlainValueFromIfIsADirectArgument) {
  Workbook wb = Workbook::create();
  EXPECT_EQ(EvalSourceIn("=MIN(IF(TRUE,\"\",1))", wb, wb.sheet(0)).as_error(), ErrorCode::Value);
  EXPECT_EQ(EvalSourceIn("=MIN(IF(TRUE,5,1))", wb, wb.sheet(0)).as_number(), 5.0);
}

TEST(BuiltinsAggregateFn, UncoercibleTextLiteralOutranksALaterError) {
  Workbook wb = Workbook::create();
  EXPECT_EQ(EvalSourceIn("=MAX(\"abc\",NA())", wb, wb.sheet(0)).as_error(), ErrorCode::Value);
  EXPECT_EQ(EvalSourceIn("=MAX(NA(),\"abc\")", wb, wb.sheet(0)).as_error(), ErrorCode::NA);
}

TEST(BuiltinsAggregateFn, AFamilyTextLiteralOutranksALaterError) {
  Workbook wb = Workbook::create();
  for (const char* fn : {"MAXA", "MINA", "AVERAGEA", "STDEVA", "VARA", "STDEVPA", "VARPA"}) {
    const std::string na = std::string("=") + fn + "(\"abc\",NA())";
    const std::string div = std::string("=") + fn + "(\"abc\",1/0)";
    EXPECT_EQ(EvalSourceIn(na, wb, wb.sheet(0)).as_error(), ErrorCode::Value) << fn;
    EXPECT_EQ(EvalSourceIn(div, wb, wb.sheet(0)).as_error(), ErrorCode::Value) << fn;
  }
}

TEST(BuiltinsAggregateFn, FractionalKFollowsLargeAndSmall) {
  Workbook wb = MakeOneToFive();
  const Value large = EvalSourceIn("=AGGREGATE(14,0,A1:A5,1.5)", wb, wb.sheet(0));
  ASSERT_TRUE(large.is_number());
  EXPECT_EQ(large.as_number(), 4.0);  // 1.5 selects the 2nd largest
  const Value small = EvalSourceIn("=AGGREGATE(15,0,A1:A5,1.5)", wb, wb.sheet(0));
  ASSERT_TRUE(small.is_number());
  EXPECT_EQ(small.as_number(), 1.0);
  const Value below_one = EvalSourceIn("=AGGREGATE(14,0,A1:A5,0.5)", wb, wb.sheet(0));
  ASSERT_TRUE(below_one.is_error());
  EXPECT_EQ(below_one.as_error(), ErrorCode::Num);
  const Value above_n = EvalSourceIn("=AGGREGATE(14,0,A1:A5,5.5)", wb, wb.sheet(0));
  ASSERT_TRUE(above_n.is_error());
  EXPECT_EQ(above_n.as_error(), ErrorCode::Num);
}

TEST(BuiltinsAggregateFn, CountSkipsAndCountaCountsErrorCells) {
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  sheet.set_cell_value(0, 0, Value::number(3.0));
  sheet.set_cell_value(1, 0, Value::error(ErrorCode::Div0));
  sheet.set_cell_value(2, 0, Value::number(4.0));
  sheet.set_cell_value(3, 0, Value::error(ErrorCode::NA));
  const Value count = EvalSourceIn("=AGGREGATE(2,0,A1:A4)", wb, wb.sheet(0));
  ASSERT_TRUE(count.is_number());
  EXPECT_EQ(count.as_number(), 2.0);
  const Value counta = EvalSourceIn("=AGGREGATE(3,0,A1:A4)", wb, wb.sheet(0));
  ASSERT_TRUE(counta.is_number());
  EXPECT_EQ(counta.as_number(), 4.0);
  const Value counta_ignoring = EvalSourceIn("=AGGREGATE(3,2,A1:A4)", wb, wb.sheet(0));
  ASSERT_TRUE(counta_ignoring.is_number());
  EXPECT_EQ(counta_ignoring.as_number(), 2.0);
}

TEST(BuiltinsAggregateFn, AnArrayOfKGivesEachKItsOwnResult) {
  const char* const ks[] = {"3", "1", "2", "0", "0.4", "9"};
  for (int code = 14; code <= 19; ++code) {
    const std::string head = "AGGREGATE(" + std::to_string(code) + ",6,{4;0;-2;7;4;1},";
    for (std::size_t i = 0; i < std::size(ks); ++i) {
      const std::string at = std::to_string(i + 1U);
      const Value one = test::EvalSource("=" + head + ks[i] + ")");
      EXPECT_EQ(test::EvalSource("=INDEX(" + head + "{3,1,2,0,0.4,9})," + at + ")"), one) << head << ks[i];
    }
  }
}

TEST(BuiltinsAggregateFn, ManyKSortTheDataOnce) {
  EXPECT_EQ(test::EvalSource("=SUM(AGGREGATE(14,6,SEQUENCE(200000),SEQUENCE(200000)))"), Value::number(20000100000.0));
  EXPECT_EQ(test::EvalSource("=MAX(AGGREGATE(16,6,SEQUENCE(200000),SEQUENCE(200000)/200000))"),
            Value::number(200000.0));
}

}  // namespace
}  // namespace eval
}  // namespace formulon
