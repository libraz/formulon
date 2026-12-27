//
// Tests for the LINEST lazy builtin (`linest_lazy.{h,cpp}`). Coverage:
// single-variable / multivariable regression with and without an
// intercept, the 5x(k+1) stats matrix, error propagation, shape rules
// (column-y vs row-y inputs), and degenerate-system rejection.
//
// Reference values are computed analytically in the test comments so the
// expected numbers can be re-derived without running Excel.

#include <cmath>
#include <cstdint>
#include <string_view>

#include "eval/eval_context.h"
#include "eval/eval_state.h"
#include "eval/function_registry.h"
#include "eval/tree_walker.h"
#include "gtest/gtest.h"
#include "parser/ast.h"
#include "parser/parser.h"
#include "sheet.h"
#include "utils/arena.h"
#include "utils/error.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace eval {
namespace {

Value EvalUnder(std::string_view src, Arena* parse_arena, Arena* eval_arena, const EvalContext& ctx) {
  parser::Parser p(src, *parse_arena);
  parser::AstNode* root = p.parse();
  EXPECT_NE(root, nullptr);
  EXPECT_TRUE(p.errors().empty());
  if (root == nullptr) {
    return Value::error(ErrorCode::Name);
  }
  return evaluate(*root, *eval_arena, default_registry(), ctx);
}

constexpr double kEps = 1e-9;

// ---------------------------------------------------------------------------
// stats=FALSE — coefficients only
// ---------------------------------------------------------------------------

TEST(BuiltinsLinest, PerfectFitSingleVariableViaArrayLiterals) {
  // y = 2x: known_y = {2,4,6,8}, known_x = {1,2,3,4}
  // Expected output: 1x2 row [slope, intercept] = [2, 0].
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  EvalState state;
  const EvalContext ctx(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=LINEST({2,4,6,8}, {1,2,3,4})", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_array());
  ASSERT_EQ(v.as_array_rows(), 1U);
  ASSERT_EQ(v.as_array_cols(), 2U);
  const Value* c = v.as_array_cells();
  EXPECT_NEAR(c[0].as_number(), 2.0, kEps);
  EXPECT_NEAR(c[1].as_number(), 0.0, kEps);
}

TEST(BuiltinsLinest, NonZeroInterceptSingleVariable) {
  // y = 2x + 1: {3,5,7,9} / {1,2,3,4}. Expect [2, 1].
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  EvalState state;
  const EvalContext ctx(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=LINEST({3,5,7,9}, {1,2,3,4})", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_array());
  EXPECT_EQ(v.as_array_rows(), 1U);
  EXPECT_EQ(v.as_array_cols(), 2U);
  EXPECT_NEAR(v.as_array_cells()[0].as_number(), 2.0, kEps);
  EXPECT_NEAR(v.as_array_cells()[1].as_number(), 1.0, kEps);
}

TEST(BuiltinsLinest, DefaultKnownXUsesOneTwoThreeSequence) {
  // No second arg -> known_x defaults to {1, 2, ..., m}. With y = {2,4,6,8}
  // this is the same as the perfect-fit case above: [2, 0].
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  EvalState state;
  const EvalContext ctx(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=LINEST({2,4,6,8})", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_array());
  EXPECT_EQ(v.as_array_cols(), 2U);
  EXPECT_NEAR(v.as_array_cells()[0].as_number(), 2.0, kEps);
  EXPECT_NEAR(v.as_array_cells()[1].as_number(), 0.0, kEps);
}

TEST(BuiltinsLinest, NoisyDataSingleVariableMatchesAnalyticSlope) {
  // y = {1, 2, 4, 7}, x = {1, 2, 3, 4}.
  //   sum_xy / sum_xx = 10 / 5 = 2 -> slope = 2.
  //   intercept = mean_y - 2 * mean_x = 3.5 - 5 = -1.5.
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  EvalState state;
  const EvalContext ctx(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=LINEST({1,2,4,7}, {1,2,3,4})", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_array());
  EXPECT_NEAR(v.as_array_cells()[0].as_number(), 2.0, kEps);
  EXPECT_NEAR(v.as_array_cells()[1].as_number(), -1.5, kEps);
}

TEST(BuiltinsLinest, ConstFalseForcesInterceptToZero) {
  // const=FALSE and y = {2,4,6,8} / x = {1,2,3,4}: regression through
  // origin gives slope = sum(xy)/sum(x^2) = 60 / 30 = 2. The output is
  // still 1x2 with the trailing intercept slot reported as 0.
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  EvalState state;
  const EvalContext ctx(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=LINEST({2,4,6,8}, {1,2,3,4}, FALSE)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_array());
  ASSERT_EQ(v.as_array_cols(), 2U);
  EXPECT_NEAR(v.as_array_cells()[0].as_number(), 2.0, kEps);
  EXPECT_EQ(v.as_array_cells()[1].as_number(), 0.0);
}

TEST(BuiltinsLinest, MultiVariableRecoversCoefficientsInReverseOrder) {
  // y = 1 + 2*x1 + 3*x2 with x1 = {1..5}, x2 = {2,3,5,7,11}.
  // Expected output 1x3 in right-to-left order: [b2, b1, b0] = [3, 2, 1].
  // known_y is column-shaped (5x1) and known_x is 5x2 (each row = one obs).
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  // y at A1:A5
  sheet.set_cell_value(0, 0, Value::number(9));
  sheet.set_cell_value(1, 0, Value::number(14));
  sheet.set_cell_value(2, 0, Value::number(22));
  sheet.set_cell_value(3, 0, Value::number(30));
  sheet.set_cell_value(4, 0, Value::number(44));
  // x1 at B1:B5
  sheet.set_cell_value(0, 1, Value::number(1));
  sheet.set_cell_value(1, 1, Value::number(2));
  sheet.set_cell_value(2, 1, Value::number(3));
  sheet.set_cell_value(3, 1, Value::number(4));
  sheet.set_cell_value(4, 1, Value::number(5));
  // x2 at C1:C5
  sheet.set_cell_value(0, 2, Value::number(2));
  sheet.set_cell_value(1, 2, Value::number(3));
  sheet.set_cell_value(2, 2, Value::number(5));
  sheet.set_cell_value(3, 2, Value::number(7));
  sheet.set_cell_value(4, 2, Value::number(11));

  EvalState state;
  const EvalContext ctx(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=LINEST(A1:A5, B1:C5)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_array());
  ASSERT_EQ(v.as_array_rows(), 1U);
  ASSERT_EQ(v.as_array_cols(), 3U);
  const Value* c = v.as_array_cells();
  EXPECT_NEAR(c[0].as_number(), 3.0, 1e-7);  // b2
  EXPECT_NEAR(c[1].as_number(), 2.0, 1e-7);  // b1
  EXPECT_NEAR(c[2].as_number(), 1.0, 1e-7);  // b0
}

TEST(BuiltinsLinest, RowOrientedKnownYAccepted) {
  // y is 1x4 (row); x is also 1x4. Expect the same answer as the
  // column-y perfect-fit case.
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  sheet.set_cell_value(0, 0, Value::number(2));
  sheet.set_cell_value(0, 1, Value::number(4));
  sheet.set_cell_value(0, 2, Value::number(6));
  sheet.set_cell_value(0, 3, Value::number(8));
  sheet.set_cell_value(1, 0, Value::number(1));
  sheet.set_cell_value(1, 1, Value::number(2));
  sheet.set_cell_value(1, 2, Value::number(3));
  sheet.set_cell_value(1, 3, Value::number(4));
  EvalState state;
  const EvalContext ctx(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=LINEST(A1:D1, A2:D2)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_array());
  EXPECT_NEAR(v.as_array_cells()[0].as_number(), 2.0, kEps);
  EXPECT_NEAR(v.as_array_cells()[1].as_number(), 0.0, kEps);
}

TEST(BuiltinsLinest, ColumnYRowXMixedOrientationAccepted) {
  // y is 4x1 (column), x is 1x4 (row). Mac Excel accepts this:
  // x is treated as a single variable transposed to match y.
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  EvalState state;
  const EvalContext ctx(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=LINEST({2;4;6;8}, {1,2,3,4})", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_array());
  EXPECT_NEAR(v.as_array_cells()[0].as_number(), 2.0, kEps);
  EXPECT_NEAR(v.as_array_cells()[1].as_number(), 0.0, kEps);
}

// ---------------------------------------------------------------------------
// stats=TRUE — 5x(k+1) statistics matrix
// ---------------------------------------------------------------------------

TEST(BuiltinsLinest, StatsBlockMatchesAnalyticReference) {
  // y = {1, 2, 4, 7}, x = {1, 2, 3, 4}.
  // slope = 2, intercept = -1.5, ss_resid = 1.0, ss_total = 21.0
  //   r2 = 1 - 1/21 = 20/21
  //   df_resid = 2; sigma2 = 0.5; se_y = sqrt(0.5)
  //   X^T X = [[30,10],[10,4]]; (X^T X)^-1 = [[0.2, -0.5],[-0.5, 1.5]]
  //   se(slope)     = sqrt(0.5 * 0.2)  = sqrt(0.1)
  //   se(intercept) = sqrt(0.5 * 1.5) = sqrt(0.75)
  //   F = (ss_reg / k) / (ss_resid / df_resid) = (20/1)/(1/2) = 40
  //   ss_reg = 20, ss_resid = 1
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  EvalState state;
  const EvalContext ctx(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=LINEST({1,2,4,7}, {1,2,3,4}, TRUE, TRUE)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_array());
  ASSERT_EQ(v.as_array_rows(), 5U);
  ASSERT_EQ(v.as_array_cols(), 2U);
  const Value* c = v.as_array_cells();
  // Row 1: [slope, intercept]
  EXPECT_NEAR(c[0].as_number(), 2.0, 1e-9);
  EXPECT_NEAR(c[1].as_number(), -1.5, 1e-9);
  // Row 2: [se(slope), se(intercept)]
  EXPECT_NEAR(c[2].as_number(), std::sqrt(0.1), 1e-9);
  EXPECT_NEAR(c[3].as_number(), std::sqrt(0.75), 1e-9);
  // Row 3: [r^2, se_y]
  EXPECT_NEAR(c[4].as_number(), 20.0 / 21.0, 1e-9);
  EXPECT_NEAR(c[5].as_number(), std::sqrt(0.5), 1e-9);
  // Row 4: [F, df]
  EXPECT_NEAR(c[6].as_number(), 40.0, 1e-9);
  EXPECT_NEAR(c[7].as_number(), 2.0, 1e-9);
  // Row 5: [ss_reg, ss_resid]
  EXPECT_NEAR(c[8].as_number(), 20.0, 1e-9);
  EXPECT_NEAR(c[9].as_number(), 1.0, 1e-9);
}

TEST(BuiltinsLinest, PerfectFitReportsAHugeFiniteFStatistic) {
  // y == x fits exactly, so the residual sum is 0 and F is infinite in the
  // limit. Excel's own rounding leaves a residual a few ULPs above zero and
  // reports a huge finite F; Formulon floors the residual at the same
  // resolution so the slot holds a number rather than #N/A. Only the
  // magnitude class is asserted — the exact value is rounding noise.
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  EvalState state;
  const EvalContext ctx(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=LINEST({1;2;3;4;5}, {1;2;3;4;5}, TRUE, TRUE)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_array());
  ASSERT_EQ(v.as_array_rows(), 5U);
  ASSERT_EQ(v.as_array_cols(), 2U);
  const Value* c = v.as_array_cells();
  // Row 3 col 1: r^2 is exactly 1 for an exact fit.
  ASSERT_TRUE(c[4].is_number());
  EXPECT_NEAR(c[4].as_number(), 1.0, 1e-12);
  // Row 4 col 1: F.
  ASSERT_TRUE(c[6].is_number()) << "F slot should not be an error on a perfect fit";
  EXPECT_TRUE(std::isfinite(c[6].as_number()));
  EXPECT_GT(c[6].as_number(), 1e20);
  // Row 5 col 2: the reported residual sum is the reflected-y tail, rounding
  // noise at most, untouched by the floor used for F.
  ASSERT_TRUE(c[9].is_number());
  EXPECT_GE(c[9].as_number(), 0.0);
  EXPECT_LT(c[9].as_number(), 1e-20);
}

TEST(BuiltinsLinest, ZeroResidualMakesTheFStatisticNum) {
  // A constant y leaves no residual, and F divides by the residual variance.
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  EvalState state;
  const EvalContext ctx(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=LINEST({7;7;7;7;7}, {1;2;3;4;5}, TRUE, TRUE)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_array());
  const Value* c = v.as_array_cells();
  ASSERT_TRUE(c[6].is_error());
  EXPECT_EQ(c[6].as_error(), ErrorCode::Num);
}

TEST(BuiltinsLinest, StatsBlockTrailingSlotsAreNAForMultiVariable) {
  // 5x3 output for k=2: rows 3-5 should have #N/A in column index 2.
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  // y = 9,14,22,30,44 at A1:A5; x at B1:C5 (perfect fit, see earlier test).
  sheet.set_cell_value(0, 0, Value::number(9));
  sheet.set_cell_value(1, 0, Value::number(14));
  sheet.set_cell_value(2, 0, Value::number(22));
  sheet.set_cell_value(3, 0, Value::number(30));
  sheet.set_cell_value(4, 0, Value::number(44));
  sheet.set_cell_value(0, 1, Value::number(1));
  sheet.set_cell_value(1, 1, Value::number(2));
  sheet.set_cell_value(2, 1, Value::number(3));
  sheet.set_cell_value(3, 1, Value::number(4));
  sheet.set_cell_value(4, 1, Value::number(5));
  sheet.set_cell_value(0, 2, Value::number(2));
  sheet.set_cell_value(1, 2, Value::number(3));
  sheet.set_cell_value(2, 2, Value::number(5));
  sheet.set_cell_value(3, 2, Value::number(7));
  sheet.set_cell_value(4, 2, Value::number(11));

  EvalState state;
  const EvalContext ctx(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=LINEST(A1:A5, B1:C5, TRUE, TRUE)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_array());
  ASSERT_EQ(v.as_array_rows(), 5U);
  ASSERT_EQ(v.as_array_cols(), 3U);
  const Value* c = v.as_array_cells();
  // Row 3 column 2, row 4 column 2, row 5 column 2 -> #N/A.
  EXPECT_TRUE(c[2 * 3 + 2].is_error());
  EXPECT_EQ(c[2 * 3 + 2].as_error(), ErrorCode::NA);
  EXPECT_TRUE(c[3 * 3 + 2].is_error());
  EXPECT_EQ(c[3 * 3 + 2].as_error(), ErrorCode::NA);
  EXPECT_TRUE(c[4 * 3 + 2].is_error());
  EXPECT_EQ(c[4 * 3 + 2].as_error(), ErrorCode::NA);
}

TEST(BuiltinsLinest, PerfectFitYieldsRSquaredOne) {
  // y = 2x exactly. r^2 = 1, ss_resid = 0, F is undefined (0/0) so
  // surfaces as #N/A. ss_resid is exactly zero.
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  EvalState state;
  const EvalContext ctx(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=LINEST({2,4,6,8}, {1,2,3,4}, TRUE, TRUE)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_array());
  const Value* c = v.as_array_cells();
  // Row 3 col 0: r^2 = 1.
  EXPECT_NEAR(c[4].as_number(), 1.0, 1e-9);
  // Row 5 col 1: ss_resid = 0 (might be tiny FP noise; tolerate).
  EXPECT_NEAR(c[9].as_number(), 0.0, 1e-9);
}

TEST(BuiltinsLinest, StatsConstFalseInterceptSeIsNA) {
  // const=false -> intercept slot in row 1 is exactly 0; intercept SE
  // in row 2 is #N/A (no intercept estimated).
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  EvalState state;
  const EvalContext ctx(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=LINEST({2,4,6,8}, {1,2,3,4}, FALSE, TRUE)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_array());
  ASSERT_EQ(v.as_array_rows(), 5U);
  ASSERT_EQ(v.as_array_cols(), 2U);
  const Value* c = v.as_array_cells();
  EXPECT_EQ(c[1].as_number(), 0.0);
  EXPECT_TRUE(c[3].is_error());
  EXPECT_EQ(c[3].as_error(), ErrorCode::NA);
}

// ---------------------------------------------------------------------------
// Error propagation and shape checking
// ---------------------------------------------------------------------------

TEST(BuiltinsLinest, ZeroArgRejected) {
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  EvalState state;
  const EvalContext ctx(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=LINEST()", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsLinest, FiveArgsRejected) {
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  EvalState state;
  const EvalContext ctx(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=LINEST({1,2,3}, {1,2,3}, TRUE, TRUE, 99)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsLinest, NonNumericYCellReturnsValue) {
  // Text cell in y -> #VALUE! (matrix-strict coercion).
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  sheet.set_cell_value(0, 0, Value::number(1));
  sheet.set_cell_value(1, 0, Value::text("x"));
  sheet.set_cell_value(2, 0, Value::number(3));
  sheet.set_cell_value(0, 1, Value::number(1));
  sheet.set_cell_value(1, 1, Value::number(2));
  sheet.set_cell_value(2, 1, Value::number(3));
  EvalState state;
  const EvalContext ctx(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=LINEST(A1:A3, B1:B3)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsLinest, ErrorCellInYIsValue) {
  // An error in y is a non-numeric cell like any other.
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  EvalState state;
  const EvalContext ctx(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=LINEST({1,#N/A,3}, {1,2,3})", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsLinest, XShapeIsCheckedBeforeItsCells) {
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  sheet.set_cell_value(0, 0, Value::error(ErrorCode::NA));
  EvalState state;
  const EvalContext ctx(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=LINEST({1;2;3}, A1)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Ref);
}

TEST(BuiltinsLinest, BlankConstCellIsFalseAndAnErrorFlagIsValue) {
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  sheet.set_cell_value(0, 1, Value::error(ErrorCode::Div0));
  EvalState state;
  const EvalContext ctx(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=LINEST({3;5;7}, {1;2;3}, A1)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_array());
  EXPECT_EQ(v.as_array_cells()[1].as_number(), 0.0);
  const Value omitted = EvalUnder("=LINEST({3;5;7}, {1;2;3}, , FALSE)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(omitted.is_array());
  EXPECT_NEAR(omitted.as_array_cells()[1].as_number(), 1.0, kEps);
  const Value err = EvalUnder("=LINEST({2;4;6}, {1;2;3}, TRUE, B1)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(err.is_error());
  EXPECT_EQ(err.as_error(), ErrorCode::Value);
}

TEST(BuiltinsLinest, ShapeMismatchReturnsRef) {
  // y is 3x1, x is 4x1 -> #REF!.
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  EvalState state;
  const EvalContext ctx(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=LINEST({1;2;3}, {1;2;3;4})", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Ref);
}

TEST(BuiltinsLinest, CollinearXReturnsPartialFit) {
  // All x equal to the intercept column (`{1,1,1,1}`) -> X^T X is exactly
  // singular. The rank-aware Gauss-Jordan kernel drops the redundant
  // predictor column and lets the intercept absorb mean(y) = 2.5,
  // matching Mac Excel 365: output is the 1x2 spill `[0, 2.5]` (slope
  // dropped, intercept = mean of y).
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  EvalState state;
  const EvalContext ctx(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=LINEST({1,2,3,4}, {1,1,1,1})", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_array());
  ASSERT_EQ(v.as_array_rows(), 1U);
  ASSERT_EQ(v.as_array_cols(), 2U);
  const Value* c = v.as_array_cells();
  EXPECT_NEAR(c[0].as_number(), 0.0, kEps);
  EXPECT_NEAR(c[1].as_number(), 2.5, kEps);
}

TEST(BuiltinsLinest, UnderdeterminedSystemReturnsNum) {
  // m=2 observations, k=3 predictors: fewer observations than predictors -> #NUM!.
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  EvalState state;
  const EvalContext ctx(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=LINEST({1;2}, {1,2,3;4,5,6})", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(BuiltinsLinest, BooleanCellsAreValueError) {
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  EvalState state;
  const EvalContext ctx(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=LINEST({2,4,6,8}, {TRUE,2,3,4})", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

// ---------------------------------------------------------------------------
// Bit-exact coefficient rows (const=TRUE and FALSE, univariate and
// multivariate, collinear-column drop boundary)
// ---------------------------------------------------------------------------

struct ExactRow {
  const char* formula;
  double expected[5];
  std::uint32_t cols;
};

TEST(BuiltinsLinest, CoefficientRowsAreBitExact) {
  static const ExactRow kRows[] = {
      {"=LINEST({1;2;3;4;5},{1;2;3;4;5})", {0.9999999999999999, 4.440892098500626e-16}, 2U},
      {"=LINEST({14;20;17;7;7},{1;5;3;9;8})", {-1.2053571428571428, 19.267857142857142}, 2U},
      {"=LINEST({14;20;17;7;7},{1;5;3;9;8},FALSE)", {1.5777777777777775, 0.0}, 2U},
      {"=LINEST({16;7;0;6;17},{6;0;6;7;5})", {0.07142857142857155, 8.857142857142856}, 2U},
      {"=LINEST({0;18;1;1;19;17},{7,7,5;6,9,4;1,0,8;7,3,2;2,9,8;3,7,4})",
       {-2.332817935833012, 2.458059528411287, -3.5270583687669133, 22.33146501739468},
       4U},
      {"=LINEST({11;14;16;12;18;12},{8,5,8;8,7,8;0,7,8;4,1,0;9,8,7;5,4,5},FALSE)",
       {-0.9651233627779482, 2.9708853690730033, 0.43222662199208034, 0.0},
       4U},
      // Second column is twice the first plus a small step: it stops being a pivot (coefficient 0)
      // once its downdated norm falls below the floor; the boundary differs between the two modes.
      {"=LINEST({3;5;8;9;13;12},{1,2;2,4;3,6.000005;4,8;5,10;6,12})",
       {1.0000001190473384, 0.0, 1.3333316666685322},
       3U},
      {"=LINEST({3;5;8;9;13;12},{1,2;2,4;3,6.00001;4,8;5,10;6,12})",
       {81395.34884895838, -162788.67444210278, 1.1162790696835145},
       3U},
      {"=LINEST({3;5;8;9;13;12},{1,2;2,4;3,6.00001;4,8;5,10;6,12},FALSE)", {1.1538459932372678, 0.0, 0.0}, 3U},
      {"=LINEST({3;5;8;9;13;12},{1,2;2,4;3,6.00005;4,8;5,10;6,12},FALSE)",
       {23902.43902495025, -47802.609757217586, 0.0},
       3U},
  };
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  EvalState state;
  const EvalContext ctx(wb, sheet, state);
  for (const ExactRow& row : kRows) {
    Arena parse_arena;
    Arena eval_arena;
    const Value v = EvalUnder(row.formula, &parse_arena, &eval_arena, ctx);
    ASSERT_TRUE(v.is_array()) << row.formula;
    ASSERT_EQ(v.as_array_cols(), row.cols) << row.formula;
    for (std::uint32_t i = 0; i < row.cols; ++i) {
      EXPECT_EQ(v.as_array_cells()[i].as_number(), row.expected[i]) << row.formula << " cell " << i;
    }
  }
}

TEST(BuiltinsLinest, TrendAndGrowthFollowTheSharedFit) {
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  EvalState state;
  const EvalContext ctx(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;
  // TREND = a + b*x with the LINEST coefficients; GROWTH = exp(a) * exp(b*x).
  const Value t = EvalUnder("=TREND({14;20;17;7;7},{1;5;3;9;8},{2})", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(t.is_array());
  EXPECT_EQ(t.as_array_cells()[0].as_number(), 19.267857142857142 + -1.2053571428571428 * 2.0);
  const Value g = EvalUnder("=GROWTH({2;4;8;16},{1;2;3;4},{5})", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(g.is_array());
  EXPECT_NEAR(g.as_array_cells()[0].as_number(), 32.0, 1e-12);
}

TEST(BuiltinsLinest, SaturatedFitReportsZeroErrorsAndZeroDf) {
  // m=2, k=2 with intercept: one column is dropped, df_resid is 0 and the
  // errors are 0; the wider-norm column survives.
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  EvalState state;
  const EvalContext ctx(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=LINEST({4.2;7.52},{7.25,2.92;9.71,1.26},TRUE,TRUE)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_array());
  const Value* c = v.as_array_cells();
  EXPECT_EQ(c[0].as_number(), 0.0);
  EXPECT_EQ(c[1].as_number(), 1.3495934959349591);
  EXPECT_EQ(c[2].as_number(), -5.584552845528455);
  EXPECT_EQ(c[3].as_number(), 0.0);
  EXPECT_EQ(c[6].as_number(), 1.0);
  EXPECT_EQ(c[10].as_number(), 0.0);
}

TEST(BuiltinsLinest, OmittedKnownXIsTheCountingSequence) {
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  EvalState state;
  const EvalContext ctx(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;
  const char* pairs[][2] = {
      {"=LINEST({2;4.5;6},,TRUE,TRUE)", "=LINEST({2;4.5;6},{1;2;3},TRUE,TRUE)"},
      {"=LOGEST({2;4.5;6},)", "=LOGEST({2;4.5;6},{1;2;3})"},
      {"=TREND({2;4.5;6},,{4;5})", "=TREND({2;4.5;6},{1;2;3},{4;5})"},
      {"=GROWTH({2,4.5,6},,{4,5})", "=GROWTH({2,4.5,6},{1,2,3},{4,5})"},
  };
  for (const auto& pair : pairs) {
    const Value omitted = EvalUnder(pair[0], &parse_arena, &eval_arena, ctx);
    const Value given = EvalUnder(pair[1], &parse_arena, &eval_arena, ctx);
    ASSERT_TRUE(omitted.is_array()) << pair[0];
    ASSERT_TRUE(given.is_array()) << pair[1];
    EXPECT_EQ(omitted.as_array_cells()[0].as_number(), given.as_array_cells()[0].as_number()) << pair[0];
    EXPECT_EQ(omitted.as_array_cells()[1].as_number(), given.as_array_cells()[1].as_number()) << pair[0];
  }
}

}  // namespace
}  // namespace eval
}  // namespace formulon
