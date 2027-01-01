//
// Regression tests for the Mac Excel 365 asymmetric sign-mismatch rule on
// the legacy FLOOR / CEILING forms:
//
//   * number > 0 AND significance < 0 -> #NUM!
//   * number < 0 AND significance > 0 -> numeric (math floor / ceil)
//   * signs match                     -> numeric (magnitude operation)
//
// See oracle reference `tests/oracle/cases/floor_ceiling_edges.yaml` and
// the sibling matching-sign cases in `tests/oracle/cases/math.yaml`.

#include <cmath>
#include <string_view>

#include "eval/eval_context.h"
#include "eval/eval_state.h"
#include "eval/function_registry.h"
#include "eval/tree_walker.h"
#include "gtest/gtest.h"
#include "parser/ast.h"
#include "parser/parser.h"
#include "sheet.h"
#include "util/test_eval_helpers.h"
#include "utils/arena.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace eval {
namespace {

using formulon::test::EvalSource;
using formulon::test::EvalSourceIn;

// ---------------------------------------------------------------------------
// FLOOR sign-mismatch (pos-num, neg-sig -> #NUM!)
// ---------------------------------------------------------------------------

TEST(FloorPosNumNegSig, ReturnsNumError) {
  const Value v = EvalSource("=FLOOR(10, -1)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(FloorPosNumNegSigFraction, ReturnsNumError) {
  const Value v = EvalSource("=FLOOR(7.1, -0.1)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(FloorBoolTrueNegSig, ReturnsNumError) {
  // TRUE coerces to 1, so this hits the (n > 0, s < 0) branch.
  const Value v = EvalSource("=FLOOR(TRUE, -1)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(FloorBoolFalseNegSig, ReturnsZero) {
  // FALSE coerces to 0 -> zero short-circuit must win over sign-mismatch.
  const Value v = EvalSource("=FLOOR(FALSE, -1)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 0.0);
}

TEST(FloorZeroNegSig, ReturnsZero) {
  // Explicit zero-num must short-circuit before the sign-mismatch check.
  const Value v = EvalSource("=FLOOR(0, -1)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 0.0);
}

TEST(FloorNegNumNegSig, ReturnsNumeric) {
  // Matching signs -> magnitude floor toward zero.
  const Value v = EvalSource("=FLOOR(-7.1, -1)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), -7.0);
}

TEST(FloorNegNumPosSig, ReturnsNumeric) {
  // Regression guard for the (neg-num, pos-sig) oracle case in
  // tests/oracle/cases/math.yaml (`floor_sign_mismatch_rounds_toward_minus_inf`):
  // math floor on the signed value -> toward -infinity.
  const Value v = EvalSource("=FLOOR(-4.3, 1)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), -5.0);
}

// ---------------------------------------------------------------------------
// CEILING sign-mismatch (pos-num, neg-sig -> #NUM!)
// ---------------------------------------------------------------------------

TEST(CeilingPosNumNegSig, ReturnsNumError) {
  const Value v = EvalSource("=CEILING(10, -1)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(CeilingNegNumPosSig, ReturnsNumeric) {
  // Regression guard for the (neg-num, pos-sig) oracle case in
  // tests/oracle/cases/math.yaml (`ceiling_sign_mismatch_rounds_toward_plus_inf`):
  // math ceil on the signed value -> toward +infinity.
  const Value v = EvalSource("=CEILING(-4.3, 1)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), -4.0);
}

// ---------------------------------------------------------------------------
// A negative number rounded to zero keeps its sign, whatever the sign of the
// significance or the mode.
// ---------------------------------------------------------------------------

TEST(FloorCeilingZeroSign, NegativeNumberRoundedToZeroIsNegativeZero) {
  for (const std::string_view source : {"=FLOOR(-1,-5)", "=CEILING(-1,5)", "=CEILING.MATH(-1,5)",
                                        "=CEILING.MATH(-1,-5)", "=FLOOR.MATH(-1,5,1)", "=FLOOR.MATH(-1,-5,1)"}) {
    const Value v = EvalSource(source);
    ASSERT_TRUE(v.is_number()) << source;
    EXPECT_EQ(v.as_number(), 0.0) << source;
    EXPECT_TRUE(std::signbit(v.as_number())) << source;
  }
}

TEST(FloorCeilingZeroSign, PositiveNumberRoundedToZeroIsPositiveZero) {
  for (const std::string_view source : {"=FLOOR(1,5)", "=FLOOR.MATH(1,5)", "=FLOOR.MATH(1,-5)", "=FLOOR.MATH(1,5,1)"}) {
    const Value v = EvalSource(source);
    ASSERT_TRUE(v.is_number()) << source;
    EXPECT_EQ(v.as_number(), 0.0) << source;
    EXPECT_FALSE(std::signbit(v.as_number())) << source;
  }
}

// ---------------------------------------------------------------------------
// FLOOR.MATH / CEILING.MATH exact-multiple snapping. IEEE-754 makes
// `7.1 / 0.1 == 70.999...`, so without a snap the `.MATH` variants would
// round an exact multiple down (FLOOR.MATH(7.1, 0.1) -> 7.0). The snap
// helper recognises the near-integer quotient and returns the multiple
// 71 * 0.1 = 7.1000000000000005, matching the legacy FLOOR / CEILING forms.
// ---------------------------------------------------------------------------

TEST(FloorMathExactMultiple, SnapsToInput) {
  const Value v = EvalSource("=FLOOR.MATH(7.1, 0.1)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 7.1000000000000005);
}

TEST(CeilingMathExactMultiple, SnapsToInput) {
  const Value v = EvalSource("=CEILING.MATH(7.1, 0.1)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 7.1000000000000005);
}

TEST(FloorMathExactMultiple, NonMultipleStillRoundsDown) {
  // 7.15 is not an exact multiple of 0.1; FLOOR.MATH rounds toward -inf.
  const Value v = EvalSource("=FLOOR.MATH(7.15, 0.1)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 7.1000000000000005);
}

TEST(CeilingMathExactMultiple, NonMultipleStillRoundsUp) {
  // 7.15 is not an exact multiple of 0.1; CEILING.MATH rounds toward +inf.
  const Value v = EvalSource("=CEILING.MATH(7.15, 0.1)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 7.2);
}

TEST(FloorMathExactMultiple, IntegerMultipleUnaffected) {
  const Value v = EvalSource("=FLOOR.MATH(63, 0.1)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 63.0);
}

// ---------------------------------------------------------------------------
// MROUND blank-scalar policy
// ---------------------------------------------------------------------------
//
// Mac Excel 365 distinguishes between a parser-injected literal-empty arg
// slot (`=MROUND(,5)` / `=MROUND(5,)`) and a Ref to a blank cell
// (`=MROUND(A1,B1)` with A1/B1 blank). The probe golden
// `tests/oracle/targets/mac-365-ja_JP/golden/lowrisk_probes.golden.json` records the full table.

TEST(MRoundBlankScalar, LiteralEmptyFirstArgYieldsNA) {
  const Value v = EvalSource("=MROUND(,5)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::NA);
}

TEST(MRoundBlankScalar, LiteralEmptySecondArgYieldsNA) {
  const Value v = EvalSource("=MROUND(5,)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::NA);
}

TEST(MRoundBlankScalar, BothBlankRefsCoerceToZero) {
  // Neither A1 nor B1 has a value; both Refs resolve to Blank, which the
  // Analysis-ToolPak rule lets through to MRound's normal coercion.
  Workbook wb = Workbook::create();
  const Value v = EvalSourceIn("=MROUND(A1,B1)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 0.0);
}

TEST(MRoundBlankScalar, ZeroMultipleStillZero) {
  const Value v = EvalSource("=MROUND(0,0)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 0.0);
}

TEST(MRoundBlankScalar, NumberWithZeroMultipleStillZero) {
  const Value v = EvalSource("=MROUND(5,0)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 0.0);
}

TEST(MRoundBlankScalar, BasicSanityFifteenAndFive) {
  const Value v = EvalSource("=MROUND(15,5)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 15.0);
}

// ---------------------------------------------------------------------------
// MROUND Mac Excel 16.112 ja-JP midpoint cutoff
// ---------------------------------------------------------------------------

TEST(MRoundMacCutoff, DecimalMidpoint145RoundsUp) {
  const Value v = EvalSource("=MROUND(0.145,0.01)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 0.15);
}

TEST(MRoundMacCutoff, NegativeDecimalMidpoint145RoundsAwayFromZero) {
  const Value v = EvalSource("=MROUND(-0.145,-0.01)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), -0.15);
}

TEST(MRoundMacCutoff, DecimalMidpoint605RoundsDown) {
  const Value v = EvalSource("=MROUND(6.05,0.1)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 6.0);
}

TEST(MRoundMacCutoff, DecimalMidpoint1005RoundsDown) {
  const Value v = EvalSource("=MROUND(1.005,0.01)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 1.0);
}

TEST(MRoundMacCutoff, K90BelowHalfRoundsUp) {
  const Value v = EvalSource("=MROUND(0.5-90*2^-54,1)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 1.0);
}

TEST(MRoundMacCutoff, K91BelowHalfRoundsDown) {
  const Value v = EvalSource("=MROUND(0.5-91*2^-54,1)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 0.0);
}

TEST(MRoundMacCutoff, B14ScaledByPointOneStaysDown) {
  const Value v = EvalSource("=MROUND((14+0.5-90*2^-54)*0.1,0.1)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 1.4000000000000001);
}

TEST(MRoundMacCutoff, NegativeB14ScaledByPointOneStaysDown) {
  const Value v = EvalSource("=MROUND(-((14+0.5-90*2^-54)*0.1),-0.1)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), -1.4000000000000001);
}

}  // namespace
}  // namespace eval
}  // namespace formulon
