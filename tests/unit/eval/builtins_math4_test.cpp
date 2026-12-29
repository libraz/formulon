//
// End-to-end tests for Formulon's combinatorial, numeral-system, precise-
// rounding, and miscellaneous scalar math built-ins: ARABIC, ROMAN, BASE,
// DECIMAL, CEILING.PRECISE, FLOOR.PRECISE, ISO.CEILING, COMBIN, COMBINA,
// FACT, FACTDOUBLE, GCD, LCM, MULTINOMIAL, SQRTPI. Each test parses a
// formula source, evaluates the AST through the default registry, and
// asserts the resulting Value. Reference values are computed from the
// mathematical definitions to keep these tests independent of any golden
// oracle fixture.

#include <cmath>
#include <string>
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

// Local pi copy; see `builtins_math2_test.cpp` for the rationale.
constexpr double kPi = 3.14159265358979323846;

// ---------------------------------------------------------------------------
// FACT
// ---------------------------------------------------------------------------

TEST(BuiltinsBaseDecimalRadix, BaseMinLengthOutOfRangeIsNum) {
  for (const char* src : {"=BASE(7, 2, 256)", "=BASE(7, 2, -1)", "=BASE(5,2,-0.5)"}) {
    const Value v = EvalSource(src);
    ASSERT_TRUE(v.is_error()) << src;
    EXPECT_EQ(v.as_error(), ErrorCode::Num) << src;
  }
}

TEST(BuiltinsBaseDecimalRadix, DecimalTrailingBlankIsNumAndLeadingBlankIsKept) {
  const Value trailing = EvalSource("=DECIMAL(\"FF \", 16)");
  ASSERT_TRUE(trailing.is_error());
  EXPECT_EQ(trailing.as_error(), ErrorCode::Num);
  const Value leading = EvalSource("=DECIMAL(\" FF\", 16)");
  ASSERT_TRUE(leading.is_number());
  EXPECT_EQ(leading.as_number(), 255.0);
}

TEST(BuiltinsBaseDecimalRadix, DecimalIgnoresLeadingZerosAtEveryLength) {
  for (const char* src : {"=DECIMAL(REPT(\"0\",254)&\"1\",36)", "=DECIMAL(REPT(\"0\",254)&\"1\",16)"}) {
    const Value v = EvalSource(src);
    ASSERT_TRUE(v.is_number()) << src;
    EXPECT_EQ(v.as_number(), 1.0) << src;
  }
}

TEST(BuiltinsBaseDecimalRadix, DecimalTextLengthLimit) {
  const Value ok = EvalSource("=DECIMAL(REPT(\"F\", 255), 16)");
  ASSERT_TRUE(ok.is_number());
  EXPECT_EQ(ok.as_number(), 1.1235582092889474e307);
  const Value too_long = EvalSource("=DECIMAL(REPT(\"F\", 256), 16)");
  ASSERT_TRUE(too_long.is_error());
  EXPECT_EQ(too_long.as_error(), ErrorCode::Value);
  const Value overflow = EvalSource("=DECIMAL(REPT(\"Z\", 200), 36)");
  ASSERT_TRUE(overflow.is_error());
  EXPECT_EQ(overflow.as_error(), ErrorCode::Num);
}

TEST(BuiltinsBaseDecimalRadix, DecimalHexPrefixAndLargeValues) {
  const Value prefixed = EvalSource("=DECIMAL(\"0x1F\", 16)");
  ASSERT_TRUE(prefixed.is_number());
  EXPECT_EQ(prefixed.as_number(), 31.0);
  const Value large = EvalSource("=DECIMAL(\"7fffffffffffffff\", 16)");
  ASSERT_TRUE(large.is_number());
  EXPECT_EQ(large.as_number(), 9.223372036854776e18);
  const Value long36 = EvalSource("=DECIMAL(\"abcdefghijklmnopqrstuvwxyz\", 36)");
  ASSERT_TRUE(long36.is_number());
  EXPECT_EQ(long36.as_number(), 8.337503854730415e39);
}

TEST(BuiltinsMath4Fact, ZeroIsOne) {
  const Value v = EvalSource("=FACT(0)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 1.0);
}

TEST(BuiltinsMath4Fact, FiveFactorial) {
  const Value v = EvalSource("=FACT(5)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 120.0);
}

TEST(BuiltinsMath4Fact, FractionalTruncates) {
  // 5.9 trunc -> 5; 5! = 120.
  const Value v = EvalSource("=FACT(5.9)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 120.0);
}

TEST(BuiltinsMath4Fact, NegativeYieldsNum) {
  const Value v = EvalSource("=FACT(-1)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(BuiltinsMath4Fact, OverflowYieldsNum) {
  // 171! overflows double precision.
  const Value v = EvalSource("=FACT(171)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(BuiltinsMath4Fact, Boundary170) {
  // 170! is the largest representable factorial.
  const Value v = EvalSource("=FACT(170)");
  ASSERT_TRUE(v.is_number());
  EXPECT_TRUE(std::isfinite(v.as_number()));
  EXPECT_GT(v.as_number(), 0.0);
}

// ---------------------------------------------------------------------------
// FACTDOUBLE
// ---------------------------------------------------------------------------

TEST(BuiltinsMath4FactDouble, ZeroIsOne) {
  const Value v = EvalSource("=FACTDOUBLE(0)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 1.0);
}

TEST(BuiltinsMath4FactDouble, MinusOneIsOne) {
  // Documented quirk: -1 is the other legal non-positive input.
  const Value v = EvalSource("=FACTDOUBLE(-1)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 1.0);
}

// The sign is judged before the fraction is dropped.
TEST(BuiltinsMath4FactDouble, AFractionBelowTheLowestArgumentIsNum) {
  for (const char* formula : {"=FACTDOUBLE(-1.5)", "=FACT(-0.5)", "=BASE(-0.5,2)"}) {
    const Value v = EvalSource(formula);
    ASSERT_TRUE(v.is_error()) << formula;
    EXPECT_EQ(v.as_error(), ErrorCode::Num) << formula;
  }
}

TEST(BuiltinsMath4FactDouble, SevenDoubleFactorial) {
  // 7!! = 7 * 5 * 3 * 1 = 105.
  const Value v = EvalSource("=FACTDOUBLE(7)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 105.0);
}

TEST(BuiltinsMath4FactDouble, EightDoubleFactorial) {
  // 8!! = 8 * 6 * 4 * 2 = 384.
  const Value v = EvalSource("=FACTDOUBLE(8)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 384.0);
}

TEST(BuiltinsMath4FactDouble, NegativeBelowMinusOneYieldsNum) {
  const Value v = EvalSource("=FACTDOUBLE(-2)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

// ---------------------------------------------------------------------------
// COMBIN
// ---------------------------------------------------------------------------

TEST(BuiltinsMath4Combin, FiveChooseTwo) {
  const Value v = EvalSource("=COMBIN(5, 2)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 10.0);
}

TEST(BuiltinsMath4Combin, ZeroChooseZeroIsOne) {
  const Value v = EvalSource("=COMBIN(0, 0)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 1.0);
}

TEST(BuiltinsMath4Combin, NChooseNIsOne) {
  const Value v = EvalSource("=COMBIN(7, 7)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 1.0);
}

TEST(BuiltinsMath4Combin, KGreaterThanNYieldsNum) {
  const Value v = EvalSource("=COMBIN(3, 5)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(BuiltinsMath4Combin, NegativeYieldsNum) {
  const Value v = EvalSource("=COMBIN(-1, 2)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(BuiltinsMath4Combin, FractionalTruncates) {
  // 5.9 -> 5, 2.5 -> 2, C(5, 2) = 10.
  const Value v = EvalSource("=COMBIN(5.9, 2.5)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 10.0);
}

TEST(BuiltinsMath4Combin, ExactIntegerForSmallKLargeN) {
  // A direct n!/(k!*(n-k)!) ratio loses precision here even though the
  // true result is a small integer: n! is well beyond 2^53 by n=24, so
  // dividing the (inexact) stored factorials used to yield 23.99999...
  // and 377.99999... instead of the exact integers.
  const Value a = EvalSource("=COMBIN(24, 1)");
  ASSERT_TRUE(a.is_number());
  EXPECT_EQ(a.as_number(), 24.0);
  const Value b = EvalSource("=COMBIN(28, 2)");
  ASSERT_TRUE(b.is_number());
  EXPECT_EQ(b.as_number(), 378.0);
}

// ---------------------------------------------------------------------------
// COMBINA
// ---------------------------------------------------------------------------

TEST(BuiltinsMath4CombinA, FourChooseThreeMultichoose) {
  // COMBINA(4, 3) = C(4 + 3 - 1, 3) = C(6, 3) = 20.
  const Value v = EvalSource("=COMBINA(4, 3)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 20.0);
}

TEST(BuiltinsMath4CombinA, ZeroChooseZeroIsOne) {
  const Value v = EvalSource("=COMBINA(0, 0)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 1.0);
}

TEST(BuiltinsMath4CombinA, ZeroChoosePositiveIsNum) {
  // Mac Excel 365: an empty set yields #NUM! for any k > 0, fractional n included.
  for (const char* src : {"=COMBINA(0, 1)", "=COMBINA(0, 5)", "=COMBINA(0.5, 1)"}) {
    const Value v = EvalSource(src);
    ASSERT_TRUE(v.is_error()) << src;
    EXPECT_EQ(v.as_error(), ErrorCode::Num) << src;
  }
}

TEST(BuiltinsMath4CombinA, NegativeYieldsNum) {
  const Value v = EvalSource("=COMBINA(-1, 2)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(BuiltinsMath4CombinA, KGreaterThanNAllowed) {
  // Unlike COMBIN, multichoose allows k > n: C(n+k-1, k).
  // COMBINA(3, 5) = C(7, 5) = 21.
  const Value v = EvalSource("=COMBINA(3, 5)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 21.0);
}

// ---------------------------------------------------------------------------
// MULTINOMIAL
// ---------------------------------------------------------------------------

TEST(BuiltinsMath4Multinomial, SingleArgIsOne) {
  // MULTINOMIAL(n) = n!/n! = 1, evaluated through base-10 logarithms.
  const Value v = EvalSource("=MULTINOMIAL(5)");
  ASSERT_TRUE(v.is_number());
  EXPECT_NEAR(v.as_number(), 1.0, 1e-12);
}

TEST(BuiltinsMath4Multinomial, TwoArgsMatchBinomial) {
  // MULTINOMIAL(2, 3) = 5! / (2! 3!) = 10.
  const Value v = EvalSource("=MULTINOMIAL(2, 3)");
  ASSERT_TRUE(v.is_number());
  EXPECT_NEAR(v.as_number(), 10.0, 1e-12);
}

TEST(BuiltinsMath4Multinomial, ThreeArgs) {
  // MULTINOMIAL(1, 2, 3) = 6! / (1! 2! 3!) = 720 / 12 = 60.
  const Value v = EvalSource("=MULTINOMIAL(1, 2, 3)");
  ASSERT_TRUE(v.is_number());
  EXPECT_NEAR(v.as_number(), 60.0, 1e-12);
}

TEST(BuiltinsMath4Multinomial, NegativeYieldsNum) {
  const Value v = EvalSource("=MULTINOMIAL(2, -1, 3)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(BuiltinsMath4Multinomial, ArgumentErrorsComeBeforeTheDomain) {
  // Every argument is read before any is range-checked, so a later
  // non-numeric or error argument outranks an earlier negative or too-large one.
  const struct {
    const char* formula;
    ErrorCode want;
  } cases[] = {
      {"=MULTINOMIAL(-1,TRUE)", ErrorCode::Value},     {"=MULTINOMIAL(-1,1/0)", ErrorCode::Div0},
      {"=MULTINOMIAL(171,NA())", ErrorCode::NA},       {"=MULTINOMIAL(2,-1,\"x\")", ErrorCode::Value},
      {"=MULTINOMIAL(100,71,TRUE)", ErrorCode::Value}, {"=MULTINOMIAL(TRUE,-1)", ErrorCode::Value},
      {"=MULTINOMIAL(2,-1,3)", ErrorCode::Num},
  };
  for (const auto& c : cases) {
    const Value v = EvalSource(c.formula);
    ASSERT_TRUE(v.is_error()) << c.formula;
    EXPECT_EQ(v.as_error(), c.want) << c.formula;
  }
}

TEST(BuiltinsMath4Multinomial, BlankScalarRefsAreOmitted) {
  Workbook wb = Workbook::create();
  for (const char* formula : {"=MULTINOMIAL(A1)", "=MULTINOMIAL(A1,B1)"}) {
    const Value v = EvalSourceIn(formula, wb, wb.sheet(0));
    ASSERT_TRUE(v.is_error()) << formula;
    EXPECT_EQ(v.as_error(), ErrorCode::Value) << formula;
  }
  for (const char* formula : {"=MULTINOMIAL(A1,2)", "=MULTINOMIAL(A1:A2)", "=MULTINOMIAL(A1,B1,2)"}) {
    const Value v = EvalSourceIn(formula, wb, wb.sheet(0));
    ASSERT_TRUE(v.is_number()) << formula;
    EXPECT_EQ(v.as_number(), 1.0) << formula;
  }
}

// ---------------------------------------------------------------------------
// GCD
// ---------------------------------------------------------------------------

TEST(BuiltinsMath4Gcd, TwoArgs) {
  const Value v = EvalSource("=GCD(12, 18)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 6.0);
}

TEST(BuiltinsMath4Gcd, ThreeArgs) {
  // gcd(24, 36, 60) = 12.
  const Value v = EvalSource("=GCD(24, 36, 60)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 12.0);
}

TEST(BuiltinsMath4Gcd, AllZeroIsZero) {
  const Value v = EvalSource("=GCD(0, 0)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 0.0);
}

TEST(BuiltinsMath4Gcd, ZeroWithValueIsValue) {
  // gcd(0, n) = n by convention.
  const Value v = EvalSource("=GCD(0, 7)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 7.0);
}

TEST(BuiltinsMath4Gcd, NegativeYieldsNum) {
  const Value v = EvalSource("=GCD(12, -18)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(BuiltinsMath4Gcd, FractionalTruncates) {
  // 12.9 -> 12, 18.2 -> 18, gcd = 6.
  const Value v = EvalSource("=GCD(12.9, 18.2)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 6.0);
}

TEST(BuiltinsMath4Gcd, ArgumentErrorsComeBeforeTheDomain) {
  // As for MULTINOMIAL, GCD and LCM read every argument before any is
  // range-checked, so a later non-numeric or error argument outranks a negative.
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(-1.0));
  wb.sheet(0).set_cell_value(1, 0, Value::text("x"));
  wb.sheet(0).set_cell_value(2, 0, Value::error(ErrorCode::Div0));
  const struct {
    const char* formula;
    ErrorCode want;
  } cases[] = {
      {"=GCD(-1,TRUE)", ErrorCode::Value},      {"=GCD(-1,\"x\")", ErrorCode::Value},
      {"=GCD(-1,1/0)", ErrorCode::Div0},        {"=GCD(-1,NA())", ErrorCode::NA},
      {"=GCD(2,-1,\"x\")", ErrorCode::Value},   {"=GCD({2,-1,\"x\"})", ErrorCode::Value},
      {"=GCD(A1:A3)", ErrorCode::Value},        {"=LCM(-1,TRUE)", ErrorCode::Value},
      {"=LCM(-1,1/0)", ErrorCode::Div0},        {"=LCM(2,-1,\"x\")", ErrorCode::Value},
      {"=LCM({2,-1,\"x\"})", ErrorCode::Value}, {"=LCM(A1:A3)", ErrorCode::Value},
      {"=GCD(2,-1,3)", ErrorCode::Num},         {"=LCM(2,-1,3)", ErrorCode::Num},
  };
  for (const auto& c : cases) {
    const Value v = EvalSourceIn(c.formula, wb, wb.sheet(0));
    ASSERT_TRUE(v.is_error()) << c.formula;
    EXPECT_EQ(v.as_error(), c.want) << c.formula;
  }
  // Numeric text still coerces once every argument has been read.
  for (const char* formula : {"=GCD(\"3\",6)", "=LCM(\"3\",1)"}) {
    const Value v = EvalSourceIn(formula, wb, wb.sheet(0));
    ASSERT_TRUE(v.is_number()) << formula;
    EXPECT_EQ(v.as_number(), 3.0) << formula;
  }
}

// ---------------------------------------------------------------------------
// GCD blank-scalar policy
// ---------------------------------------------------------------------------
//
// Mac Excel 365 surfaces #VALUE! for `=GCD(A1,B1,C1)` when every Ref
// resolves to a blank cell, but returns 0 for `=GCD(A1:C1)` over the same
// blank cells. The probe golden in
// `tests/oracle/targets/mac-365-ja_JP/golden/lowrisk_probes.golden.json` records the table.

TEST(BuiltinsMath4GcdBlankScalar, AllBlankRefsYieldValueError) {
  Workbook wb = Workbook::create();
  const Value v = EvalSourceIn("=GCD(A1,B1,C1)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsMath4GcdBlankScalar, BlankRefIsIgnoredWhenMixedWithLiteral) {
  Workbook wb = Workbook::create();
  for (const char* formula : {"=GCD(10,A1)", "=GCD(A1,10)"}) {
    const Value v = EvalSourceIn(formula, wb, wb.sheet(0));
    ASSERT_TRUE(v.is_number()) << formula;
    EXPECT_EQ(v.as_number(), 10.0) << formula;
  }
}

TEST(BuiltinsMath4GcdBlankScalar, BlankRefIsIgnoredWhenMixedWithNumericRef) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(12.0));
  for (const char* formula : {"=GCD(A1,B1)", "=GCD(B1,A1)"}) {
    const Value v = EvalSourceIn(formula, wb, wb.sheet(0));
    ASSERT_TRUE(v.is_number()) << formula;
    EXPECT_EQ(v.as_number(), 12.0) << formula;
  }
}

TEST(BuiltinsMath4GcdBlankScalar, BlankRefWithZeroKeepsZeroResult) {
  Workbook wb = Workbook::create();
  for (const char* formula : {"=GCD(0,A1)", "=GCD(A1,0)"}) {
    const Value v = EvalSourceIn(formula, wb, wb.sheet(0));
    ASSERT_TRUE(v.is_number()) << formula;
    EXPECT_EQ(v.as_number(), 0.0) << formula;
  }
}

TEST(BuiltinsMath4GcdBlankScalar, RangeAndBlankScalarKeepRangeResult) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(6.0));
  wb.sheet(0).set_cell_value(1, 0, Value::number(9.0));
  for (const char* formula : {"=GCD(A1:A2,C1)", "=GCD(C1,A1:A2)"}) {
    const Value v = EvalSourceIn(formula, wb, wb.sheet(0));
    ASSERT_TRUE(v.is_number()) << formula;
    EXPECT_EQ(v.as_number(), 3.0) << formula;
  }
}

TEST(BuiltinsMath4GcdBlankScalar, BooleanArgumentsStillYieldValueError) {
  const Value literal = EvalSource("=GCD(TRUE,2)");
  ASSERT_TRUE(literal.is_error());
  EXPECT_EQ(literal.as_error(), ErrorCode::Value);

  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::boolean(true));
  const Value reference = EvalSourceIn("=GCD(A1,2)", wb, wb.sheet(0));
  ASSERT_TRUE(reference.is_error());
  EXPECT_EQ(reference.as_error(), ErrorCode::Value);
}

TEST(BuiltinsMath4GcdBlankScalar, AllBlankRangeYieldsZero) {
  Workbook wb = Workbook::create();
  const Value v = EvalSourceIn("=GCD(A1:C1)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 0.0);
}

TEST(BuiltinsMath4GcdBlankScalar, OneCellReferenceReadsAsBlankScalarRef) {
  Workbook wb = Workbook::create();
  for (const char* fn : {"GCD", "LCM", "MULTINOMIAL"}) {
    for (const char* ref : {"A99:A99", "IF(TRUE,A99)", "INDEX(A99:A99,1)"}) {
      const std::string alone = std::string("=") + fn + "(" + ref + ")";
      const Value a = EvalSourceIn(alone.c_str(), wb, wb.sheet(0));
      ASSERT_TRUE(a.is_error()) << alone;
      EXPECT_EQ(a.as_error(), ErrorCode::Value) << alone;
      const std::string mixed = std::string("=") + fn + "(" + ref + ",2)";
      const Value m = EvalSourceIn(mixed.c_str(), wb, wb.sheet(0));
      ASSERT_TRUE(m.is_number()) << mixed;
      EXPECT_EQ(m.as_number(), std::string(fn) == "MULTINOMIAL" ? 1.0 : 2.0) << mixed;
    }
  }
}

TEST(BuiltinsMath4GcdBlankScalar, LiteralZerosStillYieldZero) {
  // Direct numeric literals are not blank; the policy must not fire.
  const Value v = EvalSource("=GCD(0,0,0)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 0.0);
}

TEST(BuiltinsMath4GcdBlankScalar, BasicSanityTwelveAndEighteen) {
  const Value v = EvalSource("=GCD(12,18)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 6.0);
}

TEST(BuiltinsMath4GcdBlankScalar, LiteralEmptySlotYieldsNA) {
  const Value v = EvalSource("=GCD(,5)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::NA);
}

// ---------------------------------------------------------------------------
// LCM
// ---------------------------------------------------------------------------

TEST(BuiltinsMath4Lcm, TwoArgs) {
  const Value v = EvalSource("=LCM(4, 6)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 12.0);
}

TEST(BuiltinsMath4Lcm, ThreeArgs) {
  // lcm(2, 3, 4) = 12.
  const Value v = EvalSource("=LCM(2, 3, 4)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 12.0);
}

TEST(BuiltinsMath4Lcm, AnyZeroIsZero) {
  // Excel quirk: a zero argument forces the whole LCM to 0.
  const Value v = EvalSource("=LCM(4, 0, 6)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 0.0);
}

TEST(BuiltinsMath4Lcm, NegativeYieldsNum) {
  const Value v = EvalSource("=LCM(4, -6)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(BuiltinsMath4Lcm, FractionalTruncates) {
  // 4.9 -> 4, 6.1 -> 6, lcm = 12.
  const Value v = EvalSource("=LCM(4.9, 6.1)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 12.0);
}

// ---------------------------------------------------------------------------
// LCM blank-scalar policy (symmetric to GCD)
// ---------------------------------------------------------------------------

TEST(BuiltinsMath4LcmBlankScalar, AllBlankRefsYieldValueError) {
  Workbook wb = Workbook::create();
  const Value v = EvalSourceIn("=LCM(A1,B1,C1)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsMath4LcmBlankScalar, BlankRefIsIgnoredWhenMixedWithLiteral) {
  Workbook wb = Workbook::create();
  for (const char* formula : {"=LCM(10,A1)", "=LCM(A1,10)"}) {
    const Value v = EvalSourceIn(formula, wb, wb.sheet(0));
    ASSERT_TRUE(v.is_number()) << formula;
    EXPECT_EQ(v.as_number(), 10.0) << formula;
  }
}

TEST(BuiltinsMath4LcmBlankScalar, BlankRefIsIgnoredWhenMixedWithNumericRef) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(6.0));
  for (const char* formula : {"=LCM(A1,B1)", "=LCM(B1,A1)"}) {
    const Value v = EvalSourceIn(formula, wb, wb.sheet(0));
    ASSERT_TRUE(v.is_number()) << formula;
    EXPECT_EQ(v.as_number(), 6.0) << formula;
  }
}

TEST(BuiltinsMath4LcmBlankScalar, BlankRefWithZeroKeepsZeroResult) {
  Workbook wb = Workbook::create();
  for (const char* formula : {"=LCM(0,A1)", "=LCM(A1,0)"}) {
    const Value v = EvalSourceIn(formula, wb, wb.sheet(0));
    ASSERT_TRUE(v.is_number()) << formula;
    EXPECT_EQ(v.as_number(), 0.0) << formula;
  }
}

TEST(BuiltinsMath4LcmBlankScalar, RangeAndBlankScalarKeepRangeResult) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(2.0));
  wb.sheet(0).set_cell_value(1, 0, Value::number(3.0));
  for (const char* formula : {"=LCM(A1:A2,C1)", "=LCM(C1,A1:A2)"}) {
    const Value v = EvalSourceIn(formula, wb, wb.sheet(0));
    ASSERT_TRUE(v.is_number()) << formula;
    EXPECT_EQ(v.as_number(), 6.0) << formula;
  }
}

TEST(BuiltinsMath4LcmBlankScalar, BooleanArgumentsStillYieldValueError) {
  const Value literal = EvalSource("=LCM(TRUE,2)");
  ASSERT_TRUE(literal.is_error());
  EXPECT_EQ(literal.as_error(), ErrorCode::Value);

  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::boolean(true));
  const Value reference = EvalSourceIn("=LCM(A1,2)", wb, wb.sheet(0));
  ASSERT_TRUE(reference.is_error());
  EXPECT_EQ(reference.as_error(), ErrorCode::Value);
}

TEST(BuiltinsMath4LcmBlankScalar, AllBlankRangeYieldsZero) {
  Workbook wb = Workbook::create();
  const Value v = EvalSourceIn("=LCM(A1:C1)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 0.0);
}

TEST(BuiltinsMath4LcmBlankScalar, TheBlankCellsOfAWholeColumnCount) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(4.0));
  wb.sheet(0).set_cell_value(1, 0, Value::number(6.0));
  for (const char* src : {"=LCM(A:A)", "=LCM(A1:A3)", "=LCM(B:B)", "=GCD(B:B)", "=LCM(3:3)"}) {
    EXPECT_EQ(EvalSourceIn(src, wb, wb.sheet(0)), Value::number(0.0)) << src;
  }
  EXPECT_EQ(EvalSourceIn("=GCD(A:A)", wb, wb.sheet(0)), Value::number(2.0));
  EXPECT_EQ(EvalSourceIn("=LCM(A1:A2)", wb, wb.sheet(0)), Value::number(12.0));
}

TEST(BuiltinsMath4LcmBlankScalar, LiteralZerosStillYieldZero) {
  // LCM with any zero argument is zero by Excel's quirk; literal zeros
  // are not blank, so the policy must not fire.
  const Value v = EvalSource("=LCM(0,0,0)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 0.0);
}

TEST(BuiltinsMath4LcmBlankScalar, BasicSanityFourAndSix) {
  const Value v = EvalSource("=LCM(4,6)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 12.0);
}

TEST(BuiltinsMath4LcmBlankScalar, LiteralEmptySlotYieldsNA) {
  const Value v = EvalSource("=LCM(,5)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::NA);
}

// ---------------------------------------------------------------------------
// ARABIC
// ---------------------------------------------------------------------------

TEST(BuiltinsMath4Arabic, SubtractiveForm) {
  const Value v = EvalSource("=ARABIC(\"MCMXCIX\")");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 1999.0);
}

TEST(BuiltinsMath4Arabic, AdditiveForm) {
  // MDCCCCLXXXXVIIII = 1 + 9 + 90 + 900 + 1000 but with additive digits.
  // = 1000 + 500 + 400 + 80 + 19 (additive) = 1999.
  // Additive: MDCCCCLXXXXVIIII = 1000+500+100+100+100+100+50+10+10+10+10+5+1+1+1+1 = 1999.
  const Value v = EvalSource("=ARABIC(\"MDCCCCLXXXXVIIII\")");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 1999.0);
}

TEST(BuiltinsMath4Arabic, EmptyIsZero) {
  const Value v = EvalSource("=ARABIC(\"\")");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 0.0);
}

TEST(BuiltinsMath4Arabic, WhitespaceIsZero) {
  const Value v = EvalSource("=ARABIC(\"   \")");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 0.0);
}

TEST(BuiltinsMath4Arabic, NegativePrefixAllowed) {
  const Value v = EvalSource("=ARABIC(\"-MCM\")");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), -1900.0);
}

TEST(BuiltinsMath4Arabic, InvalidCharYieldsValue) {
  const Value v = EvalSource("=ARABIC(\"FOO\")");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsMath4Arabic, LowercaseAccepted) {
  const Value v = EvalSource("=ARABIC(\"xiv\")");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 14.0);
}

// ---------------------------------------------------------------------------
// ROMAN
// ---------------------------------------------------------------------------

TEST(BuiltinsMath4Roman, ClassicForm) {
  const Value v = EvalSource("=ROMAN(1999)");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "MCMXCIX");
}

TEST(BuiltinsMath4Roman, ZeroIsEmpty) {
  const Value v = EvalSource("=ROMAN(0)");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "");
}

TEST(BuiltinsMath4Roman, FourIsIV) {
  const Value v = EvalSource("=ROMAN(4)");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "IV");
}

TEST(BuiltinsMath4Roman, FortyNineIsXLIX) {
  const Value v = EvalSource("=ROMAN(49)");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "XLIX");
}

TEST(BuiltinsMath4Roman, OutOfRangeNegativeYieldsValue) {
  const Value v = EvalSource("=ROMAN(-1)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsMath4Roman, OutOfRangeAboveYieldsValue) {
  const Value v = EvalSource("=ROMAN(4000)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsMath4Roman, FormSimplifiedIs1999Mim) {
  // Documented Excel example: ROMAN(1999, 4) = "MIM".
  const Value v = EvalSource("=ROMAN(1999, 4)");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "MIM");
}

TEST(BuiltinsMath4Roman, NinetyNineFormTwoIsIC) {
  // Mac Excel 365 places IC in form 2 (not 4 as the Microsoft 499/1999
  // examples might imply). Oracle fixtures confirm ROMAN(99,2) = "IC".
  const Value v = EvalSource("=ROMAN(99, 2)");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "IC");
}

TEST(BuiltinsMath4Roman, NinetyNineFormOneIsVCIV) {
  // Form 1 only enables V-subtracted pairs (VC=95), so 99 = 95+4 = VC+IV.
  const Value v = EvalSource("=ROMAN(99, 1)");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "VCIV");
}

TEST(BuiltinsMath4Roman, NinetyNineClassicIsXCIX) {
  const Value v = EvalSource("=ROMAN(99, 0)");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "XCIX");
}

// ---------------------------------------------------------------------------
// BASE
// ---------------------------------------------------------------------------

TEST(BuiltinsMath4Base, BinaryOfSeven) {
  const Value v = EvalSource("=BASE(7, 2)");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "111");
}

TEST(BuiltinsMath4Base, HexOfFifteen) {
  const Value v = EvalSource("=BASE(15, 16)");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "F");
}

TEST(BuiltinsMath4Base, Base36) {
  // 35 in base 36 is "Z".
  const Value v = EvalSource("=BASE(35, 36)");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "Z");
}

TEST(BuiltinsMath4Base, MinLenPads) {
  const Value v = EvalSource("=BASE(7, 2, 8)");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "00000111");
}

TEST(BuiltinsMath4Base, ZeroIsZero) {
  const Value v = EvalSource("=BASE(0, 2)");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "0");
}

TEST(BuiltinsMath4Base, NegativeYieldsNum) {
  const Value v = EvalSource("=BASE(-1, 2)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(BuiltinsMath4Base, BadRadixYieldsNum) {
  const Value v = EvalSource("=BASE(5, 1)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

// ---------------------------------------------------------------------------
// DECIMAL
// ---------------------------------------------------------------------------

TEST(BuiltinsMath4Decimal, BinaryOfSeven) {
  const Value v = EvalSource("=DECIMAL(\"111\", 2)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 7.0);
}

TEST(BuiltinsMath4Decimal, HexOfFF) {
  const Value v = EvalSource("=DECIMAL(\"FF\", 16)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 255.0);
}

TEST(BuiltinsMath4Decimal, LowercaseAccepted) {
  const Value v = EvalSource("=DECIMAL(\"ff\", 16)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 255.0);
}

TEST(BuiltinsMath4Decimal, EmptyIsZero) {
  // Mac Excel 365: DECIMAL("", 10) -> 0 (empty input yields zero).
  const Value v = EvalSource("=DECIMAL(\"\", 10)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 0.0);
}

TEST(BuiltinsMath4Decimal, WhitespaceIsZero) {
  // Whitespace-only input trims to empty, which also yields 0.
  const Value v = EvalSource("=DECIMAL(\"   \", 10)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 0.0);
}

TEST(BuiltinsMath4Decimal, BadDigitYieldsNum) {
  const Value v = EvalSource("=DECIMAL(\"2\", 2)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(BuiltinsMath4Decimal, BadRadixYieldsNum) {
  const Value v = EvalSource("=DECIMAL(\"10\", 1)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(BuiltinsMath4Decimal, RoundTripWithBase) {
  // DECIMAL(BASE(n, r), r) = n.
  const Value v = EvalSource("=DECIMAL(BASE(255, 16), 16)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 255.0);
}

// ---------------------------------------------------------------------------
// CEILING.PRECISE
// ---------------------------------------------------------------------------

TEST(BuiltinsMath4CeilingPrecise, PositiveDefault) {
  const Value v = EvalSource("=CEILING.PRECISE(4.3)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 5.0);
}

TEST(BuiltinsMath4CeilingPrecise, NegativeTowardPlusInf) {
  // Always rounds toward +infinity, so -4.3 -> -4 (not -5).
  const Value v = EvalSource("=CEILING.PRECISE(-4.3)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), -4.0);
}

TEST(BuiltinsMath4CeilingPrecise, NegativeSigIgnored) {
  // Negative sig is treated as |sig|; result matches the positive case.
  const Value v = EvalSource("=CEILING.PRECISE(-4.3, -2)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), -4.0);
}

TEST(BuiltinsMath4CeilingPrecise, SigZeroIsZero) {
  const Value v = EvalSource("=CEILING.PRECISE(4.3, 0)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 0.0);
}

TEST(BuiltinsMath4CeilingPrecise, DecimalExactMultipleIsNotRoundedPastIt) {
  const Value v = EvalSource("=CEILING.PRECISE(7.1, 0.1)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 7.1000000000000005);
}

// ---------------------------------------------------------------------------
// FLOOR.PRECISE
// ---------------------------------------------------------------------------

TEST(BuiltinsMath4FloorPrecise, PositiveDefault) {
  const Value v = EvalSource("=FLOOR.PRECISE(4.7)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 4.0);
}

TEST(BuiltinsMath4FloorPrecise, NegativeTowardMinusInf) {
  const Value v = EvalSource("=FLOOR.PRECISE(-4.3)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), -5.0);
}

TEST(BuiltinsMath4FloorPrecise, NegativeSigIgnored) {
  // Negative sig is treated as |sig|.
  const Value v = EvalSource("=FLOOR.PRECISE(4.7, -2)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 4.0);
}

TEST(BuiltinsMath4FloorPrecise, SigZeroIsZero) {
  const Value v = EvalSource("=FLOOR.PRECISE(4.7, 0)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 0.0);
}

TEST(BuiltinsMath4FloorPrecise, DecimalExactMultipleIsNotRoundedBelowIt) {
  const Value v = EvalSource("=FLOOR.PRECISE(7.1, 0.1)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 7.1000000000000005);
}

// ---------------------------------------------------------------------------
// ISO.CEILING
// ---------------------------------------------------------------------------

TEST(BuiltinsMath4IsoCeiling, MatchesCeilingPrecise) {
  const Value a = EvalSource("=ISO.CEILING(4.3, 2)");
  const Value b = EvalSource("=CEILING.PRECISE(4.3, 2)");
  ASSERT_TRUE(a.is_number());
  ASSERT_TRUE(b.is_number());
  EXPECT_EQ(a.as_number(), b.as_number());
}

TEST(BuiltinsMath4IsoCeiling, NegativeMatchesCeilingPrecise) {
  const Value a = EvalSource("=ISO.CEILING(-4.3)");
  const Value b = EvalSource("=CEILING.PRECISE(-4.3)");
  ASSERT_TRUE(a.is_number());
  ASSERT_TRUE(b.is_number());
  EXPECT_EQ(a.as_number(), b.as_number());
}

// ---------------------------------------------------------------------------
// SQRTPI
// ---------------------------------------------------------------------------

TEST(BuiltinsMath4SqrtPi, OneIsSqrtPi) {
  const Value v = EvalSource("=SQRTPI(1)");
  ASSERT_TRUE(v.is_number());
  EXPECT_NEAR(v.as_number(), std::sqrt(kPi), 1e-12);
}

TEST(BuiltinsMath4SqrtPi, ZeroIsZero) {
  const Value v = EvalSource("=SQRTPI(0)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 0.0);
}

TEST(BuiltinsMath4SqrtPi, FourMatches2SqrtPi) {
  const Value v = EvalSource("=SQRTPI(4)");
  ASSERT_TRUE(v.is_number());
  EXPECT_NEAR(v.as_number(), 2.0 * std::sqrt(kPi), 1e-12);
}

TEST(BuiltinsMath4SqrtPi, NegativeYieldsNum) {
  const Value v = EvalSource("=SQRTPI(-1)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

// ---------------------------------------------------------------------------
// Registration sanity: every new name must be reachable via the registry.
// ---------------------------------------------------------------------------

TEST(BuiltinsMath4Registration, AllNamesRegistered) {
  const FunctionRegistry& reg = default_registry();
  for (const char* name : {"FACT", "FACTDOUBLE", "COMBIN", "COMBINA", "MULTINOMIAL", "GCD", "LCM", "ARABIC", "ROMAN",
                           "BASE", "DECIMAL", "CEILING.PRECISE", "FLOOR.PRECISE", "ISO.CEILING", "SQRTPI"}) {
    EXPECT_NE(reg.lookup(name), nullptr) << "not registered: " << name;
  }
}

// FACT snaps up within 2^-22: 10.9999997616 is inside, 10.999999761 is not.
TEST(BuiltinsMath4Fact, NearIntegerSnapBoundary) {
  const Value inside = EvalSource("=FACT(10.9999997616)");
  ASSERT_TRUE(inside.is_number());
  EXPECT_EQ(inside.as_number(), 39916800.0);
  const Value outside = EvalSource("=FACT(10.999999761)");
  ASSERT_TRUE(outside.is_number());
  EXPECT_EQ(outside.as_number(), 3628800.0);
}

TEST(BuiltinsMath4Fact, NegativeRawValueIsNumBeforeSnap) {
  const Value v = EvalSource("=FACT(-0.0000001)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

// A char subtracts when it is smaller than the largest value to its right.
TEST(BuiltinsMath4Arabic, SubtractsAgainstLargestValueToTheRight) {
  const struct {
    const char* src;
    double expected;
  } cases[] = {
      {"=ARABIC(\"IIM\")", 998.0}, {"=ARABIC(\"IM\")", 999.0}, {"=ARABIC(\"IIX\")", 8.0},
      {"=ARABIC(\"IIC\")", 98.0},  {"=ARABIC(\"XXC\")", 80.0}, {"=ARABIC(\"VX\")", 5.0},
  };
  for (const auto& c : cases) {
    const Value v = EvalSource(c.src);
    ASSERT_TRUE(v.is_number()) << c.src;
    EXPECT_EQ(v.as_number(), c.expected) << c.src;
  }
}

// A boolean read from a range cell is #VALUE! for GCD / LCM / MULTINOMIAL.
TEST(BuiltinsMath4BoolRangeCell, GcdLcmMultinomialAreValue) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::boolean(true));
  wb.sheet(0).set_cell_value(1, 0, Value::number(2.0));
  for (const char* formula : {"=GCD(A1:A2)", "=LCM(A1:A2)", "=MULTINOMIAL(A1:A2)"}) {
    const Value v = EvalSourceIn(formula, wb, wb.sheet(0));
    ASSERT_TRUE(v.is_error()) << formula;
    EXPECT_EQ(v.as_error(), ErrorCode::Value) << formula;
  }
}

// Excel builds FACT as a backward product and COSH / SINH / TANH from EXP;
// the expected values are Mac Excel 365 results, compared bit for bit.
TEST(BuiltinsMath4ExcelBits, FactBackwardProduct) {
  struct Case {
    const char* formula;
    double expected;
  };
  const Case cases[] = {
      {"=FACT(25)", 1.5511210043330984e+25},  {"=FACT(26)", 4.032914611266057e+26},
      {"=FACT(28)", 3.048883446117138e+29},   {"=FACT(30)", 2.652528598121911e+32},
      {"=FACT(32)", 2.6313083693369355e+35},  {"=FACT(34)", 2.952327990396041e+38},
      {"=FACT(100)", 9.332621544394418e+157}, {"=FACT(170)", 7.257415615308004e+306},
  };
  for (const Case& c : cases) {
    const Value v = EvalSource(c.formula);
    ASSERT_TRUE(v.is_number()) << c.formula;
    EXPECT_EQ(v.as_number(), c.expected) << c.formula;
  }
}

TEST(BuiltinsMath4ExcelBits, HyperbolicFromExp) {
  struct Case {
    const char* formula;
    double expected;
  };
  const Case cases[] = {
      {"=SINH(1.0)", 1.1752011936438014},
      {"=COSH(1.0)", 1.5430806348152437},
      {"=TANH(1.0)", 0.7615941559557649},
      {"=COTH(1.0)", 1.3130352854993315},
      {"=SINH(-1.0)", -1.1752011936438014},
      {"=COSH(-1.0)", 1.5430806348152437},
      {"=TANH(-1.0)", -0.7615941559557649},
      {"=COTH(-1.0)", -1.3130352854993315},
      {"=SINH(2.0)", 3.626860407847019},
      {"=COSH(2.0)", 3.7621956910836314},
      {"=TANH(2.0)", 0.964027580075817},
      {"=COTH(2.0)", 1.037314720727548},
      {"=SINH(-3.5)", -16.542627287634996},
      {"=COSH(-3.5)", 16.572824671057315},
      {"=TANH(-3.5)", -0.9981778976111987},
      {"=COTH(-3.5)", -1.0018254285064434},
      {"=SINH(10.0)", 11013.232874703393},
      {"=COSH(10.0)", 11013.232920103324},
      {"=TANH(10.0)", 0.9999999958776926},
      {"=COTH(10.0)", 1.0000000041223074},
      {"=SINH(-10.0)", -11013.232874703393},
      {"=COSH(-10.0)", 11013.232920103324},
      {"=TANH(-10.0)", -0.9999999958776926},
      {"=COTH(-10.0)", -1.0000000041223074},
      {"=SINH(20.0)", 242582597.70489514},
      {"=COSH(20.0)", 242582597.70489514},
      {"=TANH(20.0)", 1.0},
      {"=COTH(20.0)", 1.0},
      {"=SINH(50.0)", 2.592352764293536e+21},
      {"=COSH(50.0)", 2.592352764293536e+21},
      {"=TANH(50.0)", 1.0},
      {"=COTH(50.0)", 1.0},
      {"=SINH(400.0)", 2.610734844882072e+173},
      {"=COSH(400.0)", 2.610734844882072e+173},
      {"=TANH(400.0)", 1.0},
      {"=COTH(400.0)", 1.0},
      {"=COSH(0.0625)", 1.0019537608656677},
      {"=COSH(0.5)", 1.1276259652063807},
      {"=COSH(0.75)", 1.2946832846768448},
  };
  for (const Case& c : cases) {
    const Value v = EvalSource(c.formula);
    ASSERT_TRUE(v.is_number()) << c.formula;
    EXPECT_EQ(v.as_number(), c.expected) << c.formula;
  }
}

TEST(BuiltinsMath4ExcelBits, HyperbolicSmallArgumentAndLimits) {
  struct Case {
    const char* formula;
    double expected;
  };
  const Case cases[] = {
      {"=SINH(0.000244140625)", 0.00024414062742531917},
      {"=TANH(0.000244140625)", 0.00024414062014936164},
      {"=COTH(0.000244140625)", 4096.000081380209},
      {"=SINH(0.001953125)", 0.0019531262417636698},
      {"=TANH(0.001953125)", 0.0019531225164769238},
      {"=COTH(0.001953125)", 512.0006510415011},
      {"=SINH(0.024658203125)", 0.02466070200977021},
      {"=TANH(0.024658203125)", 0.024653206722571572},
      {"=COTH(0.024658203125)", 40.56267451343101},
      {"=SINH(0.097900390625)", 0.09805685308192569},
      {"=TANH(0.097900390625)", 0.09758881011591694},
      {"=COTH(0.097900390625)", 10.24707647129},
      {"=SINH(0.219970703125)", 0.22174895768406133},
      {"=TANH(0.219970703125)", 0.21649013788048757},
      {"=COTH(0.219970703125)", 4.619148058153326},
      {"=SINH(0.366455078125)", 0.3747121596108565},
      {"=TANH(0.366455078125)", 0.35088712237028996},
      {"=COTH(0.366455078125)", 2.849919350829591},
      {"=SINH(0.488525390625)", 0.5081902598950909},
      {"=TANH(0.488525390625)", 0.45304527016762375},
      {"=COTH(0.488525390625)", 2.207284935631282},
      {"=SINH(0.9267578125)", 1.0652350634533054},
      {"=TANH(0.9267578125)", 0.7290786989488188},
      {"=COTH(0.9267578125)", 1.3715940425111772},
      {"=SINH(0.998779296875)", 1.1733184254161775},
      {"=TANH(0.998779296875)", 0.7610810151624962},
      {"=COTH(0.998779296875)", 1.3139205683464499},
      {"=SINH(0.999755859375)", 1.174824499993175},
      {"=TANH(0.999755859375)", 0.761491604091466},
      {"=COTH(0.999755859375)", 1.3132121150476739},
      {"=TANH(354)", 1.0},
      {"=TANH(710)", 1.0},
      {"=TANH(-1000)", -1.0},
      {"=COTH(-710)", -1.0},
      {"=SINH(1E-300)", 1e-300},
      {"=TANH(1E-300)", 1e-300},
      {"=COTH(1E-300)", 9.999999999999999e+299},
  };
  for (const Case& c : cases) {
    const Value v = EvalSource(c.formula);
    ASSERT_TRUE(v.is_number()) << c.formula;
    EXPECT_EQ(v.as_number(), c.expected) << c.formula;
  }
  for (const char* f : {"=SINH(710)", "=SINH(-710)", "=COSH(710)"}) {
    const Value v = EvalSource(f);
    ASSERT_TRUE(v.is_error()) << f;
    EXPECT_EQ(v.as_error(), ErrorCode::Num) << f;
  }
}

TEST(CombinatoricsRanges, MatchesExcelValues) {
  struct Case {
    const char* formula;
    double expected;
  };
  const Case cases[] = {
      {"=COMBIN(10,3)", 120.0},
      {"=COMBINA(10,3)", 220.0},
      {"=PERMUT(10,3)", 720.0},
      {"=PERMUTATIONA(10,3)", 1000.0},
      {"=COMBIN(50,25)", 126410606437751.98},
      {"=COMBINA(50,25)", 3.5059031427432595e+19},
      {"=PERMUT(50,25)", 1.9607814681608194e+39},
      {"=PERMUTATIONA(50,25)", 2.9802322387695315e+42},
      {"=COMBIN(100,50)", 1.0089134454556413e+29},
      {"=COMBINA(100,50)", 1.3419107273154626e+40},
      {"=PERMUT(100,50)", 3.0685187562549655e+93},
      {"=PERMUTATIONA(100,50)", 1.0000000000000002e+100},
      {"=COMBIN(1029,514)", 1.4298206864989032e+308},
      {"=COMBIN(60,30)", 1.1826458156486144e+17},
      {"=COMBINA(60,30)", 4.4875531633772e+23},
      {"=PERMUT(60,30)", 3.137001847457161e+49},
      {"=PERMUTATIONA(60,30)", 2.2107391972073335e+53},
      {"=COMBIN(170,85)", 9.144841845131565e+49},
      {"=COMBINA(170,85)", 1.0926446010344746e+69},
      {"=PERMUT(170,85)", 2.5761971587279537e+178},
      {"=PERMUTATIONA(170,85)", 3.8739884106085687e+189},
      {"=COMBINA(5,7)", 330.0},
      {"=PERMUTATIONA(5,7)", 78125.0},
      {"=COMBIN(10.9,3.9)", 120.0},
      {"=COMBINA(10.9,3.9)", 220.0},
      {"=PERMUT(10.9,3.9)", 720.0},
      {"=PERMUTATIONA(10.9,3.9)", 1000.0},
  };
  for (const Case& c : cases) {
    const Value v = EvalSource(c.formula);
    ASSERT_TRUE(v.is_number()) << c.formula;
    EXPECT_EQ(v.as_number(), c.expected) << c.formula;
  }
}

TEST(CombinatoricsRanges, OutOfRangeIsNum) {
  for (const char* formula :
       {"=COMBINA(1029,514)",     "=PERMUT(1029,514)",     "=PERMUTATIONA(1029,514)",  "=COMBIN(1030,515)",
        "=COMBINA(1030,515)",     "=PERMUT(1030,515)",     "=PERMUTATIONA(1030,515)",  "=COMBIN(2000,1000)",
        "=COMBINA(2000,1000)",    "=PERMUT(2000,1000)",    "=PERMUTATIONA(2000,1000)", "=COMBIN(5,7)",
        "=PERMUT(5,7)",           "=COMBIN(-1,0)",         "=COMBINA(-1,0)",           "=PERMUT(-1,0)",
        "=PERMUTATIONA(-1,0)",    "=COMBIN(1E+15,2)",      "=COMBINA(1E+15,2)",        "=PERMUT(1E+15,2)",
        "=PERMUTATIONA(1E+15,2)", "=COMBIN(1E+15,3)",      "=COMBINA(1E+15,3)",        "=PERMUT(1E+15,3)",
        "=PERMUTATIONA(1E+15,3)", "=COMBIN(1E+16,1)",      "=COMBINA(1E+16,1)",        "=PERMUT(1E+16,1)",
        "=PERMUTATIONA(1E+16,1)", "=COMBIN(2147483647,0)", "=COMBINA(2147483646,2)"}) {
    const Value v = EvalSource(formula);
    ASSERT_TRUE(v.is_error()) << formula;
    EXPECT_EQ(v.as_error(), ErrorCode::Num) << formula;
  }
}

TEST(BuiltinsPreciseRounding, OmittedSignificanceIsOne) {
  EXPECT_EQ(formulon::test::EvalSource("=CEILING.PRECISE(4.3,)").as_number(), 5.0);
  EXPECT_EQ(formulon::test::EvalSource("=ISO.CEILING(4.3,)").as_number(), 5.0);
  EXPECT_EQ(formulon::test::EvalSource("=FLOOR.PRECISE(4.3,)").as_number(), 4.0);
}

TEST(BuiltinsDecimal, TextLengthIsJudgedBeforeTheRadix) {
  const Value too_long = EvalSource("=DECIMAL(REPT(\"1\",256),99)");
  ASSERT_TRUE(too_long.is_error());
  EXPECT_EQ(too_long.as_error(), ErrorCode::Value);
  const Value radix = EvalSource("=DECIMAL(\"9\",99)");
  ASSERT_TRUE(radix.is_error());
  EXPECT_EQ(radix.as_error(), ErrorCode::Num);
}

}  // namespace
}  // namespace eval
}  // namespace formulon
