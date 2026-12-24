//
// End-to-end tests for Excel's hypothesis-test / probability family:
// T.TEST (TTEST), F.TEST (FTEST), CHISQ.TEST (CHITEST), Z.TEST (ZTEST),
// PROB. All nine names ride the tree walker's lazy-dispatch table
// because their array arguments carry shape information (paired T.TEST
// / CHISQ.TEST / PROB require matching `(rows, cols)`; the others
// collect each array independently but still need to see a range/Ref
// rather than a flattened `Value`).
//
// Reference values are cross-checked against scipy.stats where the
// closed-form p-value is not trivial.

#include <cmath>
#include <cstdint>
#include <iterator>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "eval/eval_context.h"
#include "eval/eval_state.h"
#include "eval/function_registry.h"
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

// ---------------------------------------------------------------------------
// Registry pin
// ---------------------------------------------------------------------------

TEST(BuiltinsHypothesisRegistry, AllNamesRegistered) {
  // Every hypothesis / probability name routes through the lazy-dispatch
  // table in tree_walker.cpp. Confirm each canonical and each legacy
  // spelling is reachable by round-tripping a trivial formula through the
  // evaluator — an unregistered name would surface as `#NAME?`.
  struct NameCheck {
    const char* formula;
    bool expect_number;
  };
  const NameCheck checks[] = {
      {"=T.TEST({1,2,3,4,5}, {6,7,8,9,10}, 2, 2)", true},
      {"=TTEST({1,2,3,4,5}, {6,7,8,9,10}, 2, 2)", true},
      {"=F.TEST({1,2,3,4,5}, {2,3,4,5,6})", true},
      {"=FTEST({1,2,3,4,5}, {2,3,4,5,6})", true},
      {"=CHISQ.TEST({58,11;35,25}, {45.35,23.65;47.65,24.85})", true},
      {"=CHITEST({58,11;35,25}, {45.35,23.65;47.65,24.85})", true},
      {"=Z.TEST({3,6,7,8,6,5,4,2,1,9}, 4)", true},
      {"=ZTEST({3,6,7,8,6,5,4,2,1,9}, 4)", true},
      {"=PROB({1,2,3,4}, {0.1,0.2,0.3,0.4}, 2)", true},
  };
  for (const auto& c : checks) {
    const Value v = EvalSource(c.formula);
    ASSERT_FALSE(v.is_error() && v.as_error() == ErrorCode::Name) << "unregistered: " << c.formula;
    if (c.expect_number) {
      EXPECT_TRUE(v.is_number()) << "not a number: " << c.formula;
    }
  }
}

// ---------------------------------------------------------------------------
// T.TEST
// ---------------------------------------------------------------------------

TEST(HypothesisTTest, PairedConstantDifferenceIsDiv0) {
  // Differences are all -1 so the within-pair variance is exactly 0 and
  // the statistic is 0/0. Excel reports this as #DIV/0!.
  const Value v = EvalSource("=T.TEST({1,2,3,4,5}, {2,3,4,5,6}, 2, 1)");
  ASSERT_TRUE(v.is_error()) << "kind=" << static_cast<int>(v.kind());
  EXPECT_EQ(v.as_error(), ErrorCode::Div0);
}

TEST(HypothesisTTest, PairedValidTwoTailed) {
  // Paired two-tailed, differences d = (a - b) = {-2, -2, -3, 0, 1}.
  // mean_d = -1.2, s_d² = 2.7, t = -1.2 / sqrt(2.7/5) ~= -1.633..., df=4.
  // Reference computed via the regularized incomplete beta:
  //   y = df/(df + t²) = 4 / 6.666... ~= 0.6
  //   p = I(2, 0.5, y) ~= 0.177807808...
  const Value v = EvalSource("=T.TEST({1,2,3,4,5}, {3,4,6,4,4}, 2, 1)");
  ASSERT_TRUE(v.is_number()) << "kind=" << static_cast<int>(v.kind());
  EXPECT_NEAR(v.as_number(), 0.17780780836, 1e-6);
}

TEST(HypothesisTTest, EqualVarianceTwoTailed) {
  // m1=3, m2=8, v1=v2=2.5, sp²=2.5, t = -5/sqrt(2.5*(1/5+1/5)) = -5.
  // df = 8. scipy: 2 * (1 - t(8).cdf(5)) ~= 0.001052826...
  const Value v = EvalSource("=T.TEST({1,2,3,4,5}, {6,7,8,9,10}, 2, 2)");
  ASSERT_TRUE(v.is_number());
  EXPECT_NEAR(v.as_number(), 0.00105282581, 1e-6);
}

TEST(HypothesisTTest, EqualVarianceOneTailIsHalfOfTwoTail) {
  const Value one = EvalSource("=T.TEST({1,2,3,4,5}, {6,7,8,9,10}, 1, 2)");
  const Value two = EvalSource("=T.TEST({1,2,3,4,5}, {6,7,8,9,10}, 2, 2)");
  ASSERT_TRUE(one.is_number());
  ASSERT_TRUE(two.is_number());
  EXPECT_NEAR(one.as_number() * 2.0, two.as_number(), 1e-12);
}

// Mac Excel 365: a cell holding the text "1" reads as tails 1.
TEST(HypothesisTTest, NumericTextFlagCoerces) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(1, 1, Value::text("1"));
  const Value v = EvalSourceIn("=T.TEST({1,2,3,4,5}, {6,7,8,9,10}, B2, 2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number()) << v.debug_to_string();
  EXPECT_EQ(v.as_number(), 0.0005264128966832697);
}

TEST(HypothesisTTest, WelchTwoTailed) {
  // Unequal-variance two-sample with m1=6.2, v1=9.7, m2=3, v2=2.5.
  //   t ~= 2.0486, df ~= 5.9334 (Welch-Satterthwaite)
  //   p_two_tailed = 2 * 0.5 * I(df/2, 0.5, df/(df+t²)) ~= 0.086938...
  const Value v = EvalSource("=T.TEST({3,4,5,9,10}, {1,2,3,4,5}, 2, 3)");
  ASSERT_TRUE(v.is_number());
  EXPECT_NEAR(v.as_number(), 0.086938233, 1e-6);
}

TEST(HypothesisTTest, LegacyAliasMatches) {
  // TTEST is identical in every respect to T.TEST; pin the equivalence
  // with a numeric case that cannot trivially collapse to zero.
  const Value a = EvalSource("=TTEST({1,2,3,4,5}, {6,7,8,9,10}, 2, 2)");
  const Value b = EvalSource("=T.TEST({1,2,3,4,5}, {6,7,8,9,10}, 2, 2)");
  ASSERT_TRUE(a.is_number());
  ASSERT_TRUE(b.is_number());
  EXPECT_EQ(a.as_number(), b.as_number());
}

TEST(HypothesisTTest, PairedShapeMismatchIsNA) {
  const Value v = EvalSource("=T.TEST({1,2,3}, {1,2}, 2, 1)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::NA);
}

TEST(HypothesisTTest, BadTypeIsNum) {
  const Value v = EvalSource("=T.TEST({1,2,3}, {4,5,6}, 2, 4)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(HypothesisTTest, BadTailsIsNum) {
  const Value v = EvalSource("=T.TEST({1,2,3}, {4,5,6}, 3, 1)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(HypothesisTTest, HugeTailsIsNumWithoutNarrowing) {
  const Value v = EvalSource("=T.TEST({1,2,3}, {4,5,6}, 1E100, 1)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(HypothesisTTest, HugeTypeIsNumWithoutNarrowing) {
  const Value v = EvalSource("=T.TEST({1,2,3}, {4,5,6}, 2, 1E100)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(HypothesisTTest, TooFewPairsIsDiv0) {
  // Paired with only one pair -> s_d undefined (n < 2) -> #DIV/0!.
  const Value v = EvalSource("=T.TEST({1}, {2}, 2, 1)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Div0);
}

TEST(HypothesisTTest, ArityWrong) {
  const Value v = EvalSource("=T.TEST({1,2,3}, {4,5,6}, 2)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(HypothesisTTest, TailsTruncates) {
  // Excel truncates toward zero before the {1,2} check. 1.9 -> 1.
  const Value a = EvalSource("=T.TEST({1,2,3,4,5}, {6,7,8,9,10}, 1.9, 2)");
  const Value b = EvalSource("=T.TEST({1,2,3,4,5}, {6,7,8,9,10}, 1, 2)");
  ASSERT_TRUE(a.is_number());
  ASSERT_TRUE(b.is_number());
  EXPECT_EQ(a.as_number(), b.as_number());
}

// ---------------------------------------------------------------------------
// F.TEST
// ---------------------------------------------------------------------------

TEST(HypothesisFTest, Basic) {
  // Verified with scipy: var([6,7,9,15,21], ddof=1) = 37.3,
  // var([20,28,31,38,40], ddof=1) = 63.2, F = 37.3/63.2 ~= 0.59019,
  // df1=df2=4, cdf = scipy.stats.f(4,4).cdf(0.59019) ~= 0.324166...,
  // p = 2*min(cdf, 1-cdf) ~= 0.648332...
  const Value v = EvalSource("=F.TEST({6,7,9,15,21}, {20,28,31,38,40})");
  ASSERT_TRUE(v.is_number());
  EXPECT_NEAR(v.as_number(), 0.648333, 1e-4);
}

TEST(HypothesisFTest, LegacyAliasMatches) {
  const Value a = EvalSource("=FTEST({6,7,9,15,21}, {20,28,31,38,40})");
  const Value b = EvalSource("=F.TEST({6,7,9,15,21}, {20,28,31,38,40})");
  ASSERT_TRUE(a.is_number());
  ASSERT_TRUE(b.is_number());
  EXPECT_EQ(a.as_number(), b.as_number());
}

TEST(HypothesisFTest, EqualVariancePEqualsOne) {
  // Two identical distributions (var ratio exactly 1): cdf at 1 is
  // exactly 0.5 for F(df, df), so 2 * min(0.5, 0.5) = 1.
  const Value v = EvalSource("=F.TEST({1,2,3,4,5}, {1,2,3,4,5})");
  ASSERT_TRUE(v.is_number());
  EXPECT_NEAR(v.as_number(), 1.0, 1e-12);
}

TEST(HypothesisFTest, ZeroVarianceIsDiv0) {
  const Value v = EvalSource("=F.TEST({7,7,7,7,7}, {1,2,3,4,5})");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Div0);
}

TEST(HypothesisFTest, TooFewSamplesIsDiv0) {
  const Value v = EvalSource("=F.TEST({1}, {2,3,4,5})");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Div0);
}

TEST(HypothesisFTest, ArityWrong) {
  const Value v = EvalSource("=F.TEST({1,2,3})");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(HypothesisFTest, DifferentShapesAllowed) {
  // Excel does NOT require shape match for F.TEST. Pin the 3-vs-5 case.
  const Value v = EvalSource("=F.TEST({1,2,3}, {20,28,31,38,40})");
  ASSERT_TRUE(v.is_number());
  EXPECT_GE(v.as_number(), 0.0);
  EXPECT_LE(v.as_number(), 1.0);
}

// ---------------------------------------------------------------------------
// CHISQ.TEST
// ---------------------------------------------------------------------------

TEST(HypothesisChisqTest, TwoByTwoTable) {
  // 2x2 contingency table. chi² sum = 15.042... df=1,
  // p = q_gamma(0.5, 7.521...) ~ scipy.stats.chi2.sf(15.042, 1)
  //   ~ 0.0001050...
  const Value v = EvalSource("=CHISQ.TEST({58,11;35,25}, {45.35,23.65;47.65,24.85})");
  ASSERT_TRUE(v.is_number()) << "kind=" << static_cast<int>(v.kind());
  EXPECT_GT(v.as_number(), 0.0);
  EXPECT_LT(v.as_number(), 0.001);
}

TEST(HypothesisChisqTest, LegacyAliasMatches) {
  const Value a = EvalSource("=CHITEST({58,11;35,25}, {45.35,23.65;47.65,24.85})");
  const Value b = EvalSource("=CHISQ.TEST({58,11;35,25}, {45.35,23.65;47.65,24.85})");
  ASSERT_TRUE(a.is_number());
  ASSERT_TRUE(b.is_number());
  EXPECT_EQ(a.as_number(), b.as_number());
}

TEST(HypothesisChisqTest, PerfectMatchIsOne) {
  // actual == expected exactly -> chi² = 0 -> q_gamma(df/2, 0) = 1.
  const Value v = EvalSource("=CHISQ.TEST({10,20;30,40}, {10,20;30,40})");
  ASSERT_TRUE(v.is_number());
  EXPECT_NEAR(v.as_number(), 1.0, 1e-12);
}

TEST(HypothesisChisqTest, ShapeMismatchIsNA) {
  const Value v = EvalSource("=CHISQ.TEST({1,2,3}, {1,2,3,4})");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::NA);
}

TEST(HypothesisChisqTest, NonNumericCellDropsItsPair) {
  // Text in A2 drops the (A2, B2) pair; the remaining pairs agree exactly, so
  // the statistic is 0 and the p-value 1 with the declared 3x1 shape's df.
  Workbook wb = Workbook::create();
  Sheet& s = wb.sheet(0);
  s.set_cell_value(0, 0, Value::number(1.0));
  s.set_cell_value(1, 0, Value::text("x"));
  s.set_cell_value(2, 0, Value::number(3.0));
  s.set_cell_value(0, 1, Value::number(1.0));
  s.set_cell_value(1, 1, Value::number(2.0));
  s.set_cell_value(2, 1, Value::number(3.0));
  const Value v = EvalSourceIn("=CHISQ.TEST(A1:A3, B1:B3)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number()) << "kind=" << static_cast<int>(v.kind());
  EXPECT_EQ(v.as_number(), 1.0);
}

TEST(HypothesisChisqTest, ExpectedZeroIsDiv0) {
  // Mac Excel returns #DIV/0! when any expected count is exactly zero
  // (the chi-squared term divides by zero).
  const Value v = EvalSource("=CHISQ.TEST({1,2,3}, {1,0,3})");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Div0);
}

TEST(HypothesisChisqTest, SinglePairHasNoDegreesOfFreedom) {
  // A 1x1 contingency table gives df = 0; Mac Excel surfaces this as
  // #N/A (degenerate shape, no test to run).
  const Value v = EvalSource("=CHISQ.TEST({5}, {5})");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::NA);
}

TEST(HypothesisChisqTest, OneDimensionalSequenceUsesNMinus1) {
  // 1x3 row: df = n - 1 = 2. actual == expected -> chi² = 0 -> p = 1.
  const Value v = EvalSource("=CHISQ.TEST({10,20,30}, {10,20,30})");
  ASSERT_TRUE(v.is_number());
  EXPECT_NEAR(v.as_number(), 1.0, 1e-12);
}

TEST(HypothesisChisqTest, ArityWrong) {
  const Value v = EvalSource("=CHISQ.TEST({1,2,3})");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

// ---------------------------------------------------------------------------
// Z.TEST
// ---------------------------------------------------------------------------

TEST(HypothesisZTest, SampleSigma) {
  // mean = 5.1, sample var = 6.7666..., sd ~= 2.6013, n = 10.
  //   z = (5.1 - 4) / (2.6013 / sqrt(10)) ~= 1.3372
  //   p = 0.5 * erfc(z/sqrt(2)) ~= 0.090574...
  const Value v = EvalSource("=Z.TEST({3,6,7,8,6,5,4,2,1,9}, 4)");
  ASSERT_TRUE(v.is_number()) << "kind=" << static_cast<int>(v.kind());
  EXPECT_NEAR(v.as_number(), 0.090574197, 1e-6);
}

TEST(HypothesisZTest, MeanSnapsCancellingPairs) {
  // The left-to-right sum leaves 2.2e-8 after the last addition; the snapped mean is exactly 0.
  const Value v = EvalSource(
      "=Z.TEST({20749139.529,77794698.955,71101969.518,30405522.059,49634806.967,"
      "-20749139.529,-77794698.955,-71101969.518,-30405522.059,-49634806.967}, 0, 0.001)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 0.5);
}

TEST(HypothesisZTest, KnownSigma) {
  // With supplied sigma = 2: z = 1.1 / (2/sqrt(10)) ~= 1.7393,
  //   p = 0.5 * erfc(z/sqrt(2)) ~= 0.040995...
  const Value v = EvalSource("=Z.TEST({3,6,7,8,6,5,4,2,1,9}, 4, 2)");
  ASSERT_TRUE(v.is_number());
  EXPECT_NEAR(v.as_number(), 0.040995160, 1e-6);
}

TEST(HypothesisZTest, LegacyAliasMatches) {
  const Value a = EvalSource("=ZTEST({3,6,7,8,6,5,4,2,1,9}, 4)");
  const Value b = EvalSource("=Z.TEST({3,6,7,8,6,5,4,2,1,9}, 4)");
  ASSERT_TRUE(a.is_number());
  ASSERT_TRUE(b.is_number());
  EXPECT_EQ(a.as_number(), b.as_number());
}

TEST(HypothesisZTest, NegativeSigmaIsNum) {
  const Value v = EvalSource("=Z.TEST({1,2,3,4,5}, 3, -1)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(HypothesisZTest, ZeroSigmaIsNum) {
  const Value v = EvalSource("=Z.TEST({1,2,3,4,5}, 3, 0)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(HypothesisZTest, ConstantSampleNoSigmaIsDiv0) {
  const Value v = EvalSource("=Z.TEST({7,7,7,7}, 7)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Div0);
}

TEST(HypothesisZTest, SubnormalSquaresFlushToZeroSigma) {
  // Each squared deviation is 1e-320, which flushes, so the sample SD is 0.
  const Value v = EvalSource("=Z.TEST({0,1E-160,2E-160}, 1E-160)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Div0);
}

TEST(HypothesisZTest, SubnormalGivenSigmaIsNum) {
  const Value v = EvalSource("=Z.TEST({1,2,3}, 2, 3E-308-2.99E-308)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(HypothesisZTest, SubnormalSigmaAboveZeroTestGivesHalf) {
  // 1e-308 passes the zero test (>= 2^-1026); dividing by it yields z = 0.
  const Value v = EvalSource("=Z.TEST({1E-307,2E-307,3E-307}, 1.5E-307, 3.25E-308-2.25E-308)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 0.5);
}

TEST(HypothesisZTest, SubnormalNumeratorProductFlushes) {
  const Value v = EvalSource("=Z.TEST({3E-308,3E-308,3E-308}, 2.5E-308, 1E-300)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 0.5);
}

TEST(HypothesisZTest, TextSigmaIsCheckedBeforeNoData) {
  const Value v = EvalSource("=Z.TEST({\"a\",\"b\"}, 1, \"s\")");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

// x and sigma coerce as scalar number arguments: numeric text, a boolean and a blank cell are read as numbers.
TEST(HypothesisZTest, XAndSigmaCoerceAsScalarNumbers) {
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  sheet.set_cell_value(0U, 0U, Value::number(1.0));
  sheet.set_cell_value(1U, 0U, Value::number(2.0));
  sheet.set_cell_value(2U, 0U, Value::number(3.0));
  for (const char* src :
       {"=Z.TEST(A1:A3,\"2\")", "=Z.TEST({0,1,2},TRUE)", "=Z.TEST({-1,0,1},H1)", "=Z.TEST(A1:A3,2,\"1\")"}) {
    const Value v = EvalSourceIn(src, wb, sheet);
    ASSERT_TRUE(v.is_number()) << src << " " << v.debug_to_string();
    EXPECT_EQ(v.as_number(), 0.5) << src;
  }
  // A blank sigma is 0, which is #NUM!.
  const Value blank_sigma = EvalSourceIn("=Z.TEST(A1:A3,2,H1)", wb, sheet);
  ASSERT_TRUE(blank_sigma.is_error());
  EXPECT_EQ(blank_sigma.as_error(), ErrorCode::Num);
}

TEST(HypothesisZTest, SingleSampleWithSigmaIsDiv0) {
  const Value v = EvalSource("=Z.TEST({1}, 1, 1)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Div0);
}

TEST(HypothesisZTest, TinyNormalSpreadStillComputes) {
  // Squares of 1e-150 stay normal, so the statistic is computed (x equals the mean).
  const Value v = EvalSource("=Z.TEST({0,1E-150,2E-150}, 1E-150)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 0.5);
}

TEST(HypothesisZTest, ArityWrong) {
  const Value under = EvalSource("=Z.TEST({1,2,3})");
  ASSERT_TRUE(under.is_error());
  EXPECT_EQ(under.as_error(), ErrorCode::Value);
  const Value over = EvalSource("=Z.TEST({1,2,3}, 2, 1, 0)");
  ASSERT_TRUE(over.is_error());
  EXPECT_EQ(over.as_error(), ErrorCode::Value);
}

// ---------------------------------------------------------------------------
// PROB
// ---------------------------------------------------------------------------

TEST(HypothesisProb, SinglePoint) {
  const Value v = EvalSource("=PROB({1,2,3,4}, {0.1,0.2,0.3,0.4}, 2)");
  ASSERT_TRUE(v.is_number());
  EXPECT_NEAR(v.as_number(), 0.2, 1e-12);
}

TEST(HypothesisProb, Range) {
  const Value v = EvalSource("=PROB({1,2,3,4}, {0.1,0.2,0.3,0.4}, 2, 3)");
  ASSERT_TRUE(v.is_number());
  EXPECT_NEAR(v.as_number(), 0.5, 1e-12);
}

TEST(HypothesisProb, RangeAllInclusive) {
  const Value v = EvalSource("=PROB({1,2,3,4}, {0.1,0.2,0.3,0.4}, 1, 4)");
  ASSERT_TRUE(v.is_number());
  EXPECT_NEAR(v.as_number(), 1.0, 1e-12);
}

TEST(HypothesisProb, NoMatchIsZero) {
  const Value v = EvalSource("=PROB({1,2,3,4}, {0.1,0.2,0.3,0.4}, 99)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 0.0);
}

TEST(HypothesisProb, UpperLessThanLowerIsZero) {
  // Mac Excel returns 0 when lower > upper (empty interval has no mass),
  // not a parameter error.
  const Value v = EvalSource("=PROB({1,2,3,4}, {0.1,0.2,0.3,0.4}, 3, 1)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 0.0);
}

TEST(HypothesisProb, ProbsSumNotOneIsNum) {
  const Value v = EvalSource("=PROB({1,2,3,4}, {0.1,0.2,0.3,0.5}, 2)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(HypothesisProb, NegativeProbIsNum) {
  const Value v = EvalSource("=PROB({1,2,3,4}, {0.1,0.2,0.3,-0.1}, 2)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

// Probabilities that only sum to 1 within ordinary rounding must be
// accepted: three cells of 0.333333 sum to 0.999999 (|diff| ~1e-6).
// Excel returns a number here; a too-strict 1e-12 tolerance rejected it.
TEST(HypothesisProb, ProbsSumWithRoundoffIsAccepted) {
  const Value v = EvalSource("=PROB({0,1,2}, {0.333333,0.333333,0.333333}, 0, 1)");
  ASSERT_TRUE(v.is_number());
  // P(0 <= x <= 1) = 0.333333 + 0.333333 = 0.666666.
  EXPECT_NEAR(v.as_number(), 0.666666, 1e-6);
}

TEST(HypothesisProb, ProbAboveOneIsNum) {
  const Value v = EvalSource("=PROB({1,2,3,4}, {0.1,0.2,0.3,1.4}, 2)");
  ASSERT_TRUE(v.is_error());
  // 1.4 > 1 triggers the per-cell check before the sum check.
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(HypothesisProb, ShapeMismatchIsNA) {
  const Value v = EvalSource("=PROB({1,2,3,4}, {0.1,0.2,0.3}, 2)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::NA);
}

TEST(HypothesisProb, ArityWrong) {
  const Value under = EvalSource("=PROB({1,2,3}, {0.2,0.3,0.5})");
  ASSERT_TRUE(under.is_error());
  EXPECT_EQ(under.as_error(), ErrorCode::Value);
  const Value over = EvalSource("=PROB({1,2,3}, {0.2,0.3,0.5}, 1, 2, 3)");
  ASSERT_TRUE(over.is_error());
  EXPECT_EQ(over.as_error(), ErrorCode::Value);
}

TEST(HypothesisProb, WithRanges) {
  // Range-argument smoke test: {1,2,3,4} in column A and matching
  // probabilities in column B. Confirms the lazy path works for the
  // non-ArrayLiteral carrier.
  Workbook wb = Workbook::create();
  Sheet& s = wb.sheet(0);
  s.set_cell_value(0, 0, Value::number(1.0));
  s.set_cell_value(1, 0, Value::number(2.0));
  s.set_cell_value(2, 0, Value::number(3.0));
  s.set_cell_value(3, 0, Value::number(4.0));
  s.set_cell_value(0, 1, Value::number(0.1));
  s.set_cell_value(1, 1, Value::number(0.2));
  s.set_cell_value(2, 1, Value::number(0.3));
  s.set_cell_value(3, 1, Value::number(0.4));
  const Value v = EvalSourceIn("=PROB(A1:A4, B1:B4, 2, 3)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number()) << "kind=" << static_cast<int>(v.kind());
  EXPECT_NEAR(v.as_number(), 0.5, 1e-12);
}

// Asserts a numeric result within `rel` relative tolerance of `expected`.
void ExpectHypRel(const char* formula, double expected, double rel) {
  const Value v = EvalSource(formula);
  ASSERT_TRUE(v.is_number()) << formula;
  EXPECT_NEAR(v.as_number(), expected, std::abs(expected) * rel) << formula;
}

void ExpectHypErr(const char* formula, ErrorCode code) {
  const Value v = EvalSource(formula);
  ASSERT_TRUE(v.is_error()) << formula;
  EXPECT_EQ(v.as_error(), code) << formula;
}

TEST(BuiltinsChisqTestPairs, NonNumericPairIsDroppedButShapeKeepsDegreesOfFreedom) {
  ExpectHypRel("=CHISQ.TEST({TRUE,2},{3,4})", 0.317310507862914, 1e-12);
  ExpectHypRel("=CHISQ.TEST({TRUE,2;3,4},{1,2;3,4})", 1.0, 1e-12);
  ExpectHypRel("=CHITEST({TRUE,2},{3,4})", 0.317310507862914, 1e-12);
}

TEST(BuiltinsChisqTestPairs, NegativeValuesOnlyFailOnNegativeStatistic) {
  ExpectHypRel("=CHISQ.TEST({-1,-2},{3,-4})", 0.03737298834065147, 1e-12);
  ExpectHypErr("=CHISQ.TEST({-1,-2},{-3,-4})", ErrorCode::Num);
  ExpectHypErr("=CHISQ.TEST({1,2},{-3,4})", ErrorCode::Num);
}

TEST(BuiltinsChisqTestPairs, ZeroExpectedAndAllDroppedAreDiv0) {
  ExpectHypErr("=CHISQ.TEST({1,2},{0,4})", ErrorCode::Div0);
  ExpectHypErr("=CHISQ.TEST({TRUE,FALSE},{1,2})", ErrorCode::Div0);
}

TEST(HypothesisProb, BlankLimitCellsAreZero) {
  Workbook wb = Workbook::create();
  Sheet& s = wb.sheet(0);
  const double xs[] = {1, 2, 3, 4, 5, 6};
  const double ps[] = {0.2, 0.111, 0.05, 0.07, 0.5, 0.069};
  for (std::uint32_t i = 0; i < 6U; ++i) {
    s.set_cell_value(i, 0, Value::number(xs[i]));
    s.set_cell_value(i, 1, Value::number(ps[i]));
  }
  const Value v = EvalSourceIn("=PROB(A1:A6,B1:B6,D1,E1)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number()) << v.debug_to_string();
  EXPECT_EQ(v.as_number(), 0.0);
}

TEST(HypothesisProb, TextOnlyRangesAreDiv0) {
  Workbook wb = Workbook::create();
  Sheet& s = wb.sheet(0);
  s.set_cell_value(0, 0, Value::text("Hi"));
  s.set_cell_value(1, 0, Value::text("ho"));
  s.set_cell_value(0, 1, Value::text("hi"));
  s.set_cell_value(1, 1, Value::text("ho"));
  s.set_cell_value(0, 2, Value::number(1.0));
  const Value v = EvalSourceIn("=PROB(A1:A2,B1:B2,C1)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error()) << v.debug_to_string();
  EXPECT_EQ(v.as_error(), ErrorCode::Div0);
}

// Cell errors answer first, then the limits, then the shape and the
// probability checks; a limit reads as a number.
TEST(HypothesisProb, LimitsRankBetweenCellErrorsAndShape) {
  ExpectHypErr("=PROB({1,2},{0.5},1+\"a\")", ErrorCode::Value);
  ExpectHypErr("=PROB({1,2},{0.5,0.6},1+\"a\")", ErrorCode::Value);
  ExpectHypErr("=PROB(1,2,1,1/0)", ErrorCode::Div0);
  ExpectHypErr("=PROB(1,0.5,1,\"x\")", ErrorCode::Value);
  ExpectHypErr("=PROB({1,2},{0.5},1,2)", ErrorCode::NA);
  ExpectHypErr("=PROB(1,0.5,\"1\")", ErrorCode::Num);
  ExpectHypErr("=PROB(1,0.5,TRUE)", ErrorCode::Num);
  ExpectHypErr("=PROB(NA(),1,1+\"a\")", ErrorCode::NA);
  ExpectHypErr("=PROB(\"x\",\"x\",1/0)", ErrorCode::Div0);
}

void ExpectZTestExact(const char* formula, double expected) {
  const Value v = EvalSource(formula);
  ASSERT_TRUE(v.is_number()) << formula;
  EXPECT_EQ(v.as_number(), expected) << formula;
}

TEST(HypothesisZTest, MatchesExcelValues) {
  ExpectZTestExact("=Z.TEST({3,6,7,8,6,5,4,2,1,9},4,2)", 0.04099516050019153);
  ExpectZTestExact("=Z.TEST({3,6,7,8,6,5,4,2,1,9},4)", 0.09057419685136381);
  ExpectZTestExact("=Z.TEST({3,6,7,8,6,5,4,2,1,9},0,2)", 3.6976929098244557e-16);
  ExpectZTestExact("=ZTEST({3,6,7,8,6,5,4,2,1,9},0)", 2.825439313895175e-10);
  ExpectZTestExact("=ZTEST({3,6,7,8,6,5,4,2,1,9},0,1)", 8.159969764416682e-59);
  ExpectZTestExact("=Z.TEST({-2,0,1,3,5},0,2)", 0.05876243404831959);
  ExpectZTestExact("=ZTEST({-2,0,1,3,5},0,0.5)", 1.9127011629693126e-10);
  ExpectZTestExact("=Z.TEST({-2,0,1,3,5},0,3.7)", 0.19875412121755615);
}

TEST(HypothesisZTest, DegenerateSamples) {
  const Value one = EvalSource("=Z.TEST({5},4)");
  ASSERT_TRUE(one.is_error());
  EXPECT_EQ(one.as_error(), ErrorCode::Div0);
  const Value flat = EvalSource("=Z.TEST({5,5,5},4)");
  ASSERT_TRUE(flat.is_error());
  EXPECT_EQ(flat.as_error(), ErrorCode::Div0);
}

TEST(HypothesisTTest, BlankTailsOrTypeCellIsZero) {
  Workbook wb = Workbook::create();
  for (const char* src : {"=T.TEST({1,2,3,4,5},{6,7,8,9,10},B2,2)", "=T.TEST({1,2,3,4,5},{6,7,8,9,10},2,B2)"}) {
    const Value v = EvalSourceIn(src, wb, wb.sheet(0));
    ASSERT_TRUE(v.is_error()) << src;
    EXPECT_EQ(v.as_error(), ErrorCode::Num) << src;
  }
}

// Each sample argument is resolved in turn and, holding one element, read before the next: a union is #VALUE! at its
// own turn and a lone error answers there. Then the first error of the first sample, row-major, and then of the
// second answers, plain, with no count comparison; fewer than two numbers on a side is #DIV/0!. The same table holds
// for F.TEST, FTEST and T.TEST types 2 and 3.
TEST(HypothesisFTest, TwoSamplesResolveInTurnThenScanByArgument) {
  Workbook wb = Workbook::create();
  const std::pair<const char*, const char*> cells[] = {
      {"A1", "=1"},    {"A2", "=NA()"}, {"A3", "=3"},    {"A4", "=4"},           {"B1", "=1"},        {"B2", "=1/0"},
      {"B3", "=3"},    {"B4", "=4"},    {"C1", "=1"},    {"C2", "=NOSUCHFN(1)"}, {"C3", "=3"},        {"C4", "=4"},
      {"D1", "=NA()"}, {"D2", "=1/0"},  {"D3", "=3"},    {"D4", "=4"},           {"E1", "=1/0"},      {"E2", "=NA()"},
      {"E3", "=3"},    {"E4", "=4"},    {"F1", "=NA()"}, {"F2", "=1/0"},         {"F3", "=SQRT(-1)"}, {"G1", "=A1:A4"},
      {"G6", "=1/0"},  {"H1", "=1"},    {"H2", "=2"},    {"H3", "=3"},           {"H4", "=5"},
  };
  for (const auto& [a1, formula] : cells) {
    const std::string ref(a1);
    const std::uint32_t col = static_cast<std::uint32_t>(ref[0] - 'A');
    const std::uint32_t row = static_cast<std::uint32_t>(std::stoul(ref.substr(1))) - 1U;
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, row, col, formula))) << a1;
  }
  const char* const samples[] = {"A1:A4", "B1:B4", "C1:C4",        "D1:D4", "E1:E4",        "G1#",
                                 "F1",    "F2",    "F3",           "G6",    "{1,#N/A,3,4}", "{1,#DIV/0!,3}",
                                 "H1:H4", "1",     "(H1:H2,A1:A2)"};
  // Row: first sample; column: second. a #N/A, d #DIV/0!, n #NUM!, v #VALUE!, m #NAME?, # a number.
  const char* const expected[] = {
      "aaaaaaadndaaaav", "ddddddadndddddv", "mmmmmmadndmmmmv", "aaaaaaadndaaaav", "ddddddadndddddv",
      "aaaaaaadndaaaav", "aaaaaaaaaaaaaaa", "ddddddddddddddd", "nnnnnnnnnnnnnnn", "ddddddddddddddd",
      "aaaaaaadndaaaav", "ddddddadndddddv", "admadaadndad#dv", "admadaadndadddv", "vvvvvvvvvvvvvvv",
  };
  const char* const calls[][2] = {{"=F.TEST(", ")"}, {"=FTEST(", ")"}, {"=T.TEST(", ",2,2)"}, {"=T.TEST(", ",2,3)"}};
  constexpr std::uint32_t kOutCol = 30U;
  std::vector<std::string> formulas;
  for (const auto& call : calls) {
    for (const char* first : samples) {
      for (const char* second : samples) {
        formulas.push_back(std::string(call[0]) + first + "," + second + call[1]);
      }
    }
  }
  for (std::uint32_t i = 0; i < formulas.size(); ++i) {
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, i, kOutCol, formulas[i]))) << formulas[i];
  }
  ASSERT_TRUE(static_cast<bool>(wb.ensure_calculated(default_registry())));
  const std::size_t n = std::size(samples);
  for (std::uint32_t i = 0; i < formulas.size(); ++i) {
    SCOPED_TRACE(formulas[i]);
    const char want = expected[(i / n) % n][i % n];
    const Value v = wb.sheet(0U).resolve_cell_value(i, kOutCol);
    if (want == '#') {
      EXPECT_TRUE(v.is_number());
      continue;
    }
    const ErrorCode code = want == 'a'   ? ErrorCode::NA
                           : want == 'd' ? ErrorCode::Div0
                           : want == 'n' ? ErrorCode::Num
                           : want == 'v' ? ErrorCode::Value
                                         : ErrorCode::Name;
    ASSERT_TRUE(v.is_error());
    EXPECT_EQ(v.as_error(), code);
    EXPECT_FALSE(wb.sheet(0U).error_detail_at(i, kOutCol).has_value());
  }
}

}  // namespace
}  // namespace eval
}  // namespace formulon
