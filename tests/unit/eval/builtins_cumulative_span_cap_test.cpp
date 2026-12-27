// Long spans of the cumulative financial functions, and the HYPGEOM.DIST count bound.

#include "gtest/gtest.h"
#include "util/test_eval_helpers.h"
#include "value.h"

namespace formulon {
namespace eval {
namespace {

using formulon::test::EvalSource;

TEST(HypgeomDistCumulative, CountAtInt32LimitIsNum) {
  for (const char* src :
       {"=HYPGEOM.DIST(5,10,50,2147483647,TRUE)", "=HYPGEOM.DIST(5,10,50,2147483647,FALSE)",
        "=HYPGEOM.DIST(2147483647,10,50,100,TRUE)", "=HYPGEOM.DIST(5,2147483647,50,2147483647,TRUE)",
        "=HYPGEOM.DIST(5,10,2147483647,2147483647,TRUE)", "=HYPGEOM.DIST(1E12,2E12,2E12,4E12,TRUE)"}) {
    const Value v = EvalSource(src);
    ASSERT_TRUE(v.is_error()) << src;
    EXPECT_EQ(v.as_error(), ErrorCode::Num) << src;
  }
}

TEST(HypgeomDistCumulative, CountBelowInt32LimitAnswers) {
  const Value v = EvalSource("=HYPGEOM.DIST(5,10,50,2147483646,TRUE)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 1.0);
  const Value w = EvalSource("=HYPGEOM.DIST(2147483646,10,50,100,TRUE)");
  ASSERT_TRUE(w.is_number());
  EXPECT_EQ(w.as_number(), 1.0);
}

TEST(HypgeomDistCumulative, LongSpanIsWalkedWithoutCap) {
  const Value v = EvalSource("=HYPGEOM.DIST(5000000,10000000,50000000,100000000,TRUE)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 0.5001329807567633);
}

TEST(HypgeomDistCumulative, SmallSpanStillSums) {
  // Population 20 with 8 successes, sample 4: CDF at the support top is 1.
  const Value top = EvalSource("=HYPGEOM.DIST(4,4,8,20,TRUE)");
  ASSERT_TRUE(top.is_number());
  EXPECT_EQ(top.as_number(), 1.0);
  const Value mid = EvalSource("=HYPGEOM.DIST(2,4,8,20,TRUE)");
  ASSERT_TRUE(mid.is_number());
  EXPECT_GT(mid.as_number(), 0.0);
  EXPECT_LT(mid.as_number(), 1.0);
}

TEST(FinancialCumulative, HugeSpanAnswers) {
  const Value principal = EvalSource("=CUMPRINC(0.01,1E15,1000,1,1E15,0)");
  ASSERT_TRUE(principal.is_number());
  EXPECT_NEAR(principal.as_number(), -1000.0, 1e-6);
  // Every payment is 10, all but the principal of it interest.
  const Value interest = EvalSource("=CUMIPMT(0.01,1E15,1000,1,1E15,0)");
  ASSERT_TRUE(interest.is_number());
  EXPECT_NEAR(interest.as_number() / -1e16, 1.0, 1e-9);
}

TEST(FinancialCumulative, NormalSpanUnchanged) {
  const Value v = EvalSource("=CUMIPMT(0.09/12,360,125000,1,1,0)");
  ASSERT_TRUE(v.is_number());
  EXPECT_NEAR(v.as_number(), -937.5, 1e-9);
}

TEST(ComplexInspectors, ImabsOverflowIsNum) {
  const Value v = EvalSource("=IMABS(\"1.7e308+1.7e308i\")");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(HypgeomDistCumulative, HugeSpanStopsOnceTermsVanish) {
  const Value v = EvalSource("=HYPGEOM.DIST(500000000,1000000000,1000000000,2000000000,TRUE)");
  ASSERT_TRUE(v.is_number());
  EXPECT_NEAR(v.as_number(), 0.5, 1e-4);
}

TEST(FinancialCumulative, SpanLongerThanAWorksheetColumnAnswers) {
  const Value interest = EvalSource("=CUMIPMT(0.000001,2000000,1000,1,2000000,0)");
  const Value principal = EvalSource("=CUMPRINC(0.000001,2000000,1000,1,2000000,0)");
  ASSERT_TRUE(interest.is_number());
  ASSERT_TRUE(principal.is_number());
  EXPECT_NEAR(principal.as_number(), -1000.0, 1e-6);
  EXPECT_NEAR(interest.as_number() + principal.as_number(),
              2000000.0 * EvalSource("=PMT(0.000001,2000000,1000)").as_number(), 1e-6);
}

}  // namespace
}  // namespace eval
}  // namespace formulon
