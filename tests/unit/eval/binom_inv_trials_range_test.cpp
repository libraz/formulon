// The binomial functions take at most 2147483646 trials; more return #NUM!, whatever the probabilities.

#include "gtest/gtest.h"
#include "util/test_eval_helpers.h"
#include "utils/error.h"
#include "value.h"

namespace formulon {
namespace eval {
namespace {

using formulon::test::EvalSource;

void ExpectNum(const char* formula) {
  const Value v = EvalSource(formula);
  ASSERT_TRUE(v.is_error()) << formula << " -> " << v.debug_to_string();
  EXPECT_EQ(v.as_error(), ErrorCode::Num) << formula;
}

TEST(BinomDistRange, AnEmptyLastArgumentIsAnAbsentOne) {
  const Value empty = test::EvalSource("=BINOM.DIST.RANGE(10,0.5,3,)");
  ASSERT_TRUE(empty.is_number());
  EXPECT_EQ(empty.as_number(), 0.11718750000000003);
  EXPECT_EQ(test::EvalSource("=BINOM.DIST.RANGE(10,0.5,3)").as_number(), 0.11718750000000003);
}

TEST(BinomInvTrialsRange, TrialsPastTheLimitAreNum) {
  for (const char* formula :
       {"=BINOM.INV(2147483647,0.5,0.5)", "=BINOM.INV(2147483648,0.5,0.5)", "=BINOM.INV(2147483647,1E-9,0.9)",
        "=BINOM.INV(2147483648,1E-20,0.5)", "=BINOM.INV(1E+15,0.5,0.5)", "=BINOM.INV(1E+300,0.5,0.5)",
        "=CRITBINOM(2147483647,0.25,0.9)", "=CRITBINOM(1E+300,0.25,0.9)"}) {
    ExpectNum(formula);
  }
}

TEST(BinomDistTrialsRange, TrialsPastTheLimitAreNum) {
  for (const char* formula : {"=BINOM.DIST(5,2147483647,1E-9,TRUE)", "=BINOM.DIST(5,2147483647,1E-9,FALSE)",
                              "=BINOMDIST(5,2147483647,1E-9,TRUE)", "=BINOM.DIST.RANGE(2147483647,1E-9,5)",
                              "=BINOM.DIST.RANGE(2147483647,1E-9,3,5)", "=BINOM.DIST(0,2147483648,0,TRUE)",
                              "=BINOM.DIST(5000000000,10000000000,0.5,TRUE)"}) {
    ExpectNum(formula);
  }
  for (const char* formula : {"=BINOM.DIST(5,2147483646,1E-9,TRUE)", "=BINOM.DIST(5,2147483646,1E-9,FALSE)",
                              "=BINOMDIST(5,2147483646,1E-9,TRUE)", "=BINOM.DIST.RANGE(2147483646,1E-9,5)",
                              "=BINOM.DIST.RANGE(2147483646,1E-9,3,5)", "=NEGBINOM.DIST(2147483648,5,1E-9,TRUE)",
                              "=NEGBINOM.DIST(5,2147483648,0.9999999,FALSE)"}) {
    const Value v = EvalSource(formula);
    EXPECT_TRUE(v.is_number()) << formula << " -> " << v.debug_to_string();
  }
}

TEST(BinomInvTrialsRange, TrialsUpToTheLimitFindTheMedian) {
  const Value billion = EvalSource("=BINOM.INV(1000000000,0.5,0.5)");
  ASSERT_TRUE(billion.is_number()) << billion.debug_to_string();
  EXPECT_EQ(billion.as_number(), 500000000.0);
  const Value last = EvalSource("=BINOM.INV(2147483646,0.5,0.5)");
  ASSERT_TRUE(last.is_number()) << last.debug_to_string();
  EXPECT_EQ(last.as_number(), 1073741823.0);
}

}  // namespace
}  // namespace eval
}  // namespace formulon
