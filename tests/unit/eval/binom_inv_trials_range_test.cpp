// BINOM.INV / CRITBINOM take at most 2147483646 trials; more return #NUM!, whatever the probabilities.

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

TEST(BinomInvTrialsRange, TrialsPastTheLimitAreNum) {
  for (const char* formula :
       {"=BINOM.INV(2147483647,0.5,0.5)", "=BINOM.INV(2147483648,0.5,0.5)", "=BINOM.INV(2147483647,1E-9,0.9)",
        "=BINOM.INV(2147483648,1E-20,0.5)", "=BINOM.INV(1E+15,0.5,0.5)", "=BINOM.INV(1E+300,0.5,0.5)",
        "=CRITBINOM(2147483647,0.25,0.9)", "=CRITBINOM(1E+300,0.25,0.9)"}) {
    ExpectNum(formula);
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
