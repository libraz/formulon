// BINOM.INV / CRITBINOM with more trials than the bisection's integer counts can hold return #NUM!; trials inside
// that range search without leaving it.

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

TEST(BinomInvTrialsRange, TrialsPastTheIntegerRangeAreNum) {
  ExpectNum("=BINOM.INV(2^63,0.5,0.5)");
  ExpectNum("=BINOM.INV(2^63-1,0.5,0.5)");
  ExpectNum("=BINOM.INV(1E+19,0.5,0.5)");
  ExpectNum("=BINOM.INV(9.3E+18,0.5,0.5)");
  ExpectNum("=BINOM.INV(1E+300,0.5,0.5)");
  ExpectNum("=CRITBINOM(1E+300,0.25,0.9)");
}

// Trials inside the range keep the bisection's counts in range too: the answer sits at the median, near n * p.
TEST(BinomInvTrialsRange, TrialsInsideTheIntegerRangeFindTheMedian) {
  const struct {
    const char* formula;
    double median;
  } cases[] = {
      {"=BINOM.INV(4611686018427387905,0.99,0.5)", 4611686018427387904.0 * 0.99},
      {"=BINOM.INV(9.2E+18,0.99,0.5)", 9.2E+18 * 0.99},
      {"=BINOM.INV(9.2E+18,0.5,0.5)", 9.2E+18 * 0.5},
  };
  for (const auto& c : cases) {
    const Value v = EvalSource(c.formula);
    ASSERT_TRUE(v.is_number()) << c.formula << " -> " << v.debug_to_string();
    EXPECT_NEAR(v.as_number(), c.median, c.median * 1E-9) << c.formula;
  }
}

}  // namespace
}  // namespace eval
}  // namespace formulon
