//
// End-to-end tests for the irregular-first-period bond-pricing
// builtins: ODDFPRICE and ODDFYIELD. The implementations live in
// `eval/builtins/financial_oddfprice.cpp` /
// `eval/builtins/financial_oddfyield.cpp` and share the schedule
// helper in `eval/builtins/financial_oddf_helpers.h`.

#include <cmath>
#include <cstdio>
#include <string>
#include <string_view>

#include "eval/eval_context.h"
#include "eval/function_registry.h"
#include "eval/tree_walker.h"
#include "gtest/gtest.h"
#include "parser/ast.h"
#include "parser/parser.h"
#include "test_eval_helpers.h"
#include "util/test_eval_helpers.h"
#include "utils/arena.h"
#include "utils/error.h"
#include "value.h"

namespace formulon {
namespace eval {
namespace {

using formulon::test::EvalSource;

// Evaluates `src` under the 1904 date system. See
// `builtins_financial_coupon_test.cpp` / `builtins_datetime_test.cpp` for
// the same helper.
Value EvalSource1904(std::string_view src) {
  static thread_local Arena parse_arena;
  static thread_local Arena eval_arena;
  parse_arena.reset();
  eval_arena.reset();
  parser::Parser p(src, parse_arena);
  parser::AstNode* root = p.parse();
  EXPECT_NE(root, nullptr) << "parse failed for: " << src;
  if (root == nullptr) {
    return Value::error(ErrorCode::Name);
  }
  return evaluate(*root, eval_arena, default_registry(), test::mac_context().with_date1904(true));
}

// ---------------------------------------------------------------------------
// date1904 threading
// ---------------------------------------------------------------------------

TEST(FinancialOddf1904, OddfPriceAgreesWithThe1900EquivalentCalendarDate) {
  // Exercises the odd-first schedule walker's own `ymd_from_serial` /
  // `serial_from_ymd` decompositions (`compute_odd_first_schedule`), a
  // hand-replicated walker separate from `coupon_schedule.cpp`'s.
  const Value v1900 = EvalSource(
      "=ODDFPRICE(DATE(2008,11,11), DATE(2021,3,1), DATE(2008,10,15), DATE(2009,3,1), 0.0785, 0.0625, 100, 2, 1)");
  const Value v1904 = EvalSource1904(
      "=ODDFPRICE(DATE(2008,11,11), DATE(2021,3,1), DATE(2008,10,15), DATE(2009,3,1), 0.0785, 0.0625, 100, 2, 1)");
  ASSERT_TRUE(v1900.is_number());
  ASSERT_TRUE(v1904.is_number());
  EXPECT_NEAR(v1900.as_number(), v1904.as_number(), 1e-9);
}

// ---------------------------------------------------------------------------
// ODDFPRICE -- canonical Microsoft documented case.
// ---------------------------------------------------------------------------

TEST(FinancialOddf, MicrosoftDocCanonicalOddfPrice) {
  // Microsoft's canonical ODDFPRICE example:
  //   settlement = 2008-11-11, maturity = 2021-03-01,
  //   issue = 2008-10-15, first_coupon = 2009-03-01,
  //   rate = 7.85%, yld = 6.25%, redemption = 100,
  //   frequency = 2 (semi-annual), basis = 1 (Actual/Actual).
  // Microsoft's docs publish ~113.5977. The brief tightens "match
  // within 1e-3 of the published value"; exact-bit parity will be
  // checked against Mac later.
  const Value v = EvalSource(
      "=ODDFPRICE(DATE(2008,11,11), DATE(2021,3,1), DATE(2008,10,15), DATE(2009,3,1), 0.0785, 0.0625, 100, 2, 1)");
  ASSERT_TRUE(v.is_number()) << "got error: " << static_cast<int>(v.is_error() ? v.as_error() : ErrorCode::NA);
  EXPECT_NEAR(v.as_number(), 113.598, 1e-3);
}

TEST(FinancialOddf, LongFirstPeriodPaysWholeOddCouponAtFirstCoupon) {
  // Issue 2020-01-15 sits two quasi-periods before first_coupon 2021-03-01
  // and settlement falls on the 2020-03-01 quasi date. The odd coupon is
  // discounted once, at first_coupon (Mac Excel values).
  const Value annual =
      EvalSource("=ODDFPRICE(DATE(2020,3,1), DATE(2030,3,1), DATE(2020,1,15), DATE(2021,3,1), 0.075, 0.05, 120, 1, 1)");
  ASSERT_TRUE(annual.is_number());
  EXPECT_NEAR(annual.as_number(), 131.5377155865953, 1e-9);

  // Basis 2: nominal 180-day periods, actual-day DSC (184 days -> 184/180).
  const Value semi =
      EvalSource("=ODDFPRICE(DATE(2020,3,1), DATE(2030,3,1), DATE(2020,1,15), DATE(2021,3,1), 0.075, 0.05, 120, 2, 2)");
  ASSERT_TRUE(semi.is_number());
  EXPECT_NEAR(semi.as_number(), 131.48376704654166, 1e-9);
}

TEST(FinancialOddf, OddfPriceDefaultBasisZero) {
  // basis omitted defaults to 0 (US 30/360); same result as the
  // explicit basis=0 case. Confirm both are finite + equal.
  const Value v_default = EvalSource(
      "=ODDFPRICE(DATE(2008,11,11), DATE(2021,3,1), DATE(2008,10,15), DATE(2009,3,1), 0.0785, 0.0625, 100, 2)");
  const Value v_explicit = EvalSource(
      "=ODDFPRICE(DATE(2008,11,11), DATE(2021,3,1), DATE(2008,10,15), DATE(2009,3,1), 0.0785, 0.0625, 100, 2, 0)");
  ASSERT_TRUE(v_default.is_number());
  ASSERT_TRUE(v_explicit.is_number());
  EXPECT_EQ(v_default.as_number(), v_explicit.as_number());
}

TEST(FinancialOddf, OddfYieldDefaultBasisZero) {
  // basis omitted defaults to 0 for ODDFYIELD as well; round-trip
  // against our own self-consistent ODDFPRICE output.
  const Value price_v = EvalSource(
      "=ODDFPRICE(DATE(2008,11,11), DATE(2021,3,1), DATE(2008,10,15), DATE(2009,3,1), 0.0785, 0.0625, 100, 2)");
  ASSERT_TRUE(price_v.is_number());
  char buf[64];
  std::snprintf(buf, sizeof(buf), "%.17g", price_v.as_number());
  const std::string yield_src =
      std::string("=ODDFYIELD(DATE(2008,11,11), DATE(2021,3,1), DATE(2008,10,15), DATE(2009,3,1), 0.0785, ") + buf +
      ", 100, 2)";
  const Value yield_v = EvalSource(yield_src);
  ASSERT_TRUE(yield_v.is_number());
  EXPECT_NEAR(yield_v.as_number(), 0.0625, 1e-9);
}

// ---------------------------------------------------------------------------
// ODDFPRICE / ODDFYIELD -- round-trip across all five bases.
// ---------------------------------------------------------------------------

// Helper: compute ODDFPRICE for a given (yld, basis), then feed the
// resulting price into ODDFYIELD and check it recovers `yld`. Anchors
// on Microsoft's canonical case so the irregular first span is
// non-trivial across bases (issue 2008-10-15 -> first_coupon
// 2009-03-01 fits within one normal semi-annual period under most
// bases, but exercise NC=1 with a meaningful test span).
void RoundTripPriceFromYield(double yld, int basis) {
  const std::string price_src =
      std::string("=ODDFPRICE(DATE(2008,11,11), DATE(2021,3,1), DATE(2008,10,15), DATE(2009,3,1), 0.0785, ") +
      std::to_string(yld) + ", 100, 2, " + std::to_string(basis) + ")";
  const Value price_v = EvalSource(price_src);
  ASSERT_TRUE(price_v.is_number()) << "basis=" << basis << " yld=" << yld;
  const double price = price_v.as_number();

  char buf[64];
  std::snprintf(buf, sizeof(buf), "%.17g", price);
  const std::string yield_src =
      std::string("=ODDFYIELD(DATE(2008,11,11), DATE(2021,3,1), DATE(2008,10,15), DATE(2009,3,1), 0.0785, ") + buf +
      ", 100, 2, " + std::to_string(basis) + ")";
  const Value yield_v = EvalSource(yield_src);
  ASSERT_TRUE(yield_v.is_number()) << "basis=" << basis << " yld=" << yld;
  EXPECT_NEAR(yield_v.as_number(), yld, 1e-9) << "basis=" << basis << " yld=" << yld;
}

// Helper: compute ODDFYIELD from a given (pr, basis), then feed the
// resulting yield back into ODDFPRICE and check it recovers `pr`.
void RoundTripYieldFromPrice(double pr, int basis) {
  char buf_pr[64];
  std::snprintf(buf_pr, sizeof(buf_pr), "%.17g", pr);
  const std::string yield_src =
      std::string("=ODDFYIELD(DATE(2008,11,11), DATE(2021,3,1), DATE(2008,10,15), DATE(2009,3,1), 0.0785, ") + buf_pr +
      ", 100, 2, " + std::to_string(basis) + ")";
  const Value yield_v = EvalSource(yield_src);
  ASSERT_TRUE(yield_v.is_number()) << "basis=" << basis << " pr=" << pr;
  const double yld = yield_v.as_number();

  char buf_y[64];
  std::snprintf(buf_y, sizeof(buf_y), "%.17g", yld);
  const std::string price_src =
      std::string("=ODDFPRICE(DATE(2008,11,11), DATE(2021,3,1), DATE(2008,10,15), DATE(2009,3,1), 0.0785, ") + buf_y +
      ", 100, 2, " + std::to_string(basis) + ")";
  const Value price_v = EvalSource(price_src);
  ASSERT_TRUE(price_v.is_number()) << "basis=" << basis << " pr=" << pr;
  EXPECT_NEAR(price_v.as_number(), pr, 1e-9) << "basis=" << basis << " pr=" << pr;
}

TEST(FinancialOddf, RoundTripPriceFromYieldBasis0) {
  RoundTripPriceFromYield(0.0625, 0);
}
TEST(FinancialOddf, RoundTripPriceFromYieldBasis1) {
  RoundTripPriceFromYield(0.0625, 1);
}
TEST(FinancialOddf, RoundTripPriceFromYieldBasis2) {
  RoundTripPriceFromYield(0.0625, 2);
}
TEST(FinancialOddf, RoundTripPriceFromYieldBasis3) {
  RoundTripPriceFromYield(0.0625, 3);
}
TEST(FinancialOddf, RoundTripPriceFromYieldBasis4) {
  RoundTripPriceFromYield(0.0625, 4);
}

TEST(FinancialOddf, RoundTripYieldFromPriceBasis0) {
  RoundTripYieldFromPrice(113.5, 0);
}
TEST(FinancialOddf, RoundTripYieldFromPriceBasis1) {
  RoundTripYieldFromPrice(113.5, 1);
}
TEST(FinancialOddf, RoundTripYieldFromPriceBasis2) {
  RoundTripYieldFromPrice(113.5, 2);
}
TEST(FinancialOddf, RoundTripYieldFromPriceBasis3) {
  RoundTripYieldFromPrice(113.5, 3);
}
TEST(FinancialOddf, RoundTripYieldFromPriceBasis4) {
  RoundTripYieldFromPrice(113.5, 4);
}

// ---------------------------------------------------------------------------
// Short first period (NC == 1): issue and first_coupon fit within one
// normal coupon period.
// ---------------------------------------------------------------------------

TEST(FinancialOddf, ShortFirstPeriodSensiblePrice) {
  // Issue 2024-04-15, first_coupon 2024-09-15: a short first period (150 of
  // 180 days). With rate == yld the price is close to par.
  const Value v = EvalSource(
      "=ODDFPRICE(DATE(2024,6,1), DATE(2027,9,15), DATE(2024,4,15), DATE(2024,9,15), 0.05, 0.05, 100, 2, 0)");
  ASSERT_TRUE(v.is_number());
  EXPECT_GT(v.as_number(), 95.0);
  EXPECT_LT(v.as_number(), 105.0);

  char buf[64];
  std::snprintf(buf, sizeof(buf), "%.17g", v.as_number());
  const std::string yield_src =
      std::string("=ODDFYIELD(DATE(2024,6,1), DATE(2027,9,15), DATE(2024,4,15), DATE(2024,9,15), 0.05, ") + buf +
      ", 100, 2, 0)";
  const Value yld_v = EvalSource(yield_src);
  ASSERT_TRUE(yld_v.is_number());
  EXPECT_NEAR(yld_v.as_number(), 0.05, 1e-9);
}

TEST(FinancialOddf, FirstPeriodOfExactlyOneRegularPeriodIsNum) {
  // issue -> first_coupon spans exactly one regular period (DFC == E).
  const Value price = EvalSource(
      "=ODDFPRICE(DATE(2024,6,1), DATE(2027,9,15), DATE(2024,3,15), DATE(2024,9,15), 0.05, 0.05, 100, 2, 0)");
  ASSERT_TRUE(price.is_error());
  EXPECT_EQ(price.as_error(), ErrorCode::Num);
  const Value yield =
      EvalSource("=ODDFYIELD(DATE(2024,6,1), DATE(2027,9,15), DATE(2024,3,15), DATE(2024,9,15), 0.05, 99, 100, 2, 0)");
  ASSERT_TRUE(yield.is_error());
  EXPECT_EQ(yield.as_error(), ErrorCode::Num);
}

// ---------------------------------------------------------------------------
// Long first period (NC > 1): issue spans more than one normal period
// before first_coupon.
// ---------------------------------------------------------------------------

TEST(FinancialOddf, LongFirstPeriodSensiblePriceNc3) {
  // Long-first case: issue 2008-01-01, first_coupon 2009-07-01,
  // semi-annual frequency. Walking back from 2009-07-01 by 6 months:
  //   2009-01-01, 2008-07-01, 2008-01-01 = issue
  // Three quasi-periods: NC = 3. Settlement somewhere inside.
  const Value v =
      EvalSource("=ODDFPRICE(DATE(2008,4,1), DATE(2015,1,1), DATE(2008,1,1), DATE(2009,7,1), 0.06, 0.05, 100, 2, 0)");
  ASSERT_TRUE(v.is_number());
  EXPECT_GT(v.as_number(), 90.0);
  EXPECT_LT(v.as_number(), 130.0);

  // Round-trip.
  char buf[64];
  std::snprintf(buf, sizeof(buf), "%.17g", v.as_number());
  const std::string yield_src =
      std::string("=ODDFYIELD(DATE(2008,4,1), DATE(2015,1,1), DATE(2008,1,1), DATE(2009,7,1), 0.06, ") + buf +
      ", 100, 2, 0)";
  const Value yld_v = EvalSource(yield_src);
  ASSERT_TRUE(yld_v.is_number());
  EXPECT_NEAR(yld_v.as_number(), 0.05, 1e-9);
}

TEST(FinancialOddf, LongFirstPeriodAcrossAllBases) {
  // Same NC>1 setup, exercise each basis. Round-trip must still close.
  for (int basis = 0; basis <= 4; ++basis) {
    const std::string price_src =
        std::string("=ODDFPRICE(DATE(2008,4,1), DATE(2015,1,1), DATE(2008,1,1), DATE(2009,7,1), 0.06, 0.05, 100, 2, ") +
        std::to_string(basis) + ")";
    const Value price_v = EvalSource(price_src);
    ASSERT_TRUE(price_v.is_number()) << "basis=" << basis;

    char buf[64];
    std::snprintf(buf, sizeof(buf), "%.17g", price_v.as_number());
    const std::string yield_src =
        std::string("=ODDFYIELD(DATE(2008,4,1), DATE(2015,1,1), DATE(2008,1,1), DATE(2009,7,1), 0.06, ") + buf +
        ", 100, 2, " + std::to_string(basis) + ")";
    const Value yld_v = EvalSource(yield_src);
    ASSERT_TRUE(yld_v.is_number()) << "basis=" << basis;
    EXPECT_NEAR(yld_v.as_number(), 0.05, 1e-9) << "basis=" << basis;
  }
}

// ---------------------------------------------------------------------------
// Frequency = 4 (quarterly).
// ---------------------------------------------------------------------------

TEST(FinancialOddf, OddfPriceQuarterlyFrequency) {
  // Quarterly frequency exercises period_days = 360/4 = 90 (basis 0).
  // Issue 2024-01-15, first_coupon 2024-07-15 -> 6 months = 2
  // quarterly periods, so NC = 2.
  const Value price_v = EvalSource(
      "=ODDFPRICE(DATE(2024,4,1), DATE(2026,7,15), DATE(2024,1,15), DATE(2024,7,15), 0.04, 0.045, 100, 4, 0)");
  ASSERT_TRUE(price_v.is_number());
  EXPECT_GT(price_v.as_number(), 80.0);
  EXPECT_LT(price_v.as_number(), 120.0);

  // Round-trip.
  char buf[64];
  std::snprintf(buf, sizeof(buf), "%.17g", price_v.as_number());
  const std::string yield_src =
      std::string("=ODDFYIELD(DATE(2024,4,1), DATE(2026,7,15), DATE(2024,1,15), DATE(2024,7,15), 0.04, ") + buf +
      ", 100, 4, 0)";
  const Value yield_v = EvalSource(yield_src);
  ASSERT_TRUE(yield_v.is_number());
  EXPECT_NEAR(yield_v.as_number(), 0.045, 1e-9);
}

TEST(FinancialOddf, OddfPriceAnnualFrequency) {
  // Annual frequency: period_days = 360 (basis 0). Issue 2018-01-01,
  // first_coupon 2020-01-01 -> NC = 2 (long first).
  const Value price_v =
      EvalSource("=ODDFPRICE(DATE(2018,7,1), DATE(2025,1,1), DATE(2018,1,1), DATE(2020,1,1), 0.06, 0.05, 100, 1, 0)");
  ASSERT_TRUE(price_v.is_number());
  EXPECT_GT(price_v.as_number(), 80.0);
  EXPECT_LT(price_v.as_number(), 130.0);
}

// ---------------------------------------------------------------------------
// ODDFPRICE -- domain / validation errors.
// ---------------------------------------------------------------------------

TEST(FinancialOddf, OddfPriceIssueEqualSettlementIsNum) {
  // issue must be strictly less than settlement.
  const Value v = EvalSource(
      "=ODDFPRICE(DATE(2008,10,15), DATE(2021,3,1), DATE(2008,10,15), DATE(2009,3,1), 0.0785, 0.0625, 100, 2, 1)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(FinancialOddf, OddfPriceIssueAfterSettlementIsNum) {
  const Value v = EvalSource(
      "=ODDFPRICE(DATE(2008,10,1), DATE(2021,3,1), DATE(2008,10,15), DATE(2009,3,1), 0.0785, 0.0625, 100, 2, 1)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(FinancialOddf, OddfPriceSettlementEqualFirstCouponIsNum) {
  const Value v = EvalSource(
      "=ODDFPRICE(DATE(2009,3,1), DATE(2021,3,1), DATE(2008,10,15), DATE(2009,3,1), 0.0785, 0.0625, 100, 2, 1)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(FinancialOddf, OddfPriceSettlementAfterFirstCouponIsNum) {
  const Value v = EvalSource(
      "=ODDFPRICE(DATE(2009,4,1), DATE(2021,3,1), DATE(2008,10,15), DATE(2009,3,1), 0.0785, 0.0625, 100, 2, 1)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(FinancialOddf, OddfPriceFirstCouponEqualMaturityIsNum) {
  const Value v = EvalSource(
      "=ODDFPRICE(DATE(2008,11,11), DATE(2009,3,1), DATE(2008,10,15), DATE(2009,3,1), 0.0785, 0.0625, 100, 2, 1)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(FinancialOddf, OddfPriceFirstCouponAfterMaturityIsNum) {
  const Value v = EvalSource(
      "=ODDFPRICE(DATE(2008,11,11), DATE(2009,1,1), DATE(2008,10,15), DATE(2009,3,1), 0.0785, 0.0625, 100, 2, 1)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(FinancialOddf, OddfPriceFrequencyThreeIsNum) {
  const Value v = EvalSource(
      "=ODDFPRICE(DATE(2008,11,11), DATE(2021,3,1), DATE(2008,10,15), DATE(2009,3,1), 0.0785, 0.0625, 100, 3, 1)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(FinancialOddf, OddfPriceFrequencyZeroIsNum) {
  const Value v = EvalSource(
      "=ODDFPRICE(DATE(2008,11,11), DATE(2021,3,1), DATE(2008,10,15), DATE(2009,3,1), 0.0785, 0.0625, 100, 0, 1)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(FinancialOddf, OddfPriceBasisFiveIsNum) {
  const Value v = EvalSource(
      "=ODDFPRICE(DATE(2008,11,11), DATE(2021,3,1), DATE(2008,10,15), DATE(2009,3,1), 0.0785, 0.0625, 100, 2, 5)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(FinancialOddf, OddfPriceBasisNegativeIsNum) {
  const Value v = EvalSource(
      "=ODDFPRICE(DATE(2008,11,11), DATE(2021,3,1), DATE(2008,10,15), DATE(2009,3,1), 0.0785, 0.0625, 100, 2, -1)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(FinancialOddf, OddfPriceNegativeRateIsNum) {
  const Value v = EvalSource(
      "=ODDFPRICE(DATE(2008,11,11), DATE(2021,3,1), DATE(2008,10,15), DATE(2009,3,1), -0.01, 0.0625, 100, 2, 1)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(FinancialOddf, OddfPriceNegativeYieldIsNum) {
  const Value v = EvalSource(
      "=ODDFPRICE(DATE(2008,11,11), DATE(2021,3,1), DATE(2008,10,15), DATE(2009,3,1), 0.0785, -0.01, 100, 2, 1)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(FinancialOddf, OddfPriceZeroRedemptionIsNum) {
  const Value v = EvalSource(
      "=ODDFPRICE(DATE(2008,11,11), DATE(2021,3,1), DATE(2008,10,15), DATE(2009,3,1), 0.0785, 0.0625, 0, 2, 1)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(FinancialOddf, OddfPriceNegativeRedemptionIsNum) {
  const Value v = EvalSource(
      "=ODDFPRICE(DATE(2008,11,11), DATE(2021,3,1), DATE(2008,10,15), DATE(2009,3,1), 0.0785, 0.0625, -50, 2, 1)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

// ---------------------------------------------------------------------------
// ODDFYIELD -- domain / validation errors.
// ---------------------------------------------------------------------------

TEST(FinancialOddf, OddfYieldIssueEqualSettlementIsNum) {
  const Value v = EvalSource(
      "=ODDFYIELD(DATE(2008,10,15), DATE(2021,3,1), DATE(2008,10,15), DATE(2009,3,1), 0.0785, 113.5, 100, 2, 1)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(FinancialOddf, OddfYieldSettlementAfterFirstCouponIsNum) {
  const Value v = EvalSource(
      "=ODDFYIELD(DATE(2009,4,1), DATE(2021,3,1), DATE(2008,10,15), DATE(2009,3,1), 0.0785, 113.5, 100, 2, 1)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(FinancialOddf, OddfYieldFirstCouponAfterMaturityIsNum) {
  const Value v = EvalSource(
      "=ODDFYIELD(DATE(2008,11,11), DATE(2009,1,1), DATE(2008,10,15), DATE(2009,3,1), 0.0785, 113.5, 100, 2, 1)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(FinancialOddf, OddfYieldFrequencyThreeIsNum) {
  const Value v = EvalSource(
      "=ODDFYIELD(DATE(2008,11,11), DATE(2021,3,1), DATE(2008,10,15), DATE(2009,3,1), 0.0785, 113.5, 100, 3, 1)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(FinancialOddf, OddfYieldBasisFiveIsNum) {
  const Value v = EvalSource(
      "=ODDFYIELD(DATE(2008,11,11), DATE(2021,3,1), DATE(2008,10,15), DATE(2009,3,1), 0.0785, 113.5, 100, 2, 5)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(FinancialOddf, OddfYieldNegativeRateIsNum) {
  const Value v = EvalSource(
      "=ODDFYIELD(DATE(2008,11,11), DATE(2021,3,1), DATE(2008,10,15), DATE(2009,3,1), -0.01, 113.5, 100, 2, 1)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(FinancialOddf, OddfYieldZeroPriceIsNum) {
  const Value v = EvalSource(
      "=ODDFYIELD(DATE(2008,11,11), DATE(2021,3,1), DATE(2008,10,15), DATE(2009,3,1), 0.0785, 0, 100, 2, 1)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(FinancialOddf, OddfYieldNegativePriceIsNum) {
  const Value v = EvalSource(
      "=ODDFYIELD(DATE(2008,11,11), DATE(2021,3,1), DATE(2008,10,15), DATE(2009,3,1), 0.0785, -50, 100, 2, 1)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(FinancialOddf, OddfYieldZeroRedemptionIsNum) {
  const Value v = EvalSource(
      "=ODDFYIELD(DATE(2008,11,11), DATE(2021,3,1), DATE(2008,10,15), DATE(2009,3,1), 0.0785, 113.5, 0, 2, 1)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(FinancialOddf, OddfYieldUnreachablePriceIsNum) {
  // No yield can reach a price this far above the bond's theoretical yld=0
  // ceiling, so the solver must surface #NUM! rather than a boundary value.
  const Value v = EvalSource(
      "=ODDFYIELD(DATE(2008,11,11), DATE(2021,3,1), DATE(2008,10,15), DATE(2009,3,1), 0.0785, 100000, 100, 2, 1)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

// ---------------------------------------------------------------------------
// ODDFPRICE / ODDFYIELD -- dispatcher / propagation behaviour.
// ---------------------------------------------------------------------------

TEST(FinancialOddf, OddfPriceErrorInArgPropagates) {
  // `propagate_errors = true` short-circuits before the impl runs;
  // the first `#N/A` argument flows through unchanged.
  const Value v =
      EvalSource("=ODDFPRICE(NA(), DATE(2021,3,1), DATE(2008,10,15), DATE(2009,3,1), 0.0785, 0.0625, 100, 2, 1)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::NA);
}

TEST(FinancialOddf, OddfYieldErrorInArgPropagates) {
  const Value v = EvalSource(
      "=ODDFYIELD(DATE(2008,11,11), DATE(2021,3,1), DATE(2008,10,15), DATE(2009,3,1), NA(), 113.5, 100, 2, 1)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::NA);
}

TEST(FinancialOddf, OddfPriceTooFewArgsIsValue) {
  // arity 7 is below the min_arity of 8.
  const Value v =
      EvalSource("=ODDFPRICE(DATE(2008,11,11), DATE(2021,3,1), DATE(2008,10,15), DATE(2009,3,1), 0.0785, 0.0625, 100)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(FinancialOddf, OddfPriceTooManyArgsIsValue) {
  // arity 10 exceeds max_arity of 9.
  const Value v = EvalSource(
      "=ODDFPRICE(DATE(2008,11,11), DATE(2021,3,1), DATE(2008,10,15), DATE(2009,3,1), 0.0785, 0.0625, 100, 2, 1, 0)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(FinancialOddf, OddfYieldTooFewArgsIsValue) {
  const Value v =
      EvalSource("=ODDFYIELD(DATE(2008,11,11), DATE(2021,3,1), DATE(2008,10,15), DATE(2009,3,1), 0.0785, 113.5, 100)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(FinancialOddf, OddfYieldTooManyArgsIsValue) {
  const Value v = EvalSource(
      "=ODDFYIELD(DATE(2008,11,11), DATE(2021,3,1), DATE(2008,10,15), DATE(2009,3,1), 0.0785, 113.5, 100, 2, 1, 0)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

// ---------------------------------------------------------------------------
// ODDFYIELD -- convergence robustness.
// ---------------------------------------------------------------------------

TEST(FinancialOddf, OddfYieldConvergesFromMicrosoftHeuristic) {
  // The Microsoft "approximate yield" initial guess is the only
  // public formula and is reliably within a few percent of the truth.
  // Verify it converges from a far-off price (deep discount). Bonds
  // trading well below par (yld >> rate) are the most adversarial
  // case for the heuristic.
  const Value yld_v = EvalSource(
      "=ODDFYIELD(DATE(2008,11,11), DATE(2021,3,1), DATE(2008,10,15), DATE(2009,3,1), 0.0785, 60, 100, 2, 1)");
  ASSERT_TRUE(yld_v.is_number());
  // Round-trip: pricing the recovered yield must reproduce the input.
  char buf[64];
  std::snprintf(buf, sizeof(buf), "%.17g", yld_v.as_number());
  const std::string price_src =
      std::string("=ODDFPRICE(DATE(2008,11,11), DATE(2021,3,1), DATE(2008,10,15), DATE(2009,3,1), 0.0785, ") + buf +
      ", 100, 2, 1)";
  const Value price_v = EvalSource(price_src);
  ASSERT_TRUE(price_v.is_number());
  EXPECT_NEAR(price_v.as_number(), 60.0, 1e-9);
}

TEST(FinancialOddf, OddfYieldConvergesFromHighPremium) {
  // Deep premium (yld << rate). Same robustness check.
  const Value yld_v = EvalSource(
      "=ODDFYIELD(DATE(2008,11,11), DATE(2021,3,1), DATE(2008,10,15), DATE(2009,3,1), 0.0785, 140, 100, 2, 1)");
  ASSERT_TRUE(yld_v.is_number());
  char buf[64];
  std::snprintf(buf, sizeof(buf), "%.17g", yld_v.as_number());
  const std::string price_src =
      std::string("=ODDFPRICE(DATE(2008,11,11), DATE(2021,3,1), DATE(2008,10,15), DATE(2009,3,1), 0.0785, ") + buf +
      ", 100, 2, 1)";
  const Value price_v = EvalSource(price_src);
  ASSERT_TRUE(price_v.is_number());
  EXPECT_NEAR(price_v.as_number(), 140.0, 1e-9);
}

TEST(FinancialOddf, OddfYieldLowYieldRoundTrip) {
  const Value yld_v = EvalSource(
      "=ODDFYIELD(DATE(2024,1,1), DATE(2054,1,1), DATE(2023,1,1), DATE(2024,7,1), 0.005, "
      "ODDFPRICE(DATE(2024,1,1), DATE(2054,1,1), DATE(2023,1,1), DATE(2024,7,1), 0.005, 0.0125, 100, 2, 0), "
      "100, 2, 0)");
  ASSERT_TRUE(yld_v.is_number());
  EXPECT_NEAR(yld_v.as_number(), 0.0125, 1e-9);
}

TEST(FinancialOddf, OddfYieldMatchesExcelValueWithinOneUlp) {
  // Excel's iteration divides by the regular-bond derivative, so its result
  // sits ~1e-12 from the exact root; the engine reproduces it to the last bit.
  const Value v = EvalSource(
      "=ODDFYIELD(DATE(2008,11,11), DATE(2021,3,1), DATE(2008,10,15), DATE(2009,3,1), 0.0575, 84.5, 100, 2, 0)");
  ASSERT_TRUE(v.is_number());
  EXPECT_NEAR(v.as_number(), 0.07724554159729888, 2e-17);
}

// Quasi periods before a long first coupon step from settlement itself, and only a month-end first coupon moves
// settlement to its month end.
TEST(FinancialOddf, QuasiPeriodsStepFromSettlement) {
  const struct {
    const char* formula;
    double expected;
  } cases[] = {
      {"=ODDFPRICE(38561,39811,38457,39080,0.05,0.04,100,2,0)", 102.96417991454895},
      {"=ODDFYIELD(38561,39811,38457,39080,0.05,95,100,2,0)", 0.06549198040483657},
      {"=ODDFPRICE(38640,39811,38457,39080,0.05,0.04,100,2,0)", 102.78283248779306},
      {"=ODDFYIELD(38640,39811,38457,39080,0.05,95,100,2,0)", 0.0664477806308238},
      {"=ODDFPRICE(38561,39812,38457,39081,0.05,0.04,100,2,0)", 102.96582378978962},
      {"=ODDFYIELD(38561,39812,38457,39081,0.05,95,100,2,0)", 0.06547659392201337},
      {"=ODDFPRICE(38593,39812,38457,39081,0.05,0.04,100,2,0)", 102.89191494258873},
      {"=ODDFYIELD(38593,39812,38457,39081,0.05,95,100,2,0)", 0.0658398955683033},
      {"=ODDFPRICE(38640,39812,38457,39081,0.05,0.04,100,2,0)", 102.78449034765367},
      {"=ODDFYIELD(38640,39812,38457,39081,0.05,95,100,2,0)", 0.06643046349404724},
      {"=ODDFPRICE(38439,39690,38336,38959,0.05,0.04,100,2,0)", 102.96734519123798},
      {"=ODDFYIELD(38439,39690,38336,38959,0.05,95,100,2,0)", 0.0654847519441447},
      {"=ODDFPRICE(38471,39690,38336,38959,0.05,0.04,100,2,0)", 102.89334664504321},
      {"=ODDFYIELD(38471,39690,38336,38959,0.05,95,100,2,0)", 0.06584780125787781},
      {"=ODDFPRICE(38518,39690,38336,38959,0.05,0.04,100,2,0)", 102.78578838334121},
      {"=ODDFYIELD(38518,39690,38336,38959,0.05,95,100,2,0)", 0.06643796687900984},
  };
  for (const auto& c : cases) {
    const Value v = EvalSource(c.formula);
    ASSERT_TRUE(v.is_number()) << c.formula;
    EXPECT_EQ(v.as_number(), c.expected) << c.formula;
  }
}

}  // namespace
}  // namespace eval
}  // namespace formulon
