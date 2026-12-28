//
// In a 1904 book the bond, coupon and discount functions and YEARFRAC compute on the day after the one a serial names,
// and return coupon dates moved back by the same day, as do AMORDEGRC and AMORLINC. DAYS360, EDATE and ACCRINT use the
// dates as they are.

#include <cstddef>
#include <string_view>

#include "eval/eval_context.h"
#include "eval/function_registry.h"
#include "eval/tree_walker.h"
#include "gtest/gtest.h"
#include "parser/ast.h"
#include "parser/parser.h"
#include "test_eval_helpers.h"
#include "utils/arena.h"
#include "utils/error.h"
#include "value.h"

namespace formulon {
namespace {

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
  return eval::evaluate(*root, eval_arena, eval::default_registry(), eval::test::mac_context().with_date1904(true));
}

struct NumberCase {
  const char* formula;
  double expected;
};

template <std::size_t N>
void ExpectNumbers(const NumberCase (&cases)[N]) {
  for (const NumberCase& c : cases) {
    const Value v = EvalSource1904(c.formula);
    ASSERT_TRUE(v.is_number()) << c.formula << ": " << v.debug_to_string();
    EXPECT_EQ(v.as_number(), c.expected) << c.formula;
  }
}

TEST(SecurityDates1904, CountFromTheDayAfterTheSerial) {
  constexpr NumberCase cases[] = {
      {"=COUPPCD(37078,37984,2)", 37070.0},
      {"=COUPDAYBS(37078,37984,2,0)", 8.0},
      {"=PRICE(37078,37984,0.05,0.04,100,2,0)", 102.33574417206594},
      {"=PRICE(37078,37984,0.05,0.04,100,2,1)", 102.33619953681449},
      {"=YIELD(37078,37984,0.05,95,100,2,0)", 0.07239708155094401},
      {"=DURATION(37078,37984,0.05,0.04,2,0)", 2.3603750787885818},
      {"=YEARFRAC(37078,37984,4)", 2.477777777777778},
      {"=COUPPCD(37078,38044,2)", 36948.0},
      {"=COUPNCD(37078,38044,2)", 37132.0},
      {"=COUPDAYBS(37078,38044,2,0)", 128.0},
      {"=YIELD(37078,38044,0.05,95,100,2,0)", 0.07103396902157373},
      {"=DURATION(37078,38044,0.05,0.04,2,0)", 2.4702357276966653},
      {"=DISC(37132,37985,97,100,0)", 0.012841854934601675},
      {"=DISC(37132,37985,97,100,1)", 0.01284583821805394},
      {"=INTRATE(37132,37985,97,100,0)", 0.013239025705774912},
      {"=RECEIVED(37132,37985,97,0.05,0)", 109.8285894008492},
      {"=PRICEDISC(37132,37985,0.05,100,0)", 88.31944444444444},
      {"=YIELDDISC(37132,37985,97,100,0)", 0.013239025705774912},
      {"=YEARFRAC(37132,37985,0)", 2.3361111111111112},
      {"=ACCRINTM(37132,37985,0.05,1000,0)", 116.80555555555556},
      {"=ODDLPRICE(37132,37985,37087,0.05,0.04,100,2,0)", 102.07154309069765},
      {"=INTRATE(37254,37786,97,100,0)", 0.021167339579005136},
      {"=RECEIVED(37254,37786,97,0.05,0)", 104.64489062031765},
      {"=PRICEDISC(37254,37786,0.05,100,0)", 92.69444444444444},
      {"=YIELDDISC(37254,37786,97,100,0)", 0.021167339579005136},
      {"=ACCRINTM(37254,37786,0.05,1000,0)", 73.05555555555556},
      {"=ODDLPRICE(37254,37786,37209,0.05,0.04,100,2,0)", 101.3327997060676},
      {"=PRICEMAT(37085,37785,37040,0.05,0.04,0)", 101.73568111455108},
      {"=YIELDMAT(37085,37785,37040,0.05,95,0)", 0.07956805910770108},
      {"=MDURATION(37078,37984,0.05,0.04,2,0)", 2.3140932144986097},
      {"=MDURATION(37078,37984,0.05,0.04,2,1)", 2.3145668338980605},
      {"=ODDLYIELD(37078,37984,37033,0.05,95,100,2,4)", 0.07340085412850489},
      {"=ODDFPRICE(37078,37984,37033,37619,0.05,0.04,100,2,0)", 100.14968825141926},
      {"=ODDFPRICE(37078,37984,37033,37619,0.05,0.04,100,2,1)", 100.14896082067072},
      {"=ODDFYIELD(37078,37984,37033,37619,0.05,95,100,2,0)", 0.05858378810718663},
      {"=ODDFYIELD(37078,37984,37033,37619,0.05,95,100,2,1)", 0.05857732978103039},
      {"=ODDLYIELD(36979,37862,36934,0.05,95,100,2,4)", 0.07391308702314546},
  };
  ExpectNumbers(cases);
}

TEST(SecurityDates1904, OtherDateFunctionsUseTheSerialAsItIs) {
  constexpr NumberCase cases[] = {
      {"=DAYS360(37132,37985)", 840.0},
      {"=ACCRINT(37132,37985,37985,0.05,1000,2,0)", 116.66666666666667},
      {"=EDATE(37985,-6)", 37801.0},
      {"=ACCRINT(37132,37285,37985,0.05,1000,2,0)", 116.66666666666667},
      {"=ACCRINT(37132,37285,37985,0.05,1000,2,1)", 116.71195652173914},
      {"=ACCRINT(37132,37285,37985,0.05,1000,2,4)", 116.66666666666667},
      {"=ACCRINT(37078,37231,37984,0.05,1000,2,0)", 124.02777777777779},
      {"=ACCRINT(37078,37231,37984,0.05,1000,2,1)", 124.04371584699454},
      {"=ACCRINT(37078,37231,37984,0.05,1000,2,4)", 124.02777777777779},
  };
  ExpectNumbers(cases);
}

TEST(SecurityDates1904, DepreciationCountsFromTheDayAfterTheSerial) {
  constexpr NumberCase cases[] = {
      {"=AMORDEGRC(1000,37078,37231,100,0,0.15,0)", 156.0},
      {"=AMORDEGRC(1000,37078,37231,100,0,0.15,1)", 157.0},
      {"=AMORDEGRC(1000,37078,37231,100,0,0.15,4)", 156.0},
      {"=AMORDEGRC(1000,36949,37255,100,0,0.15,0)", 313.0},
      {"=AMORDEGRC(1000,36949,37255,100,0,0.15,4)", 313.0},
      {"=AMORLINC(1000,36949,37255,100,0,0.15,0)", 125.0},
      {"=AMORLINC(1000,36949,37255,100,0,0.15,4)", 125.0},
      {"=AMORDEGRC(1000,36949,37255,100,1,0.15,0)", 258.0},
      {"=AMORLINC(1000,37132,37255,100,0,0.15,0)", 50.41666666666667},
      {"=AMORLINC(1000,36583,37255,100,0,0.15,0)", 275.41666666666663},
      {"=AMORLINC(1000,36583,37255,100,0,0.15,1)", 275.8196721311475},
      {"=AMORLINC(1000,37132,37255,100,0,0.15,1)", 50.54794520547945},
  };
  ExpectNumbers(cases);
}

// A first period after the last security date charges a full year under every basis.
TEST(SecurityDates1904, DepreciationAfterTheLastAcceptedDate) {
  constexpr NumberCase cases[] = {
      {"=AMORDEGRC(1000,2955371,2955541,100,0,0.15,0)", 174.0},
      {"=AMORLINC(1000,2955371,2955541,100,0,0.15,0)", 69.58333333333333},
      {"=AMORDEGRC(1000,2955372,2955542,100,0,0.15,0)", 375.0},
      {"=AMORLINC(1000,2955372,2955542,100,0,0.15,0)", 150.0},
      {"=AMORDEGRC(1000,2955372,2955542,100,1,0.15,0)", 234.0},
      {"=AMORDEGRC(1000,2956833,2957003,100,0,0.15,0)", 375.0},
      {"=AMORLINC(1000,2956833,2957003,100,0,0.15,0)", 150.0},
      {"=AMORLINC(1000,2956833,2957003,100,1,0.15,0)", 150.0},
      {"=AMORDEGRC(1000,2955372,2955542,100,0,0.15,1)", 375.0},
      {"=AMORDEGRC(1000,2955372,2955542,100,1,0.15,3)", 234.0},
      {"=AMORDEGRC(1000,2955372,2955542,100,3,0.15,4)", 92.0},
      {"=AMORDEGRC(1000,2955372,2955542,100,5,0.15,1)", 0.0},
      {"=AMORLINC(1000,2955372,2955542,100,0,0.15,1)", 150.0},
      {"=AMORLINC(1000,2955372,2955542,100,5,0.15,3)", 150.0},
      {"=AMORLINC(1000,2955372,2955542,100,6,0.15,4)", 0.0},
  };
  ExpectNumbers(cases);
}

// One year from settlement is counted on the days the serials name, and must end inside the calendar.
TEST(SecurityDates1904, TBillTermLimit) {
  constexpr NumberCase cases[] = {
      {"=TBILLPRICE(36218,36583,0.05)", 94.93055555555556},
      {"=TBILLPRICE(36583,36949,0.05)", 94.91666666666667},
      {"=TBILLPRICE(36584,36950,0.05)", 94.91666666666667},
  };
  ExpectNumbers(cases);
  for (const char* formula : {"=TBILLPRICE(36218,36584,0.05)", "=TBILLPRICE(36584,36951,0.05)",
                              "=TBILLPRICE(2956831,2957001,0.05)", "=TBILLPRICE(2956832,2957002,0.05)"}) {
    const Value v = EvalSource1904(formula);
    ASSERT_TRUE(v.is_error()) << formula;
    EXPECT_EQ(v.as_error(), ErrorCode::Num) << formula;
  }
}

// COUPNUM needs the coupon date before settlement to be serial 0 or later.
TEST(SecurityDates1904, CouponCountAtTheFirstDay) {
  constexpr NumberCase cases[] = {
      {"=COUPNUM(0,366,2,0)", 2.0},
      {"=COUPNUM(30,200,2,0)", 1.0},
      {"=COUPNUM(59,400,2,0)", 2.0},
  };
  ExpectNumbers(cases);
  for (const char* formula : {"=COUPNUM(0,200,2,0)", "=COUPNUM(1,400,2,0)", "=COUPNUM(30,400,2,0)"}) {
    const Value v = EvalSource1904(formula);
    ASSERT_TRUE(v.is_error()) << formula;
    EXPECT_EQ(v.as_error(), ErrorCode::Num) << formula;
  }
}

TEST(SecurityDates1904, TheLastAcceptedDate) {
  constexpr NumberCase cases[] = {
      {"=DISC(2955300,2955541,97,100,0)", 0.0455696202531646},
      {"=YEARFRAC(2955300,2955541,1)", 0.6602739726027397},
      {"=MDURATION(2955371,2955541,0.05,0.04,2,0)", 0.4520697167755992},
      {"=ODDFPRICE(2955141,2955541,2955096,2955176,0.05,0.04,100,2,0)", 101.06463330903532},
      {"=TBILLPRICE(2955372,2955542,0.05)", 97.63888888888889},
      {"=TBILLYIELD(2955372,2955542,97)", 0.06549423893268648},
  };
  ExpectNumbers(cases);
}

TEST(SecurityDates1904, ALaterDateIsNum) {
  constexpr const char* formulas[] = {
      "=DURATION(2955300,2955542,0.05,0.04,2,0)",
      "=DISC(2955300,2955542,97,100,0)",
      "=INTRATE(2955300,2955542,97,100,0)",
      "=RECEIVED(2955300,2955542,97,0.05,0)",
      "=PRICEDISC(2955300,2955542,0.05,100,0)",
      "=YIELDDISC(2955300,2955542,97,100,0)",
      "=YEARFRAC(2955300,2955542,0)",
      "=ACCRINTM(2955300,2955542,0.05,1000,0)",
      "=PRICEMAT(2955300,2955542,2955255,0.05,0.04,0)",
      "=YIELDMAT(2955300,2955542,2955255,0.05,95,0)",
      "=MDURATION(2955372,2955542,0.05,0.04,2,0)",
      "=ODDFPRICE(2955142,2955542,2955097,2955177,0.05,0.04,100,2,0)",
      "=ODDFYIELD(2955142,2955542,2955097,2955177,0.05,95,100,2,0)",
      "=TBILLPRICE(2956833,2957003,0.05)",
      "=TBILLYIELD(2956833,2957003,97)",
      "=TBILLEQ(2956833,2957003,0.05)",
      "=PRICE(2956000,2957003,0.05,0.04,100,2)",
  };
  for (const char* formula : formulas) {
    const Value v = EvalSource1904(formula);
    ASSERT_TRUE(v.is_error()) << formula;
    EXPECT_EQ(v.as_error(), ErrorCode::Num) << formula;
  }
}

// Past that date the coupon functions still answer: the count is right, and the coupon period runs from the calendar's
// first day to maturity.
TEST(SecurityDates1904, CouponFunctionsAfterTheLastAcceptedDate) {
  constexpr NumberCase cases[] = {
      {"=COUPPCD(2956000,2957003,1)", -1462.0},       {"=COUPNCD(2956000,2957003,4)", 2957003.0},
      {"=COUPNUM(2956000,2957003,4)", 11.0},          {"=COUPNUM(2956000,2956972,2)", 6.0},
      {"=COUPDAYBS(2955000,2955542,1,1)", 2956462.0}, {"=COUPDAYSNC(2955000,2955542,1,1)", 542.0},
      {"=COUPDAYS(2955000,2955542,1,1)", 2957004.0},  {"=COUPDAYSNC(2955000,2955542,2,2)", 542.0},
  };
  ExpectNumbers(cases);
  // The 30/360 bases have no days left in such a period.
  for (const char* formula : {"=COUPDAYSNC(2955000,2955542,2,0)", "=COUPDAYSNC(2955530,2957003,2,4)"}) {
    const Value v = EvalSource1904(formula);
    ASSERT_TRUE(v.is_error()) << formula;
    EXPECT_EQ(v.as_error(), ErrorCode::Num) << formula;
  }
}

// A purchase on February 29 counts from the 28th under the actual-day bases.
TEST(SecurityDates1904, DepreciationFromFebruary29) {
  constexpr NumberCase cases[] = {
      {"=AMORDEGRC(1000,36583,37255,100,0,0.15,1)", 690.0},
      {"=AMORDEGRC(1000,36583,37255,100,1,0.15,1)", 116.0},
      {"=AMORLINC(1000,36583,37255,100,0,0.15,1)", 275.8196721311475},
  };
  ExpectNumbers(cases);
}

}  // namespace
}  // namespace formulon
