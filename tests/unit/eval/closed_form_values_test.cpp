// Exact values of the power core, SERIESSUM, the normal density and the
// exponential distribution.

#include <array>
#include <cstddef>
#include <string>

#include "eval/coerce.h"
#include "gtest/gtest.h"
#include "util/test_eval_helpers.h"
#include "utils/error.h"
#include "value.h"

namespace formulon {
namespace eval {
namespace {

using formulon::test::EvalSource;

void ExpectNum(const std::string& formula, double expected) {
  const Value v = EvalSource(formula);
  ASSERT_TRUE(v.is_number()) << formula << " kind=" << static_cast<int>(v.kind());
  EXPECT_EQ(v.as_number(), expected) << formula;
}

TEST(PowerOfTen, MatchesExcelValues) {
  ExpectNum("=10^100", 1e100);
  ExpectNum("=10^200", 1e200);
  ExpectNum("=10^300", 1e300);
  ExpectNum("=10^308", 1e308);
  ExpectNum("=POWER(10,150)", 1e150);
  ExpectNum("=10^-5", 1e-5);
  const Value over = EvalSource("=10^309");
  ASSERT_TRUE(over.is_error());
  EXPECT_EQ(over.as_error(), ErrorCode::Num);
}

// Every power of ten is the correctly rounded literal, bit for bit.
TEST(PowerOfTen, EveryExponentIsTheCorrectlyRoundedValue) {
  static constexpr double kPowersOfTen[] = {
      1e0,   1e1,   1e2,   1e3,   1e4,   1e5,   1e6,   1e7,   1e8,   1e9,   1e10,  1e11,  1e12,  1e13,  1e14,  1e15,
      1e16,  1e17,  1e18,  1e19,  1e20,  1e21,  1e22,  1e23,  1e24,  1e25,  1e26,  1e27,  1e28,  1e29,  1e30,  1e31,
      1e32,  1e33,  1e34,  1e35,  1e36,  1e37,  1e38,  1e39,  1e40,  1e41,  1e42,  1e43,  1e44,  1e45,  1e46,  1e47,
      1e48,  1e49,  1e50,  1e51,  1e52,  1e53,  1e54,  1e55,  1e56,  1e57,  1e58,  1e59,  1e60,  1e61,  1e62,  1e63,
      1e64,  1e65,  1e66,  1e67,  1e68,  1e69,  1e70,  1e71,  1e72,  1e73,  1e74,  1e75,  1e76,  1e77,  1e78,  1e79,
      1e80,  1e81,  1e82,  1e83,  1e84,  1e85,  1e86,  1e87,  1e88,  1e89,  1e90,  1e91,  1e92,  1e93,  1e94,  1e95,
      1e96,  1e97,  1e98,  1e99,  1e100, 1e101, 1e102, 1e103, 1e104, 1e105, 1e106, 1e107, 1e108, 1e109, 1e110, 1e111,
      1e112, 1e113, 1e114, 1e115, 1e116, 1e117, 1e118, 1e119, 1e120, 1e121, 1e122, 1e123, 1e124, 1e125, 1e126, 1e127,
      1e128, 1e129, 1e130, 1e131, 1e132, 1e133, 1e134, 1e135, 1e136, 1e137, 1e138, 1e139, 1e140, 1e141, 1e142, 1e143,
      1e144, 1e145, 1e146, 1e147, 1e148, 1e149, 1e150, 1e151, 1e152, 1e153, 1e154, 1e155, 1e156, 1e157, 1e158, 1e159,
      1e160, 1e161, 1e162, 1e163, 1e164, 1e165, 1e166, 1e167, 1e168, 1e169, 1e170, 1e171, 1e172, 1e173, 1e174, 1e175,
      1e176, 1e177, 1e178, 1e179, 1e180, 1e181, 1e182, 1e183, 1e184, 1e185, 1e186, 1e187, 1e188, 1e189, 1e190, 1e191,
      1e192, 1e193, 1e194, 1e195, 1e196, 1e197, 1e198, 1e199, 1e200, 1e201, 1e202, 1e203, 1e204, 1e205, 1e206, 1e207,
      1e208, 1e209, 1e210, 1e211, 1e212, 1e213, 1e214, 1e215, 1e216, 1e217, 1e218, 1e219, 1e220, 1e221, 1e222, 1e223,
      1e224, 1e225, 1e226, 1e227, 1e228, 1e229, 1e230, 1e231, 1e232, 1e233, 1e234, 1e235, 1e236, 1e237, 1e238, 1e239,
      1e240, 1e241, 1e242, 1e243, 1e244, 1e245, 1e246, 1e247, 1e248, 1e249, 1e250, 1e251, 1e252, 1e253, 1e254, 1e255,
      1e256, 1e257, 1e258, 1e259, 1e260, 1e261, 1e262, 1e263, 1e264, 1e265, 1e266, 1e267, 1e268, 1e269, 1e270, 1e271,
      1e272, 1e273, 1e274, 1e275, 1e276, 1e277, 1e278, 1e279, 1e280, 1e281, 1e282, 1e283, 1e284, 1e285, 1e286, 1e287,
      1e288, 1e289, 1e290, 1e291, 1e292, 1e293, 1e294, 1e295, 1e296, 1e297, 1e298, 1e299, 1e300, 1e301, 1e302, 1e303,
      1e304, 1e305, 1e306, 1e307, 1e308};
  static_assert(sizeof(kPowersOfTen) / sizeof(kPowersOfTen[0]) == 309U);
  for (std::size_t n = 0; n < 309U; ++n) {
    const auto power = apply_pow_ieee(10.0, static_cast<double>(n));
    ASSERT_TRUE(static_cast<bool>(power)) << n;
    EXPECT_EQ(power.value(), kPowersOfTen[n]) << n;
  }
}

constexpr std::array<double, 171> CompiledFactorials() {
  std::array<double, 171> table{};
  for (std::size_t n = 0; n < table.size(); ++n) {
    table[n] = 1.0;
    for (std::size_t i = n; i >= 1; --i) {
      table[n] *= static_cast<double>(i);
    }
  }
  return table;
}

// Every factorial computed at run time equals the compiler's product, bit for bit.
TEST(Factorial, EveryArgumentIsTheBackwardProduct) {
  static constexpr std::array<double, 171> kFactorials = CompiledFactorials();
  for (std::size_t n = 0; n < kFactorials.size(); ++n) {
    ExpectNum("=FACT(" + std::to_string(n) + ")", kFactorials[n]);
  }
}

TEST(SeriesSumExponent, MatchesExcelValues) {
  ExpectNum("=SERIESSUM(1.5,0,0.1,{1;1;1;1;1;1;1;1;1;1;1;1})", 15.145276319531888);
  ExpectNum("=SERIESSUM(1.5,1,0.1,{1;1;1;1;1;1;1;1;1;1;1;1})", 22.71791447929784);
  ExpectNum("=SERIESSUM(1.5,0.2,0.1,{1;1;1;1;1;1;1;1;1;1;1;1})", 16.424624635521308);
  ExpectNum("=SERIESSUM(10,100,100,{1;1;1})", 1e300);
}

TEST(SeriesSumExponent, NegativeBaseDropsFractionalTerms) {
  ExpectNum("=SERIESSUM(-2.2,0,0.5,{1;2})", 1.0);
  ExpectNum("=SERIESSUM(-8,1/3,1,{1})", 0.0);
  ExpectNum("=SERIESSUM(-2.2,0,1,{1;2})", -3.4000000000000004);
}

TEST(NormalDensity, MatchesExcelValues) {
  ExpectNum("=PHI(4.2697)", 4.387755789814979e-05);
  ExpectNum("=PHI(5.7036)", 3.442561205188857e-08);
  ExpectNum("=PHI(-2.8921)", 0.006090289032507509);
  ExpectNum("=PHI(38.5)", 0.0);
  ExpectNum("=NORM.DIST(17.947,-3.482,1.962,FALSE)", 2.538700187017102e-27);
  ExpectNum("=NORM.DIST(19.353,-7.699,3.836,FALSE)", 1.6509151245796868e-12);
  ExpectNum("=NORM.DIST(3.474,2.227,1.206,FALSE)", 0.19382061706176956);
  ExpectNum("=NORM.DIST(39,1,1,FALSE)", 0.0);
  ExpectNum("=NORM.S.DIST(4.493,FALSE)", 1.6494838680992867e-05);
  ExpectNum("=NORM.S.DIST(-3.1222,FALSE)", 0.0030488068756613657);
}

TEST(ExponentialDistribution, MatchesExcelValues) {
  ExpectNum("=EXPON.DIST(6.999,4.305,TRUE)", 0.9999999999999178);
  ExpectNum("=EXPON.DIST(6.999,4.305,FALSE)", 3.5349117938495164e-13);
  ExpectNum("=EXPONDIST(19.898,1.523,TRUE)", 0.9999999999999309);
  ExpectNum("=EXPON.DIST(19.898,1.523,FALSE)", 1.0508866987863447e-13);
  ExpectNum("=EXPON.DIST(1E-300,1,TRUE)", 1e-300);
  ExpectNum("=EXPON.DIST(1E-300,1,FALSE)", 1.0);
  ExpectNum("=EXPON.DIST(745,1,TRUE)", 1.0);
  ExpectNum("=EXPON.DIST(745,1,FALSE)", 0.0);
}

}  // namespace
}  // namespace eval
}  // namespace formulon
