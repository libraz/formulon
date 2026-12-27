#include "utils/date_time.h"

#include <cstdint>
#include <cstring>
#include <limits>
#include <vector>

#include "gtest/gtest.h"

namespace formulon::date_time {
namespace {

TEST(DateTimeNormalization, ZeroDayRewindsAcrossMarchInBothEpochs) {
  EXPECT_EQ(days_from_civil(2024, 3, 0), days_from_civil(2024, 2, 29));
  EXPECT_EQ(days_from_civil(2023, 3, 0), days_from_civil(2023, 2, 28));
  for (bool date1904 : {false, true}) {
    EXPECT_EQ(serial_from_ymd(2024, 3, 0, date1904), serial_from_ymd(2024, 2, 29, date1904));
  }
}

TEST(DateTimeNormalization, MonthOverflowUsesCalendarMonthLengths) {
  EXPECT_EQ(days_from_civil(2023, 15, 1), days_from_civil(2024, 3, 1));
  EXPECT_EQ(days_from_civil(2024, 0, 1), days_from_civil(2023, 12, 1));
  EXPECT_EQ(days_from_civil(2024, 25, 1), days_from_civil(2026, 1, 1));
  for (bool date1904 : {false, true}) {
    EXPECT_EQ(serial_from_ymd(2023, 15, 1, date1904), serial_from_ymd(2024, 3, 1, date1904));
  }
}

TEST(DateTimeNormalization, WideDayOffsetsDoNotWrap) {
  constexpr unsigned day = std::numeric_limits<unsigned>::max();
  EXPECT_EQ(days_from_civil(2024, 1, day), days_from_civil(2024, 1, 1) + static_cast<std::int64_t>(day) - 1);
}

TEST(DateTimeNormalization, ExtremeYearsRetainTheirLeapRule) {
  constexpr int first = std::numeric_limits<int>::min();
  constexpr int last = std::numeric_limits<int>::max();
  EXPECT_EQ(days_from_civil(first, 3, 1) - days_from_civil(first, 1, 1), 60);
  EXPECT_EQ(days_from_civil(last, 3, 1) - days_from_civil(last, 1, 1), 59);
}

TEST(DateTimeNormalization, ExtremeYearsRoundTripWithoutIntermediateOverflow) {
  for (int year : {std::numeric_limits<int>::min(), std::numeric_limits<int>::max()}) {
    const YMD date = civil_from_days(days_from_civil(year, 3, 1));
    EXPECT_EQ(date.y, year);
    EXPECT_EQ(date.m, 3u);
    EXPECT_EQ(date.d, 1u);
  }
  EXPECT_EQ(days_from_civil(0, std::numeric_limits<unsigned>::max(), 1), days_from_civil(357913941, 3, 1));
}

TEST(DateTimeNormalization, YearsPastIntRoundTripThroughTheWideInverse) {
  for (const std::int64_t year :
       {std::int64_t{-25000000000000}, std::int64_t{3000000000}, std::int64_t{25000000000000}}) {
    std::int64_t y = 0;
    unsigned m = 0;
    unsigned d = 0;
    civil_from_days(days_from_civil(year, 2, 29), &y, &m, &d);
    EXPECT_EQ(y, year);
    EXPECT_EQ(m, 2u);
    EXPECT_EQ(d, 29u);
    EXPECT_EQ(days_from_civil(year + 400, 1, 1) - days_from_civil(year, 1, 1), 146097);
  }
}

TEST(CivilTimeValid, AcceptsTheBoundsOfEveryField) {
  EXPECT_TRUE(civil_time_valid(1900, 1, 1, 0, 0, 0));
  EXPECT_TRUE(civil_time_valid(9999, 12, 31, 23, 59, 59));
}

TEST(CivilTimeValid, RejectsYearsOutsideTheEngineRange) {
  EXPECT_FALSE(civil_time_valid(1899, 12, 31, 0, 0, 0));
  EXPECT_FALSE(civil_time_valid(10000, 1, 1, 0, 0, 0));
}

TEST(CivilTimeValid, RejectsMonthsOutsideOneToTwelve) {
  EXPECT_FALSE(civil_time_valid(2024, 0, 1, 0, 0, 0));
  EXPECT_FALSE(civil_time_valid(2024, 13, 1, 0, 0, 0));
  EXPECT_FALSE(civil_time_valid(2024, -1, 1, 0, 0, 0));
}

TEST(CivilTimeValid, RejectsDaysPastTheEndOfTheMonth) {
  EXPECT_FALSE(civil_time_valid(2024, 1, 0, 0, 0, 0));
  EXPECT_FALSE(civil_time_valid(2024, 1, 32, 0, 0, 0));
  EXPECT_TRUE(civil_time_valid(2024, 4, 30, 0, 0, 0));
  EXPECT_FALSE(civil_time_valid(2024, 4, 31, 0, 0, 0));
}

TEST(CivilTimeValid, FebruaryTwentyNinthFollowsTheLeapRule) {
  EXPECT_TRUE(civil_time_valid(2024, 2, 29, 0, 0, 0));
  EXPECT_FALSE(civil_time_valid(2023, 2, 29, 0, 0, 0));
  EXPECT_FALSE(civil_time_valid(2024, 2, 30, 0, 0, 0));
  EXPECT_TRUE(civil_time_valid(2000, 2, 29, 0, 0, 0));
  EXPECT_FALSE(civil_time_valid(1900, 2, 29, 0, 0, 0));
}

TEST(CivilTimeValid, RejectsTimeFieldsOutsideTheirRange) {
  EXPECT_FALSE(civil_time_valid(2024, 1, 1, 24, 0, 0));
  EXPECT_FALSE(civil_time_valid(2024, 1, 1, -1, 0, 0));
  EXPECT_FALSE(civil_time_valid(2024, 1, 1, 0, 60, 0));
  EXPECT_FALSE(civil_time_valid(2024, 1, 1, 0, -1, 0));
  EXPECT_FALSE(civil_time_valid(2024, 1, 1, 0, 0, 60));
  EXPECT_FALSE(civil_time_valid(2024, 1, 1, 0, 0, -1));
}

// The financial 30/360 count written out, with February 1900 as the 29-day month of the 1900 date system.
inline bool old_is_feb_end(const YMD& d) noexcept {
  return d.m == 2u && d.d == (d.y == 1900 ? 29u : days_in_month(d.y, 2u));
}

inline double old_days_30_360(double start, double end, int mode, bool us, bool date1904) noexcept {
  const YMD a = ymd_from_serial(start, date1904);
  const YMD b = ymd_from_serial(end, date1904);
  unsigned d1 = a.d;
  unsigned d2 = b.d;
  if (!us) {
    d1 = d1 == 31u ? 30u : d1;
    d2 = d2 == 31u ? 30u : d2;
  } else {
    if (old_is_feb_end(b) && (old_is_feb_end(a) || mode == 3)) {
      d2 = 30u;
    }
    if (d2 == 31u && (mode == 3 || d1 >= 30u)) {
      d2 = 30u;
    }
    if (d1 == 31u) {
      d1 = 30u;
    }
    if (old_is_feb_end(a)) {
      d1 = 30u;
    }
  }
  return static_cast<double>(b.y - a.y) * 360.0 + (static_cast<double>(b.m) - static_cast<double>(a.m)) * 30.0 +
         (static_cast<double>(d2) - static_cast<double>(d1));
}

bool same_bits(double x, double y) noexcept {
  return std::memcmp(&x, &y, sizeof x) == 0;
}

TEST(DateTimeDays30360, MatchesFinancialFormulaBitForBit) {
  const int years[] = {1900, 1904, 1999, 2000, 2023, 2024, 2100};
  for (bool date1904 : {false, true}) {
    std::vector<double> serials;
    for (int y : years) {
      for (unsigned m = 1; m <= 12; ++m) {
        const unsigned last = days_in_month(y, m);
        const unsigned days[] = {1u, 15u, 28u, 29u, 30u, 31u};
        for (unsigned d : days) {
          if (d > last) {
            continue;
          }
          const double serial = serial_from_ymd(y, m, d, date1904);
          if (serial >= first_calendar_serial(date1904)) {
            serials.push_back(serial);
          }
        }
      }
    }
    for (double a : serials) {
      for (double b : serials) {
        for (bool us : {false, true}) {
          for (int mode : {0, 1, 2, 3, 4}) {
            ASSERT_TRUE(same_bits(days_30_360(a, b, mode, us, date1904), old_days_30_360(a, b, mode, us, date1904)))
                << a << " " << b << " mode " << mode << " us " << us << " 1904 " << date1904;
          }
        }
        ASSERT_TRUE(same_bits(basis_days_between(a, b, 0, date1904), old_days_30_360(a, b, 0, true, date1904)));
        ASSERT_TRUE(same_bits(basis_days_between(a, b, 4, date1904), old_days_30_360(a, b, 0, false, date1904)));
      }
    }
  }
}

}  // namespace
}  // namespace formulon::date_time
