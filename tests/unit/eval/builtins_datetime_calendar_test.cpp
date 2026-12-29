// End-to-end date/time built-in tests: week numbering, year fractions, date differences, and workdays.

#include <cstdlib>
#include <string>
#include <utility>
#include <vector>

#include "builtins_datetime_test_helpers.h"
namespace formulon {
namespace eval {
namespace {

// ---------------------------------------------------------------------------
// WEEKNUM / ISOWEEKNUM
// ---------------------------------------------------------------------------

TEST(DateTimeWeeknum, DefaultSundayType) {
  // 2024-01-01 is a Monday. Default return_type=1 (Sunday start); week 1
  // contains Jan 1, Jan 1 itself is the second day of that week.
  const Value v = EvalSource("=WEEKNUM(DATE(2024,1,1))");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 1.0);
}

TEST(DateTimeWeeknum, MidYearDefault) {
  // 2024-07-04 is a Thursday of ISO week 27; return_type=1 (Sun start)
  // yields 27 as well.
  const Value v = EvalSource("=WEEKNUM(DATE(2024,7,4))");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 27.0);
}

TEST(DateTimeWeeknum, MondayTypeTwo) {
  // 2024-01-01 is a Monday; with return_type=2 (Mon start) it is the
  // first day of week 1.
  const Value v = EvalSource("=WEEKNUM(DATE(2024,1,1),2)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 1.0);
}

TEST(DateTimeWeeknum, Iso21Matches2024Jan1) {
  // ISO 8601: 2024-01-01 is a Monday -> week 1 of 2024.
  const Value v = EvalSource("=WEEKNUM(DATE(2024,1,1),21)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 1.0);
}

TEST(DateTimeWeeknum, Iso21_2023Jan1_RollsToPrevYear) {
  // 2023-01-01 is a Sunday -> ISO week 52 of 2022.
  const Value v = EvalSource("=WEEKNUM(DATE(2023,1,1),21)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 52.0);
}

// An unsupported return_type is #NUM! on every host; 0, 3..10 and 18..20 are
// always rejected, as are types truncating to them or to a negative / 22+ value.
TEST(DateTimeWeeknum, InvalidReturnTypeIsNum) {
  for (const char* src :
       {"=WEEKNUM(DATE(2024,1,1),99)", "=WEEKNUM(DATE(2024,1,1),0)", "=WEEKNUM(DATE(2024,1,1),3)",
        "=WEEKNUM(DATE(2024,1,1),10)", "=WEEKNUM(DATE(2024,1,1),18)", "=WEEKNUM(DATE(2024,1,1),20)",
        "=WEEKNUM(DATE(2024,1,1),22)", "=WEEKNUM(DATE(2024,1,1),-1)", "=WEEKNUM(DATE(2024,1,1),-12)",
        "=WEEKNUM(DATE(2024,1,1),0.9)", "=WEEKNUM(DATE(2024,1,1),-0.5)", "=WEEKNUM(DATE(2024,1,1),3.9)"}) {
    const Value v = EvalSource(src);
    ASSERT_TRUE(v.is_error()) << src;
    EXPECT_EQ(v.as_error(), ErrorCode::Num) << src;
  }
}

// return_type truncates toward zero and a numeric string coerces.
TEST(DateTimeWeeknum, ReturnTypeTruncatesAndCoerces) {
  // 2024-01-01 is a Monday: type 1 (Sunday start) and type 2 (Monday start) both give week 1,
  // 2024-01-07 (Sunday) tells them apart: 2 under type 1, 1 under type 2.
  const Value truncated = EvalSource("=WEEKNUM(DATE(2024,1,7),2.9)");
  ASSERT_TRUE(truncated.is_number());
  EXPECT_EQ(truncated.as_number(), 1.0);
  const Value text = EvalSource("=WEEKNUM(DATE(2024,1,7),\"2\")");
  ASSERT_TRUE(text.is_number());
  EXPECT_EQ(text.as_number(), 1.0);
  const Value top = EvalSource("=WEEKNUM(DATE(2024,1,1),21.9)");
  ASSERT_TRUE(top.is_number());
  EXPECT_EQ(top.as_number(), 1.0);
}

TEST(DateTimeWeeknum, NonNumericReturnTypeIsValueError) {
  for (const char* src :
       {"=WEEKNUM(DATE(2024,1,1),TRUE)", "=WEEKNUM(DATE(2024,1,1),\"\")", "=WEEKNUM(DATE(2024,1,1),\"abc\")"}) {
    const Value v = EvalSource(src);
    ASSERT_TRUE(v.is_error()) << src;
    EXPECT_EQ(v.as_error(), ErrorCode::Value) << src;
  }
}

TEST(DateTimeWeeknum, EveryAcceptedReturnTypeComputes) {
  for (const char* src :
       {"=WEEKNUM(DATE(2024,1,1),1)", "=WEEKNUM(DATE(2024,1,1),2)", "=WEEKNUM(DATE(2024,1,1),11)",
        "=WEEKNUM(DATE(2024,1,1),17)", "=WEEKNUM(DATE(2024,1,1),21)", "=WEEKNUM(DATE(2024,1,1),11.9)"}) {
    EXPECT_TRUE(EvalSource(src).is_number()) << src;
  }
}

TEST(DateTimeWeeknum, NegativeSerialIsNum) {
  const Value v = EvalSource("=WEEKNUM(-1)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(DateTimeIsoWeeknum, MidYear) {
  // 2024-07-04 -> ISO week 27.
  const Value v = EvalSource("=ISOWEEKNUM(DATE(2024,7,4))");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 27.0);
}

TEST(DateTimeIsoWeeknum, Jan1_2023_IsWeek52OfPrevYear) {
  const Value v = EvalSource("=ISOWEEKNUM(DATE(2023,1,1))");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 52.0);
}

TEST(DateTimeIsoWeeknum, Dec31_2024_IsWeek1OfNextYear) {
  // 2024-12-31 is a Tuesday -> ISO week 1 of 2025.
  const Value v = EvalSource("=ISOWEEKNUM(DATE(2024,12,31))");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 1.0);
}

// ---------------------------------------------------------------------------
// YEARFRAC
// ---------------------------------------------------------------------------

TEST(DateTimeYearfrac, Basis0_US30_360_HalfYear) {
  // 2024-01-01 -> 2024-07-01 under 30/360 = 180/360 = 0.5 exactly.
  const Value v = EvalSource("=YEARFRAC(DATE(2024,1,1),DATE(2024,7,1),0)");
  ASSERT_TRUE(v.is_number());
  EXPECT_NEAR(v.as_number(), 0.5, 1e-12);
}

TEST(DateTimeYearfrac, Basis1_ActualActual_OneFullLeapYear) {
  // 2023-01-01 -> 2024-01-01 exact anniversary spanning 365 days across
  // two calendar years -> 1.0 under the avg-year rule.
  const Value v = EvalSource("=YEARFRAC(DATE(2023,1,1),DATE(2024,1,1),1)");
  ASSERT_TRUE(v.is_number());
  EXPECT_NEAR(v.as_number(), 1.0, 1e-12);
}

TEST(DateTimeYearfrac, Basis1_ActualActual_OneYearSpanEnclosingFeb29) {
  // 2020-01-01 -> 2021-01-01 is exactly one year and encloses 2020-02-29, so
  // the denominator is the single leap year length 366 (not the multi-year
  // average 365.5): 366/366 = 1.0 exactly. Regression for the actual/actual
  // leap-year bug (previously 1.0013679890560876).
  const Value v = EvalSource("=YEARFRAC(DATE(2020,1,1),DATE(2021,1,1),1)");
  ASSERT_TRUE(v.is_number());
  EXPECT_NEAR(v.as_number(), 1.0, 1e-12);
}

TEST(DateTimeYearfrac, Basis1_ActualActual_OneYearSpanAnniversaryEnclosingFeb29) {
  // 2019-03-01 -> 2020-03-01 is a one-year span whose interval includes
  // 2020-02-29, so the denominator is 366 and the fraction is exactly 1.0.
  const Value v = EvalSource("=YEARFRAC(DATE(2019,3,1),DATE(2020,3,1),1)");
  ASSERT_TRUE(v.is_number());
  EXPECT_NEAR(v.as_number(), 1.0, 1e-12);
}

TEST(DateTimeYearfrac, Basis1_ActualActual_NonLeapOneYearSpan) {
  // 2021-01-01 -> 2022-01-01: neither year is leap, span is one year -> 1.0.
  const Value v = EvalSource("=YEARFRAC(DATE(2021,1,1),DATE(2022,1,1),1)");
  ASSERT_TRUE(v.is_number());
  EXPECT_NEAR(v.as_number(), 1.0, 1e-12);
}

TEST(DateTimeYearfrac, Basis1_ActualActual_MultiYearAveragesFullYearLengths) {
  // Spans longer than one year divide by the average full length of the
  // years y1..y2, even when the leap year's Feb 29 lies outside the span.
  // Values captured from Excel 365.
  const Value leap_start = EvalSource("=YEARFRAC(DATE(2024,3,1),DATE(2026,6,1),1)");
  ASSERT_TRUE(leap_start.is_number());
  EXPECT_EQ(leap_start.as_number(), 2.25);
  const Value leap_end = EvalSource("=YEARFRAC(DATE(2022,6,1),DATE(2024,2,1),1)");
  ASSERT_TRUE(leap_end.is_number());
  EXPECT_EQ(leap_end.as_number(), 1.6697080291970803);
  const Value contains = EvalSource("=YEARFRAC(DATE(2023,6,1),DATE(2025,6,1),1)");
  ASSERT_TRUE(contains.is_number());
  EXPECT_EQ(contains.as_number(), 2.0009124087591244);
}

TEST(DateTimeYearfrac, Basis2_Actual360_HalfLeapYear) {
  // 2024-01-01 -> 2024-07-01 is 182 days in 2024; 182/360.
  const Value v = EvalSource("=YEARFRAC(DATE(2024,1,1),DATE(2024,7,1),2)");
  ASSERT_TRUE(v.is_number());
  EXPECT_NEAR(v.as_number(), 182.0 / 360.0, 1e-12);
}

TEST(DateTimeYearfrac, Basis3_Actual365_HalfLeapYear) {
  const Value v = EvalSource("=YEARFRAC(DATE(2024,1,1),DATE(2024,7,1),3)");
  ASSERT_TRUE(v.is_number());
  EXPECT_NEAR(v.as_number(), 182.0 / 365.0, 1e-12);
}

TEST(DateTimeYearfrac, Basis4_EU30_360_HalfYear) {
  const Value v = EvalSource("=YEARFRAC(DATE(2024,1,1),DATE(2024,7,1),4)");
  ASSERT_TRUE(v.is_number());
  EXPECT_NEAR(v.as_number(), 0.5, 1e-12);
}

TEST(DateTimeYearfrac, NegativeIntervalSwaps) {
  // Oracle-documented behaviour: YEARFRAC is symmetric in its first two
  // args (positive regardless of order).
  const Value a = EvalSource("=YEARFRAC(DATE(2024,1,1),DATE(2024,7,1),0)");
  const Value b = EvalSource("=YEARFRAC(DATE(2024,7,1),DATE(2024,1,1),0)");
  ASSERT_TRUE(a.is_number());
  ASSERT_TRUE(b.is_number());
  EXPECT_EQ(a.as_number(), b.as_number());
}

// Mac Excel 365: serial 0 is 1900-01-00, so actual/actual averages the 119
// years 1900..2018 rather than starting in 1899.
TEST(DateTimeYearfrac, Basis1FromSerialZeroStartsIn1900) {
  const Value v = EvalSource("=YEARFRAC(0,DATE(2018,6,15),1)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 118.4578961899503);
}

TEST(DateTimeYearfrac, SerialZeroAcrossBases) {
  const std::pair<const char*, double> cases[] = {
      {"=YEARFRAC(0,DATE(2018,5,31),0)", 118.41944444444445}, {"=YEARFRAC(0,DATE(2018,5,31),4)", 118.41666666666667},
      {"=YEARFRAC(0,DATE(2018,6,15),0)", 118.45833333333333}, {"=YEARFRAC(0,DATE(1900,12,31),1)", 1.0027397260273974},
      {"=YEARFRAC(0,DATE(1901,3,1),1)", 1.167123287671233},
  };
  for (const auto& [src, want] : cases) {
    const Value v = EvalSource(src);
    ASSERT_TRUE(v.is_number()) << src;
    EXPECT_EQ(v.as_number(), want) << src;
  }
}

TEST(DateTimeYearfrac, InvalidBasisIsNum) {
  const Value v = EvalSource("=YEARFRAC(DATE(2024,1,1),DATE(2024,7,1),5)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

// ---------------------------------------------------------------------------
// DATEDIF
// ---------------------------------------------------------------------------

TEST(DateTimeDatedif, YearsBetween) {
  const Value v = EvalSource("=DATEDIF(DATE(2020,3,15),DATE(2024,7,1),\"Y\")");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 4.0);
}

TEST(DateTimeDatedif, MonthsBetween) {
  // 2024-01-15 -> 2024-07-01: 5 complete months (d2 < d1 shaves one off).
  const Value v = EvalSource("=DATEDIF(DATE(2024,1,15),DATE(2024,7,1),\"M\")");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 5.0);
}

TEST(DateTimeDatedif, DaysBetween) {
  const Value v = EvalSource("=DATEDIF(DATE(2024,1,1),DATE(2024,1,15),\"D\")");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 14.0);
}

TEST(DateTimeDatedif, YmIgnoresYears) {
  // 4 years 3 months 16 days -> YM = 3.
  const Value v = EvalSource("=DATEDIF(DATE(2020,3,15),DATE(2024,7,1),\"YM\")");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 3.0);
}

TEST(DateTimeDatedif, YdIgnoresYearsSameCalendarPosition) {
  // Same month/day pair: YD = 0 when the calendar positions align.
  const Value v = EvalSource("=DATEDIF(DATE(2020,3,15),DATE(2024,3,15),\"YD\")");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 0.0);
}

TEST(DateTimeDatedif, MdDayOnlyDiff) {
  // Same day-of-month -> MD = 0.
  const Value v = EvalSource("=DATEDIF(DATE(2024,1,15),DATE(2024,7,15),\"MD\")");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 0.0);
}

TEST(DateTimeDatedif, EndBeforeStartIsNum) {
  const Value v = EvalSource("=DATEDIF(DATE(2024,7,1),DATE(2020,3,15),\"Y\")");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(DateTimeDatedif, UnknownUnitIsNum) {
  const Value v = EvalSource("=DATEDIF(DATE(2024,1,1),DATE(2024,12,31),\"X\")");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(DateTimeDatedif, UnitTokensAreCaseInsensitive) {
  struct Case {
    std::string_view unit;
    std::string_view start;
    std::string_view end;
    double expected;
  };
  const Case cases[] = {
      {"y", "DATE(2020,3,15)", "DATE(2024,7,1)", 4.0},   {"m", "DATE(2024,1,15)", "DATE(2024,7,1)", 5.0},
      {"d", "DATE(2024,1,1)", "DATE(2024,1,15)", 14.0},  {"yM", "DATE(2020,3,15)", "DATE(2024,7,1)", 3.0},
      {"Yd", "DATE(2020,3,15)", "DATE(2024,3,15)", 0.0}, {"mD", "DATE(2024,1,15)", "DATE(2024,7,15)", 0.0},
  };
  for (const Case& test : cases) {
    const std::string formula =
        "=DATEDIF(" + std::string(test.start) + "," + std::string(test.end) + ",\"" + std::string(test.unit) + "\")";
    const Value v = EvalSource(formula);
    ASSERT_TRUE(v.is_number()) << formula << ": " << v.debug_to_string();
    EXPECT_EQ(v.as_number(), test.expected) << formula;
  }
}

// Mac Excel 365: serial 0 is 1900-01-00, so a span from it counts from January 1900, day 0.
TEST(DateTimeDatedif, SerialZeroIsJanuaryDayZero) {
  struct Case {
    std::string_view formula;
    double expected;
  };
  const Case cases[] = {
      {"=DATEDIF(0,31,\"M\")", 0.0},    {"=DATEDIF(0,31,\"MD\")", 31.0},   {"=DATEDIF(0,31,\"YM\")", 0.0},
      {"=DATEDIF(0,366,\"Y\")", 0.0},   {"=DATEDIF(0,91,\"MD\")", 31.0},   {"=DATEDIF(0,397,\"M\")", 12.0},
      {"=DATEDIF(0,61,\"MD\")", 1.0},   {"=DATEDIF(0,366,\"M\")", 11.0},   {"=DATEDIF(0,366,\"YM\")", 11.0},
      {"=DATEDIF(0,366,\"MD\")", 31.0}, {"=DATEDIF(0,366,\"YD\")", 366.0}, {"=DATEDIF(0,60,\"MD\")", 29.0},
      {"=DATEDIF(0,61,\"M\")", 2.0},    {"=DATEDIF(0,400,\"YD\")", 34.0},  {"=DATEDIF(1,32,\"M\")", 1.0},
      {"=DATEDIF(60,91,\"MD\")", 2.0},
  };
  for (const Case& test : cases) {
    const Value v = EvalSource(test.formula);
    ASSERT_TRUE(v.is_number()) << test.formula << ": " << v.debug_to_string();
    EXPECT_EQ(v.as_number(), test.expected) << test.formula;
  }
}

// ---------------------------------------------------------------------------
// NETWORKDAYS / WORKDAY
// ---------------------------------------------------------------------------

TEST(DateTimeNetworkdays, OneCompleteWeek) {
  // 2024-01-01 (Mon) .. 2024-01-05 (Fri) inclusive -> 5 business days.
  const Value v = EvalSource("=NETWORKDAYS(DATE(2024,1,1),DATE(2024,1,5))");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 5.0);
}

TEST(DateTimeNetworkdays, TwoCompleteWeeks) {
  // 2024-01-01 .. 2024-01-12 (Fri) inclusive -> 10 business days.
  const Value v = EvalSource("=NETWORKDAYS(DATE(2024,1,1),DATE(2024,1,12))");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 10.0);
}

TEST(DateTimeNetworkdays, SingleWeekdayIsOne) {
  // Mon .. Mon same day -> 1.
  const Value v = EvalSource("=NETWORKDAYS(DATE(2024,1,1),DATE(2024,1,1))");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 1.0);
}

TEST(DateTimeNetworkdays, SingleSaturdayIsZero) {
  // 2024-01-06 is a Saturday. A weekend-only interval counts as zero.
  const Value v = EvalSource("=NETWORKDAYS(DATE(2024,1,6),DATE(2024,1,6))");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 0.0);
}

TEST(DateTimeNetworkdays, ArrayLiteralHolidays) {
  // Drop Jan 1 and Jan 2 via an inline array literal; 2024-01-01..01-05
  // has 5 business days, minus 2 holidays -> 3.
  const Value v = EvalSource("=NETWORKDAYS(DATE(2024,1,1),DATE(2024,1,5),{45292,45293})");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 3.0);
}

TEST(DateTimeNetworkdays, RangeHolidays) {
  // Same setup as above but sourced from A1:A2 on a bound sheet.
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(45292.0));  // 2024-01-01
  wb.sheet(0).set_cell_value(1, 0, Value::number(45293.0));  // 2024-01-02
  const Value v = EvalSourceIn("=NETWORKDAYS(DATE(2024,1,1),DATE(2024,1,5),A1:A2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 3.0);
}

TEST(DateTimeNetworkdays, ReversedRangeNegates) {
  // Excel 365 returns the negated business-day count when start > end.
  const Value v = EvalSource("=NETWORKDAYS(DATE(2024,1,5),DATE(2024,1,1))");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), -5.0);
}

TEST(DateTimeNetworkdays, ErrorPropagates) {
  const Value v = EvalSource("=NETWORKDAYS(\"abc\",DATE(2024,1,5))");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(DateTimeNetworkdays, RejectsOutOfRangeSerialBeforeIteration) {
  const Value v = EvalSource("=NETWORKDAYS(1,1000000000)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(DateTimeNetworkdays, ManyWideIntervalsTakeConstantTimeEach) {
  EXPECT_EQ(EvalSource("=SUM(NETWORKDAYS(SEQUENCE(100000),2958465))"), Value::number(207747607144.0));
}

// Holidays: a run of five days, a weekend day under both masks and a later single day.
TEST(DateTimeNetworkdays, AnIntervalCountsItsSingleWorkingDays) {
  for (const char* weekend : {"1", "\"0101001\"", "\"0000000\"", "\"1111110\""}) {
    const std::string tail = std::string(",") + weekend + ",{45001,45002,45003,45004,45005,45010,45017})";
    for (const char* ends : {"44990,45030", "44999,45006", "45001,45005", "45003,45003", "44995,45001"}) {
      const std::string e(ends);
      const std::string first = e.substr(0, 5);
      const std::string days = "SEQUENCE(" + e.substr(6) + "-" + first + "+1,1," + first + ")";
      const std::string whole = "NETWORKDAYS.INTL(" + e + tail;
      EXPECT_EQ(EvalSource("=" + whole + "=SUM(NETWORKDAYS.INTL(" + days + "," + days + tail + ")"),
                Value::boolean(true))
          << whole;
    }
  }
}

TEST(DateTimeWorkday, ManyFarResultsTakeConstantTimeEach) {
  EXPECT_EQ(EvalSource("=SUM(WORKDAY(SEQUENCE(100000),2000000))"), Value::number(285000007143.0));
}

TEST(DateTimeWorkday, AResultPastEitherEndOfTheDateRangeIsNum) {
  // The last serial is a Friday, and serial 2 is the first Monday.
  EXPECT_EQ(EvalSource("=WORKDAY(2958464,1)"), Value::number(2958465.0));
  EXPECT_EQ(EvalSource("=WORKDAY(2958464,2)"), Value::error(ErrorCode::Num));
  EXPECT_EQ(EvalSource("=WORKDAY(2958465,1)"), Value::error(ErrorCode::Num));
  EXPECT_EQ(EvalSource("=WORKDAY(2958464,1,2958465)"), Value::error(ErrorCode::Num));
  EXPECT_EQ(EvalSource("=WORKDAY(3,-1)"), Value::number(2.0));
  EXPECT_EQ(EvalSource("=WORKDAY(3,-2)"), Value::error(ErrorCode::Num));
  EXPECT_EQ(EvalSource("=WORKDAY(3,-1,2)"), Value::error(ErrorCode::Num));
}

TEST(DateTimeWorkday, TheResultIsTheWorkingDayThatManyDaysAway) {
  for (const char* weekend : {"1", "\"0101001\"", "\"0000000\"", "\"1111110\""}) {
    const std::string tail = std::string(",") + weekend + ",{45001,45002,45003,45004,45005,45010,45017})";
    for (const char* start : {"44998", "45000", "45003", "45005"}) {
      for (const int days : {1, 2, 5, 11, 40, -1, -2, -5, -11, -40}) {
        const std::string target = "WORKDAY.INTL(" + std::string(start) + "," + std::to_string(days) + tail;
        const std::string between = days > 0 ? std::string(start) + "+1," + target : target + "," + start + "-1";
        EXPECT_EQ(EvalSource("=NETWORKDAYS.INTL(" + between + tail), Value::number(std::abs(days))) << target;
        EXPECT_EQ(EvalSource("=NETWORKDAYS.INTL(" + target + "," + target + tail), Value::number(1.0)) << target;
      }
    }
  }
}

TEST(DateTimeWorkday, RejectsOutOfRangeDayCountBeforeIteration) {
  const Value v = EvalSource("=WORKDAY(1,1000000000)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(DateTimeWorkday, ForwardFiveDays) {
  // 2024-01-01 (Mon). +5 business days -> 2024-01-08 (the next Monday,
  // because Jan 6/7 are Sat/Sun and skip without counting).
  const Value v = EvalSource("=WORKDAY(DATE(2024,1,1),5)");
  const Value exp = EvalSource("=DATE(2024,1,8)");
  ASSERT_TRUE(v.is_number());
  ASSERT_TRUE(exp.is_number());
  EXPECT_EQ(v.as_number(), exp.as_number());
}

TEST(DateTimeWorkday, BackwardFiveDays) {
  // 2024-01-15 (Mon) - 5 business days -> 2024-01-08 (Mon).
  const Value v = EvalSource("=WORKDAY(DATE(2024,1,15),-5)");
  const Value exp = EvalSource("=DATE(2024,1,8)");
  ASSERT_TRUE(v.is_number());
  ASSERT_TRUE(exp.is_number());
  EXPECT_EQ(v.as_number(), exp.as_number());
}

TEST(DateTimeWorkday, ZeroDaysReturnsStart) {
  // Excel: WORKDAY(start, 0) returns start regardless of weekday status.
  const Value v = EvalSource("=WORKDAY(DATE(2024,1,3),0)");
  const Value exp = EvalSource("=DATE(2024,1,3)");
  ASSERT_TRUE(v.is_number());
  ASSERT_TRUE(exp.is_number());
  EXPECT_EQ(v.as_number(), exp.as_number());
}

TEST(DateTimeWorkday, HolidaysExtendForward) {
  // +5 business days from Mon with Tue / Wed as holidays -> Fri of next
  // week (the 5 working days skipped the two holidays AND the weekend).
  const Value v = EvalSource("=WORKDAY(DATE(2024,1,1),5,{45293,45294})");
  const Value exp = EvalSource("=DATE(2024,1,10)");
  ASSERT_TRUE(v.is_number());
  ASSERT_TRUE(exp.is_number());
  EXPECT_EQ(v.as_number(), exp.as_number());
}

TEST(DateTimeWorkday, RangeHolidays) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(45293.0));  // 2024-01-02
  wb.sheet(0).set_cell_value(1, 0, Value::number(45294.0));  // 2024-01-03
  const Value v = EvalSourceIn("=WORKDAY(DATE(2024,1,1),5,A1:A2)", wb, wb.sheet(0));
  const Value exp = EvalSource("=DATE(2024,1,10)");
  ASSERT_TRUE(v.is_number());
  ASSERT_TRUE(exp.is_number());
  EXPECT_EQ(v.as_number(), exp.as_number());
}

TEST(DateTimeWorkday, ErrorPropagates) {
  const Value v = EvalSource("=WORKDAY(\"abc\",5)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

// ---------------------------------------------------------------------------
// Excel near-integer snap, second rounding, DATE limits, serial 0 and
// the Analysis-ToolPak argument rule for the calendar family.
// ---------------------------------------------------------------------------

void ExpectNumber(std::string_view src, double expected) {
  const Value v = EvalSource(src);
  ASSERT_TRUE(v.is_number()) << src;
  EXPECT_EQ(v.as_number(), expected) << src;
}

void ExpectError(std::string_view src, ErrorCode code) {
  const Value v = EvalSource(src);
  ASSERT_TRUE(v.is_error()) << src;
  EXPECT_EQ(v.as_error(), code) << src;
}

TEST(DateTimeSnap, DateParts) {
  ExpectNumber("=DATE(2025,1,14.9999997616)", 45672.0);
  ExpectNumber("=DATE(2025,1,14.999999761)", 45671.0);
  ExpectNumber("=DATE(2025,1,10000.9999997616)", 55658.0);
  ExpectNumber("=DATE(2025,1,0.9999999)", 45658.0);
  ExpectNumber("=DATE(2025,3,-1.9999999)", 45714.0);
  ExpectNumber("=DATE(2025,3,-1.0000001)", 45715.0);
  ExpectNumber("=DATE(1899.9999999,1,1)", 1.0);
  ExpectNumber("=DATE(2025,12.9999999,1)", 46023.0);
}

TEST(DateTimeSnap, TimeParts) {
  ExpectNumber("=TIME(0,0,0.99999995)*86400", 1.0);
  ExpectNumber("=TIME(1,-0.9999999,0)*1440", 59.0);
  ExpectNumber("=TIME(0,0,0.5)*86400", 0.0);
}

TEST(DateTimeSnap, ReturnTypes) {
  ExpectNumber("=WEEKDAY(1,1.9999999)", 7.0);
  ExpectNumber("=WEEKDAY(1,1.999999)", 1.0);
  ExpectNumber("=WEEKNUM(10,1.9999999)", 3.0);
}

TEST(DateTimeSnap, DoesNotSnapElsewhere) {
  ExpectNumber("=EOMONTH(DATE(2025,1,15),0.9999999)", 45688.0);
  ExpectNumber("=EDATE(DATE(2025,1,15),1.9999999)", 45703.0);
}

TEST(DateTimeSecondRounding, DayMonthYearWeekday) {
  ExpectNumber("=DAY(40000.9999942)", 6.0);
  ExpectNumber("=DAY(40000.9999943)", 7.0);
  ExpectNumber("=MONTH(45688.9999999)", 2.0);
  ExpectNumber("=YEAR(DATE(2025,12,31)+0.9999999)", 2026.0);
  ExpectNumber("=WEEKDAY(40000.9999999)", 3.0);
  ExpectNumber("=WEEKDAY(40000.9999942)", 2.0);
  ExpectError("=DAY(2958465.999999)", ErrorCode::Num);
  ExpectNumber("=DAY(2958465.99998)", 31.0);
}

TEST(DateTimeDateLimits, MonthBounds) {
  ExpectError("=DATE(2025,32767,1)", ErrorCode::Num);
  ExpectError("=DATE(5000,-32768,1)", ErrorCode::Num);
  ExpectError("=DATE(2025,32766.9999999,1)", ErrorCode::Num);
  ExpectError("=DATE(5000,-32767.9999999,1)", ErrorCode::Num);
  EXPECT_TRUE(EvalSource("=DATE(1900,32766,1)").is_number());
}

TEST(DateTimeDateLimits, DaySaturates) {
  ExpectNumber("=DATE(2025,1,32767)", 78424.0);
  ExpectNumber("=DATE(2025,1,32768)", 78424.0);
  ExpectNumber("=DATE(2025,1,1000000)", 78424.0);
  ExpectNumber("=DATE(2025,1,32767.5)", 78424.0);
  ExpectNumber("=DATE(2025,1,-32768)", 12889.0);
  ExpectNumber("=DATE(2025,1,-32769)", 78424.0);
  ExpectNumber("=DATE(2025,1,-1000000)", 78424.0);
  ExpectError("=DATE(10000,1,1)", ErrorCode::Num);
}

TEST(DateTimeDateLimits, TimeLimits) {
  ExpectNumber("=ROUND(TIME(32767,0,0)*24, 9)", 7.0);
  ExpectError("=TIME(32768,0,0)", ErrorCode::Num);
  ExpectError("=TIME(0,0,100000)", ErrorCode::Num);
}

TEST(DateTimeNetworkdays, ATimeOnTheLastCalendarDayIsThatDay) {
  ExpectNumber("=NETWORKDAYS(2958465,2958465.5)", 1.0);
  ExpectNumber("=NETWORKDAYS.INTL(2958465.5,2958465.5,1)", 1.0);
  ExpectError("=NETWORKDAYS(1,2958466)", ErrorCode::Num);
}

TEST(DateTimeFebruary1900, EndsOnThe28thExceptInDays360AndDatedif) {
  ExpectNumber("=EOMONTH(32,0)", 59.0);
  ExpectNumber("=EOMONTH(1,1)", 59.0);
  ExpectNumber("=EOMONTH(61,-1)", 59.0);
  ExpectNumber("=EDATE(31,1)", 59.0);
  ExpectNumber("=EDATE(60,12)", 425.0);
  ExpectNumber("=COUPPCD(DATE(1900,3,10),DATE(1901,8,31),2)", 59.0);
  ExpectNumber("=COUPNCD(DATE(1900,2,1),DATE(1901,8,31),2)", 59.0);
  // The 28th counts as day 30 and serial 60 as day 29.
  ExpectNumber("=YEARFRAC(59,60)*360", -1.0);
  ExpectNumber("=YEARFRAC(60,61)*360", 2.0);
  ExpectNumber("=DAYS360(59,60)", 1.0);
}

TEST(DateTimeSerialZero, EomonthAndEdate) {
  ExpectNumber("=EOMONTH(0,0)", 31.0);
  ExpectNumber("=EOMONTH(0,7)", 244.0);
  ExpectError("=EOMONTH(0,-1)", ErrorCode::Num);
  Workbook wb = Workbook::create();
  const Value blank_start = EvalSourceIn("=EOMONTH(A1,0)", wb, wb.sheet(0));
  ASSERT_TRUE(blank_start.is_number());
  EXPECT_EQ(blank_start.as_number(), 31.0);
  ExpectNumber("=EDATE(0,1)", 31.0);
  ExpectNumber("=EDATE(0,0)", 0.0);
  ExpectError("=EOMONTH(1,-1)", ErrorCode::Num);
}

TEST(DateTimeWeekday, TextReturnTypeCheckedBeforeSerialRange) {
  ExpectError("=WEEKDAY(-1,\"abc\")", ErrorCode::Value);
  ExpectError("=WEEKDAY(-1,1)", ErrorCode::Num);
}

TEST(DateTimeAnalysisToolPak, BooleansAreValue) {
  ExpectError("=EDATE(TRUE,1)", ErrorCode::Value);
  ExpectError("=EDATE(1,TRUE)", ErrorCode::Value);
  ExpectError("=EOMONTH(TRUE,1)", ErrorCode::Value);
  ExpectError("=NETWORKDAYS(TRUE,10)", ErrorCode::Value);
  ExpectError("=NETWORKDAYS(1,TRUE)", ErrorCode::Value);
  ExpectError("=WORKDAY(TRUE,1)", ErrorCode::Value);
  ExpectError("=WORKDAY(1,TRUE)", ErrorCode::Value);
  ExpectError("=WORKDAY(1,5,TRUE)", ErrorCode::Value);
  ExpectError("=WORKDAY.INTL(TRUE,5)", ErrorCode::Value);
  ExpectError("=NETWORKDAYS.INTL(TRUE,5)", ErrorCode::Value);
  ExpectError("=YEARFRAC(TRUE,10)", ErrorCode::Value);
  ExpectError("=YEARFRAC(1,10,TRUE)", ErrorCode::Value);
  ExpectError("=WEEKNUM(TRUE)", ErrorCode::Value);
  ExpectError("=WEEKNUM(10,FALSE)", ErrorCode::Value);
}

TEST(DateTimeAnalysisToolPak, OmittedRequiredIsNA) {
  ExpectError("=EDATE(,1)", ErrorCode::NA);
  ExpectError("=EDATE(1,)", ErrorCode::NA);
  ExpectError("=EDATE(,)", ErrorCode::NA);
  ExpectError("=EOMONTH(1,)", ErrorCode::NA);
  ExpectError("=NETWORKDAYS(1,)", ErrorCode::NA);
  ExpectError("=NETWORKDAYS(,)", ErrorCode::NA);
  ExpectError("=WORKDAY(,)", ErrorCode::NA);
  ExpectError("=WORKDAY(1,)", ErrorCode::NA);
  ExpectError("=WORKDAY.INTL(,5)", ErrorCode::NA);
  ExpectError("=NETWORKDAYS.INTL(,5)", ErrorCode::NA);
  ExpectError("=YEARFRAC(,1)", ErrorCode::NA);
  ExpectError("=YEARFRAC(1,)", ErrorCode::NA);
  ExpectError("=WEEKNUM(,1)", ErrorCode::NA);
  ExpectError("=WEEKNUM(,)", ErrorCode::NA);
}

TEST(DateTimeAnalysisToolPak, OmittedOptionalTakesDefault) {
  ExpectNumber("=WEEKNUM(10,)", 2.0);
  ExpectNumber("=YEARFRAC(1,400,)", 392.0 / 360.0);
  ExpectNumber("=WORKDAY.INTL(DATE(2025,1,1),10,,)", 45672.0);
  ExpectNumber("=WORKDAY.INTL(DATE(2025,1,1),10,,{45660})", 45673.0);
  ExpectNumber("=WORKDAY(DATE(2025,1,1),10,)", 45672.0);
  ExpectNumber("=NETWORKDAYS(DATE(2025,1,1),DATE(2025,1,31),)", 23.0);
}

TEST(DateTimeAnalysisToolPak, NonMembersKeepCoercion) {
  ExpectNumber("=DAYS(,5)", -5.0);
  ExpectNumber("=WEEKDAY(,1)", 7.0);
  ExpectError("=DATEDIF(1,,\"d\")", ErrorCode::Num);
  ExpectNumber("=DAY(TRUE)", 1.0);
  ExpectNumber("=HOUR(TRUE)", 0.0);
}

TEST(DateTimeIntlWeekend, Selectors) {
  ExpectNumber("=WORKDAY.INTL(DATE(2025,1,1),10,TRUE)", 45672.0);
  ExpectNumber("=NETWORKDAYS.INTL(DATE(2025,1,1),DATE(2025,12,31),TRUE)", 261.0);
  ExpectError("=WORKDAY.INTL(DATE(2025,1,1),10,FALSE)", ErrorCode::Num);
  ExpectError("=NETWORKDAYS.INTL(DATE(2025,1,1),DATE(2025,12,31),FALSE)", ErrorCode::Num);
  ExpectError("=WORKDAY.INTL(DATE(2025,1,1),10,\"1\")", ErrorCode::Value);
}

TEST(DateTimeIntlWeekend, BlankCellIsNumAndBlankHolidaysPass) {
  Workbook wb = Workbook::create();
  const Value blank_weekend = EvalSourceIn("=WORKDAY.INTL(DATE(2025,1,1),10,A1)", wb, wb.sheet(0));
  ASSERT_TRUE(blank_weekend.is_error());
  EXPECT_EQ(blank_weekend.as_error(), ErrorCode::Num);
  const Value blank_holidays = EvalSourceIn("=WORKDAY.INTL(DATE(2025,1,1),10,1,A1)", wb, wb.sheet(0));
  ASSERT_TRUE(blank_holidays.is_number());
  EXPECT_EQ(blank_holidays.as_number(), 45672.0);
}

TEST(DateTimeAnalysisToolPak, BooleanCellsAreValue) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::boolean(true));
  for (const char* formula : {"=EDATE(10,A1)", "=NETWORKDAYS(1,A1)", "=WORKDAY(1,5,A1)", "=YEARFRAC(1,10,A1)",
                              "=WEEKNUM(A1)", "=WORKDAY.INTL(A1,5)"}) {
    const Value v = EvalSourceIn(formula, wb, wb.sheet(0));
    ASSERT_TRUE(v.is_error()) << formula;
    EXPECT_EQ(v.as_error(), ErrorCode::Value) << formula;
  }
}

TEST(DateTimeNetworkdaysIntl, ErrorCellAsWeekendIsValue) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 1, Value::error(ErrorCode::NA));
  const Value v = EvalSourceIn("=NETWORKDAYS.INTL(DATE(2024,1,1),DATE(2024,1,12),B1,{45292,45293})", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

// Each element of a lifted call, read row-major.
std::vector<Value> LiftedCells(const Value& v) {
  if (!v.is_array()) {
    return {};
  }
  const Value* first = v.as_array_cells();
  return std::vector<Value>(first, first + static_cast<std::size_t>(v.as_array_rows()) * v.as_array_cols());
}

void ExpectLiftedNumbers(const Value& v, const std::vector<double>& want, const char* formula) {
  const std::vector<Value> cells = LiftedCells(v);
  ASSERT_EQ(cells.size(), want.size()) << formula;
  for (std::size_t i = 0; i < want.size(); ++i) {
    ASSERT_TRUE(cells[i].is_number()) << formula << " [" << i << "]";
    EXPECT_EQ(cells[i].as_number(), want[i]) << formula << " [" << i << "]";
  }
}

TEST(DateTimeWorkdayLift, DateAndCountArgumentsLiftOverArrays) {
  const std::pair<const char*, std::vector<double>> cases[] = {
      {"=WORKDAY(45292,{1,2})", {45293.0, 45294.0}},        {"=WORKDAY({45292,45293},1)", {45293.0, 45294.0}},
      {"=WORKDAY.INTL(45292,{1,2},1)", {45293.0, 45294.0}}, {"=NETWORKDAYS({45292,45293},45300)", {7.0, 6.0}},
      {"=NETWORKDAYS(45292,{45300;45301})", {7.0, 8.0}},    {"=WORKDAY(45292,{1,2},{45293})", {45294.0, 45295.0}},
  };
  for (const auto& [formula, want] : cases) {
    ExpectLiftedNumbers(EvalSource(formula), want, formula);
  }
}

TEST(DateTimeWorkdayLift, WeekendArgumentLiftsOverArraysAndReferences) {
  ExpectLiftedNumbers(EvalSource("=WORKDAY.INTL(45292,1,{1,2})"), {45293.0, 45293.0}, "WORKDAY.INTL array");
  ExpectLiftedNumbers(EvalSource("=NETWORKDAYS.INTL(45292,45300,{1,2})"), {7.0, 6.0}, "NETWORKDAYS.INTL array");
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(1.0));
  wb.sheet(0).set_cell_value(1, 0, Value::number(2.0));
  ExpectLiftedNumbers(EvalSourceIn("=WORKDAY.INTL(45292,1,A1:A2)", wb, wb.sheet(0)), {45293.0, 45293.0},
                      "WORKDAY.INTL reference");
  ExpectLiftedNumbers(EvalSourceIn("=NETWORKDAYS.INTL(45292,45300,A1:A2)", wb, wb.sheet(0)), {7.0, 6.0},
                      "NETWORKDAYS.INTL reference");
}

TEST(DateTimeWorkdayLift, MultiCellReferenceInADateOrCountSlotIsValue) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(1.0));
  wb.sheet(0).set_cell_value(1, 0, Value::number(2.0));
  for (const char* formula : {"=WORKDAY(45292,A1:A2)", "=WORKDAY(45292,(A1:A2))", "=WORKDAY.INTL(45292,A1:A2,1)",
                              "=NETWORKDAYS(45292,A1:A2)"}) {
    const Value v = EvalSourceIn(formula, wb, wb.sheet(0));
    ASSERT_TRUE(v.is_error()) << formula;
    EXPECT_EQ(v.as_error(), ErrorCode::Value) << formula;
  }
  // A computed array over the same cells lifts.
  ExpectLiftedNumbers(EvalSourceIn("=WORKDAY(45292,A1:A2*1)", wb, wb.sheet(0)), {45293.0, 45294.0}, "computed");
}

TEST(DateTimeWorkdayLift, AScalarErrorBesideALiftingArgumentFillsEveryElement) {
  const std::pair<const char*, ErrorCode> cases[] = {
      {"=WORKDAY(NA(),{1,2})", ErrorCode::NA},
      {"=WORKDAY(45292,{1,2}*1,1/0)", ErrorCode::Div0},
      {"=NETWORKDAYS({45292,45293},1/0)", ErrorCode::Div0},
      {"=WORKDAY.INTL(NA(),1,{1,2})", ErrorCode::NA},
  };
  for (const auto& [formula, code] : cases) {
    const std::vector<Value> cells = LiftedCells(EvalSource(formula));
    ASSERT_EQ(cells.size(), 2U) << formula;
    for (const Value& cell : cells) {
      ASSERT_TRUE(cell.is_error()) << formula;
      EXPECT_EQ(cell.as_error(), code) << formula;
    }
  }
}

TEST(DateTimeWorkdayLift, AnErrorWeekendElementReadsAsAnInvalidWeekend) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(1.0));
  wb.sheet(0).set_cell_value(1, 0, Value::error(ErrorCode::NA));
  const std::pair<const char*, std::pair<double, ErrorCode>> cases[] = {
      {"=WORKDAY.INTL(45292,1,{1,#N/A})", {45293.0, ErrorCode::Num}},
      {"=NETWORKDAYS.INTL(45292,45300,{1,#DIV/0!})", {7.0, ErrorCode::Value}},
      {"=WORKDAY.INTL(45292,1,A1:A2)", {45293.0, ErrorCode::Num}},
      {"=NETWORKDAYS.INTL(45292,45300,A1:A2)", {7.0, ErrorCode::Value}},
  };
  for (const auto& [formula, want] : cases) {
    const std::vector<Value> cells = LiftedCells(EvalSourceIn(formula, wb, wb.sheet(0)));
    ASSERT_EQ(cells.size(), 2U) << formula;
    ASSERT_TRUE(cells[0].is_number()) << formula;
    EXPECT_EQ(cells[0].as_number(), want.first) << formula;
    ASSERT_TRUE(cells[1].is_error()) << formula;
    EXPECT_EQ(cells[1].as_error(), want.second) << formula;
  }
}

TEST(DateTimeWorkdayLift, HolidaysAreReadWholeNotLifted) {
  const Value v = EvalSource("=WORKDAY(45292,1,{45293,45294})");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 45295.0);
}

// Which of two bad arguments answers: a serial outside the date range is #NUM!, text that is no number #VALUE!.
TEST(DateTimeErrorOrder, CoercionAgainstTheDateRange) {
  const std::pair<const char*, ErrorCode> cases[] = {
      {"=YEARFRAC(-1,1,\"x\")", ErrorCode::Value}, {"=YEARFRAC(-1,\"x\")", ErrorCode::Num},
      {"=DATEDIF(-1,1,1/0)", ErrorCode::Div0},     {"=DATEDIF(-1,\"x\",\"d\")", ErrorCode::Value},
      {"=DAYS360(-1,\"x\")", ErrorCode::Value},    {"=DAYS360(-1,1,\"x\")", ErrorCode::Value},
      {"=WEEKNUM(-1,\"x\")", ErrorCode::Num},      {"=WEEKDAY(-1,\"x\")", ErrorCode::Value},
      {"=DAYS(-1,\"x\")", ErrorCode::Num},         {"=EDATE(-1,\"x\")", ErrorCode::Num},
      {"=EOMONTH(-1,\"x\")", ErrorCode::Num},      {"=YEARFRAC(1,-1,\"x\")", ErrorCode::Value},
      {"=YEARFRAC(\"x\",1,1/0)", ErrorCode::Div0}, {"=YEARFRAC(1,\"x\",1/0)", ErrorCode::Div0},
      {"=WEEKNUM(-1,1/0)", ErrorCode::Num},        {"=DAYS360(-1,1/0)", ErrorCode::Div0},
  };
  for (const auto& [src, want] : cases) {
    const Value v = EvalSource(src);
    ASSERT_TRUE(v.is_error()) << src;
    EXPECT_EQ(v.as_error(), want) << src;
  }
}

}  // namespace
}  // namespace eval
}  // namespace formulon
