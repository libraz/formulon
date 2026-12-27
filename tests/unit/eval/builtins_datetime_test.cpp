// End-to-end date/time built-in tests: constructors and extractors.

#include <limits>
#include <string>
#include <utility>

#include "builtins_datetime_test_helpers.h"
#include "eval/eval_profile_scope.h"
#include "excel_profile.h"
namespace formulon {
namespace eval {
namespace {

// ---------------------------------------------------------------------------
// DATE
// ---------------------------------------------------------------------------

TEST(DateTimeTime, OverflowingComponentsReturnNumError) {
  for (const char* formula : {"=TIME(9E307,0,0)", "=TIME(0,9E307,0)", "=TIME(9E307,-9E307,0)"}) {
    SCOPED_TRACE(formula);
    const Value value = EvalSource(formula);
    ASSERT_TRUE(value.is_error());
    EXPECT_EQ(value.as_error(), ErrorCode::Num);
  }
  const Value carry = EvalSource("=TIME(25,0,0)");
  ASSERT_TRUE(carry.is_number());
  EXPECT_NEAR(carry.as_number(), 1.0 / 24.0, 1e-14);
}

TEST(DateTimeTime, ComponentUpperBoundsApplyBeforeDayWrapping) {
  for (const char* formula : {"=TIME(32768,0,0)", "=TIME(0,32768,0)", "=TIME(0,0,32768)", "=TIME(0,0,9E307)"}) {
    SCOPED_TRACE(formula);
    const Value value = EvalSource(formula);
    ASSERT_TRUE(value.is_error());
    EXPECT_EQ(value.as_error(), ErrorCode::Num);
  }
  for (const auto& row :
       {std::pair{"=TIME(32767,0,0)", 7.0 / 24.0},
        std::pair{"=TIME(0,32767,0)", (32767.0 * 60.0 - 22.0 * 86400.0) / 86400.0},
        std::pair{"=TIME(0,0,32767)", 32767.0 / 86400.0}, std::pair{"=TIME(32767.9,0,0)", 7.0 / 24.0}}) {
    SCOPED_TRACE(row.first);
    const Value value = EvalSource(row.first);
    ASSERT_TRUE(value.is_number());
    EXPECT_NEAR(value.as_number(), row.second, 1e-11);
  }
}

TEST(DateTimeNumericSafety, NonFiniteCellTimesReturnNumError) {
  Workbook workbook = Workbook::create();
  for (double input : {std::numeric_limits<double>::quiet_NaN(), std::numeric_limits<double>::infinity(),
                       -std::numeric_limits<double>::infinity()}) {
    workbook.sheet(0).set_cell_value(0, 0, Value::number(input));
    for (const char* formula : {"=HOUR(A1)", "=MINUTE(A1)", "=SECOND(A1)"}) {
      const Value value = EvalSourceIn(formula, workbook, workbook.sheet(0));
      ASSERT_TRUE(value.is_error()) << formula;
      EXPECT_EQ(value.as_error(), ErrorCode::Num);
    }
  }
}

TEST(DateTimeNumericSafety, HugeSelectorsReturnNumError) {
  for (const char* formula : {"=WEEKDAY(1,1E300)", "=WEEKDAY(1,-1E300)", "=WEEKNUM(1,1E300)", "=WEEKNUM(1,-1E300)",
                              "=YEARFRAC(1,2,1E300)", "=YEARFRAC(1,2,-1E300)"}) {
    SCOPED_TRACE(formula);
    const Value value = EvalSource(formula);
    ASSERT_TRUE(value.is_error());
    EXPECT_EQ(value.as_error(), ErrorCode::Num);
  }
}

TEST(DateTimeDate, CurrentDateSerial) {
  const Value v = EvalSource("=DATE(2026, 4, 23)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 46135.0);
}

TEST(DateTimeDate, FirstSerial) {
  const Value v = EvalSource("=DATE(1900, 1, 1)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 1.0);
}

TEST(DateTimeDate, LastPreGhostDay) {
  const Value v = EvalSource("=DATE(1900, 2, 28)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 59.0);
}

TEST(DateTimeDate, FirstPostGhostDay) {
  // Serial 60 is Excel's fictional 1900-02-29 (Lotus leap-year bug);
  // the next real day, 1900-03-01, is serial 61.
  const Value v = EvalSource("=DATE(1900, 3, 1)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 61.0);
}

TEST(DateTimeDate, ActualLeapDay2024) {
  const Value v = EvalSource("=DATE(2024, 2, 29)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 45351.0);
}

TEST(DateTimeDate, TwoDigitYearExpansion) {
  // Excel's documented rule: `0 <= year < 1900` adds 1900. So 26 -> 1926,
  // NOT 2026 (Excel does not infer a 20xx pivot for two-digit years inside
  // DATE, unlike some parsers). See Excel function reference for DATE.
  const Value a = EvalSource("=DATE(26, 4, 23)");
  const Value b = EvalSource("=DATE(1926, 4, 23)");
  ASSERT_TRUE(a.is_number());
  ASSERT_TRUE(b.is_number());
  EXPECT_EQ(a.as_number(), b.as_number());
}

TEST(DateTimeDate, ZeroYearExpandsTo1900) {
  // `DATE(0, 1, 1)` is `DATE(1900, 1, 1)` = 1.
  const Value v = EvalSource("=DATE(0, 1, 1)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 1.0);
}

TEST(DateTimeDate, MonthOverflowRollsYear) {
  const Value a = EvalSource("=DATE(2026, 13, 1)");
  const Value b = EvalSource("=DATE(2027, 1, 1)");
  ASSERT_TRUE(a.is_number());
  ASSERT_TRUE(b.is_number());
  EXPECT_EQ(a.as_number(), b.as_number());
}

TEST(DateTimeDate, MonthUnderflowRollsYear) {
  // Month 0 -> December of previous year.
  const Value a = EvalSource("=DATE(2026, 0, 15)");
  const Value b = EvalSource("=DATE(2025, 12, 15)");
  ASSERT_TRUE(a.is_number());
  ASSERT_TRUE(b.is_number());
  EXPECT_EQ(a.as_number(), b.as_number());
}

TEST(DateTimeDate, DayOverflowRollsMonth) {
  // Feb 30 in a non-leap year -> March 2.
  const Value a = EvalSource("=DATE(2026, 2, 30)");
  const Value b = EvalSource("=DATE(2026, 3, 2)");
  ASSERT_TRUE(a.is_number());
  ASSERT_TRUE(b.is_number());
  EXPECT_EQ(a.as_number(), b.as_number());
}

TEST(DateTimeDate, NegativeMonthSubtracts) {
  const Value a = EvalSource("=DATE(2026, -1, 1)");
  const Value b = EvalSource("=DATE(2025, 11, 1)");
  ASSERT_TRUE(a.is_number());
  ASSERT_TRUE(b.is_number());
  EXPECT_EQ(a.as_number(), b.as_number());
}

TEST(DateTimeDate, Year9999Accepted) {
  const Value v = EvalSource("=DATE(9999, 12, 31)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 2958465.0);
}

TEST(DateTimeDate, DayOverflowNormalisesToUpperEndpoint) {
  const Value v = EvalSource("=DATE(9999, 11, 61)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 2958465.0);
}

TEST(DateTimeDate, DayOverflowPastUpperEndpointIsNum) {
  const Value v = EvalSource("=DATE(9999, 12, 32)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(DateTimeDate, NegativeDayNormalisesToLowerBoundary) {
  // 1900 has 366 days in the 1900 date system, 29 February included.
  const Value serial_one = EvalSource("=DATE(1901, 1, -365)");
  ASSERT_TRUE(serial_one.is_number());
  EXPECT_EQ(serial_one.as_number(), 1.0);

  const Value serial_zero = EvalSource("=DATE(1901, 1, -366)");
  ASSERT_TRUE(serial_zero.is_number());
  EXPECT_EQ(serial_zero.as_number(), 0.0);

  const Value below = EvalSource("=DATE(1901, 1, -367)");
  ASSERT_TRUE(below.is_error());
  EXPECT_EQ(below.as_error(), ErrorCode::Num);
}

TEST(DateTimeDate, DaysCountAcrossTheEndOfFebruary1900) {
  const struct {
    const char* formula;
    double expected;
  } cases[] = {
      {"=DATE(1900,1,60)", 60.0}, {"=DATE(1900,1,61)", 61.0},  {"=DATE(1900,2,30)", 61.0}, {"=DATE(1900,3,0)", 60.0},
      {"=DATE(1900,3,-1)", 59.0}, {"=DATE(1900,4,-31)", 60.0}, {"=DATE(1901,1,0)", 366.0}, {"=DATE(1901,1,-306)", 60.0},
  };
  for (const auto& c : cases) {
    const Value v = EvalSource(c.formula);
    ASSERT_TRUE(v.is_number()) << c.formula;
    EXPECT_EQ(v.as_number(), c.expected) << c.formula;
  }
}

TEST(DateTimeDate, Year10000Rejected) {
  const Value v = EvalSource("=DATE(10000, 1, 1)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(DateTimeDate, NegativeYearRejected) {
  const Value v = EvalSource("=DATE(-1, 1, 1)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(DateTimeDate, NonNumericYearPropagatesValueError) {
  const Value v = EvalSource("=DATE(\"abc\", 1, 1)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

// ---------------------------------------------------------------------------
// TIME
// ---------------------------------------------------------------------------

TEST(DateTimeTime, NoonIsHalf) {
  const Value v = EvalSource("=TIME(12, 0, 0)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 0.5);
}

TEST(DateTimeTime, OneSecond) {
  const Value v = EvalSource("=TIME(0, 0, 1)");
  ASSERT_TRUE(v.is_number());
  EXPECT_NEAR(v.as_number(), 1.0 / 86400.0, 1e-12);
}

TEST(DateTimeTime, EndOfDay) {
  const Value v = EvalSource("=TIME(23, 59, 59)");
  ASSERT_TRUE(v.is_number());
  EXPECT_NEAR(v.as_number(), 86399.0 / 86400.0, 1e-12);
}

TEST(DateTimeTime, HourOverflowWrapsModuloDay) {
  // TIME(25, 0, 0) == TIME(1, 0, 0) up to the rounding of the day-fraction
  // subtraction (Excel divides first, then keeps the fractional part).
  const Value a = EvalSource("=TIME(25, 0, 0)");
  const Value b = EvalSource("=TIME(1, 0, 0)");
  ASSERT_TRUE(a.is_number());
  ASSERT_TRUE(b.is_number());
  EXPECT_NEAR(a.as_number(), b.as_number(), 1e-14);
}

TEST(DateTimeTime, MinuteOverflowNormalises) {
  // TIME(1, 60, 0) == TIME(2, 0, 0), bit-identical (same reasoning as above).
  const Value a = EvalSource("=TIME(1, 60, 0)");
  const Value b = EvalSource("=TIME(2, 0, 0)");
  ASSERT_TRUE(a.is_number());
  ASSERT_TRUE(b.is_number());
  EXPECT_EQ(a.as_number(), b.as_number());
}

TEST(DateTimeTime, NegativeComponentProducesNum) {
  const Value v = EvalSource("=TIME(-1, 0, 0)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

// ---------------------------------------------------------------------------
// YEAR / MONTH / DAY
// ---------------------------------------------------------------------------

TEST(DateTimeYear, ExtractsFromKnownSerial) {
  const Value v = EvalSource("=YEAR(DATE(2026, 4, 23))");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 2026.0);
}

TEST(DateTimeYear, BoundedRangeSpillsElementwise) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0, 0U, 0U, Value::number(46135.0))));  // 2026-04-23
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0, 1U, 0U, Value::number(45351.0))));  // 2024-02-29
  const Value result = EvalSourceIn("=YEAR(A1:A2)", wb, wb.sheet(0));
  ASSERT_TRUE(result.is_array());
  ASSERT_EQ(result.as_array_rows(), 2U);
  ASSERT_EQ(result.as_array_cols(), 1U);
  EXPECT_EQ(result.as_array()->cells[0].as_number(), 2026.0);
  EXPECT_EQ(result.as_array()->cells[1].as_number(), 2024.0);
}

// ---------------------------------------------------------------------------
// DATESTRING
// ---------------------------------------------------------------------------

// Evaluation takes its profile from the workbook, so each call binds one in `locale`.
Value DatestringValueIn(ExcelLocale locale, const std::string& arg) {
  const ExcelProfile profile{ExcelHost::kMac365, locale};
  ScopedEvalProfile scope(profile);
  Workbook wb = Workbook::create();
  wb.set_excel_profile(profile);
  return EvalSourceIn("=DATESTRING(" + arg + ")", wb, wb.sheet(0));
}

std::string DatestringIn(ExcelLocale locale, const std::string& arg, bool date1904 = false) {
  const std::string src = "=DATESTRING(" + arg + ")";
  const Value v = date1904 ? EvalSource1904(src) : DatestringValueIn(locale, arg);
  EXPECT_TRUE(v.is_text()) << src;
  return v.is_text() ? std::string(v.as_text()) : std::string();
}

TEST(DateTimeDatestring, JaEraBoundaries) {
  EXPECT_EQ(DatestringIn(ExcelLocale::kJaJP, "DATE(1989,1,7)"), "昭和64年01月07日");
  EXPECT_EQ(DatestringIn(ExcelLocale::kJaJP, "DATE(1989,1,8)"), "平成01年01月08日");
  EXPECT_EQ(DatestringIn(ExcelLocale::kJaJP, "DATE(2019,4,30)"), "平成31年04月30日");
  EXPECT_EQ(DatestringIn(ExcelLocale::kJaJP, "DATE(2019,5,1)"), "令和01年05月01日");
}

TEST(DateTimeDatestring, JaDayZeroAndLeap1900) {
  EXPECT_EQ(DatestringIn(ExcelLocale::kJaJP, "0"), "明治33年01月00日");
  EXPECT_EQ(DatestringIn(ExcelLocale::kJaJP, "60"), "明治33年02月29日");
}

TEST(DateTimeDatestring, JaLastDayAndInputForms) {
  EXPECT_EQ(DatestringIn(ExcelLocale::kJaJP, "2958465"), "令和7981年12月31日");
  EXPECT_EQ(DatestringIn(ExcelLocale::kJaJP, "45000.9"), "令和05年03月15日");
  EXPECT_EQ(DatestringIn(ExcelLocale::kJaJP, "\"45000\""), "令和05年03月15日");
  EXPECT_EQ(DatestringIn(ExcelLocale::kJaJP, "\"2024/1/5\""), "令和06年01月05日");
}

TEST(DateTimeDatestring, KoZhFormats) {
  EXPECT_EQ(DatestringIn(ExcelLocale::kKoKR, "1"), "00년01월01일");
  EXPECT_EQ(DatestringIn(ExcelLocale::kKoKR, "2958465"), "99년12월31일");
  EXPECT_EQ(DatestringIn(ExcelLocale::kZhCN, "1"), "00年01月01日");
  EXPECT_EQ(DatestringIn(ExcelLocale::kZhTW, "0"), "1900年01月00日");
  EXPECT_EQ(DatestringIn(ExcelLocale::kZhTW, "2958465"), "9999年12月31日");
}

TEST(DateTimeDatestring, Date1904Epoch) {
  EXPECT_EQ(DatestringIn(ExcelLocale::kJaJP, "0", /*date1904=*/true), "明治37年01月01日");
  EXPECT_EQ(DatestringIn(ExcelLocale::kJaJP, "1", /*date1904=*/true), "明治37年01月02日");
}

TEST(DateTimeDatestring, OtherLocalesAreNA) {
  for (ExcelLocale locale : {ExcelLocale::kEnUS, ExcelLocale::kDeDE, ExcelLocale::kThTH}) {
    for (const char* arg : {"45000", "-1"}) {
      const Value v = DatestringValueIn(locale, arg);
      ASSERT_TRUE(v.is_error()) << arg;
      EXPECT_EQ(v.as_error(), ErrorCode::NA) << arg;
    }
  }
}

TEST(DateTimeDatestring, ErrorArgumentPropagatesBeforeLocaleGate) {
  for (ExcelLocale locale : {ExcelLocale::kEnUS, ExcelLocale::kJaJP}) {
    const Value v = DatestringValueIn(locale, "1/0");
    ASSERT_TRUE(v.is_error());
    EXPECT_EQ(v.as_error(), ErrorCode::Div0);
  }
}

TEST(DateTimeDatestring, OutOfRangeSerialIsValueError) {
  for (const char* arg : {"-1", "2958466"}) {
    const Value v = DatestringValueIn(ExcelLocale::kJaJP, arg);
    ASSERT_TRUE(v.is_error()) << arg;
    EXPECT_EQ(v.as_error(), ErrorCode::Value) << arg;
  }
}

TEST(DateTimeMonth, ExtractsFromKnownSerial) {
  const Value v = EvalSource("=MONTH(DATE(2026, 4, 23))");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 4.0);
}

TEST(DateTimeDay, ExtractsFromKnownSerial) {
  const Value v = EvalSource("=DAY(DATE(2026, 4, 23))");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 23.0);
}

TEST(DateTimeYear, GhostDaySerial60) {
  // Serial 60 is the fictional 1900-02-29: Excel still reports year 1900,
  // month 2, day 29, so the engine matches.
  const Value y = EvalSource("=YEAR(60)");
  const Value m = EvalSource("=MONTH(60)");
  const Value d = EvalSource("=DAY(60)");
  ASSERT_TRUE(y.is_number());
  ASSERT_TRUE(m.is_number());
  ASSERT_TRUE(d.is_number());
  EXPECT_EQ(y.as_number(), 1900.0);
  EXPECT_EQ(m.as_number(), 2.0);
  EXPECT_EQ(d.as_number(), 29.0);
}

TEST(DateTimeYear, IgnoresTimeFraction) {
  const Value v = EvalSource("=YEAR(DATE(2026, 4, 23) + 0.75)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 2026.0);
}

TEST(DateTimeUpperEndpoint, AcceptsFinalDayTimeFraction) {
  const Value year = EvalSource("=YEAR(2958465.999988426)");
  const Value month = EvalSource("=MONTH(2958465.999988426)");
  const Value day = EvalSource("=DAY(2958465.999988426)");
  ASSERT_TRUE(year.is_number());
  ASSERT_TRUE(month.is_number());
  ASSERT_TRUE(day.is_number());
  EXPECT_EQ(year.as_number(), 9999.0);
  EXPECT_EQ(month.as_number(), 12.0);
  EXPECT_EQ(day.as_number(), 31.0);
}

TEST(DateTimeUpperEndpoint, RejectsExactNextDay) {
  const Value year = EvalSource("=YEAR(2958466)");
  const Value month = EvalSource("=MONTH(2958466)");
  const Value day = EvalSource("=DAY(2958466)");
  ASSERT_TRUE(year.is_error());
  ASSERT_TRUE(month.is_error());
  ASSERT_TRUE(day.is_error());
  EXPECT_EQ(year.as_error(), ErrorCode::Num);
  EXPECT_EQ(month.as_error(), ErrorCode::Num);
  EXPECT_EQ(day.as_error(), ErrorCode::Num);
}

TEST(DateTimeYear, NegativeSerialIsNum) {
  const Value v = EvalSource("=YEAR(-1)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(DateTimeYear, NonNumericIsValueError) {
  const Value v = EvalSource("=YEAR(\"abc\")");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

// ---------------------------------------------------------------------------
// HOUR / MINUTE / SECOND
// ---------------------------------------------------------------------------

TEST(DateTimeHour, ExtractsFromDatePlusTime) {
  const Value v = EvalSource("=HOUR(DATE(2026, 4, 23) + TIME(14, 30, 15))");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 14.0);
}

TEST(DateTimeMinute, ExtractsFromDatePlusTime) {
  const Value v = EvalSource("=MINUTE(DATE(2026, 4, 23) + TIME(14, 30, 15))");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 30.0);
}

TEST(DateTimeSecond, ExtractsFromDatePlusTime) {
  const Value v = EvalSource("=SECOND(DATE(2026, 4, 23) + TIME(14, 30, 15))");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 15.0);
}

TEST(DateTimeHour, NoonIs12) {
  const Value v = EvalSource("=HOUR(0.5)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 12.0);
}

TEST(DateTimeHour, MidnightIs0) {
  const Value v = EvalSource("=HOUR(0)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 0.0);
}

TEST(DateTimeSecond, NearFullDayRoundsToZero) {
  // 0.999999999 of a day is 86399.9999136 seconds; rounded to the nearest
  // second this becomes 86400, which wraps back to 0:0:0 of the next day.
  const Value h = EvalSource("=HOUR(0.999999999)");
  const Value m = EvalSource("=MINUTE(0.999999999)");
  const Value s = EvalSource("=SECOND(0.999999999)");
  ASSERT_TRUE(h.is_number());
  ASSERT_TRUE(m.is_number());
  ASSERT_TRUE(s.is_number());
  EXPECT_EQ(h.as_number(), 0.0);
  EXPECT_EQ(m.as_number(), 0.0);
  EXPECT_EQ(s.as_number(), 0.0);
}

TEST(DateTimeMinute, NegativeSerialIsNum) {
  const Value v = EvalSource("=MINUTE(-1)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

// ---------------------------------------------------------------------------
// WEEKDAY
// ---------------------------------------------------------------------------

TEST(DateTimeWeekday, DefaultTypeSundayBased) {
  // 2026-04-23 is a Thursday; type 1 returns Sun=1..Sat=7, so Thu = 5.
  const Value v = EvalSource("=WEEKDAY(DATE(2026, 4, 23))");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 5.0);
}

TEST(DateTimeWeekday, Type2MondayBased) {
  const Value v = EvalSource("=WEEKDAY(DATE(2026, 4, 23), 2)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 4.0);
}

TEST(DateTimeWeekday, Type3MondayZero) {
  const Value v = EvalSource("=WEEKDAY(DATE(2026, 4, 23), 3)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 3.0);
}

TEST(DateTimeWeekday, PreGhostDaysUseExcelSerialWeekdays) {
  // Excel counts weekdays off the serial, so days before the fictitious
  // 1900-02-29 fall one day earlier than their Gregorian weekday.
  const Value jan_1 = EvalSource("=WEEKDAY(DATE(1900, 1, 1), 2)");
  const Value feb_28 = EvalSource("=WEEKDAY(DATE(1900, 2, 28), 2)");
  ASSERT_TRUE(jan_1.is_number());
  ASSERT_TRUE(feb_28.is_number());
  EXPECT_EQ(jan_1.as_number(), 7.0);   // Sunday
  EXPECT_EQ(feb_28.as_number(), 2.0);  // Tuesday
}

TEST(DateTimeWeekday, BlankCellIsSerialZeroSaturday) {
  Workbook wb = Workbook::create();
  const Value v = EvalSourceIn("=WEEKDAY(A1)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 7.0);
}

TEST(DateTimeWeekday, Type11MondayStart) {
  // Type 11 starts the week on Monday, returns 1..7. Thursday -> 4.
  const Value v = EvalSource("=WEEKDAY(DATE(2026, 4, 23), 11)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 4.0);
}

TEST(DateTimeWeekday, Type14ThursdayStart) {
  // Type 14 starts the week on Thursday, so Thursday itself -> 1.
  const Value v = EvalSource("=WEEKDAY(DATE(2026, 4, 23), 14)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 1.0);
}

TEST(DateTimeWeekday, Type16SaturdayStart) {
  // Type 16 starts on Saturday. Thursday is 6 days after Saturday -> 6.
  const Value v = EvalSource("=WEEKDAY(DATE(2026, 4, 23), 16)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 6.0);
}

TEST(DateTimeWeekday, Type17SundayStart) {
  // Type 17 starts on Sunday. Thursday is 4 days after Sunday -> 5.
  const Value v = EvalSource("=WEEKDAY(DATE(2026, 4, 23), 17)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 5.0);
}

TEST(DateTimeWeekday, UnsupportedTypeIsNum) {
  const Value v = EvalSource("=WEEKDAY(DATE(2026, 4, 23), 5)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(DateTimeDays360, FractionalSerialsRoundToNearestSecondBeforeDateExtraction) {
  Value v = EvalSource("=DAYS360(DATE(2025,1,1)+0.0000001,DATE(2025,1,1)+0.9999999)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 1.0);
  v = EvalSource("=DAYS360(DATE(2025,1,1)+0.9999999,DATE(2025,1,2)+0.0000001)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 0.0);
  v = EvalSource("=DAYS360(DATE(2025,1,1)+0.9999999,DATE(2025,1,1))");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), -1.0);
}

TEST(DateTimeDays360, SerialZeroIsJanuaryZeroth1900) {
  Value v = EvalSource("=DAYS360(DATE(2025,1,1),0)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), -45001.0);
  v = EvalSource("=DAYS360(DATE(2025,1,10),)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), -45010.0);
  v = EvalSource("=DAYS360(10,0)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), -10.0);
  v = EvalSource("=DAYS360(TRUE,0)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), -1.0);
}

TEST(DateTimeWorkday, NegativeFractionalDaysFloorTowardMinusInfinity) {
  for (const char* days : {"-0.9999999", "-0.000000001"}) {
    const std::string src = std::string("=WORKDAY(DATE(2025,1,10),") + days + ")";
    const Value v = EvalSource(src);
    ASSERT_TRUE(v.is_number());
    EXPECT_EQ(v.as_number(), 45666.0);
    const Value w = EvalSource(std::string("=WORKDAY.INTL(DATE(2025,1,10),") + days + ")");
    ASSERT_TRUE(w.is_number());
    EXPECT_EQ(w.as_number(), 45666.0);
  }
}

}  // namespace
}  // namespace eval
}  // namespace formulon
