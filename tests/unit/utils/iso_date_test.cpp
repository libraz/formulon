//
// Unit tests for the strict ISO 8601 date-time parser.

#include "utils/iso_date.h"

#include <optional>

#include "gtest/gtest.h"

namespace formulon::date_time {
namespace {

TEST(IsoDate, PlainDateParses) {
  double serial = 0.0;
  ASSERT_TRUE(parse_iso_date_serial("2024-02-29", &serial));
  EXPECT_GT(serial, 0.0);
}

TEST(IsoDate, DateTimeWithFractionalSecondsParses) {
  double serial = 0.0;
  ASSERT_TRUE(parse_iso_date_serial("2024-01-01T12:30:45.5", &serial));
  EXPECT_GT(serial, 0.0);
}

TEST(IsoDate, FractionalSecondsAreOneExactQuotient) {
  // Digit-by-digit accumulation drifts one ulp on this input.
  double serial = 0.0;
  ASSERT_TRUE(parse_iso_date_serial("1900-01-01T15:45:23.77631706", &serial));
  EXPECT_EQ(serial, 1.0 + (56723.0 + 77631706.0 / 1e8) / 86400.0);
}

TEST(IsoDate, LeapDayInLeapYearIsAccepted) {
  // 2024 is a leap year (divisible by 4, not by 100).
  double serial = 0.0;
  EXPECT_TRUE(parse_iso_date_serial("2024-02-29", &serial));
}

TEST(IsoDate, LeapDayInNonLeapYearIsRejected) {
  // 2023 is not a leap year: February 29 does not exist.
  double serial = 0.0;
  EXPECT_FALSE(parse_iso_date_serial("2023-02-29", &serial));
}

TEST(IsoDate, LeapDayInCenturyNonLeapYearIsRejected) {
  // 1900 is divisible by 100 but not 400: not a leap year under the
  // Gregorian rule.
  double serial = 0.0;
  EXPECT_FALSE(parse_iso_date_serial("1900-02-29", &serial));
}

TEST(IsoDate, LeapDayInCenturyLeapYearIsAccepted) {
  // 2000 is divisible by 400: a leap year.
  double serial = 0.0;
  EXPECT_TRUE(parse_iso_date_serial("2000-02-29", &serial));
}

TEST(IsoDate, Day30OfFebruaryIsRejected) {
  // Regression: `serial_from_ymd` silently normalizes an out-of-range day
  // into the following month, so without an explicit month-length check
  // `2024-02-30` used to parse successfully as March 1.
  double serial = 0.0;
  EXPECT_FALSE(parse_iso_date_serial("2024-02-30", &serial));
}

TEST(IsoDate, Day31OfApril30DayMonthIsRejected) {
  double serial = 0.0;
  EXPECT_FALSE(parse_iso_date_serial("2024-04-31", &serial));
}

TEST(IsoDate, Day31OfMonthWith31DaysIsAccepted) {
  double serial = 0.0;
  EXPECT_TRUE(parse_iso_date_serial("2024-01-31", &serial));
}

TEST(IsoDate, MonthOutOfRangeIsRejected) {
  double serial = 0.0;
  EXPECT_FALSE(parse_iso_date_serial("2024-13-01", &serial));
}

TEST(IsoDate, DayZeroIsRejected) {
  double serial = 0.0;
  EXPECT_FALSE(parse_iso_date_serial("2024-01-00", &serial));
}

TEST(IsoDate, MalformedLexemeIsRejected) {
  double serial = 0.0;
  EXPECT_FALSE(parse_iso_date_serial("not-a-date", &serial));
}

TEST(IsoDate, TimeZoneOffsetIsAcceptedButIgnored) {
  double serial = 0.0;
  ASSERT_TRUE(parse_iso_date_serial("2024-01-01T00:00:00+09:00", &serial));
}

TEST(IsoDate, TimeZoneBoundsAreValidatedWithoutChangingOutputOnFailure) {
  for (const char* text : {"2024-01-01T12:00:00+99:99", "2024-01-01T12:00:00+09:60", "2024-01-01T12:00:00+14:01",
                           "2024-01-01T12:00:00-15:00"}) {
    SCOPED_TRACE(text);
    double serial = -123.0;
    EXPECT_FALSE(parse_iso_date_serial(text, &serial));
    EXPECT_EQ(serial, -123.0);
  }
}

TEST(IsoDate, PlainDateAcceptsTheDocumentedTimeZoneSuffix) {
  for (const char* text : {"2024-01-01Z", "2024-01-01+09:00", "2024-01-01-14:00"}) {
    SCOPED_TRACE(text);
    double serial = 0.0;
    ASSERT_TRUE(parse_iso_date_serial(text, &serial));
    EXPECT_EQ(serial, 45292.0);
  }
  double serial = -123.0;
  EXPECT_FALSE(parse_iso_date_serial("2024-01-01+14:01", &serial));
  EXPECT_EQ(serial, -123.0);
}

TEST(IsoDate, ValidOffsetsPreserveWallClockInBothSigns) {
  for (const char* text : {"2024-01-01T12:00:00Z", "2024-01-01T12:00:00+00:00", "2024-01-01T12:00:00+09:30",
                           "2024-01-01T12:00:00-09:30", "2024-01-01T12:00:00+14:00", "2024-01-01T12:00:00-14:00"}) {
    SCOPED_TRACE(text);
    double serial = 0.0;
    ASSERT_TRUE(parse_iso_date_serial(text, &serial));
    EXPECT_EQ(serial, 45292.5);
  }
}

TEST(IsoDate, TrailingZDesignatorIsAccepted) {
  double serial = 0.0;
  EXPECT_TRUE(parse_iso_date_serial("2024-01-01T00:00:00Z", &serial));
}

// A `<c t="d">` value as Excel 16.118 reads it (1900 date system); nullopt where Excel refuses the file.
TEST(IsoDate, CellValueFormReadsAsExcelDoes) {
  const struct {
    const char* text;
    std::optional<double> serial;
  } rows[] = {
      {"1900-01-01", 1.0},
      {"1900-02-28", 59.0},
      {"1900-02-29", 60.0},
      {"1900-03-01", 61.0},
      {"9999-12-31", 2958465.0},
      {"2023-01-01T24:00:00", 44928.0},
      {"2023-01-01T00:00:00Z", 44927.0},
      {"2023-01-01T", 44927.0},
      {"2023-13-01", std::nullopt},
      {"2023-02-30", std::nullopt},
      {"10000-01-01", std::nullopt},
      {"abc", std::nullopt},
      {"2023-01-01T24:00:01", std::nullopt},
      {"2023-01-01T24:00:00.5", std::nullopt},
  };
  for (const auto& row : rows) {
    SCOPED_TRACE(row.text);
    double serial = -1.0;
    const bool ok = parse_iso_date_serial(row.text, &serial, IsoDateForm::kCellValue);
    ASSERT_EQ(ok, row.serial.has_value());
    if (ok) {
      EXPECT_EQ(serial, *row.serial);
    }
  }
}

// The pivot-item form keeps the real calendar: no phantom day, no hour 24, no bare `T`.
TEST(IsoDate, PivotItemFormRefusesTheCellOnlySpellings) {
  for (const char* text : {"1900-02-29", "2023-01-01T24:00:00", "2023-01-01T"}) {
    SCOPED_TRACE(text);
    double serial = 0.0;
    EXPECT_FALSE(parse_iso_date_serial(text, &serial));
  }
}

}  // namespace
}  // namespace formulon::date_time
