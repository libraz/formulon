//
// Implementation of the date/time primitives declared in date_time.h. The
// heavy lifting is Howard Hinnant's civil_from_days / days_from_civil pair
// (epoch 1970-01-01), wrapped by two Excel-aware offset constants that
// absorb the 1900 leap-year bug.

#include "utils/date_time.h"

#include <chrono>
#include <cmath>
#include <cstdint>
#include <ctime>
#include <ratio>

namespace formulon {
namespace date_time {
namespace {

// Excel's day 1 is 1900-01-01. If we use the (y, m, d) -> days-since-1970
// mapping from Hinnant's paper, we need offsets that convert in both
// directions.
//
// * `kExcelBaseBeforeGhost` = -days_from_civil(1899, 12, 31) = 25568.
//   Used for serials 1..59 (strictly before the ghost 1900-02-29).
//   serial = days_from_civil(y, m, d) + kExcelBaseBeforeGhost.
//
// * `kExcelBaseAfterGhost` = -days_from_civil(1899, 12, 30) = 25569.
//   Used for serials >= 61 (strictly after the ghost). The one-day gap
//   is what absorbs the fictitious 1900-02-29.
constexpr std::int64_t kExcelBaseBeforeGhost = 25568;
constexpr std::int64_t kExcelBaseAfterGhost = 25569;

// 1904 date system (Excel "Use 1904 date system"): serial 0 is
// 1904-01-01 and there is no fictitious 1900-02-29, so a single linear
// base suffices with no ghost handling. 1904-01-01 is serial 1462 in the
// 1900 system, hence this base is exactly `kExcelBaseAfterGhost - 1462`;
// every 1904 serial is 1462 less than the 1900 serial for the same day.
constexpr std::int64_t kExcel1904Base = kExcelBaseAfterGhost - static_cast<std::int64_t>(kDate1904EpochGap);

// days_from_civil(1900, 2, 28) in the 1970 epoch. Any serial mapped through
// `kExcelBaseBeforeGhost` must produce a civil day <= this value; anything
// past it has crossed the ghost 1900-02-29 and must use the post-ghost
// base.
constexpr std::int64_t kCivilDays1900Feb28 = -25509;

/// 30/360 day count between two already-adjusted (y, m, d) triples.
inline double days_30_360(int y1, unsigned m1, unsigned d1, int y2, unsigned m2, unsigned d2) noexcept {
  return 360.0 * (y2 - y1) + 30.0 * (static_cast<double>(m2) - static_cast<double>(m1)) +
         (static_cast<double>(d2) - static_cast<double>(d1));
}

}  // namespace

std::int64_t days_from_civil(std::int64_t y, unsigned m, unsigned d) noexcept {
  // Canonicalise the month first. `m` is unsigned, so doing this in the
  // original Hinnant expression would make month 0 and large month values
  // wrap before they can roll into the corresponding year.
  const std::int64_t month0 = static_cast<std::int64_t>(m) - 1;
  std::int64_t year = y + month0 / 12;
  std::int64_t month_rem = month0 % 12;
  if (month_rem < 0) {
    --year;
    month_rem += 12;
  }
  const unsigned canonical_month = static_cast<unsigned>(month_rem) + 1u;

  // Hinnant, "chrono-Compatible Low-Level Date Algorithms", algorithm (7).
  // Compute the day count for the canonical month's first day, then add the
  // (possibly out-of-range) day offset in signed arithmetic. This keeps the
  // public unsigned day parameter from wrapping at UINT_MAX.
  year -= static_cast<std::int64_t>(canonical_month <= 2u);
  const std::int64_t era = (year >= 0 ? year : year - 399) / 400;
  const std::int64_t yoe = year - era * 400;  // [0, 399]
  const std::int64_t month_index = canonical_month > 2u ? canonical_month - 3u : canonical_month + 9u;
  const std::int64_t doy = (153 * month_index + 2) / 5;
  const std::int64_t doe = yoe * 365 + yoe / 4 - yoe / 100 + doy;  // [0, 146096]
  const std::int64_t first_of_month = era * 146097 + doe - 719468;
  return first_of_month + static_cast<std::int64_t>(d) - 1;
}

void civil_from_days(std::int64_t z, std::int64_t* y, unsigned* m, unsigned* d) noexcept {
  // Hinnant's inverse algorithm (matching (7)).
  z += 719468;
  const std::int64_t era = (z >= 0 ? z : z - 146096) / 146097;
  const unsigned doe = static_cast<unsigned>(z - era * 146097);                    // [0, 146096]
  const unsigned yoe = (doe - doe / 1460u + doe / 36524u - doe / 146096u) / 365u;  // [0, 399]
  const unsigned doy = doe - (365u * yoe + yoe / 4u - yoe / 100u);                 // [0, 365]
  const unsigned mp = (5u * doy + 2u) / 153u;                                      // [0, 11]
  *d = doy - (153u * mp + 2u) / 5u + 1u;                                           // [1, 31]
  *m = mp < 10u ? mp + 3u : mp - 9u;                                               // [1, 12]
  *y = era * 400 + static_cast<std::int64_t>(yoe) + (*m <= 2u ? 1 : 0);
}

YMD civil_from_days(std::int64_t z) noexcept {
  std::int64_t year = 0;
  unsigned m = 0;
  unsigned d = 0;
  civil_from_days(z, &year, &m, &d);
  // Only day counts whose civil year fits `YMD::y` reach this overload.
  return YMD{static_cast<int>(year), m, d};
}

YMD ymd_from_serial(double serial_floor, bool date1904) noexcept {
  const std::int64_t s = static_cast<std::int64_t>(std::floor(serial_floor));
  if (date1904) {
    // 1904 system: no ghost day, single linear base.
    return civil_from_days(s - kExcel1904Base);
  }
  if (s == 60) {
    // Preserve Excel's ghost day.
    return YMD{1900, 2u, 29u};
  }
  const std::int64_t base = (s < 60) ? kExcelBaseBeforeGhost : kExcelBaseAfterGhost;
  return civil_from_days(s - base);
}

YMD legacy_1900_ymd(double serial) noexcept {
  if (std::floor(serial) == 0.0) {
    return YMD{1900, 1u, 0u};
  }
  return ymd_from_serial(serial, /*date1904=*/false);
}

double serial_from_ymd(int y, unsigned m, unsigned d, bool date1904) noexcept {
  if (date1904) {
    // 1904 system: no ghost day; single linear base off 1904-01-01.
    return static_cast<double>(days_from_civil(y, m, d) + kExcel1904Base);
  }
  // Excel reserves serial 60 for the fictitious 1900-02-29 that the 1900
  // leap-year bug retains. `days_from_civil` would normalise (1900, 2, 29)
  // to the real civil day 1900-03-01, which maps through
  // `kExcelBaseAfterGhost` to serial 61 (the correct answer for 1900-03-01).
  // Intercept the literal input shape here BEFORE normalisation so
  // DATE(1900, 2, 29) still returns 60. Callers that reach the ghost day
  // via month/day overflow (e.g. DATE(1900, 1, 60) -> 1900-03-01) are
  // unaffected because their raw (y, m, d) triple is not (1900, 2, 29).
  if (y == 1900 && m == 2u && d == 29u) {
    return 60.0;
  }
  const std::int64_t civil = days_from_civil(y, m, d);
  // Dates strictly before 1900-03-01 use the "before-ghost" base; the rest
  // (including negative civil days for pre-1900 inputs, which the caller
  // will typically reject upstream) use the "after-ghost" base so the 1900
  // leap-year bug is preserved for every valid Excel date.
  const std::int64_t base = (civil <= kCivilDays1900Feb28) ? kExcelBaseBeforeGhost : kExcelBaseAfterGhost;
  return static_cast<double>(civil + base);
}

double serial_from_ymd_clamped(int y, unsigned m, unsigned anchor_day, bool date1904) noexcept {
  const unsigned last = days_in_month(y, m);
  const unsigned day = anchor_day > last ? last : anchor_day;
  return serial_from_ymd(y, m, day, date1904);
}

double serial_from_shifted_ymd(const YMD& base, std::int64_t delta_months, unsigned anchor_day,
                               bool date1904) noexcept {
  int y = base.y;
  unsigned m = base.m;
  shift_year_month(y, m, delta_months);
  return serial_from_ymd_clamped(y, m, anchor_day, date1904);
}

int weekday_sun0(double serial_floor, bool date1904) noexcept {
  // 1900: serial 1 is a Sunday. 1904: serial 0 (1904-01-01) is a Friday.
  const std::int64_t s = static_cast<std::int64_t>(std::floor(serial_floor)) + (date1904 ? 5 : 6);
  return static_cast<int>((s % 7 + 7) % 7);
}

DayRange calendar_period(CalendarUnit unit, int shift, double today, bool date1904) noexcept {
  if (unit == CalendarUnit::kDay) {
    return {today + shift, today + shift + 1.0};
  }
  if (unit == CalendarUnit::kWeek) {
    const double sunday = sunday_of_week(today, date1904) + shift * 7.0;
    return {sunday, sunday + 7.0};
  }
  const int months = unit == CalendarUnit::kMonth ? 1 : (unit == CalendarUnit::kQuarter ? 3 : 12);
  YMD start = ymd_from_serial(today, date1904);
  const int into_unit = static_cast<int>(start.m - 1U) % months;
  shift_year_month(start.y, start.m, shift * months - into_unit);
  YMD next = start;
  shift_year_month(next.y, next.m, months);
  return {serial_from_ymd(start.y, start.m, 1U, date1904), serial_from_ymd(next.y, next.m, 1U, date1904)};
}

DayRange relative_filter_period(unsigned index, double today, bool date1904) noexcept {
  if (index + 1U == kRelativeFilterPeriods) {
    return {calendar_period(CalendarUnit::kYear, 0, today, date1904).first, today + 1.0};
  }
  return calendar_period(static_cast<CalendarUnit>(index / 3U), 1 - static_cast<int>(index % 3U), today, date1904);
}

double yearfrac_us30_360(int y1, unsigned m1, unsigned d1, int y2, unsigned m2, unsigned d2) noexcept {
  // NASD rule set (Excel's implementation):
  //   if d1 == 31                         -> d1 = 30
  //   if d2 == 31 and d1 >= 30            -> d2 = 30
  //   if last-day-of-Feb(d1)              -> d1 = 30
  //     and last-day-of-Feb(d2) too       -> d2 = 30
  const bool d1_last_feb = is_feb_end(YMD{y1, m1, d1});
  const bool d2_last_feb = is_feb_end(YMD{y2, m2, d2});
  if (d1_last_feb && d2_last_feb) {
    d2 = 30;
  }
  if (d1_last_feb) {
    d1 = 30;
  }
  if (d2 == 31u && d1 >= 30u) {
    d2 = 30;
  }
  if (d1 == 31u) {
    d1 = 30;
  }
  return days_30_360(y1, m1, d1, y2, m2, d2) / 360.0;
}

double yearfrac_eu30_360(int y1, unsigned m1, unsigned d1, int y2, unsigned m2, unsigned d2) noexcept {
  if (d1 > 30u) {
    d1 = 30;
  }
  if (d2 > 30u) {
    d2 = 30;
  }
  return days_30_360(y1, m1, d1, y2, m2, d2) / 360.0;
}

double actual_actual_year_length(int y1, unsigned m1, unsigned d1, int y2, unsigned m2, unsigned d2) noexcept {
  const std::int64_t days1 = days_from_civil(y1, m1, d1);
  const std::int64_t days2 = days_from_civil(y2, m2, d2);
  // Excel's basis=1 (actual/actual): the denominator depends on whether the
  // span is contained in a single calendar year.
  //
  // Same-year span: denominator is 366 iff the year is a leap year, 365
  // otherwise -- the position of Feb 29 relative to the range does not
  // matter. (Observed behaviour: YEARFRAC("2008-03-01","2008-08-31",1) = 0.5
  // even though Feb 29 2008 sits before the start of the range.)
  //
  // Span of at most one year that crosses a single year boundary
  // (`y2 == y1 + 1` and end falls on or before start's anniversary): Excel
  // uses a SINGLE-year denominator, not the multi-year average. It is 366 iff
  // a Feb 29 falls in the closed interval [start, end], else 365. This is why
  // YEARFRAC("2020-01-01","2021-01-01",1) is exactly 1.0 (366/366) rather
  // than 366/365.5.
  //
  // Longer cross-year spans: denominator is the average full calendar-year
  // length over the inclusive year range [y1, y2], whether or not a leap
  // year's Feb 29 lies inside the span. (Observed behaviour:
  // YEARFRAC("2024-03-01","2026-06-01",1) = 822/365.333... = 2.25.)
  double denom = 0.0;
  if (y1 == y2) {
    denom = is_leap_year(y1) ? 366.0 : 365.0;
  } else if (y2 == y1 + 1 && (m1 > m2 || (m1 == m2 && d1 >= d2))) {
    bool has_feb29 = false;
    for (int y = y1; y <= y2; ++y) {
      if (!is_leap_year(y)) {
        continue;
      }
      const std::int64_t feb29 = days_from_civil(y, 2, 29);
      if (feb29 >= days1 && feb29 <= days2) {
        has_feb29 = true;
        break;
      }
    }
    denom = has_feb29 ? 366.0 : 365.0;
  } else {
    const int total_years = y2 - y1 + 1;
    const std::int64_t span_days = days_from_civil(y2 + 1, 1, 1) - days_from_civil(y1, 1, 1);
    denom = static_cast<double>(span_days) / static_cast<double>(total_years);
  }
  return denom;
}

double yearfrac_actual_actual(double days, int y1, unsigned m1, unsigned d1, int y2, unsigned m2,
                              unsigned d2) noexcept {
  return days / actual_actual_year_length(y1, m1, d1, y2, m2, d2);
}

HMS hms_from_fraction(double serial) noexcept {
  // The fractional part is never negative; a tiny negative serial rounds it to 1.
  const double frac = serial - std::floor(serial);
  // Round to the nearest second so `HOUR(TIME(h, m, s))` is exact for
  // integer h/m/s triples. Total seconds are modulo 86,400 so we never
  // leak into the next day.
  std::int64_t total = static_cast<std::int64_t>(std::llround(frac * static_cast<double>(kSecondsPerDay)));
  total %= kSecondsPerDay;
  if (total < 0) {
    total += kSecondsPerDay;
  }
  const unsigned h = static_cast<unsigned>(total / 3600);
  const unsigned m = static_cast<unsigned>((total / 60) % 60);
  const unsigned s = static_cast<unsigned>(total % 60);
  return HMS{h, m, s};
}

unsigned days_in_month(int y, unsigned m) noexcept {
  static constexpr unsigned kTable[] = {31, 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31};
  if (m < 1u || m > 12u) {
    return 31u;
  }
  if (m == 2u) {
    return is_leap_year(y) ? 29u : 28u;
  }
  return kTable[m - 1u];
}

bool civil_time_valid(int year, int month, int day, int hour, int minute, int second) noexcept {
  return year >= kMinCalendarYear && year <= kMaxCalendarYear && month >= 1 && month <= 12 && day >= 1 &&
         day <= static_cast<int>(days_in_month(year, static_cast<unsigned>(month))) && hour >= 0 && hour <= 23 &&
         minute >= 0 && minute <= 59 && second >= 0 && second <= 59;
}

void shift_year_month(int& y, unsigned& m, std::int64_t delta_months) noexcept {
  // Split the delta before adding it to the year/month pair, making the negative remainder explicit.
  std::int64_t year_delta = delta_months / 12;
  std::int64_t month_index = static_cast<std::int64_t>(m) - 1 + delta_months % 12;
  if (month_index < 0) {
    month_index += 12;
    --year_delta;
  } else if (month_index >= 12) {
    month_index -= 12;
    ++year_delta;
  }
  y = static_cast<int>(static_cast<std::int64_t>(y) + year_delta);
  m = static_cast<unsigned>(month_index + 1);
}

double days_30_360(double start, double end, int mode, bool us, bool date1904) noexcept {
  const YMD a = ymd_from_serial(start, date1904);
  const YMD b = ymd_from_serial(end, date1904);
  unsigned d1 = a.d;
  unsigned d2 = b.d;
  if (!us) {
    d1 = d1 == 31u ? 30u : d1;
    d2 = d2 == 31u ? 30u : d2;
  } else {
    // The start's February-end rule is applied last, after the end day has been
    // compared against the unadjusted start.
    const bool a_feb_end = is_feb_end(a);
    if (is_feb_end(b) && (a_feb_end || mode == 3)) {
      d2 = 30u;
    }
    if (d2 == 31u && (mode == 3 || d1 >= 30u)) {
      d2 = 30u;
    }
    if (d1 == 31u) {
      d1 = 30u;
    }
    if (a_feb_end) {
      d1 = 30u;
    }
  }
  return days_30_360(a.y, a.m, d1, b.y, b.m, d2);
}

double basis_days_between(double a, double b, int basis) noexcept {
  if (basis == 0 || basis == 4) {
    return days_30_360(a, b, /*mode=*/0, /*us=*/basis == 0, /*date1904=*/false);
  }
  // Bases 1, 2, 3: actual days.
  return b - a;
}

namespace {

CivilTime CivilFromTm(const std::tm& tm) noexcept {
  CivilTime out{};
  out.date.y = tm.tm_year + 1900;
  out.date.m = static_cast<unsigned>(tm.tm_mon + 1);
  out.date.d = static_cast<unsigned>(tm.tm_mday);
  out.time.h = static_cast<unsigned>(tm.tm_hour);
  out.time.m = static_cast<unsigned>(tm.tm_min);
  out.time.s = static_cast<unsigned>(tm.tm_sec);
  return out;
}

}  // namespace

CivilTime host_utc_civil_time() noexcept {
  const std::time_t stamp = std::chrono::system_clock::to_time_t(std::chrono::system_clock::now());
  std::tm utc{};
#if defined(_WIN32)
  gmtime_s(&utc, &stamp);
#else
  gmtime_r(&stamp, &utc);
#endif
  return CivilFromTm(utc);
}

#if defined(FORMULON_WASM_HOST_UTC_OFFSET)
// The standalone module has no time zone of its own; the host answers the
// local UTC offset in seconds at a given Unix time.
extern "C" __attribute__((import_module("env"), import_name("formulon_host_utc_offset"))) std::int32_t
formulon_host_utc_offset(std::int64_t unix_seconds);
#endif

CivilTime host_civil_time() noexcept {
  // Excel's clock functions are locale-bound: a worksheet shows the user's
  // local calendar, not UTC. `localtime_r` / `localtime_s` is therefore the
  // decomposition to use, and the result is handed back as civil fields so
  // no caller has to re-derive a timezone.
  using std::chrono::system_clock;
  const system_clock::time_point now = system_clock::now();
  const system_clock::time_point whole = std::chrono::floor<std::chrono::seconds>(now);
  const std::time_t stamp = system_clock::to_time_t(whole);
  std::tm local{};
#if defined(FORMULON_WASM_HOST_UTC_OFFSET)
  const std::time_t shifted = stamp + formulon_host_utc_offset(static_cast<std::int64_t>(stamp));
  gmtime_r(&shifted, &local);
#elif defined(_WIN32)
  localtime_s(&local, &stamp);
#else
  localtime_r(&stamp, &local);
#endif
  CivilTime out = CivilFromTm(local);
  // Truncated to the centisecond; rounding the host reading instead is not observable.
  out.centisecond = static_cast<unsigned>(
      std::chrono::duration_cast<std::chrono::duration<std::int64_t, std::centi>>(now - whole).count());
  return out;
}

}  // namespace date_time
}  // namespace formulon
