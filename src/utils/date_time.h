//
// Date / time primitives shared by the calendar-aware built-ins (DATE, YEAR,
// MONTH, DAY, HOUR, MINUTE, SECOND, WEEKDAY, EDATE, EOMONTH, DAYS, ...).
//
// Excel represents date-times as double-precision serial numbers: the integer
// part is a day count anchored at 1900-01-01 (serial 1), the fractional part
// is the time-of-day as a fraction of 86,400 seconds.
//
// Two peculiarities of the serial scheme must be preserved:
//
//   1. Excel keeps Lotus 1-2-3's 1900 leap-year bug: serial 60 is the
//      non-existent "1900-02-29". Every serial >= 61 is therefore one greater
//      than the proleptic-Gregorian day offset from 1899-12-31.
//   2. Negative serials are not accepted by the date-aware functions; the
//      calling builtins map them to `#NUM!`.
//
// The helpers below are intentionally minimal: each calendar conversion is
// implemented via Howard Hinnant's civil_from_days algorithm (public domain,
// see howardhinnant.github.io/date_algorithms.html). The same routine is used
// by the C++20 <chrono> year_month_day calendar; we port it directly to keep
// the engine C++17 and dependency-free.

#ifndef FORMULON_UTILS_DATE_TIME_H_
#define FORMULON_UTILS_DATE_TIME_H_

#include <cmath>
#include <cstdint>

namespace formulon {
namespace date_time {

/// Calendar date triple used by the conversion helpers. Fields are *not*
/// range-checked: the civil <-> days routines accept arbitrary month/day
/// values and normalise them.
struct YMD {
  int y;
  unsigned m;
  unsigned d;
};

/// Time-of-day triple produced by `hms_from_fraction`.
struct HMS {
  unsigned h;
  unsigned m;
  unsigned s;
};

/// A wall-clock reading decomposed into local civil fields.
///
/// This is the currency of the engine's clock seam. Everything that asks
/// "what does the user's calendar say right now" — `NOW`, `TODAY`, and the
/// pivot relative-period filters — resolves through a value of this type, so
/// a single workbook-level reading keeps them mutually consistent instead of
/// each racing the clock independently.
///
/// Decomposed local fields are stored rather than a timestamp on purpose: a
/// pinned reading then carries no residual timezone interpretation and
/// reproduces identically on any host, which is what makes a clock-dependent
/// result testable at all.
struct CivilTime {
  YMD date;
  HMS time;
  /// Hundredths of the second, the finest step Excel's clock takes.
  unsigned centisecond = 0;
};

/// True when both readings name the same centisecond.
inline bool same_civil_time(const CivilTime& lhs, const CivilTime& rhs) noexcept {
  return lhs.date.y == rhs.date.y && lhs.date.m == rhs.date.m && lhs.date.d == rhs.date.d && lhs.time.h == rhs.time.h &&
         lhs.time.m == rhs.time.m && lhs.time.s == rhs.time.s && lhs.centisecond == rhs.centisecond;
}

/// Number of seconds in one day. Floating-point expressions explicitly cast
/// this value where needed; integer date rendering can use it directly.
inline constexpr std::int64_t kSecondsPerDay = 86400;
inline constexpr std::int64_t kSecondsPerHour = 3600;
inline constexpr std::int64_t kSecondsPerMinute = 60;

/// Reads the host's local wall clock.
///
/// Lives beside the calendar primitives rather than beside `NOW` because the
/// pivot filter engine needs the same reading and must not have to depend on
/// the calendar builtins to get it. Callers that need a reproducible result
/// take a pinned reading from the workbook instead of calling this.
CivilTime host_civil_time() noexcept;

/// Reads the host clock as UTC civil fields, independent of the host time zone.
CivilTime host_utc_civil_time() noexcept;

/// Gap between the two Excel date systems, in days: the 1904-system serial
/// for a calendar day is exactly this much less than its 1900-system serial.
/// Shared by the calendar builtins and by callers that must move a serial
/// produced under the 1900 system into the workbook's epoch.
inline constexpr double kDate1904EpochGap = 1462.0;

/// Last serial of the 1900 calendar (9999-12-31). The 1904 system ends the
/// same day, `kDate1904EpochGap` serials earlier.
// @limit: excel
inline constexpr double kMaxSerial1900 = 2958465.0;

/// First and last calendar years a date serial can name.
// @limit: excel
inline constexpr int kMinCalendarYear = 1900;
// @limit: excel
inline constexpr int kMaxCalendarYear = 9999;

/// First serial that names a calendar day: 1900-01-01 is serial 1, while the
/// 1904 system starts at serial 0 (1904-01-01).
inline constexpr double first_calendar_serial(bool date1904) noexcept {
  return date1904 ? 0.0 : 1.0;
}

/// Gregorian leap-year rule.
inline constexpr bool is_leap_year(int y) noexcept {
  return (y % 4 == 0 && y % 100 != 0) || (y % 400 == 0);
}

/// Last valid day-of-month for a Gregorian (year, month) pair, under the
/// Gregorian leap rule. Months outside `[1, 12]` return 31 rather than
/// asserting: every caller normalises first, and the fallback keeps a
/// mis-normalised month from clamping a date it should have rolled over.
unsigned days_in_month(int y, unsigned m) noexcept;

/// `days_in_month` as DAYS360 and DATEDIF count it: February 1900 has 29
/// days. Every other date function ends that month on the 28th, although
/// serial 60 reads as its 29th. The 1904 system starts later, so it serves both.
inline unsigned workbook_days_in_month(int y, unsigned m) noexcept {
  return (y == 1900 && m == 2u) ? 29u : days_in_month(y, m);
}

/// True when `d` is the last day of February in its year.
inline bool is_feb_end(const YMD& d) noexcept {
  return d.m == 2u && d.d == days_in_month(d.y, 2u);
}

/// True when the fields name a real wall-clock second the engine's calendar can hold: year 1900..9999, a month,
/// a day that exists in it (`days_in_month`), hour 0..23, minute 0..59 and second 0..59. The 1900-02-29
/// serial-60 day is not a real date and is not accepted here.
bool civil_time_valid(int year, int month, int day, int hour, int minute, int second) noexcept;

/// Shifts a normalised year/month pair by `delta_months`.
///
/// The month remainder is floor-normalised, so a negative shift from January
/// lands in December of the preceding year rather than producing month 0.
/// Callers must keep the resulting year representable by the `int` year field.
void shift_year_month(int& y, unsigned& m, std::int64_t delta_months) noexcept;

/// Converts a Gregorian (y, m, d) to days since 1970-01-01.
///
/// Accepts any `y` and any `m` / `d`; out-of-range months/days are normalised
/// (e.g. month = 13 rolls into January of the following year). This is
/// Howard Hinnant's canonical `days_from_civil` algorithm. Years are 64-bit
/// so calendar stepping far past the date range does not wrap.
std::int64_t days_from_civil(std::int64_t y, unsigned m, unsigned d) noexcept;

/// Inverse of `days_from_civil`: converts a day count relative to
/// 1970-01-01 back into a calendar triple with a 64-bit year. `m` is 1..12
/// and `d` 1..31.
void civil_from_days(std::int64_t days, std::int64_t* y, unsigned* m, unsigned* d) noexcept;

/// `civil_from_days` for day counts whose year fits `YMD::y`.
YMD civil_from_days(std::int64_t days) noexcept;

/// Converts an Excel serial (integer part) to a calendar triple, honouring
/// the 1900 leap-year bug.
///
/// * `serial_floor == 60` is returned as the fictitious `{1900, 2, 29}`.
/// * `serial_floor < 60` maps against base 1899-12-31.
/// * `serial_floor > 60` maps against base 1899-12-30 (the off-by-one
///   correction that absorbs the ghost day).
///
/// When `date1904` is true the serial is interpreted under the 1904 date
/// system (serial 0 = 1904-01-01). That system carries no 1900 leap-year
/// bug, so the ghost-day handling is skipped entirely: every serial maps
/// linearly off the 1904 epoch. A 1904 serial is exactly 1462 less than
/// the 1900 serial for the same calendar day.
///
/// Callers must ensure `serial_floor >= 0`; negative serials are invalid
/// and should be rejected at the builtin boundary.
YMD ymd_from_serial(double serial_floor, bool date1904 = false) noexcept;

/// `ymd_from_serial` under the 1900 system, but with Excel's literal
/// "1900-01-00" spelling for serial 0 rather than the proleptic
/// 1899-12-31 `ymd_from_serial` returns for it.
YMD legacy_1900_ymd(double serial) noexcept;

/// `legacy_1900_ymd` under the 1900 system, `ymd_from_serial` under the 1904 system.
inline YMD legacy_ymd(double serial, bool date1904) noexcept {
  return date1904 ? ymd_from_serial(serial, true) : legacy_1900_ymd(serial);
}

/// Inverse of `ymd_from_serial`. The input triple need not be a valid
/// calendar date: out-of-range months/days are normalised first (via
/// `days_from_civil`), so `serial_from_ymd(2026, 13, 1)` returns the serial
/// for `2027-01-01`.
///
/// The 1900 leap-year bug is reinserted for any result strictly after
/// 1900-02-28 (i.e. the Excel serial is one greater than the proleptic
/// offset for all dates from 1900-03-01 onward).
///
/// When `date1904` is true the result is a 1904-date-system serial
/// (serial 0 = 1904-01-01); the 1900 leap-year bug does not apply, so the
/// ghost-day interception is skipped. The 1904 serial is exactly 1462
/// less than the 1900 serial for the same calendar day.
double serial_from_ymd(int y, unsigned m, unsigned d, bool date1904 = false) noexcept;

/// Serial of 9999-12-31, the last day a date serial can name.
inline constexpr double max_date_serial(bool date1904) noexcept {
  return date1904 ? kMaxSerial1900 - kDate1904EpochGap : kMaxSerial1900;
}

/// True for a finite, non-negative serial on or before 9999-12-31; fractions on that day count. Convert a
/// serial to a calendar date only after this check succeeds.
inline bool is_valid_date_serial(double serial, bool date1904) noexcept {
  return std::isfinite(serial) && serial >= 0.0 && serial < max_date_serial(date1904) + 1.0;
}

/// Converts a year/month and anchor day to a serial, clamping the day to the
/// target month's last day before applying the normal serial rules (an
/// Aug-31 anchor three months back is May-31, six months back Feb-28/29).
double serial_from_ymd_clamped(int y, unsigned m, unsigned anchor_day, bool date1904 = false) noexcept;

/// Serial of `base` moved by `delta_months` calendar months, with `anchor_day`
/// clamped to the target month's length (`shift_year_month` then
/// `serial_from_ymd_clamped`).
double serial_from_shifted_ymd(const YMD& base, std::int64_t delta_months, unsigned anchor_day,
                               bool date1904 = false) noexcept;

/// Excel's weekday for a serial, Sunday = 0 .. Saturday = 6.
///
/// Excel counts weekdays off the serial, not the calendar: in the 1900
/// system serial 1 (1900-01-01) is a Sunday and the ghost serial 60 a
/// Wednesday, so serials 0..60 sit one day off the proleptic calendar and
/// agree with it from serial 61 on. The 1904 system has no ghost day and
/// matches the calendar throughout. Every weekday-dependent builtin and
/// format token reads the weekday through this one function.
int weekday_sun0(double serial_floor, bool date1904 = false) noexcept;

/// Serial of the Sunday that starts the week containing `serial_floor`.
inline double sunday_of_week(double serial_floor, bool date1904 = false) noexcept {
  return serial_floor - weekday_sun0(serial_floor, date1904);
}

enum class CalendarUnit : std::uint8_t { kDay, kWeek, kMonth, kQuarter, kYear };

/// The serials `[first, next)` of a run of whole days.
struct DayRange {
  double first;
  double next;
};

/// The day, Sunday-to-Saturday week, month, quarter or year that lies `shift` units from the one holding `today`.
DayRange calendar_period(CalendarUnit unit, int shift, double today, bool date1904) noexcept;

/// Number of relative periods a date filter can name.
inline constexpr unsigned kRelativeFilterPeriods = 16U;

/// The relative period at `index` in the order SpreadsheetML lists them: next, this and last of each `CalendarUnit`,
/// then the year to date, which ends with `today`.
DayRange relative_filter_period(unsigned index, double today, bool date1904) noexcept;

/// Extracts hour/minute/second from the fractional part of a serial. The
/// total seconds in the day are rounded to the nearest integer; this
/// matches observed Excel behaviour for common values like `TIME(0,0,1)`
/// and keeps `HOUR(serial + TIME(h,m,s))` round-trip stable.
HMS hms_from_fraction(double serial) noexcept;

/// Year fraction under the US 30/360 (NASD) convention — Excel basis 0.
/// Callers must ensure `(y1, m1, d1) <= (y2, m2, d2)`; the sign convention
/// of the result assumes that ordering. Implements the NASD ruleset
/// (end-of-February adjustments, 31st collapsed to 30th).
double yearfrac_us30_360(int y1, unsigned m1, unsigned d1, int y2, unsigned m2, unsigned d2) noexcept;

/// Year fraction under the European 30/360 convention — Excel basis 4.
/// Both day components are capped at 30 unconditionally.
double yearfrac_eu30_360(int y1, unsigned m1, unsigned d1, int y2, unsigned m2, unsigned d2) noexcept;

/// Year fraction under the Actual/Actual convention — Excel basis 1.
/// `days` is the difference of the two serials (the 1900 day 60 counts as a
/// day). A same-year span divides by that year's length; a span of at most one
/// year divides by 366 when a Feb 29 lies in `[start, end]`, else 365; a
/// longer span divides by the average full length of the years `y1..y2`.
double yearfrac_actual_actual(double days, int y1, unsigned m1, unsigned d1, int y2, unsigned m2, unsigned d2) noexcept;

/// Year length, in days, that `yearfrac_actual_actual` divides the actual day
/// count by for the span `(y1, m1, d1)` to `(y2, m2, d2)`.
double actual_actual_year_length(int y1, unsigned m1, unsigned d1, int y2, unsigned m2, unsigned d2) noexcept;

/// 30/360 day count from serial `start` to serial `end`. `us == false` is the
/// European count (days capped at 30). The US count applies the NASD
/// end-of-February and 31st rules; `mode` 3 additionally forces an end day that
/// is a February end or the 31st to 30.
double days_30_360(double start, double end, int mode, bool us, bool date1904) noexcept;

/// Days between two Excel serials under a day-count `basis`, with `a <= b`.
///
/// Bases 0 and 4 (the 30/360 family) decompose both serials and apply the
/// NASD / EU day-count rules, scaled by 360 so the result is the integer day
/// count Excel reports for COUPDAYBS / COUPDAYSNC. Bases 1, 2 and 3 are
/// actual-day conventions and use the raw serial difference. `a` and `b` are
/// 1900-system serials.
double basis_days_between(double a, double b, int basis) noexcept;

}  // namespace date_time
}  // namespace formulon

#endif  // FORMULON_UTILS_DATE_TIME_H_
