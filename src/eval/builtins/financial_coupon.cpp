//
// Implementation of the six coupon-date financial built-ins —
// COUPPCD, COUPNCD, COUPNUM, COUPDAYBS, COUPDAYSNC, COUPDAYS.
//
// All six share the common signature `(settlement, maturity,
// frequency, [basis=0])` and route through the shared
// `compute_coupon_dates` engine in `eval/coupon_schedule.h`. Each
// builtin only reads the relevant sub-field of the resulting
// `CouponDates` struct.
//
// All six decompose a date serial via `compute_coupon_dates`, which needs
// the calling workbook's date1904 flag -- unreachable through the eager
// `FunctionDef` calling convention, so these are registered through the
// lazy financial-date dispatch table (`eval/financial_lazy.h`) instead of
// `register_builtin_functions`. Each impl takes a trailing `date1904`.

#include "eval/builtins/financial_coupon.h"

#include <cstdint>

#include "eval/builtins/financial_helpers.h"
#include "eval/coupon_schedule.h"
#include "utils/arena.h"
#include "utils/date_time.h"
#include "utils/expected.h"
#include "utils/status_macros.h"
#include "value.h"

namespace formulon {
namespace eval {
namespace financial_detail {
namespace {

// COUPDAYS under basis 1: the length of the coupon period holding `settlement` on the schedule anchored at the next
// coupon date. That date is reached from `maturity` one period at a time, each step keeping the day of the date before
// it, so a day lost to a short month stays lost.
double actual_coupon_period_days(double settlement, double maturity, int frequency) noexcept {
  const std::int64_t step = 12 / frequency;
  double next = maturity;
  for (double cur = maturity; cur > settlement;) {
    next = cur;
    const date_time::YMD d = date_time::ymd_from_serial(cur);
    cur = date_time::serial_from_shifted_ymd(d, -step, d.d);
  }
  const date_time::YMD anchor = date_time::ymd_from_serial(next);
  const unsigned day = anchor.d == date_time::days_in_month(anchor.y, anchor.m) ? 31u : anchor.d;
  double after = next;
  double before = next;
  for (std::int64_t k = 1; before > settlement; ++k) {
    after = before;
    before = date_time::serial_from_shifted_ymd(anchor, -k * step, day);
  }
  // Excel counts a date before 1900 from 1899-12-30, past the 1900 ghost day.
  return after - (before < date_time::first_calendar_serial(/*date1904=*/false) ? before + 1.0 : before);
}

// Shared argument-validation helper for the COUP* family. Truncates
// settlement / maturity to integer serials, validates the frequency
// / basis domains, enforces `settlement < maturity`, and runs the
// coupon-schedule engine. On success the caller receives a populated
// `CouponDates` in 1900-system serials (`security_date_shift`); on any
// validation failure a `#NUM!` error is returned.
Expected<CouponDates, ErrorCode> resolve_coupon(const Value* args, std::uint32_t arity, bool date1904) {
  double dates[2];
  RETURN_IF_ERROR(read_required_numbers(args, "ss", dates, date1904));
  // Settlement on or after maturity outranks a frequency or basis error.
  const double s = dates[0] + security_date_shift(date1904);
  const double m = dates[1] + security_date_shift(date1904);
  if (s >= m) {
    return ErrorCode::Num;
  }
  ASSIGN_OR_RETURN(auto f_e, read_coupon_frequency(args, 2));
  ASSIGN_OR_RETURN(auto b_e, read_day_count_basis(args, arity, 3));

  const int frequency = f_e;
  const int basis = b_e;

  CouponDates out{};
  if (!compute_coupon_dates(s, m, frequency, basis, &out)) {
    return ErrorCode::Num;
  }
  if (basis == 1) {
    out.period_days = actual_coupon_period_days(s, m, frequency);
  }
  if (date1904) {
    // A 1904 book has no count once the coupon date it reports is negative.
    out.pcd_in_calendar = out.pcd >= security_date_shift(date1904);
  }
  if (date1904 && m > kMaxSecurityDate1904) {
    // A maturity in the last years of a 1904 book keeps its coupon count, but the period holding settlement runs from
    // the calendar's first day to maturity.
    out.pcd = date_time::first_calendar_serial(/*date1904=*/false);
    out.ncd = m;
    out.days_bs = date_time::basis_days_between(out.pcd, s, basis);
    // The 30/360 bases take the days left from the nominal period, which the days passed exceed.
    out.days_nc = basis == 0 || basis == 4 ? out.period_days - out.days_bs : date_time::basis_days_between(s, m, basis);
    out.pcd_in_calendar = true;
    if (basis == 1) {
      out.period_days = m - out.pcd;
    }
  }
  return out;
}

}  // namespace

// --- COUPPCD(settlement, maturity, frequency, [basis=0]) ---------------
//
// Excel serial of the previous coupon date on or before settlement; 0 when
// that date precedes the date system's first day.
Value CoupPcd(const Value* args, std::uint32_t arity, Arena& /*arena*/, bool date1904) {
  ASSIGN_OR_RETURN_WITH(auto ctx, resolve_coupon(args, arity, date1904), Value::error);
  return to_finite_value(ctx.pcd - security_date_shift(date1904));
}

// --- COUPNCD(settlement, maturity, frequency, [basis=0]) ---------------
//
// Excel serial of the next coupon date strictly after settlement.
Value CoupNcd(const Value* args, std::uint32_t arity, Arena& /*arena*/, bool date1904) {
  ASSIGN_OR_RETURN_WITH(auto ctx, resolve_coupon(args, arity, date1904), Value::error);
  return to_finite_value(ctx.ncd - security_date_shift(date1904));
}

// --- COUPNUM(settlement, maturity, frequency, [basis=0]) ---------------
//
// Number of coupon dates strictly after settlement and up to (and
// including) maturity. The shared engine already tracks this across
// its backward walk, so the builtin just returns that counter; with
// the PCD before the date system's first day there is no count (#NUM!).
Value CoupNum(const Value* args, std::uint32_t arity, Arena& /*arena*/, bool date1904) {
  ASSIGN_OR_RETURN_WITH(auto ctx, resolve_coupon(args, arity, date1904), Value::error);
  if (!ctx.pcd_in_calendar) {
    return Value::error(ErrorCode::Num);
  }
  return to_finite_value(static_cast<double>(ctx.coupons_remaining));
}

// --- COUPDAYBS(settlement, maturity, frequency, [basis=0]) -------------
//
// Basis-adjusted days from the start of the current coupon period
// (PCD) to settlement.
Value CoupDayBs(const Value* args, std::uint32_t arity, Arena& /*arena*/, bool date1904) {
  ASSIGN_OR_RETURN_WITH(auto ctx, resolve_coupon(args, arity, date1904), Value::error);
  return to_finite_value(ctx.days_bs);
}

// --- COUPDAYSNC(settlement, maturity, frequency, [basis=0]) ------------
//
// Basis-adjusted days from settlement to the next coupon date (NCD).
Value CoupDaysNc(const Value* args, std::uint32_t arity, Arena& /*arena*/, bool date1904) {
  ASSIGN_OR_RETURN_WITH(auto ctx, resolve_coupon(args, arity, date1904), Value::error);
  if (ctx.days_nc < 0.0) {
    return Value::error(ErrorCode::Num);
  }
  return to_finite_value(ctx.days_nc);
}

// --- COUPDAYS(settlement, maturity, frequency, [basis=0]) --------------
//
// Basis-adjusted total days in the coupon period containing
// settlement. For the 30/360 bases and basis 2/3 this is a fixed
// `360 / freq` or `365 / freq`; for basis 1 (actual/actual) it is the
// length of the period in days (`actual_coupon_period_days`).
Value CoupDays(const Value* args, std::uint32_t arity, Arena& /*arena*/, bool date1904) {
  ASSIGN_OR_RETURN_WITH(auto ctx, resolve_coupon(args, arity, date1904), Value::error);
  return to_finite_value(ctx.period_days);
}

}  // namespace financial_detail
}  // namespace eval
}  // namespace formulon
