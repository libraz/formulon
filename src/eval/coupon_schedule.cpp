//
// Implementation of the shared coupon-schedule engine declared in
// `coupon_schedule.h`. See that header for the semantic contract and
// the list of callers that will reuse this module.

#include "eval/coupon_schedule.h"

#include <cmath>
#include <cstdint>

#include "utils/date_time.h"

namespace formulon {
namespace eval {
namespace {

// Calendar day-count helpers shared with the COUP* engine and the date
// builtins; see `utils/date_time.h`.
using date_time::basis_days_between;

}  // namespace

bool compute_coupon_dates(double settlement, double maturity, int frequency, int basis, bool date1904,
                          CouponDates* out) noexcept {
  if (out == nullptr) {
    return false;
  }
  const double s = std::trunc(settlement);
  const double m = std::trunc(maturity);

  // Decompose maturity into (y, m, d). The anchor day-of-month is
  // preserved across the backward walk and clamped to each target
  // month's last day as needed. A month-end maturity anchors every coupon
  // date at its own month end.
  const date_time::YMD mat = date_time::ymd_from_serial(m, date1904);
  const unsigned anchor_day = mat.d == date_time::workbook_days_in_month(mat.y, mat.m) ? 31u : mat.d;
  const int step_months = 12 / frequency;

  // Walk backwards from maturity in `step_months` increments until
  // the candidate is `<= settlement`. The "one step forward" from
  // that candidate is the NCD; the candidate itself is the PCD.
  //
  // We also count how many coupon dates lie strictly after settlement
  // and up to maturity — this is the loop-count of full step iterations
  // we performed before reaching PCD.
  int y_walk = mat.y;
  unsigned m_walk = mat.m;
  double current = m;
  std::int32_t coupons = 0;

  // If maturity's own serial is already <= settlement (shouldn't
  // happen given the caller's pre-validation of settlement < maturity,
  // but guard defensively), there is one coupon remaining.
  while (current > s) {
    // Record that `current` is a coupon strictly after settlement
    // and <= maturity.
    ++coupons;
    // Step one period back.
    date_time::shift_year_month(y_walk, m_walk, -static_cast<std::int64_t>(step_months));
    current = date_time::serial_from_ymd_clamped(y_walk, m_walk, anchor_day, date1904);
  }

  const double pcd = current;
  // NCD is one step forward from PCD.
  int y_ncd = y_walk;
  unsigned m_ncd = m_walk;
  date_time::shift_year_month(y_ncd, m_ncd, static_cast<std::int64_t>(step_months));
  const double ncd = date_time::serial_from_ymd_clamped(y_ncd, m_ncd, anchor_day, date1904);

  // A PCD before the date system's first day is reported, and accrued from, as serial 0.
  const bool pcd_in_calendar = pcd >= date_time::first_calendar_serial(date1904);
  const double accrual_start = pcd_in_calendar ? pcd : 0.0;

  // Basis-adjusted day counts. `days_bs` = settlement - PCD;
  // `days_nc` = NCD - settlement. Rounded to match Excel's
  // integer day-count output.
  const double days_bs_raw = basis_days_between(accrual_start, s, basis, date1904);
  const double days_nc_raw = basis_days_between(s, ncd, basis, date1904);

  // Period length. Bases 0/4 always use 360/freq; basis 2 uses
  // 360/freq; basis 3 uses 365/freq; basis 1 uses the actual NCD-PCD
  // gap (integer, since both are date serials).
  double period_days = 0.0;
  switch (basis) {
    case 0:
    case 2:
    case 4:
      period_days = 360.0 / static_cast<double>(frequency);
      break;
    case 3:
      period_days = 365.0 / static_cast<double>(frequency);
      break;
    case 1:
      // Excel counts a date before 1900 from 1899-12-30, past the 1900 ghost day.
      period_days = ncd - (pcd_in_calendar || date1904 ? pcd : pcd + 1.0);
      break;
    default:
      return false;
  }

  out->pcd = accrual_start;
  out->ncd = ncd;
  out->days_bs = std::round(days_bs_raw);
  out->days_nc = std::round(days_nc_raw);
  out->period_days = period_days;
  out->coupons_remaining = coupons;
  out->pcd_in_calendar = pcd_in_calendar;
  // `bond_dsc` is the effective DSC for bond pricing. For bases 0/1/4
  // the raw `days_nc` already satisfies `days_bs + days_nc ==
  // period_days`, so `bond_dsc == days_nc`. For bases 2 / 3 the raw
  // counts use actual days but `period_days` uses the nominal
  // `360/freq` or `365/freq`, so the identity breaks; we re-derive
  // `bond_dsc = period_days - days_bs` to restore `A/E + DSC/E == 1`,
  // matching Mac Excel 365's PRICE / YIELD / DURATION / MDURATION
  // output for those bases.
  out->bond_dsc = (basis == 2 || basis == 3) ? (period_days - out->days_bs) : out->days_nc;
  return true;
}

}  // namespace eval
}  // namespace formulon
