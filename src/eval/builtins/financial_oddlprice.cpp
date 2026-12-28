//
// Implementation of the irregular-last-period bond-pricing built-in:
//
//   * ODDLPRICE(settlement, maturity, last_interest, rate, yld,
//               redemption, frequency, [basis=0])
//
// Returns the clean price per 100 face. The "odd last" family handles
// bonds whose final coupon period does not align with the regular
// `12/freq`-month grid: the bond pays its periodic coupons up to
// `last_interest` and then a single irregular coupon + redemption at
// `maturity`. Microsoft's documented closed form (semi-annual / annual
// / quarterly):
//
//   cf   = (sum_i DC_i / NL_i) * 100 * rate / freq
//   ai   = (sum_i A_i  / NL_i) * 100 * rate / freq
//   disc = 1 + (sum_i DSC_i / NL_i) * yld / freq
//   ODDLPRICE = (redemption + cf) / disc - ai
//
// summed over the quasi-coupon periods from `last_interest` to `maturity`
// as built by `compute_odd_last_schedule` -- see `financial_oddl_helpers.h` for the
// derivation. The companion ODDLYIELD inverts this in closed form.

#include "eval/builtins/financial_oddlprice.h"

#include <cmath>
#include <cstdint>

#include "eval/builtins/financial_helpers.h"
#include "eval/builtins/financial_oddl_helpers.h"
#include "utils/arena.h"
#include "utils/date_time.h"
#include "utils/expected.h"
#include "utils/status_macros.h"
#include "value.h"

namespace formulon {
namespace eval {
namespace financial_detail {
namespace {

// Day count of [a, b] for the basis; `mode` is the 30/360 US end-day rule of `date_time::days_30_360`.
double count_days(double a, double b, int basis, int mode) noexcept {
  if (basis == 0 || basis == 4) {
    return date_time::days_30_360(a, b, mode, /*us=*/basis == 0, /*date1904=*/false);
  }
  return b - a;
}

// Quasi-coupon periods from `last_interest` to `maturity`, counted back from maturity with its month-end rule.
std::int32_t quasi_period_count(double last_interest, double maturity, int months) noexcept {
  const date_time::YMD m = date_time::ymd_from_serial(maturity);
  const unsigned day = m.d == date_time::days_in_month(m.y, m.m) ? 31u : m.d;
  std::int32_t n = 0;
  for (double cur = maturity; cur > last_interest;) {
    ++n;
    cur = date_time::serial_from_shifted_ymd(m, -static_cast<std::int64_t>(n) * months, day);
  }
  return n;
}

}  // namespace

Expected<OddLastSchedule, ErrorCode> compute_odd_last_schedule(double settlement, double maturity, double last_interest,
                                                               double rate, int frequency, int basis,
                                                               double last_date) noexcept {
  const double s = std::trunc(settlement);
  const double m = std::trunc(maturity);
  const double li = std::trunc(last_interest);
  const int months = 12 / frequency;
  const double coupon = 100.0 * rate / static_cast<double>(frequency);
  const std::int32_t periods = quasi_period_count(li, m, months);
  OddLastSchedule out{};
  double qstart = li;
  for (std::int32_t k = 1; k <= periods; ++k) {
    // Each date steps from the one before it, so a day lost to a short month stays lost.
    const date_time::YMD d = date_time::ymd_from_serial(qstart);
    const double qend = date_time::serial_from_shifted_ymd(d, months, d.d);
    if (qend > last_date) {
      return ErrorCode::Num;
    }
    const double nl = count_days(qstart, qend, basis, 3);
    if (nl <= 0.0) {
      return ErrorCode::Num;
    }
    out.cf += count_days(qstart, k == periods ? m : qend, basis, 3) / nl;
    if (s > qstart) {
      out.ai += count_days(qstart, s < qend ? s : qend, basis, 0) / nl;
    }
    const double end = qend < m ? qend : m;
    if (end > s) {
      out.dsc_units += count_days(s > qstart ? s : qstart, end, basis, 0) / nl;
    }
    qstart = qend;
  }
  // The coupon multiplies the summed fractions, not each one.
  out.cf *= coupon;
  out.ai *= coupon;
  if (std::isnan(out.cf) || std::isnan(out.ai) || std::isnan(out.dsc_units)) {
    return ErrorCode::Num;
  }
  if (out.dsc_units <= 0.0) {
    return ErrorCode::Num;
  }
  return out;
}

Expected<OddLastInputs, ErrorCode> read_odd_last_inputs(const Value* args, std::uint32_t arity,
                                                        bool slot4_must_be_positive, bool date1904) {
  double dates[3];
  RETURN_IF_ERROR(read_required_numbers(args, "ddd", dates, date1904));
  const double settlement = dates[0];
  const double maturity = dates[1];
  const double last_interest = dates[2];
  ASSIGN_OR_RETURN(auto tail, read_coupon_bond_tail(args, arity, 3));
  const auto [rate, slot4, redemption, frequency, basis] = tail;

  // Validation mirrors PRICE. The odd-last family adds the
  // ordering constraint `last_interest < settlement` (the bond's last
  // regular coupon must precede settlement).
  if (last_interest >= settlement) {
    return ErrorCode::Num;
  }
  if (settlement >= maturity) {
    return ErrorCode::Num;
  }
  if (slot4_must_be_positive ? (slot4 <= 0.0) : (slot4 < 0.0)) {
    return ErrorCode::Num;
  }

  ASSIGN_OR_RETURN(auto sched, compute_odd_last_schedule(settlement, maturity, last_interest, rate, frequency, basis,
                                                         last_security_date(date1904)));

  const double freq_d = static_cast<double>(frequency);
  OddLastInputs out{};
  out.slot4 = slot4;
  out.redemption = redemption;
  out.dsc_units = sched.dsc_units;
  out.freq_d = freq_d;
  out.cf = sched.cf;
  out.ai = sched.ai;
  return out;
}

Expected<double, ErrorCode> compute_oddl_clean_price(const Value* args, std::uint32_t arity, bool date1904) {
  ASSIGN_OR_RETURN(auto in, read_odd_last_inputs(args, arity, /*slot4_must_be_positive=*/false, date1904));
  const double disc = 1.0 + in.dsc_units * in.slot4 / in.freq_d;
  if (disc == 0.0) {
    return ErrorCode::Num;
  }
  const double price = (in.redemption + in.cf) / disc - in.ai;
  return builtins_detail::finite_or_num(price);
}

// --- ODDLPRICE(settlement, maturity, last_interest, rate, yld,
//              redemption, frequency, [basis=0]) ----------------------------
//
// Clean price per 100 face for a security whose final coupon period is
// irregular (the bond pays periodic coupons up to `last_interest` and a
// single irregular coupon + redemption at `maturity`).
Value OddlPrice(const Value* args, std::uint32_t arity, Arena& /*arena*/, bool date1904) {
  return finalize_expected(compute_oddl_clean_price(args, arity, date1904));
}

}  // namespace financial_detail
}  // namespace eval
}  // namespace formulon
