//
// Internal header -- do not include outside `src/eval/builtins/financial*`.
//
// Shared closed-form schedule + clean-price helpers used by both
// ODDLPRICE (which returns the price directly) and ODDLYIELD (which
// inverts ODDLPRICE in closed form to recover the yield-to-maturity from
// a target market price). The "odd last" family handles a final coupon
// period that does not align with the regular `12/freq`-month grid: the
// bond pays its periodic coupons up to `last_interest` and then a single
// irregular coupon + redemption at `maturity`. The interval
// (last_interest, maturity] is split into quasi-coupon periods. Their number
// is counted back from `maturity` with its month-end rule; their dates walk
// forward from `last_interest` by `12/freq` months, each step keeping the day
// of the date before it. The last period ends at `maturity`.
//
// `compute_odd_last_schedule` sums, over those periods, each period's
// days divided by its length NL_i: 30/360 days for bases 0 / 4, actual days
// for bases 1 / 2 / 3. Under basis 0, NL_i and DC_i count an end day at a
// month end as the 30th; A_i and DSC_i do not. Each term is formed left to
// right and accumulated in period order:
//
//   * `cf`        -- sum of 100 * rate / freq * DC_i / NL_i (last_interest to maturity).
//   * `ai`        -- sum of 100 * rate / freq * A_i / NL_i (last_interest to settlement).
//   * `dsc_units` -- sum of DSC_i / NL_i, days from settlement to maturity.
//
// `compute_oddl_clean_price` evaluates ODDLPRICE's closed form:
//
//   disc = 1 + dsc_units * yld / freq
//   ODDLPRICE = (redemption + cf) / disc - ai
//
// `compute_oddl_yield` inverts the above for `yld`:
//
//   yld = (((redemption + cf) - (pr + ai)) / (pr + ai)) * (freq / dsc_units)
//
// All three helpers return `Expected<...>` and surface any
// validation/numerical failure as `ErrorCode::Num`.
//
// The shared header pattern mirrors `financial_clean_price.h` (which
// links PRICE / YIELD); see that file for the precedent.

#ifndef FORMULON_EVAL_BUILTINS_FINANCIAL_ODDL_HELPERS_H_
#define FORMULON_EVAL_BUILTINS_FINANCIAL_ODDL_HELPERS_H_

#include <cstdint>

#include "utils/error.h"
#include "utils/expected.h"
#include "value.h"

namespace formulon {
namespace eval {
namespace financial_detail {

/// Schedule context for an ODDLPRICE / ODDLYIELD evaluation.
struct OddLastSchedule {
  double cf;         ///< Irregular final coupon per 100 face.
  double ai;         ///< Accrued interest per 100 face.
  double dsc_units;  ///< Coupon periods from settlement to maturity.
};

/// Builds the OddLastSchedule for `(last_interest, settlement, maturity,
/// rate, frequency, basis)`. Callers must have already validated
/// `last_interest < settlement < maturity`, `frequency` in {1, 2, 4}, and
/// `basis` in {0..4}.
///
/// Returns `ErrorCode::Num` when the coupon period holding maturity ends after
/// `last_date`, and on a non-finite or empty result.
Expected<OddLastSchedule, ErrorCode> compute_odd_last_schedule(double settlement, double maturity, double last_interest,
                                                               double rate, int frequency, int basis,
                                                               double last_date) noexcept;

/// Everything ODDLPRICE and ODDLYIELD read and derive before their closed
/// forms diverge. Slot 4 is the one argument whose meaning differs between the
/// two — `yld` for the price spelling, `pr` for the yield spelling — so it is
/// carried unnamed.
struct OddLastInputs {
  double slot4;       ///< args[4]: yld for ODDLPRICE, pr for ODDLYIELD.
  double redemption;  ///< args[5], per 100 face.
  double cf;          ///< Irregular final coupon per 100 face.
  double ai;          ///< Accrued interest per 100 face.
  double dsc_units;   ///< Coupon periods from settlement to maturity.
  double freq_d;      ///< Coupon frequency as a double.
};

/// Reads and validates the eight-slot ODDL argument list and walks the coupon
/// schedule, leaving only the closed form itself to the caller.
///
/// Validation order is PRICE's: date ordering -> frequency -> basis -> rate
/// sign -> slot-4 sign -> redemption sign, plus the odd-last constraint
/// `last_interest < settlement`. `slot4_must_be_positive` is the one
/// difference between the two spellings: ODDLPRICE accepts a zero `yld`, while
/// ODDLYIELD rejects a non-positive `pr` because a zero price implies an
/// infinite yield. Any failure surfaces as `ErrorCode::Num`.
Expected<OddLastInputs, ErrorCode> read_odd_last_inputs(const Value* args, std::uint32_t arity,
                                                        bool slot4_must_be_positive, bool date1904);

/// Computes the ODDLPRICE clean price per 100 face. Performs the same
/// argument validation order as PRICE (date ordering -> frequency domain
/// -> basis domain -> rate / yld sign -> redemption sign), additionally
/// rejecting `last_interest >= settlement`. Surfaces any failure as
/// `ErrorCode::Num`.
///
/// `args` layout is ODDLPRICE's positional contract:
///
///   args[0] = settlement     (Excel serial)
///   args[1] = maturity       (Excel serial)
///   args[2] = last_interest  (Excel serial)
///   args[3] = rate           (annual coupon rate, decimal)
///   args[4] = yld            (annual yield to maturity, decimal)
///   args[5] = redemption     (per 100 face, > 0)
///   args[6] = frequency      (1, 2, or 4)
///   args[7] = basis          (0..4, optional; only consulted when arity == 8)
Expected<double, ErrorCode> compute_oddl_clean_price(const Value* args, std::uint32_t arity, bool date1904);

/// Computes the ODDLYIELD yield-to-maturity (decimal). Same arg layout as
/// ODDLPRICE except slot 4 holds `pr` (clean market price, > 0) instead
/// of `yld`. Returns `ErrorCode::Num` on any validation / numerical
/// failure (including the closed-form denominator `pr + ai == 0`).
Expected<double, ErrorCode> compute_oddl_yield(const Value* args, std::uint32_t arity, bool date1904);

}  // namespace financial_detail
}  // namespace eval
}  // namespace formulon

#endif  // FORMULON_EVAL_BUILTINS_FINANCIAL_ODDL_HELPERS_H_
