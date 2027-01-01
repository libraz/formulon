//
// Internal header -- do not include outside `src/eval/builtins/financial*`.
//
// What PRICE and YIELD share: the reading of their arguments and the clean price of a bond with more than one
// coupon left.

#ifndef FORMULON_EVAL_BUILTINS_FINANCIAL_CLEAN_PRICE_H_
#define FORMULON_EVAL_BUILTINS_FINANCIAL_CLEAN_PRICE_H_

#include <cstdint>

#include "eval/builtins/financial_helpers.h"
#include "eval/coupon_schedule.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "value.h"

namespace formulon {
namespace eval {
namespace financial_detail {

/// Argument prelude shared by PRICE and YIELD: the dates as 1900-system serials, the parsed tail, the coupon schedule
/// and the per-period coupon derived from them.
struct CouponBondInputs {
  double settlement;
  double maturity;
  CouponBondTail tail;
  CouponDates cd;
  double freq_d;
  double cf;
};

/// Multi-period clean price (more than one coupon left) at yield `yld`: `e` is the coupon period
/// length, `a` the accrued days, `n` the coupons remaining.
double bond_price_multi(double yld, double rate, double redemption, double freq, double e, double a,
                        std::int32_t n) noexcept;

/// Reads args[0..6] and builds `CouponBondInputs`. `#NUM!` on date ordering, coupon-schedule failure or
/// an exhausted schedule; the caller applies its own sign rule on `tail.amount`.
Expected<CouponBondInputs, ErrorCode> read_coupon_bond(const Value* args, std::uint32_t arity, bool date1904);

}  // namespace financial_detail
}  // namespace eval
}  // namespace formulon

#endif  // FORMULON_EVAL_BUILTINS_FINANCIAL_CLEAN_PRICE_H_
