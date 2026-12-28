//
// Implementation of the closed-form bond-pricing built-ins:
// PRICEDISC, PRICEMAT, YIELDDISC, YIELDMAT.
// Registered from `financial.cpp` via `register_financial_builtins`.
//
// All four closed-form helpers share the following conventions with the
// sibling `financial_rates.cpp` TU:
//   * Date arguments are Excel serial numbers (doubles); the integer part
//     is taken with `std::trunc` before use.
//   * Date ordering is validated per the Microsoft documentation:
//     PRICEDISC / YIELDDISC require `settlement < maturity`; PRICEMAT /
//     YIELDMAT additionally require `issue < settlement`.
//   * `basis` (where present) must be in {0, 1, 2, 3, 4} after truncation.

#include "eval/builtins/financial_bond_simple.h"

#include <cmath>
#include <cstdint>

#include "eval/builtins/financial_helpers.h"
#include "utils/arena.h"
#include "utils/expected.h"
#include "utils/status_macros.h"
#include "value.h"

namespace formulon {
namespace eval {
namespace financial_detail {

namespace {

// The `(settlement, maturity, issue, rate, amount, [basis])` arguments of
// PRICEMAT (amount = yld) and YIELDMAT (amount = pr).
struct MaturityInterestArgs {
  double settlement;
  double maturity;
  double issue;
  double rate;
  double amount;
  int basis;
};

// Reads `MaturityInterestArgs`; `#NUM!` unless issue < settlement < maturity
// and rate >= 0. The amount's sign rule is the caller's.
Expected<MaturityInterestArgs, ErrorCode> read_maturity_interest_args(const Value* args, std::uint32_t arity,
                                                                      bool date1904) {
  double v[5];
  RETURN_IF_ERROR(read_required_numbers(args, "dddnn", v, date1904));
  ASSIGN_OR_RETURN(auto basis, read_day_count_basis(args, arity, 5));
  if (v[2] >= v[0]) {
    return ErrorCode::Num;
  }
  if (v[0] >= v[1]) {
    return ErrorCode::Num;
  }
  if (v[3] < 0.0) {
    return ErrorCode::Num;
  }
  return MaturityInterestArgs{v[0], v[1], v[2], v[3], v[4], basis};
}

// The day counts of the PRICEMAT / YIELDMAT closed forms and the one year length they are divided by.
struct MaturityDays {
  double accrued;    ///< Issue to settlement.
  double remaining;  ///< Settlement to maturity: the whole term less the accrued days.
  double term;       ///< Issue to maturity.
  double year;       ///< Under basis 1, the year length of the issue-to-settlement span.
};

Expected<MaturityDays, ErrorCode> maturity_days(const MaturityInterestArgs& in) {
  ASSIGN_OR_RETURN(auto accrued, day_count_span(in.issue, in.settlement, in.basis));
  ASSIGN_OR_RETURN(auto term, day_count_span(in.issue, in.maturity, in.basis));
  return MaturityDays{accrued.days, term.days - accrued.days, term.days, accrued.year};
}

}  // namespace

// --- PRICEDISC(settlement, maturity, discount, redemption, [basis=0]) --
//
// Price per $100 face value of a discounted security:
//
//   PRICEDISC = redemption - ((discount * redemption) * DSM) / B
//
// Domain per Microsoft docs:
//   - settlement >= maturity         ->  #NUM!
//   - discount <= 0                  ->  #NUM!
//   - redemption <= 0                ->  #NUM!
//   - basis not in {0, 1, 2, 3, 4}   ->  #NUM!
Value PriceDisc(const Value* args, std::uint32_t arity, Arena& /*arena*/, bool date1904) {
  ASSIGN_OR_RETURN_WITH(auto parsed, read_security_rate_span(args, arity, date1904), Value::error);
  const auto [discount, redemption, span] = parsed;
  const double result = -(((discount * redemption) * span.days) / span.year) + redemption;
  return to_finite_value(result);
}

// --- PRICEMAT(settlement, maturity, issue, rate, yld, [basis=0]) -------
//
// Price per $100 face value of a security that pays interest at maturity.
// The `100` in the formula is the implicit par value.
//
//   A   = days from issue to settlement / B
//   DIM = days from issue to maturity / B
//   DSM = DIM - A, taken in days
//   PRICEMAT = (100 + DIM * rate * 100) / (1 + DSM * yld) - A * rate * 100
//
// with B the year length of the basis (`maturity_days`).
//
// Domain per Microsoft docs:
//   - issue >= settlement                 ->  #NUM!
//   - settlement >= maturity              ->  #NUM!
//   - rate < 0                            ->  #NUM!
//   - yld  < 0                            ->  #NUM!
//   - basis not in {0, 1, 2, 3, 4}        ->  #NUM!
//   - 1 + DSM * yld == 0 (degenerate)     ->  #NUM!
Value PriceMat(const Value* args, std::uint32_t arity, Arena& /*arena*/, bool date1904) {
  ASSIGN_OR_RETURN_WITH(auto parsed, read_maturity_interest_args(args, arity, date1904), Value::error);
  const double rate = parsed.rate;
  const double yld = parsed.amount;
  if (yld < 0.0) {
    return Value::error(ErrorCode::Num);
  }
  ASSIGN_OR_RETURN_WITH(auto days, maturity_days(parsed), Value::error);
  const double a = days.accrued / days.year;
  const double dsm = days.remaining / days.year;
  const double dim = days.term / days.year;
  const double denom = 1.0 + dsm * yld;
  if (denom == 0.0) {
    return Value::error(ErrorCode::Num);
  }
  const double result = (100.0 + dim * rate * 100.0) / denom - a * rate * 100.0;
  return to_finite_value(result);
}

// --- YIELDMAT(settlement, maturity, issue, rate, pr, [basis=0]) --------
//
// Annual yield of a security that pays interest at maturity:
//
//   YIELDMAT = ((1 + DIM/B*rate) - (pr/100 + A/B*rate)) / (pr/100 + A/B*rate) * (B/DSM)
//
// with A / DSM / DIM the day counts and B the year length of `maturity_days`.
//
// Domain per Microsoft docs:
//   - issue >= settlement              ->  #NUM!
//   - settlement >= maturity           ->  #NUM!
//   - rate < 0                         ->  #NUM!
//   - pr <= 0                          ->  #NUM!
//   - basis not in {0, 1, 2, 3, 4}     ->  #NUM!
//   - pr/100 + A * rate == 0           ->  #NUM!
//   - DSM == 0                         ->  #NUM!
Value YieldMat(const Value* args, std::uint32_t arity, Arena& /*arena*/, bool date1904) {
  ASSIGN_OR_RETURN_WITH(auto parsed, read_maturity_interest_args(args, arity, date1904), Value::error);
  const double rate = parsed.rate;
  const double pr = parsed.amount;
  if (pr <= 0.0) {
    return Value::error(ErrorCode::Num);
  }
  ASSIGN_OR_RETURN_WITH(auto days, maturity_days(parsed), Value::error);
  if (days.remaining == 0.0) {
    return Value::error(ErrorCode::Num);
  }
  const double accrued = pr / 100.0 + days.accrued / days.year * rate;
  if (accrued == 0.0) {
    return Value::error(ErrorCode::Num);
  }
  const double result = ((1.0 + days.term / days.year * rate) - accrued) / accrued * (days.year / days.remaining);
  return to_finite_value(result);
}

}  // namespace financial_detail
}  // namespace eval
}  // namespace formulon
