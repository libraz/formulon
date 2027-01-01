//
// Horner evaluation shared by the special-function kernels: one multiply and
// one add per coefficient, never fused, with a subnormal product flushed to
// zero as Excel's multiply does.

#ifndef FORMULON_EVAL_STATS_HORNER_H_
#define FORMULON_EVAL_STATS_HORNER_H_

#include <cstddef>

namespace formulon {
namespace eval {
namespace stats {

/// Polynomial of `n` coefficients with `c[0]` the highest-degree one, evaluated
/// at `y`; `c[0]` itself when `n` is at most 1.
double horner_n(const double* c, int n, double y) noexcept;

/// `horner_n` over a whole coefficient array.
template <std::size_t N>
double horner(const double (&c)[N], double y) noexcept {
  return horner_n(c, static_cast<int>(N), y);
}

}  // namespace stats
}  // namespace eval
}  // namespace formulon

#endif  // FORMULON_EVAL_STATS_HORNER_H_
