#ifndef FORMULON_EVAL_STATS_LENTZ_H_
#define FORMULON_EVAL_STATS_LENTZ_H_

#include "eval/stats/flushed_ops.h"
#include "eval/stats/numeric_constants.h"

namespace formulon {
namespace eval {
namespace stats {

/// One modified-Lentz step of a continued fraction with the partial numerator
/// `an` and denominator `bn`: updates `*c` and `*d`, replacing a zero by
/// `kLentzTiny`, and returns the factor the running value is multiplied by.
inline double lentz_step(double an, double bn, double* c, double* d) noexcept {
  *d = bn + flushed::mul(an, *d);
  if (*d == 0.0) {
    *d = kLentzTiny;
  }
  *d = flushed::div(1.0, *d);
  *c = bn + flushed::div(an, *c);
  if (*c == 0.0) {
    *c = kLentzTiny;
  }
  return flushed::mul(*c, *d);
}

}  // namespace stats
}  // namespace eval
}  // namespace formulon

#endif  // FORMULON_EVAL_STATS_LENTZ_H_
