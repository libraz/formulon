//
// Higher-moment descriptive-statistics family:
// GEOMEAN, HARMEAN, DEVSQ, AVEDEV, SKEW, SKEW.P, KURT, STANDARDIZE.
//
// All entries share the direct-argument rule of the VAR / STDEV family
// (`collect_direct_stats`): a direct Bool / numeric Text / omitted slot
// counts, non-numeric Text is #VALUE!, range-sourced non-Numbers are
// dropped by the dispatcher; Errors are short-circuited by the dispatcher. STANDARDIZE is the odd
// one out -- scalar-only, no range expansion -- but it is grouped here
// because it consumes the same `(x, mean, sd)` triple that backs every
// other moment-based function in this TU.
//
// Registration lives in the sibling `stats.cpp` translation unit; the
// shared helpers (`collect_numerics`, `compute_mean_ss`, `mean_of`,
// `centered_and_scaled`, `read_number_triple`, `to_finite_value`)
// are declared in `stats/stats_helpers.h`.

#include <cmath>
#include <cstdint>
#include <utility>
#include <vector>

#include "eval/builtins/stats/stats_helpers.h"
#include "eval/stats/flushed_ops.h"
#include "utils/arena.h"
#include "utils/elementary_math.h"
#include "utils/status_macros.h"
#include "utils/subnormal_flush.h"
#include "value.h"

namespace formulon {
namespace eval {
namespace stats_detail {

namespace {

/// The numbers `collect_direct_stats` reads, or `when_empty` when there are none.
Expected<std::vector<double>, ErrorCode> collect_nonempty_direct_stats(const Value* args, std::uint32_t arity,
                                                                       ErrorCode when_empty) {
  auto collected = collect_direct_stats(args, arity);
  if (!collected) {
    return std::move(collected.error());
  }
  if (collected.value().empty()) {
    return when_empty;
  }
  return std::move(collected.value());
}

}  // namespace

// GEOMEAN(value, ...) - geometric mean. Every numeric input must be
// strictly positive; a zero or negative value (including a range cell
// coerced via the numeric provenance rule) yields `#NUM!`. The product is
// kept as a mantissa in [1, 2) with a separate binary exponent E, so it can
// neither overflow nor underflow; the root is exp(log(m * 2^rem) * (1/n)) times
// 2^q, with q = trunc(E / n) and rem = E - q * n.
Value GeoMean(const Value* args, std::uint32_t arity, Arena& /*arena*/) {
  ASSIGN_OR_RETURN_WITH(auto collected, collect_nonempty_direct_stats(args, arity, ErrorCode::Num), Value::error);
  const std::vector<double>& xs = collected;
  double mantissa = 1.0;
  long long exponent = 0;
  for (double x : xs) {
    if (x <= 0.0) {
      return Value::error(ErrorCode::Num);
    }
    mantissa = flush_subnormal(mantissa * x);
    int e = 0;
    mantissa = std::frexp(mantissa, &e) * 2.0;
    exponent += e - 1;
  }
  const long long n = static_cast<long long>(xs.size());
  const long long q = exponent / n;
  const long long rem = exponent - q * n;
  // Past about a thousand values `rem` can leave the range of a double either way; both are `#NUM!`.
  const double scaled = flush_subnormal(std::ldexp(mantissa, static_cast<int>(rem)));
  if (scaled == 0.0) {
    return Value::error(ErrorCode::Num);
  }
  const double r = elementary::exp(
      flush_subnormal(elementary::log(scaled) * stats::flushed::guarded_div(1.0, static_cast<double>(n))));
  return to_finite_value(std::ldexp(r, static_cast<int>(q)));
}

// HARMEAN(value, ...) - harmonic mean. Every input must be strictly
// positive; any value <= 0 yields `#NUM!`, no number at all `#N/A`.
// `1 / (sum(1/x_i) / n)`, the sum in argument order.
Value HarMean(const Value* args, std::uint32_t arity, Arena& /*arena*/) {
  ASSIGN_OR_RETURN_WITH(auto collected, collect_nonempty_direct_stats(args, arity, ErrorCode::NA), Value::error);
  const std::vector<double>& xs = collected;
  double inv_sum = 0.0;
  for (double x : xs) {
    if (x <= 0.0) {
      return Value::error(ErrorCode::Num);
    }
    inv_sum += stats::flushed::guarded_div(1.0, x);
  }
  const double r =
      stats::flushed::guarded_div(1.0, stats::flushed::guarded_div(inv_sum, static_cast<double>(xs.size())));
  return to_finite_value(r);
}

// DEVSQ(value, ...) - sum of squared deviations from the mean,
// `sum((x_i - mean)^2)`. No number at all yields `#NUM!`.
Value DevSq(const Value* args, std::uint32_t arity, Arena& /*arena*/) {
  ASSIGN_OR_RETURN_WITH(auto collected, collect_nonempty_direct_stats(args, arity, ErrorCode::Num), Value::error);
  const std::vector<double>& xs = collected;
  const MeanSS ms = compute_mean_ss(xs);
  return to_finite_value(ms.ss);
}

// AVEDEV(value, ...) - mean absolute deviation from the mean,
// `sum(|x_i - mean|) / n`. Empty numeric slice yields `#NUM!`.
Value AveDev(const Value* args, std::uint32_t arity, Arena& /*arena*/) {
  ASSIGN_OR_RETURN_WITH(auto collected, collect_nonempty_direct_stats(args, arity, ErrorCode::Num), Value::error);
  const std::vector<double>& xs = collected;
  const double mean = mean_of(xs);
  double abs_sum = 0.0;
  for (double x : xs) {
    abs_sum += std::fabs(x - mean);
  }
  const double r = abs_sum / static_cast<double>(xs.size());
  return to_finite_value(r);
}

// Sum of `((x - mean) / scale)^3` over `xs`, shared by SKEW and SKEW.P.
static double cubed_z_sum(const CenteredScaled& stat) {
  double cubed_sum = 0.0;
  for (double x : stat.xs) {
    const double z = (x - stat.mean) / stat.scale;
    cubed_sum += z * z * z;
  }
  return cubed_sum;
}

// SKEW(value, ...) - sample skewness,
// `(n / ((n - 1)(n - 2))) * sum(((x_i - mean) / s)^3)` where `s` is the
// sample stdev. Requires at least 3 distinct non-zero deviations; fewer
// than 3 numeric inputs or zero sample variance yields `#DIV/0!`.
Value Skew(const Value* args, std::uint32_t arity, Arena& /*arena*/) {
  ASSIGN_OR_RETURN_WITH(auto stat, centered_and_scaled(args, arity, 3u, 1.0), Value::error);
  const double cubed_sum = cubed_z_sum(stat);
  const double n = stat.n;
  const double coeff = n / ((n - 1.0) * (n - 2.0));
  return to_finite_value(coeff * cubed_sum);
}

// SKEW.P(value, ...) - population skewness,
// `(1 / n) * sum(((x_i - mean) / sigma)^3)` where `sigma` is the
// population stdev. A constant data set (sigma == 0) yields `#DIV/0!`;
// matching Excel, fewer than 3 numeric inputs also yields `#DIV/0!` so
// callers never see a degenerate near-symmetric zero.
Value SkewP(const Value* args, std::uint32_t arity, Arena& /*arena*/) {
  ASSIGN_OR_RETURN_WITH(auto stat, centered_and_scaled(args, arity, 3u, 0.0), Value::error);
  return to_finite_value(cubed_z_sum(stat) / stat.n);
}

// KURT(value, ...) - excess kurtosis (Fisher's definition),
// `(n(n+1) / ((n-1)(n-2)(n-3))) * sum(((x - mean) / s)^4)
//   - 3(n-1)^2 / ((n-2)(n-3))`.
// Requires at least 4 numeric inputs (the cubic denominator collapses
// otherwise) and non-zero sample variance; both failures yield `#DIV/0!`.
Value Kurt(const Value* args, std::uint32_t arity, Arena& /*arena*/) {
  ASSIGN_OR_RETURN_WITH(auto stat, centered_and_scaled(args, arity, 4u, 1.0), Value::error);
  const double n = stat.n;
  double quartic_sum = 0.0;
  for (double x : stat.xs) {
    const double q = (x - stat.mean) / stat.scale;
    quartic_sum += (q * q) * (q * q);
  }
  const double coeff_a = (n * (n + 1.0)) / (((n - 1.0) * (n - 2.0)) * (n - 3.0));
  const double coeff_b = (3.0 * ((n - 1.0) * (n - 1.0))) / ((n - 2.0) * (n - 3.0));
  return to_finite_value(coeff_a * quartic_sum - coeff_b);
}

// STANDARDIZE(x, mean, standard_dev) - z-score, `(x - mean) / standard_dev`.
// Scalar-only: `accepts_ranges` stays false so the dispatcher coerces each
// argument directly. `standard_dev <= 0` yields `#NUM!`.
Value Standardize(const Value* args, std::uint32_t /*arity*/, Arena& /*arena*/) {
  ASSIGN_OR_RETURN_WITH(auto input, read_number_triple(args, 0, 1, 2), Value::error);
  const double sd = input.third;
  if (sd <= 0.0) {
    return Value::error(ErrorCode::Num);
  }
  return to_finite_value((input.first - input.second) / sd);
}

}  // namespace stats_detail
}  // namespace eval
}  // namespace formulon
