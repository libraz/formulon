//
// Order-statistic and quantile family for the statistical builtins:
// MEDIAN, MODE / MODE.SNGL / MODE.MULT, LARGE / SMALL, PERCENTILE[.INC] /
// PERCENTILE.EXC, QUARTILE[.INC] / QUARTILE.EXC, TRIMMEAN.
//
// Range-sourced non-Numbers are skipped (the dispatcher's
// `range_filter_numeric_only` filter; error arguments short-circuit via
// `propagate_errors = true`). LARGE / SMALL / PERCENTILE / QUARTILE go
// through `collect_direct_scalar_coerced`, which coerces direct scalar
// Bool / Text to numeric.
//
// Registration lives in the sibling `stats.cpp` translation unit; the
// shared helpers (`collect_numerics`, `collect_direct_scalar_coerced`,
// `build_mode_frequencies`) are declared in `stats/stats_helpers.h` so this TU can call them by
// reference without owning their bodies.

#include <algorithm>
#include <cfloat>
#include <cmath>
#include <cstddef>
#include <cstdint>
#include <utility>
#include <vector>

#include "eval/array_alloc.h"
#include "eval/builtins/stats/stats_helpers.h"
#include "eval/coerce.h"
#include "numeric_aggregate_kernels.h"
#include "utils/arena.h"
#include "value.h"

namespace formulon {
namespace eval {
namespace stats_detail {

// An omitted slot is the only Blank that survives the dispatcher's range filter.
static bool has_omitted_slot(const Value* args, std::uint32_t arity) {
  for (std::uint32_t i = 0; i < arity; ++i) {
    if (args[i].kind() == ValueKind::Blank) {
      return true;
    }
  }
  return false;
}

// MEDIAN(value, ...) - median of numeric values. Range-sourced non-numerics are skipped;
// an empty collection yields `#NUM!`. For an even count the result is the
// arithmetic mean of the two middle elements. The arithmetic and the
// error-code surface live in `numeric_aggregate_kernels::run_median`, which
// AGGREGATE function 12 shares, so the two spellings of this aggregate
// cannot drift apart.
Value Median(const Value* args, std::uint32_t arity, Arena& /*arena*/) {
  auto collected = collect_direct_stats(args, arity);
  if (!collected) {
    return Value::error(collected.error());
  }
  return numeric_aggregate_kernels::value_from_kernel_result(
      numeric_aggregate_kernels::run_median(std::move(collected.value())));
}

// MODE / MODE.SNGL(value, ...) - most-frequent numeric value. Ties resolve
// to the first occurrence in the input order; if every value is unique the
// result is `#N/A`. Empty numeric slice also yields `#N/A`. Shares the
// first-occurrence tie-break kernel with AGGREGATE function 13 so the two
// surfaces cannot diverge.
Value Mode(const Value* args, std::uint32_t arity, Arena& /*arena*/) {
  if (has_omitted_slot(args, arity)) {
    return Value::error(ErrorCode::Value);
  }
  const std::vector<double> xs = collect_numerics(args, arity);
  return numeric_aggregate_kernels::value_from_kernel_result(numeric_aggregate_kernels::mode_first_occurrence(xs));
}

// MODE.MULT(value, ...) - vertical (column) array of every value tied for
// the maximum frequency. Order is first-occurrence in the input. If no
// value repeats (or the numeric slice is empty), the result is `#N/A`,
// matching MODE / MODE.SNGL. The output is always a 1-column array even
// when only one mode exists (Excel: MODE.MULT({1,2,1}) -> {1} as a 1x1
// vertical array, which spills as a single cell).
Value ModeMult(const Value* args, std::uint32_t arity, Arena& arena) {
  if (has_omitted_slot(args, arity)) {
    return Value::error(ErrorCode::Value);
  }
  std::vector<double> xs = collect_numerics(args, arity);
  if (xs.empty()) {
    return Value::error(ErrorCode::NA);
  }
  const ModeFrequencies freq = build_mode_frequencies(xs);
  if (freq.best_count < 2u) {
    return Value::error(ErrorCode::NA);
  }
  std::vector<double> modes;
  modes.reserve(freq.values.size());
  for (std::size_t i = 0; i < freq.values.size(); ++i) {
    if (freq.counts[i] == freq.best_count) {
      modes.push_back(freq.values[i]);
    }
  }
  const auto rows = static_cast<std::uint32_t>(modes.size());
  Value* buffer = nullptr;
  ArrayValue* arr = allocate_derived_array_value(rows, 1u, arena, buffer);
  if (arr == nullptr) {
    return Value::error(ErrorCode::Num);
  }
  for (std::size_t i = 0; i < modes.size(); ++i) {
    buffer[i] = Value::number(modes[i]);
  }
  return Value::array(arr);
}

// Shared body of LARGE / SMALL. `LARGE(arr, k) == SMALL(arr, N + 1 - k)`
// with TRUNC indexing on the derived position. The bounds check is
// performed on the *raw* k, not on the truncated index: Mac Excel 365
// rejects `LARGE({10;20;30}, 0.5)` with `#NUM!` even though
// `TRUNC(N + 1 - 0.5) = 3` would land in range
// (probe `large_k_below_one_fractional`). Conversely
// `LARGE({10;20;30}, 1.9)` succeeds because raw k=1.9 satisfies
// `1 <= k <= N` and `TRUNC(N + 1 - 1.9) = TRUNC(2.1) = 2`, picking the
// second-largest element (probe `large_k_fractional_truncates`). SMALL
// applies the same rule on the lower end: `SMALL({10;20;30}, 3.0001)`
// is `#NUM!` (probe `small_k_above_n_fractional`).
//
// Direct scalar Text / Bool arguments coerce through `collect_direct_scalar_coerced`
// (Bool -> 1 / 0, Text -> strict numeric coercion with `#VALUE!` on
// failure). Range-sourced and array-literal-sourced non-Number cells are
// dropped by the dispatcher via `range_filter_numeric_only` before
// reaching this impl.
static Value large_small(const Value* args, std::uint32_t arity, bool want_large) {
  const std::uint32_t data_count = arity - 1u;
  auto k_raw = coerce_to_number(args[arity - 1u]);
  if (!k_raw) {
    return Value::error(k_raw.error());
  }
  auto xs_e = collect_direct_scalar_coerced(args, data_count);
  if (!xs_e) {
    return Value::error(xs_e.error());
  }
  std::vector<double>& xs = xs_e.value();
  const auto idx = builtins_detail::kth_ascending_position(k_raw.value(), xs.size(), want_large);
  if (!idx) {
    return Value::error(idx.error());
  }
  numeric_aggregate_kernels::select_kth_preserving_sort_bits(xs, idx.value() - 1u);
  return Value::number(xs[idx.value() - 1u]);
}

Value Large(const Value* args, std::uint32_t arity, Arena& /*arena*/) {
  return large_small(args, arity, true);
}

Value Small(const Value* args, std::uint32_t arity, Arena& /*arena*/) {
  return large_small(args, arity, false);
}

// Sorted numeric data arguments, coerced like LARGE / MEDIAN: a direct Bool or
// numeric Text converts and other direct Text is `#VALUE!`, while the
// dispatcher has already dropped range-sourced non-Numbers. The data is read
// before the trailing argument, so its error wins.
static Expected<std::vector<double>, ErrorCode> sorted_data(const Value* args, std::uint32_t data_count) {
  auto xs = collect_direct_scalar_coerced(args, data_count);
  if (xs) {
    std::sort(xs.value().begin(), xs.value().end());
  }
  return xs;
}

// Interpolates percentile `k` of sorted data; an empty slice is `#NUM!`. The
// exclusive kernel refuses a rank outside (1, n) with `#NUM!`; either kernel
// gives `#NUM!` on a non-finite blend.
static Value percentile_of_sorted(const std::vector<double>& xs, double k, bool exclusive) {
  if (xs.empty()) {
    return Value::error(ErrorCode::Num);
  }
  return builtins_detail::finalize_expected(exclusive ? numeric_aggregate_kernels::percentile_sorted_exc(xs, k)
                                                      : numeric_aggregate_kernels::percentile_sorted_inc(xs, k));
}

// Shared body of PERCENTILE.INC / PERCENTILE.EXC: the trailing argument is `k`;
// the inclusive form requires it in [0, 1], the exclusive form leaves the
// range check to the interpolation.
static Value percentile_by_trailing_k(const Value* args, std::uint32_t arity, bool exclusive) {
  auto xs = sorted_data(args, arity - 1u);
  if (!xs) {
    return Value::error(xs.error());
  }
  auto k_raw = coerce_to_number(args[arity - 1u]);
  if (!k_raw) {
    return Value::error(k_raw.error());
  }
  const double k = k_raw.value();
  if (!exclusive && (k < 0.0 || k > 1.0)) {
    return Value::error(ErrorCode::Num);
  }
  return percentile_of_sorted(xs.value(), k, exclusive);
}

// PERCENTILE.INC(array, k) / PERCENTILE(array, k) - linear-interpolation
// percentile. k is the fractional rank in [0, 1]; out-of-range yields
// `#NUM!`. Empty numeric slice yields `#NUM!`. The interpolation point is
// `pos = k * (n - 1)` (0-based); fractional `pos` blends the two
// neighbours.
Value PercentileInc(const Value* args, std::uint32_t arity, Arena& /*arena*/) {
  return percentile_by_trailing_k(args, arity, /*exclusive=*/false);
}

// PERCENTILE.EXC(array, k) - exclusive-interpolation percentile. `k` must
// lie strictly inside the open interval (1/(n+1), n/(n+1)); values at or
// beyond the boundary yield `#NUM!`. Empty numeric slice yields `#NUM!`.
// The interpolation point is `pos = k * (n + 1)` (1-based); if
// `1 <= floor(pos) < n` the result is
// `xs[idx-1] + (pos - idx) * (xs[idx] - xs[idx-1])`.
Value PercentileExc(const Value* args, std::uint32_t arity, Arena& /*arena*/) {
  return percentile_by_trailing_k(args, arity, /*exclusive=*/true);
}

// Shared body of QUARTILE.INC / QUARTILE.EXC: `quart` must lie in [lo, hi)
// and is truncated toward zero before becoming the rank `quart / 4`.
static Value quartile_of_data(const Value* args, std::uint32_t arity, double lo, double hi, bool exclusive) {
  auto xs = sorted_data(args, arity - 1u);
  if (!xs) {
    return Value::error(xs.error());
  }
  auto q_raw = coerce_to_number(args[arity - 1u]);
  if (!q_raw) {
    return Value::error(q_raw.error());
  }
  const double q_in = q_raw.value();
  if (q_in < lo || q_in >= hi) {
    return Value::error(ErrorCode::Num);
  }
  const double q = std::trunc(q_in);
  return percentile_of_sorted(xs.value(), q / 4.0, exclusive);
}

// QUARTILE.INC(array, quart) / QUARTILE(array, quart) - quartile by
// `PERCENTILE.INC(array, quart/4)`. `quart` must be in [0, 5);
// Excel truncates a fractional `quart` toward zero, so `1.5` is `Q1`.
Value QuartileInc(const Value* args, std::uint32_t arity, Arena& /*arena*/) {
  return quartile_of_data(args, arity, 0.0, 5.0, /*exclusive=*/false);
}

// QUARTILE.EXC(array, quart) - exclusive quartile, equivalent to
// `PERCENTILE.EXC(array, quart/4)` with `quart` restricted to {1, 2, 3}.
// Unlike QUARTILE.INC there is no Q0 or Q4: `quart < 1` or `quart >= 4`
// yields `#NUM!`. Excel truncates a fractional `quart` toward zero, so
// `quart = 1.5` is treated as `1`. Empty numeric slice yields `#NUM!`.
Value QuartileExc(const Value* args, std::uint32_t arity, Arena& /*arena*/) {
  return quartile_of_data(args, arity, 1.0, 4.0, /*exclusive=*/true);
}

// TRIMMEAN(array, percent) - mean after trimming `percent / 2` from each
// tail. `percent` must be in [0, 1); out-of-range yields `#NUM!`. The
// trimmed count is `floor(n * percent / 2) * 2`, i.e. rounded down to the
// nearest even integer so the two tails are symmetric. Empty numeric
// slice yields `#NUM!`.
Value TrimMean(const Value* args, std::uint32_t arity, Arena& /*arena*/) {
  const std::uint32_t data_count = arity - 1u;
  auto p_raw = coerce_to_number(args[arity - 1u]);
  if (!p_raw) {
    return Value::error(p_raw.error());
  }
  const double percent = p_raw.value();
  if (percent < 0.0 || percent >= 1.0) {
    return Value::error(ErrorCode::Num);
  }
  const std::vector<double> listed = collect_numerics(args, data_count);
  if (listed.empty()) {
    return Value::error(ErrorCode::Num);
  }
  std::vector<double> sorted = listed;
  std::sort(sorted.begin(), sorted.end());
  const std::size_t n = sorted.size();
  const std::size_t trim_each = static_cast<std::size_t>(std::floor(static_cast<double>(n) * percent)) / 2U;
  if (n - 2U * trim_each == 0U) {
    return Value::error(ErrorCode::Num);
  }
  // The kept range [low, high] is summed in listed order, ties with the cut
  // values included; the cut copies are then taken off one by one.
  const double low = sorted[trim_each];
  const double high = sorted[n - trim_each - 1U];
  double sum = 0.0;
  std::size_t count = 0;
  for (const double x : listed) {
    if (x >= low && x <= high) {
      sum = sum + x;
      ++count;
    }
  }
  std::size_t low_copies = 0;
  for (std::size_t i = 0; i < trim_each; ++i) {
    low_copies += sorted[i] == low ? 1U : 0U;
  }
  std::size_t high_copies = 0;
  for (std::size_t i = n - trim_each; i < n; ++i) {
    high_copies += sorted[i] == high ? 1U : 0U;
  }
  for (std::size_t i = 0; i < low_copies; ++i) {
    sum = sum - low;
  }
  for (std::size_t i = 0; i < high_copies; ++i) {
    sum = sum - high;
  }
  const double remaining = static_cast<double>(count - low_copies - high_copies);
  const double r = (std::fabs(remaining) < DBL_MIN) ? 0.0 : sum / remaining;
  return to_finite_value(r);
}

}  // namespace stats_detail
}  // namespace eval
}  // namespace formulon
