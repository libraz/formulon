//
// Statistical built-ins: dispersion family (VAR.S / VAR.P / STDEV.S /
// STDEV.P) plus the "A" variants (AVERAGEA / MAXA / MINA / VARA / VARPA /
// STDEVA / STDEVPA), the shared collector / moment helpers consumed by
// the sibling stats TUs, and the central `register_stats_builtins`
// registrar that wires every entry into the registry.
//
// The order-statistic family (MEDIAN / MODE / LARGE / SMALL / PERCENTILE
// / QUARTILE / TRIMMEAN) lives in `stats/stats_order.cpp`. The higher-
// moment descriptive family (GEOMEAN / HARMEAN / DEVSQ / AVEDEV / SKEW /
// SKEW.P / KURT / STANDARDIZE) lives in `stats/stats_moments.cpp`. The
// probability-distribution catalog (NORM.*, BINOM.DIST, POISSON.DIST,
// EXPON.DIST, CHISQ.*, T.*, F.*, plus legacy NORMSDIST / TDIST) lives
// in `stats/stats_distributions.cpp` and `stats/stats_distributions_misc.cpp`.
// All four TUs share `stats/stats_helpers.h` and register here.
//
// Argument-type rule: TRIMMEAN / MODE (`stats/stats_order.cpp`) silently
// SKIP text, boolean, and blank direct inputs -- only values whose kind is
// `Number` participate. VAR / STDEV / MEDIAN and the higher-moment family (`collect_direct_stats`) follow the
// AVERAGE-family rule: a range/array-sourced non-Number cell is dropped (via
// the dispatcher's `range_filter_numeric_only` filter), but a DIRECT Bool,
// numeric-Text or omitted argument counts (TRUE = 1, omitted = 0) and other
// direct Text is #VALUE!. SMALL / LARGE / PERCENTILE / QUARTILE use `collect_direct_scalar_coerced`,
// the same rule without the omitted-slot term.

#include "eval/builtins/stats.h"

#include <algorithm>
#include <cmath>
#include <cstddef>
#include <cstdint>
#include <utility>
#include <vector>

#include "eval/builtins/numeric_helpers.h"
#include "eval/builtins/registration_helpers.h"
#include "eval/builtins/stats/stats_helpers.h"
#include "eval/coerce.h"
#include "eval/function_registry.h"
#include "eval/stats/special_functions.h"
#include "numeric_aggregate_kernels.h"
#include "utils/arena.h"
#include "utils/index_sort.h"
#include "utils/status_macros.h"
#include "value.h"

namespace formulon {
namespace eval {
namespace stats_detail {

// --- Shared helpers (declared in `stats/stats_helpers.h`). ---------------
//
// Each of these is a thin wrapper around `eval::collect_numerics(Value*,
// count, NumericCollectPolicy)` -- the policy flags pick the per-family
// type-coercion rule (numeric-only AVERAGE / SUM family, "A"-family with
// Bool+Text+Blank coercion, SMALL / LARGE direct-scalar with Bool+Text
// but no Blank). The shared helper consolidates the per-kind switch so
// the SMALL / LARGE / A-family rule cannot drift from its companions in
// `eval/coerce.cpp`.

std::vector<double> collect_numerics(const Value* args, std::uint32_t count) {
  // Every caller is range-aware with `propagate_errors = true`, so the
  // dispatcher short-circuits error arguments before the impl runs.
  NumericCollectPolicy policy;  // Defaults: numbers only.
  auto collected = eval::collect_numerics(args, count, policy);
  if (!collected) {
    // Unreachable in normal operation; return an empty slice so the
    // caller's subsequent emptiness guard fires gracefully.
    return {};
  }
  return std::move(collected.value());
}

// Collector for the SMALL / LARGE data arguments. The dispatcher's
// `range_filter_numeric_only` filter has already dropped range-sourced
// Text / Bool / Blank cells, so a Text or Bool here is a direct scalar:
// Bool -> 1 / 0, Text -> strict `coerce_to_number` (`#VALUE!` on unparseable
// text such as `"Hello"`). Anything else (Blank, Ref, Array, Lambda) is skipped.
Expected<std::vector<double>, ErrorCode> collect_direct_scalar_coerced(const Value* args, std::uint32_t count) {
  NumericCollectPolicy policy;
  policy.include_bool = true;                  // Direct Bool -> 1 / 0.
  policy.include_text_numeric_literal = true;  // Direct Text -> strict coerce.
  policy.error_on_text = true;                 // "Hello" -> #VALUE!.
  // Blank stays dropped (default `blank_as_zero = false`) -- the SMALL /
  // LARGE direct-scalar rule diverges from the "A"-family here.
  return eval::collect_numerics(args, count, policy);
}

Expected<std::vector<double>, ErrorCode> collect_direct_stats(const Value* args, std::uint32_t count) {
  NumericCollectPolicy policy;
  policy.include_bool = true;
  policy.include_text_numeric_literal = true;
  policy.error_on_text = true;
  policy.blank_as_zero = true;
  return eval::collect_numerics(args, count, policy);
}

MeanSS compute_mean_ss(const std::vector<double>& xs) {
  if (xs.empty()) {
    return {0.0, 0.0};
  }
  const double mean = mean_of(xs);
  return {mean, numeric_aggregate_kernels::squared_deviation_sum(xs, mean)};
}

Expected<CenteredScaled, ErrorCode> centered_and_scaled(const Value* args, std::uint32_t arity, std::size_t min_n,
                                                        double sample_offset) {
  ASSIGN_OR_RETURN(auto collected, collect_direct_stats(args, arity));
  std::vector<double> xs = std::move(collected);
  if (xs.size() < min_n) {
    return ErrorCode::Div0;
  }
  const MeanSS ms = compute_mean_ss(xs);
  const double n = static_cast<double>(xs.size());
  const double variance = ms.ss / (n - sample_offset);
  if (variance == 0.0) {
    return ErrorCode::Div0;
  }
  return CenteredScaled{std::move(xs), n, ms.mean, std::sqrt(variance)};
}

double mean_of(const std::vector<double>& xs) noexcept {
  double s = 0.0;
  for (double x : xs) {
    s += x;
  }
  return s / static_cast<double>(xs.size());
}

// Core dispersion kernel shared by VAR.S / VAR.P / STDEV.S / STDEV.P (and
// indirectly by VARA / VARPA / STDEVA / STDEVPA through
// `var_or_stdev_dispatch`). `sample = true` selects the (n - 1) divisor;
// `square_root = true` selects the stdev branch. Empty / single-element
// inputs collapse to `#DIV/0!` per the relevant Excel rule.
static Value variance_or_stdev(const std::vector<double>& xs, bool sample, bool square_root) {
  return numeric_aggregate_kernels::value_from_kernel_result(square_root
                                                                 ? numeric_aggregate_kernels::run_stdev(xs, sample)
                                                                 : numeric_aggregate_kernels::run_variance(xs, sample));
}

ModeFrequencies build_mode_frequencies(const std::vector<double>& xs) {
  ModeFrequencies freq;
  std::vector<numeric_aggregate_kernels::ValueRun> runs = numeric_aggregate_kernels::group_equal_values(xs);
  for (const numeric_aggregate_kernels::ValueRun& run : runs) {
    freq.best_count = std::max(freq.best_count, run.count);
  }
  sort_by_index(runs, [](const numeric_aggregate_kernels::ValueRun& lhs,
                         const numeric_aggregate_kernels::ValueRun& rhs) { return lhs.first < rhs.first; });
  freq.values.reserve(runs.size());
  freq.counts.reserve(runs.size());
  for (const numeric_aggregate_kernels::ValueRun& run : runs) {
    freq.values.push_back(run.value);
    freq.counts.push_back(run.count);
  }
  return freq;
}

double InverseStandardNormal(double p) {
  return stats::normal_quantile(p);
}

// ---------------------------------------------------------------------------
// Dispersion family: VAR.S / VAR.P / STDEV.S / STDEV.P. Each is a thin
// wrapper that collects the numeric slice and delegates to
// `variance_or_stdev`.
// ---------------------------------------------------------------------------

// Shared entry for VAR.S / VAR.P / STDEV.S / STDEV.P: collects via
// `collect_direct_stats` (direct Bool / numeric-Text / omitted slot coerce; a
// range-sourced non-Number cell was already dropped by the dispatcher's
// `range_filter_numeric_only` filter) per Microsoft's documented rule that
// "logical values and text representations of numbers that you type
// directly into the list of arguments are counted".
static Value var_or_stdev_dispatch(const Value* args, std::uint32_t arity, bool sample, bool square_root) {
  ASSIGN_OR_RETURN_WITH(auto collected, collect_direct_stats(args, arity), Value::error);
  return variance_or_stdev(collected, sample, square_root);
}

// VAR.S(value, ...) / VAR(value, ...) - sample variance with divisor n - 1.
// Fewer than 2 numeric inputs yields `#DIV/0!`.
static Value VarS(const Value* args, std::uint32_t arity, Arena& /*arena*/) {
  return var_or_stdev_dispatch(args, arity, true, false);
}

// VAR.P(value, ...) - population variance with divisor n. A single numeric
// input yields 0; no numeric inputs yields `#DIV/0!`.
static Value VarP(const Value* args, std::uint32_t arity, Arena& /*arena*/) {
  return var_or_stdev_dispatch(args, arity, false, false);
}

// STDEV.S(value, ...) / STDEV(value, ...) - sample standard deviation,
// `sqrt(VAR.S)`. Fewer than 2 numeric inputs yields `#DIV/0!`.
static Value StdevS(const Value* args, std::uint32_t arity, Arena& /*arena*/) {
  return var_or_stdev_dispatch(args, arity, true, true);
}

// STDEV.P(value, ...) - population standard deviation, `sqrt(VAR.P)`.
static Value StdevP(const Value* args, std::uint32_t arity, Arena& /*arena*/) {
  return var_or_stdev_dispatch(args, arity, false, true);
}

// ---------------------------------------------------------------------------
// "A" family: AVERAGEA / MAXA / MINA / VARA / VARPA / STDEVA / STDEVPA.
// Differ from the non-A counterparts by evaluating text as 0 and Bool as
// 0 / 1 instead of skipping them. Range-sourced Blanks are still dropped;
// direct Blank arguments are counted as 0 (see `collect_direct_stats`). Registered
// with `range_filter_a_coerce = true` so the dispatcher performs the
// provenance-aware transform on range cells before the impl runs. VARA /
// VARPA / STDEVA / STDEVPA reuse the VAR.S / VAR.P / STDEV.S / STDEV.P impls;
// only the registration flags differ.
// ---------------------------------------------------------------------------

static Value AverageA(const Value* args, std::uint32_t arity, Arena& /*arena*/) {
  ASSIGN_OR_RETURN_WITH(auto collected, collect_direct_stats(args, arity), Value::error);
  return numeric_aggregate_kernels::value_from_kernel_result(numeric_aggregate_kernels::run_average(collected));
}

static Value extreme_a(const Value* args, std::uint32_t arity, bool want_max) {
  ASSIGN_OR_RETURN_WITH(auto collected, collect_direct_stats(args, arity), Value::error);
  return numeric_aggregate_kernels::value_from_kernel_result(want_max ? numeric_aggregate_kernels::run_max(collected)
                                                                      : numeric_aggregate_kernels::run_min(collected));
}

static Value MaxA(const Value* args, std::uint32_t arity, Arena& /*arena*/) {
  return extreme_a(args, arity, true);
}

static Value MinA(const Value* args, std::uint32_t arity, Arena& /*arena*/) {
  return extreme_a(args, arity, false);
}

}  // namespace stats_detail

constexpr OmittedArgDefault kBinomDistRangeOmitted[] = {
    {3u, OmittedArgDefault::Kind::kAbsent, 0.0},
};

void register_stats_builtins(FunctionRegistry& registry) {
  static constexpr builtins_detail::BuiltinRegistration range_stats[] = {
      builtins_detail::nested({"MEDIAN", 1u, kVariadic, &stats_detail::Median, true, true, true}, NestedElement::kNA),
      builtins_detail::nested({"MODE", 1u, kVariadic, &stats_detail::Mode, true, true, true, false, false,
                               FunctionDef::BlankScalarPolicy::RejectAnyScalarBlank, ErrorCode::Value},
                              NestedElement::kNA),
      builtins_detail::nested({"MODE.SNGL", 1u, kVariadic, &stats_detail::Mode, true, true, true, false, false,
                               FunctionDef::BlankScalarPolicy::RejectAnyScalarBlank, ErrorCode::Value},
                              NestedElement::kNA),
      builtins_detail::nested(builtins_detail::array_result(
                                  {"MODE.MULT", 1u, kVariadic, &stats_detail::ModeMult, true, true, true, false, false,
                                   FunctionDef::BlankScalarPolicy::RejectAnyScalarBlank, ErrorCode::Value}),
                              NestedElement::kNA),
      builtins_detail::nested(
          builtins_detail::scalar_last_arg({"LARGE", 2u, 2u, &stats_detail::Large, true, true, true}),
          NestedElement::kNA),
      builtins_detail::nested(
          builtins_detail::scalar_last_arg({"SMALL", 2u, 2u, &stats_detail::Small, true, true, true}),
          NestedElement::kNA),
      builtins_detail::nested(
          builtins_detail::scalar_last_arg({"PERCENTILE.INC", 2u, 2u, &stats_detail::PercentileInc, true, true, true}),
          NestedElement::kNA),
      builtins_detail::nested(
          builtins_detail::scalar_last_arg({"PERCENTILE", 2u, 2u, &stats_detail::PercentileInc, true, true, true}),
          NestedElement::kNA),
      builtins_detail::nested(
          builtins_detail::scalar_last_arg({"PERCENTILE.EXC", 2u, 2u, &stats_detail::PercentileExc, true, true, true}),
          NestedElement::kNA),
      builtins_detail::nested(
          builtins_detail::scalar_last_arg({"QUARTILE.INC", 2u, 2u, &stats_detail::QuartileInc, true, true, true}),
          NestedElement::kNA),
      builtins_detail::nested(
          builtins_detail::scalar_last_arg({"QUARTILE", 2u, 2u, &stats_detail::QuartileInc, true, true, true}),
          NestedElement::kNA),
      builtins_detail::nested(
          builtins_detail::scalar_last_arg({"QUARTILE.EXC", 2u, 2u, &stats_detail::QuartileExc, true, true, true}),
          NestedElement::kNA),
      // range_filter_numeric_only = true: a range/array-sourced Bool or
      // Text cell is dropped, but a direct Bool/numeric-Text argument
      // still coerces via `collect_direct_stats` -- Microsoft's
      // documented VAR.S/VAR.P/STDEV.S/STDEV.P rule for direct arguments.
      builtins_detail::nested({"STDEV.S", 1u, kVariadic, &stats_detail::StdevS, true, true, true}, NestedElement::kNA),
      builtins_detail::nested(
          builtins_detail::grid_top_left({"STDEV", 1u, kVariadic, &stats_detail::StdevS, true, true, true}),
          NestedElement::kNA),
      builtins_detail::nested({"STDEV.P", 1u, kVariadic, &stats_detail::StdevP, true, true, true}, NestedElement::kNA),
      builtins_detail::nested({"VAR.S", 1u, kVariadic, &stats_detail::VarS, true, true, true}, NestedElement::kNA),
      builtins_detail::nested({"VAR", 1u, kVariadic, &stats_detail::VarS, true, true, true}, NestedElement::kNA),
      builtins_detail::nested({"VAR.P", 1u, kVariadic, &stats_detail::VarP, true, true, true}, NestedElement::kNA),
      builtins_detail::nested({"VARP", 1u, kVariadic, &stats_detail::VarP, true, true, true}, NestedElement::kNA),
      builtins_detail::nested({"STDEVP", 1u, kVariadic, &stats_detail::StdevP, true, true, true}, NestedElement::kNA),
      builtins_detail::nested(builtins_detail::grid_top_left(
                                  {"AVERAGEA", 1u, kVariadic, &stats_detail::AverageA, true, true, false, false, true}),
                              NestedElement::kNA),
      builtins_detail::nested({"MAXA", 1u, kVariadic, &stats_detail::MaxA, true, true, false, false, true},
                              NestedElement::kNA),
      builtins_detail::nested({"MINA", 1u, kVariadic, &stats_detail::MinA, true, true, false, false, true},
                              NestedElement::kNA),
      builtins_detail::nested({"VARA", 1u, kVariadic, &stats_detail::VarS, true, true, false, false, true},
                              NestedElement::kNA),
      builtins_detail::nested({"VARPA", 1u, kVariadic, &stats_detail::VarP, true, true, false, false, true},
                              NestedElement::kNA),
      builtins_detail::nested({"STDEVA", 1u, kVariadic, &stats_detail::StdevS, true, true, false, false, true},
                              NestedElement::kNA),
      builtins_detail::nested({"STDEVPA", 1u, kVariadic, &stats_detail::StdevP, true, true, false, false, true},
                              NestedElement::kNA),
      builtins_detail::nested({"GEOMEAN", 1u, kVariadic, &stats_detail::GeoMean, true, true, true}, NestedElement::kNA),
      builtins_detail::nested({"HARMEAN", 1u, kVariadic, &stats_detail::HarMean, true, true, true}, NestedElement::kNA),
      builtins_detail::nested({"DEVSQ", 1u, kVariadic, &stats_detail::DevSq, true, true, true}, NestedElement::kNA),
      builtins_detail::nested({"AVEDEV", 1u, kVariadic, &stats_detail::AveDev, true, true, true}, NestedElement::kNA),
      builtins_detail::nested(
          builtins_detail::scalar_last_arg({"TRIMMEAN", 2u, 2u, &stats_detail::TrimMean, true, true}),
          NestedElement::kNA),
      builtins_detail::nested({"SKEW", 1u, kVariadic, &stats_detail::Skew, true, true, true}, NestedElement::kNA),
      builtins_detail::nested({"SKEW.P", 1u, kVariadic, &stats_detail::SkewP, true, true, true}, NestedElement::kNA),
      builtins_detail::nested({"KURT", 1u, kVariadic, &stats_detail::Kurt, true, true, true}, NestedElement::kNA),
  };
  builtins_detail::register_builtin_functions(registry, range_stats, sizeof(range_stats) / sizeof(range_stats[0]));

  // Probability-distribution family. Scalar-only: `accepts_ranges` is left
  // at its default `false`, and `propagate_errors` stays `true` so the
  // first failing argument is reported. Impls live in
  // `stats/stats_distributions.cpp`.
  static constexpr builtins_detail::BuiltinRegistration scalar_stats[] = {
      {"STANDARDIZE", 3u, 3u, &stats_detail::Standardize},
      {"NORM.DIST", 4u, 4u, &stats_detail::NormDist},
      {"NORM.S.DIST", 2u, 2u, &stats_detail::NormSDist},
      {"NORM.INV", 3u, 3u, &stats_detail::NormInv},
      {"NORM.S.INV", 1u, 1u, &stats_detail::NormSInv},
      {"BINOM.DIST", 4u, 4u, &stats_detail::BinomDist},
      {"POISSON.DIST", 3u, 3u, &stats_detail::PoissonDist},
      {"EXPON.DIST", 3u, 3u, &stats_detail::ExponDist},
      {"CHISQ.DIST", 3u, 3u, &stats_detail::ChisqDist},
      {"CHISQ.DIST.RT", 2u, 2u, &stats_detail::ChisqDistRt},
      {"CHISQ.INV", 2u, 2u, &stats_detail::ChisqInv},
      {"CHISQ.INV.RT", 2u, 2u, &stats_detail::ChisqInvRt},
      {"T.DIST", 3u, 3u, &stats_detail::TDist},
      {"T.DIST.2T", 2u, 2u, &stats_detail::TDist2T},
      {"T.DIST.RT", 2u, 2u, &stats_detail::TDistRt},
      {"T.INV", 2u, 2u, &stats_detail::TInv},
      {"T.INV.2T", 2u, 2u, &stats_detail::TInv2T},
      {"F.DIST", 4u, 4u, &stats_detail::FDist},
      {"F.DIST.RT", 3u, 3u, &stats_detail::FDistRt},
      {"F.INV", 3u, 3u, &stats_detail::FInv},
      {"F.INV.RT", 3u, 3u, &stats_detail::FInvRt},
      {"NORMDIST", 4u, 4u, &stats_detail::NormDist},
      {"NORMINV", 3u, 3u, &stats_detail::NormInv},
      {"NORMSDIST", 1u, 1u, &stats_detail::NormSDistLegacy},
      {"NORMSINV", 1u, 1u, &stats_detail::NormSInv},
      {"BINOMDIST", 4u, 4u, &stats_detail::BinomDist},
      {"POISSON", 3u, 3u, &stats_detail::PoissonDist},
      {"EXPONDIST", 3u, 3u, &stats_detail::ExponDist},
      {"CHIDIST", 2u, 2u, &stats_detail::ChisqDistRt},
      {"CHIINV", 2u, 2u, &stats_detail::ChisqInvRt},
      {"FDIST", 3u, 3u, &stats_detail::FDistRt},
      {"FINV", 3u, 3u, &stats_detail::FInvRt},
      {"TDIST", 3u, 3u, &stats_detail::TDistLegacy},
      {"TINV", 2u, 2u, &stats_detail::TInv2T},
      {"CONFIDENCE", 3u, 3u, &stats_detail::ConfidenceNorm},
      {"CONFIDENCE.NORM", 3u, 3u, &stats_detail::ConfidenceNorm},
      {"CONFIDENCE.T", 3u, 3u, &stats_detail::ConfidenceT},
      {"BINOM.INV", 3u, 3u, &stats_detail::BinomInv},
      {"CRITBINOM", 3u, 3u, &stats_detail::BinomInv},
      builtins_detail::with_omitted_defaults({"BINOM.DIST.RANGE", 3u, 4u, &stats_detail::BinomDistRange},
                                             kBinomDistRangeOmitted),
      {"FISHER", 1u, 1u, &stats_detail::Fisher},
      {"FISHERINV", 1u, 1u, &stats_detail::FisherInv},
      {"GAUSS", 1u, 1u, &stats_detail::Gauss},
      {"PHI", 1u, 1u, &stats_detail::Phi},
      {"NEGBINOM.DIST", 4u, 4u, &stats_detail::NegBinomDist},
      {"NEGBINOMDIST", 3u, 3u, &stats_detail::NegBinomDistLegacy},
  };
  builtins_detail::register_builtin_functions(registry, scalar_stats, sizeof(scalar_stats) / sizeof(scalar_stats[0]));

  // The pairwise linear-regression family (CORREL, COVARIANCE.P,
  // COVARIANCE.S, SLOPE, INTERCEPT, RSQ, FORECAST / FORECAST.LINEAR)
  // is routed through the lazy dispatch table (see
  // `eval_*_lazy` in `regression_lazy.cpp`) because each array
  // argument must preserve its (rows, cols) shape so the two inputs
  // can be shape-matched cell-by-cell. Pre-evaluating every arg via
  // the eager path would erase that shape.
}

}  // namespace eval
}  // namespace formulon
