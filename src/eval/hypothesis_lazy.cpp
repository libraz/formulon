//
// Implementation of the hypothesis-test / probability lazy impls: T.TEST
// (TTEST), F.TEST (FTEST), CHISQ.TEST (CHITEST), Z.TEST (ZTEST), PROB.
//
// A lone value as an array argument is a one-cell sample; Z.TEST's lazy-table
// policy refuses lone text first. `collect_numeric_pairs` pairs two resolved
// arrays for the paired paths (T.TEST type==1, CHISQ.TEST, PROB);
// `collect_numeric_samples` collects T.TEST types 2 and 3 and F.TEST's two
// samples without pairing them, and Z.TEST reads its one array through
// `collect_single_array_numeric`; both drop non-numeric cells.
//
// T.TEST, F.TEST and CHISQ.TEST evaluate through `eval/stats/hypothesis_tests.h`;
// the standard-normal tail used by Z.TEST comes from `eval/stats/special_functions.h`.

#include "eval/hypothesis_lazy.h"

#include <cfloat>
#include <cmath>
#include <cstddef>
#include <cstdint>
#include <utility>
#include <variant>
#include <vector>

#include "eval/array_context.h"
#include "eval/builtins/numeric_helpers.h"
#include "eval/coerce.h"
#include "eval/eval_context.h"
#include "eval/lazy_impls.h"
#include "eval/numeric_pairs.h"
#include "eval/range_args.h"
#include "eval/scalar_args.h"
#include "eval/stats/hypothesis_tests.h"
#include "eval/stats/numeric_constants.h"
#include "eval/stats/special_functions.h"
#include "parser/ast.h"
#include "utils/arena.h"
#include "utils/cancellation_snap.h"
#include "utils/error.h"
#include "utils/subnormal_flush.h"
#include "value.h"

namespace formulon {
namespace eval {
namespace {

using builtins_detail::to_finite_value;

// Error-scan order of the paired paths' two equal-extent arguments (Mac Excel
// 16.118; ArrayErrorOrder.PairedStatisticsScanInDeclaredOrder).
constexpr PairScan kPairedTTestScan = PairScan::kByIndex;
constexpr PairScan kChisqTestScan = PairScan::kByArgument;
constexpr PairScan kProbScan = PairScan::kByArgument;

// Resolves a single array argument and returns the numeric cells
// (silently dropping Blank/Bool/Text). Error cells propagate via
// `*out_err`. Used by Z.TEST, whose one array has no pairing constraint. Returns
// `true` on success; `false` if `*out_err` was written.
bool collect_single_array_numeric(const parser::AstNode& arg_node, Arena& arena, const FunctionRegistry& registry,
                                  const EvalContext& ctx, std::vector<double>* out, Value* out_err) {
  auto resolved = resolve_range_arg_na(arg_node, arena, registry, ctx);
  if (!resolved) {
    *out_err = Value::error(resolved.error());
    return false;
  }
  RangeResult r = std::move(resolved.value());
  if (const Value* e = first_error(r.cells)) {
    *out_err = *e;
    return false;
  }
  out->clear();
  out->reserve(r.cells.size());
  for (const Value& v : r.cells) {
    if (v.is_number()) {
      out->push_back(v.as_number());
    }
  }
  return true;
}

// Collects the two independent samples T.TEST (types 2 and 3) and F.TEST
// both take: each argument resolved and, holding one element, read in turn,
// then the first error of the first argument and then of the second, plain.
//
// Returns `false` with the error in `*out_err`.
bool two_samples(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry, const EvalContext& ctx,
                 std::vector<double>* first, std::vector<double>* second, Value* out_err) {
  auto samples = collect_numeric_samples(call.as_call_arg(0), call.as_call_arg(1), arena, registry, ctx);
  if (std::holds_alternative<Value>(samples)) {
    *out_err = std::get<Value>(samples);
    return false;
  }
  NumericSamples& s = std::get<NumericSamples>(samples);
  *first = std::move(s.first);
  *second = std::move(s.second);
  return true;
}

}  // namespace

Value eval_t_test_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                       const EvalContext& ctx) {
  if (call.as_call_arity() != 4U) {
    return Value::error(ErrorCode::Value);
  }
  // `tails` and `type` are read before the arrays, but a lone error in
  // either array is reported ahead of their failure.
  const auto flag_failure = [&](const Value& failure) -> Value {
    for (std::uint32_t i = 0; i < 2U; ++i) {
      const Value a = eval_node_as_array(call.as_call_arg(i), arena, registry, ctx);
      if (a.is_error()) {
        return a;
      }
      if (const Value* lone = a.is_array() ? lone_error_cell(*a.as_array()) : nullptr) {
        return *lone;
      }
    }
    return failure;
  };
  // Numeric text coerces (a cell holding "1" reads as 1); a written Boolean reads
  // as 1 or 0, a referenced one is #VALUE!, and a blank cell reads as zero. Excel
  // truncates (not rounds) `tails` and `type` toward zero before the domain check.
  double flags[2] = {0.0, 0.0};
  for (std::uint32_t i = 0; i < 2U; ++i) {
    const parser::AstNode& flag = call.as_call_arg(2U + i);
    const Value v = eval_node(flag, arena, registry, ctx);
    if (v.is_boolean() && flag.kind() != parser::NodeKind::Literal) {
      return flag_failure(Value::error(ErrorCode::Value));
    }
    Value err = Value::blank();
    if (!number_from_value(v, flags[i], err)) {
      return flag_failure(err);
    }
  }
  const double tails_d = std::trunc(flags[0]);
  const double type_d = std::trunc(flags[1]);
  if (!std::isfinite(tails_d) || (tails_d != 1.0 && tails_d != 2.0)) {
    return flag_failure(Value::error(ErrorCode::Num));
  }
  if (!std::isfinite(type_d) || (type_d != 1.0 && type_d != 2.0 && type_d != 3.0)) {
    return flag_failure(Value::error(ErrorCode::Num));
  }
  const int tails = static_cast<int>(tails_d);
  const int type = static_cast<int>(type_d);

  stats::TestOutcome outcome{};
  if (type == 1) {
    // Paired t-test over every (a, b) pair where both sides are numeric.
    auto prepared =
        collect_numeric_pairs(call.as_call_arg(0), call.as_call_arg(1), arena, registry, ctx, kPairedTTestScan);
    if (std::holds_alternative<Value>(prepared)) {
      return std::get<Value>(prepared);
    }
    const NumericPairs& pairs = std::get<NumericPairs>(prepared);
    outcome = stats::t_test_paired_excel(pairs.first.data(), pairs.second.data(), pairs.first.size(), tails);
  } else {
    // Two-sample paths collect each array independently with no pairing.
    std::vector<double> first;
    std::vector<double> second;
    Value err = Value::blank();
    if (!two_samples(call, arena, registry, ctx, &first, &second, &err)) {
      return err;
    }
    outcome = stats::t_test_two_sample_excel(first.data(), first.size(), second.data(), second.size(), tails, type);
  }
  if (outcome.div0) {
    return Value::error(ErrorCode::Div0);
  }
  return to_finite_value(outcome.p);
}

Value eval_f_test_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                       const EvalContext& ctx) {
  if (call.as_call_arity() != 2U) {
    return Value::error(ErrorCode::Value);
  }
  std::vector<double> first;
  std::vector<double> second;
  Value err = Value::blank();
  if (!two_samples(call, arena, registry, ctx, &first, &second, &err)) {
    return err;
  }
  const stats::TestOutcome outcome = stats::f_test_excel(first.data(), first.size(), second.data(), second.size());
  if (outcome.div0) {
    return Value::error(ErrorCode::Div0);
  }
  return to_finite_value(outcome.p);
}

Value eval_chisq_test_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                           const EvalContext& ctx) {
  if (call.as_call_arity() != 2U) {
    return Value::error(ErrorCode::Value);
  }
  const auto prepared =
      collect_numeric_pairs(call.as_call_arg(0), call.as_call_arg(1), arena, registry, ctx, kChisqTestScan);
  if (std::holds_alternative<Value>(prepared)) {
    return std::get<Value>(prepared);
  }
  const NumericPairs& pairs = std::get<NumericPairs>(prepared);
  // Degrees of freedom follow the first argument's extent: (r-1)(c-1) for a
  // 2-D table, `n - 1` for a single row or column. Fewer than one leaves no
  // test to run (`#N/A`, distinct from the `#DIV/0!` of a zero expected count).
  double df = 0.0;
  if (pairs.first_rows > 1U && pairs.first_cols > 1U) {
    df = static_cast<double>((pairs.first_rows - 1U) * (pairs.first_cols - 1U));
  } else {
    df = static_cast<double>(pairs.first_rows) * pairs.first_cols - 1.0;
  }
  if (df < 1.0) {
    return Value::error(ErrorCode::NA);
  }
  // Non-numeric pairs are dropped, though the degrees of freedom above still
  // follow the declared extent. An expected count of exactly zero divides by
  // zero; negative counts are allowed and only a negative statistic is rejected.
  double chi2 = 0.0;
  const std::size_t used = pairs.first.size();
  for (std::size_t i = 0; i < used; ++i) {
    const double e = pairs.second[i];
    if (e == 0.0) {
      return Value::error(ErrorCode::Div0);
    }
    chi2 = stats::chisq_accumulate_excel(chi2, pairs.first[i], e);
  }
  if (used == 0U) {
    return Value::error(ErrorCode::Div0);
  }
  if (chi2 < 0.0) {
    return Value::error(ErrorCode::Num);
  }
  const double p = stats::chisq_test_p_excel(chi2, df);
  if (std::isnan(p)) {
    return Value::error(ErrorCode::Num);
  }
  return to_finite_value(p);
}

Value eval_z_test_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                       const EvalContext& ctx) {
  const std::uint32_t arity = call.as_call_arity();
  if (arity < 2U || arity > 3U) {
    return Value::error(ErrorCode::Value);
  }
  // Scalar `x` is evaluated eagerly so its error (if any) takes
  // precedence over anything in the array argument.
  const Value x_v = eval_node(call.as_call_arg(1), arena, registry, ctx);
  if (x_v.is_error()) {
    return x_v;
  }
  if (!x_v.is_number()) {
    return Value::error(ErrorCode::Value);
  }
  const double x = x_v.as_number();

  std::vector<double> samples;
  Value err = Value::blank();
  if (!collect_single_array_numeric(call.as_call_arg(0), arena, registry, ctx, &samples, &err)) {
    return err;
  }
  // A given sigma is type-checked before the no-data #N/A, as `x` is.
  double sigma = 0.0;
  if (arity == 3U) {
    const Value sigma_v = eval_node(call.as_call_arg(2), arena, registry, ctx);
    if (sigma_v.is_error()) {
      return sigma_v;
    }
    if (!sigma_v.is_number()) {
      return Value::error(ErrorCode::Value);
    }
    sigma = sigma_v.as_number();
  }
  if (samples.empty()) {
    return Value::error(ErrorCode::NA);
  }
  // A single sample is #DIV/0! even with sigma given.
  if (samples.size() < 2U) {
    return Value::error(ErrorCode::Div0);
  }
  FinalStepSnapSum total;
  for (double v : samples) {
    total.add(v);
  }
  const double n = static_cast<double>(samples.size());
  const double mean = total.result() / n;

  if (arity == 3U) {
    // Excel's one-sided zero test, not a flush: a subnormal above 2^-1026 passes.
    if (sigma < 0.0 || tests_as_zero(sigma)) {
      return Value::error(ErrorCode::Num);
    }
  } else {
    // Sample SD (two-pass); a zero SD is #DIV/0!. Squares and the quotient
    // flush subnormals, as Excel's `*` and `/` do.
    double ss = 0.0;
    for (double v : samples) {
      ss += flush_subnormal((v - mean) * (v - mean));
    }
    sigma = std::sqrt(flush_subnormal(ss / (n - 1.0)));
    if (sigma == 0.0) {
      return Value::error(ErrorCode::Div0);
    }
  }

  // The product flushes; a subnormal sigma that passed the zero test divides to 0.
  const double scaled = flush_subnormal(std::sqrt(n) * (mean - x));
  const double z = std::fabs(sigma) < DBL_MIN ? 0.0 : flush_subnormal(scaled / sigma);
  // Upper-tail area of the standard normal at z.
  const double p = stats::erfc_excel(z * stats::kInvSqrt2) * 0.5;
  return to_finite_value(p);
}

namespace {

// PROB's tolerance on |sum(prob) - 1|.
constexpr double kProbSumTolerance = 1e-5;

// Reads a PROB limit as a number (blank 0, TRUE 1, numeric text); an error
// propagates and other text is #VALUE!.
bool read_limit(const parser::AstNode& node, Arena& arena, const FunctionRegistry& registry, const EvalContext& ctx,
                double* out, Value* out_err) {
  const Value v = eval_node(node, arena, registry, ctx);
  auto number = coerce_to_number(v);
  if (!number) {
    *out_err = v.is_error() ? v : Value::error(number.error());
    return false;
  }
  *out = number.value();
  return true;
}

}  // namespace

Value eval_prob_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                     const EvalContext& ctx) {
  const std::uint32_t arity = call.as_call_arity();
  if (arity < 3U || arity > 4U) {
    return Value::error(ErrorCode::Value);
  }
  // Cell errors (x_range first, then prob_range) answer first, then the
  // limits, then the shape and probability checks.
  bool shape_mismatch = false;
  auto prepared =
      collect_numeric_pairs(call.as_call_arg(0), call.as_call_arg(1), arena, registry, ctx, kProbScan, &shape_mismatch);
  if (std::holds_alternative<Value>(prepared) && !shape_mismatch) {
    return std::get<Value>(prepared);
  }
  double lower = 0.0;
  double upper = 0.0;
  Value limit_err = Value::blank();
  if (!read_limit(call.as_call_arg(2), arena, registry, ctx, &lower, &limit_err) ||
      (arity == 4U && !read_limit(call.as_call_arg(3), arena, registry, ctx, &upper, &limit_err))) {
    return limit_err;
  }
  if (shape_mismatch) {
    return std::get<Value>(prepared);
  }
  const NumericPairs& pairs = std::get<NumericPairs>(prepared);
  // `pairs.first` holds the x-values (first arg), `pairs.second` the probs.
  // No numeric (x, prob) pair survives, e.g. text-only ranges.
  if (pairs.first.empty()) {
    return Value::error(ErrorCode::Div0);
  }
  double prob_sum = 0.0;
  for (double p : pairs.second) {
    if (p < 0.0 || p > 1.0) {
      return Value::error(ErrorCode::Num);
    }
    prob_sum += p;
  }
  // Probability vectors that only sum to 1 within decimal rounding (three
  // cells of 0.333333) are accepted; coarse errors surface #NUM!. Excel's
  // exact threshold is unmeasured.
  if (std::fabs(prob_sum - 1.0) > kProbSumTolerance) {
    return Value::error(ErrorCode::Num);
  }

  if (arity == 3U) {
    // Upper omitted: degenerate single-point probability — sum of the
    // prob cells whose matched x equals the lower_limit exactly.
    double total = 0.0;
    for (std::size_t i = 0; i < pairs.first.size(); ++i) {
      if (pairs.first[i] == lower) {
        total += pairs.second[i];
      }
    }
    return to_finite_value(total);
  }

  if (upper < lower) {
    // Empty interval (lower_limit > upper_limit): Mac Excel treats this
    // as zero probability mass rather than a parameter error.
    return Value::number(0.0);
  }
  double total = 0.0;
  for (std::size_t i = 0; i < pairs.first.size(); ++i) {
    const double xi = pairs.first[i];
    if (xi >= lower && xi <= upper) {
      total += pairs.second[i];
    }
  }
  return to_finite_value(total);
}

}  // namespace eval
}  // namespace formulon
