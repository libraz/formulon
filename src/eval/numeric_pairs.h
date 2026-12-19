//
// Paired numeric-sample collection shared by the regression family
// (CORREL / COVARIANCE / SLOPE / INTERCEPT / RSQ / PEARSON / STEYX / FORECAST
// and the SUMX* sums) and the hypothesis family (T.TEST's paired mode,
// CHISQ.TEST, PROB), and the unpaired samples of F.TEST and T.TEST.
//
// Every member agrees on the extent rule; they differ only in the order the
// error scan visits two equal-extent arguments, named by `PairScan` and
// declared per function next to its implementation.

#ifndef FORMULON_EVAL_NUMERIC_PAIRS_H_
#define FORMULON_EVAL_NUMERIC_PAIRS_H_

#include <cstdint>
#include <variant>
#include <vector>

#include "eval/eval_context.h"
#include "eval/function_registry.h"
#include "parser/ast.h"
#include "utils/arena.h"
#include "value.h"

namespace formulon::eval {

/// Numeric samples distilled from two resolved array arguments, named by
/// argument position rather than by role: the callers disagree on which
/// argument carries the independent variable, so `first`/`second` is the only
/// naming that reads correctly at every call site. Both vectors always have
/// the same length.
struct NumericPairs {
  std::vector<double> first;     ///< Numeric cells of the first argument.
  std::vector<double> second;    ///< Numeric cells of the second argument.
  std::uint32_t first_rows = 0;  ///< Declared extent of the first argument (a lone value is 1x1).
  std::uint32_t first_cols = 0;
};

/// Order in which the error scan visits two arguments of equal element count.
enum class PairScan {
  /// Element i of the first argument, then element i of the second, both row-major.
  kByIndex,
  /// Every element of the first argument row-major, then every element of the second.
  kByArgument,
};

/// Resolves both array arguments and applies Excel's paired-argument rules in order:
///  1. each argument in turn is resolved and, when it has one element (a lone
///     value or a one-cell range), read before the next is resolved: a
///     resolution error, #VALUE! for a union, that element's error, or #VALUE!
///     for a blank cell answers;
///  2. otherwise two arguments whose element counts differ are `#N/A`, whatever
///     errors they hold; a row pairs with a column of the same count;
///  3. otherwise the first error in `scan` order answers.
/// Rule 1's error comes back as read; an error found by rule 3 is returned as its code alone, with no detail.
/// Then collects every pair whose *both* cells are numeric: Blank, Bool and Text
/// are not samples, and dropping one side alone would misalign the sequences.
///
/// Returns the error on the left of the variant, or the pairs on the right.
/// `*extent_mismatch`, when given, is set when that error is rule 2's.
std::variant<Value, NumericPairs> collect_numeric_pairs(const parser::AstNode& first_arg,
                                                        const parser::AstNode& second_arg, Arena& arena,
                                                        const FunctionRegistry& registry, const EvalContext& ctx,
                                                        PairScan scan, bool* extent_mismatch = nullptr);

/// Numeric samples of two arguments read independently (F.TEST, T.TEST's unpaired modes). The two vectors may differ
/// in length.
struct NumericSamples {
  std::vector<double> first;   ///< Numeric cells of the first argument.
  std::vector<double> second;  ///< Numeric cells of the second argument.
};

/// Step 1 of `collect_numeric_pairs`, then the first error of the first argument row-major and of the second
/// answers, returned as its code alone; element counts are not compared. Otherwise each argument's numeric cells, in
/// order: Blank, Bool and Text are not samples.
std::variant<Value, NumericSamples> collect_numeric_samples(const parser::AstNode& first_arg,
                                                            const parser::AstNode& second_arg, Arena& arena,
                                                            const FunctionRegistry& registry, const EvalContext& ctx);

}  // namespace formulon::eval

#endif  // FORMULON_EVAL_NUMERIC_PAIRS_H_
