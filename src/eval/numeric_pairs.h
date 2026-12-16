//
// Paired numeric-sample collection shared by the regression family
// (CORREL / COVARIANCE / SLOPE / INTERCEPT / RSQ / PEARSON / STEYX and the
// LINEST-style drivers) and the hypothesis family (T.TEST's paired mode,
// PROB).
//
// The two families agree on everything the pairing rule does and disagree on
// the shape rule, named by `PairRule`.

#ifndef FORMULON_EVAL_NUMERIC_PAIRS_H_
#define FORMULON_EVAL_NUMERIC_PAIRS_H_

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
  std::vector<double> first;   ///< Numeric cells of the first argument.
  std::vector<double> second;  ///< Numeric cells of the second argument.
};

/// The shape rule of a pairing family.
enum class PairRule {
  /// A row vector pairs with a column vector of the same cell count; a lone value is #N/A.
  kRegression,
  /// Both dimensions must agree; a lone value is a one-cell sample (`T.TEST(1,2,1,1)` is #DIV/0!).
  kHypothesis,
};

/// Resolves both array arguments, enforces shape agreement, propagates errors
/// in row-major scan order (first argument first, so the leftmost error wins
/// as Excel requires), and collects every pair whose *both* cells are numeric.
///
/// A pair with a non-numeric cell on either side is dropped whole: Blank, Bool
/// and Text are not numeric samples, and dropping one side alone would
/// misalign the two sequences.
///
/// `rule` selects the shape rule; under `kRegression` the arrays are 1-D
/// sequences read in row-major order and the transpose is implicit. A shape
/// mismatch is `#N/A` either way.
///
/// Returns the error `Value` to propagate on the left of the variant, or the
/// collected pairs on the right. `*shape_mismatch`, when given, is set when
/// that error is the shape mismatch rather than a cell or argument error.
std::variant<Value, NumericPairs> collect_numeric_pairs(const parser::AstNode& first_arg,
                                                        const parser::AstNode& second_arg, Arena& arena,
                                                        const FunctionRegistry& registry, const EvalContext& ctx,
                                                        PairRule rule, bool* shape_mismatch = nullptr);

}  // namespace formulon::eval

#endif  // FORMULON_EVAL_NUMERIC_PAIRS_H_
