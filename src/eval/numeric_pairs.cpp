//
// See `eval/numeric_pairs.h` for the contract.

#include "eval/numeric_pairs.h"

#include <cstddef>
#include <optional>
#include <utility>

#include "eval/error_origin.h"
#include "eval/eval_context.h"
#include "eval/lazy_impls.h"
#include "eval/name_env_resolve.h"
#include "eval/range_args.h"
#include "parser/ast.h"
#include "utils/error.h"

namespace formulon::eval {

namespace {

/// A held error as these functions return it: the code alone, saved plain.
Value PlainError(const Value& held) {
  forget_error_origin();
  return Value::error(held.as_error());
}

/// Step 1 for both arguments in turn: each is resolved, a union refused with #VALUE!, and a one-element argument
/// read, before the next is resolved. Returns the answering error, or nullopt with both arguments in `args`.
std::optional<Value> ResolveInTurn(const parser::AstNode& first_arg, const parser::AstNode& second_arg, Arena& arena,
                                   const FunctionRegistry& registry, const EvalContext& ctx, RangeResult (&args)[2]) {
  // Resolved without the scalar rejection: a lone value is a one-element argument.
  const parser::AstNode* nodes[2] = {&first_arg, &second_arg};
  if (const parser::AstNode* pair = parser::make_call(arena, {}, nodes, 2U); pair != nullptr) {
    if (const parser::AstNode* evaluated = evaluate_reference_args(*pair, 0U, 1U, arena, registry, ctx);
        evaluated != nullptr) {
      WholeAxisScope scope;
      scope.call = evaluated;
      return ResolveInTurn(evaluated->as_call_arg(0), evaluated->as_call_arg(1), arena, registry,
                           ctx.with_whole_axis_scope(&scope), args);
    }
  }
  for (std::size_t a = 0; a < 2U; ++a) {
    const parser::AstNode& bound = resolve_name_ast(*nodes[a], ctx.name_env());
    if (bound.kind() == parser::NodeKind::UnionOp ||
        (is_literal_reference(bound) && bound.as_literal().ref_form() == RefForm::kUnion)) {
      return Value::error(ErrorCode::Value);
    }
    auto resolved = resolve_range_arg_na(*nodes[a], arena, registry, ctx);
    if (!resolved) {
      return Value::error(resolved.error());
    }
    args[a] = std::move(resolved.value());
    if (args[a].cells.size() != 1U) {
      continue;
    }
    const Value& only = args[a].cells.front();
    if (only.is_error()) {
      return only;
    }
    if (only.is_blank()) {
      return Value::error(ErrorCode::Value);
    }
  }
  return std::nullopt;
}

/// The first error of the first argument row-major, then of the second.
const Value* FirstErrorByArgument(const RangeResult (&args)[2]) {
  for (const RangeResult& arg : args) {
    if (const Value* error = first_error(arg.cells)) {
      return error;
    }
  }
  return nullptr;
}

}  // namespace

std::variant<Value, NumericPairs> collect_numeric_pairs(const parser::AstNode& first_arg,
                                                        const parser::AstNode& second_arg, Arena& arena,
                                                        const FunctionRegistry& registry, const EvalContext& ctx,
                                                        PairScan scan, bool* extent_mismatch) {
  RangeResult args[2];
  if (std::optional<Value> answer = ResolveInTurn(first_arg, second_arg, arena, registry, ctx, args)) {
    return *std::move(answer);
  }
  const std::vector<Value>& x = args[0].cells;
  const std::vector<Value>& y = args[1].cells;
  if (x.size() != y.size()) {
    if (extent_mismatch != nullptr) {
      *extent_mismatch = true;
    }
    return Value{Value::error(ErrorCode::NA)};
  }
  // The scan covers every cell, including those the pairing below drops.
  const std::size_t count = x.size();
  if (scan == PairScan::kByIndex) {
    for (std::size_t i = 0; i < count; ++i) {
      if (x[i].is_error()) {
        return PlainError(x[i]);
      }
      if (y[i].is_error()) {
        return PlainError(y[i]);
      }
    }
  } else if (const Value* error = FirstErrorByArgument(args)) {
    return PlainError(*error);
  }

  NumericPairs pairs;
  pairs.first_rows = args[0].rows;
  pairs.first_cols = args[0].cols;
  // A whole column or row counts at its declared size, not the size walked.
  (void)static_reference_shape(first_arg, ctx, &pairs.first_rows, &pairs.first_cols);
  pairs.first.reserve(count);
  pairs.second.reserve(count);
  for (std::size_t i = 0; i < count; ++i) {
    if (!x[i].is_number() || !y[i].is_number()) {
      continue;
    }
    pairs.first.push_back(x[i].as_number());
    pairs.second.push_back(y[i].as_number());
  }
  return pairs;
}

std::variant<Value, NumericSamples> collect_numeric_samples(const parser::AstNode& first_arg,
                                                            const parser::AstNode& second_arg, Arena& arena,
                                                            const FunctionRegistry& registry, const EvalContext& ctx) {
  RangeResult args[2];
  if (std::optional<Value> answer = ResolveInTurn(first_arg, second_arg, arena, registry, ctx, args)) {
    return *std::move(answer);
  }
  if (const Value* error = FirstErrorByArgument(args)) {
    return PlainError(*error);
  }
  NumericSamples samples;
  std::vector<double>* outs[2] = {&samples.first, &samples.second};
  for (std::size_t a = 0; a < 2U; ++a) {
    outs[a]->reserve(args[a].cells.size());
    for (const Value& cell : args[a].cells) {
      if (cell.is_number()) {
        outs[a]->push_back(cell.as_number());
      }
    }
  }
  return samples;
}

}  // namespace formulon::eval
