//
// See `eval/numeric_pairs.h` for the contract.

#include "eval/numeric_pairs.h"

#include <cstddef>
#include <initializer_list>
#include <utility>

#include "eval/range_args.h"
#include "utils/error.h"

namespace formulon::eval {

std::variant<Value, NumericPairs> collect_numeric_pairs(const parser::AstNode& first_arg,
                                                        const parser::AstNode& second_arg, Arena& arena,
                                                        const FunctionRegistry& registry, const EvalContext& ctx,
                                                        PairScan scan, bool* extent_mismatch) {
  // Resolved without the scalar rejection: a lone value is a one-element argument.
  RangeResult args[2];
  const parser::AstNode* nodes[2] = {&first_arg, &second_arg};
  for (std::size_t a = 0; a < 2U; ++a) {
    auto resolved = resolve_range_arg_na(*nodes[a], arena, registry, ctx);
    if (!resolved) {
      return Value{Value::error(resolved.error())};
    }
    args[a] = std::move(resolved.value());
  }
  const std::vector<Value>& x = args[0].cells;
  const std::vector<Value>& y = args[1].cells;

  // A one-element argument is read before the extents are compared: its error, or #VALUE! for a blank cell.
  for (const RangeResult& arg : args) {
    if (arg.cells.size() != 1U) {
      continue;
    }
    if (arg.cells.front().is_error()) {
      return arg.cells.front();
    }
    if (arg.cells.front().is_blank()) {
      return Value{Value::error(ErrorCode::Value)};
    }
  }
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
        return x[i];
      }
      if (y[i].is_error()) {
        return y[i];
      }
    }
  } else {
    for (const std::vector<Value>* cells : {&x, &y}) {
      for (const Value& cell : *cells) {
        if (cell.is_error()) {
          return cell;
        }
      }
    }
  }

  NumericPairs pairs;
  pairs.first_rows = args[0].rows;
  pairs.first_cols = args[0].cols;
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

}  // namespace formulon::eval
