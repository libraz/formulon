
#include "eval/dynamic_array/reshape.h"

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <limits>
#include <vector>

#include "eval/array_context.h"
#include "eval/builtin_names.h"
#include "eval/dynamic_array/common.h"
#include "eval/lazy_impls.h"
#include "eval/omitted_arg.h"
#include "eval/spill_potential.h"
#include "parser/ast.h"
#include "sheet.h"
#include "utils/arena.h"
#include "utils/error.h"
#include "value.h"

namespace formulon {
namespace eval {

namespace {

/// Resolve every call argument into an `ArrayValue` for stacking. A scalar
/// Number, Text, Bool or Blank is a 1x1 block, and a reference or array
/// literal keeps its error cells. A scalar error argument (`NA()`, `1/0`)
/// makes the whole call that error, as Excel returns a lone `#N/A` for
/// `=VSTACK(7,NA())`; the first such argument wins.
///
/// Returns true on success and populates `out`; otherwise `error_out` holds
/// the call's result. The returned `ArrayValue` pointers borrow from the
/// caller arena, which must outlive their use.
bool resolve_stack_args(const parser::AstNode& call, std::uint32_t arity, Arena& arena,
                        const FunctionRegistry& registry, const EvalContext& ctx, std::vector<const ArrayValue*>& out,
                        Value& error_out) {
  out.reserve(arity);
  for (std::uint32_t i = 0; i < arity; ++i) {
    // `eval_node_as_array` wraps non-error scalars into 1x1 arrays and
    // expands ranges / array literals; it returns a scalar only for an error.
    const parser::AstNode& arg = call.as_call_arg(i);
    const Value v = eval_node_as_array(arg, arena, registry, ctx);
    if (!v.is_array()) {
      error_out = v;
      return false;
    }
    // An operator over scalars (`1/0`) is a scalar too, though the broadcaster returns it as a 1x1 array.
    const ArrayValue* arr = v.as_array();
    const parser::NodeKind kind = arg.kind();
    if ((kind == parser::NodeKind::BinaryOp || kind == parser::NodeKind::UnaryOp) && arr->rows == 1U &&
        arr->cols == 1U && arr->cells[0].is_error() && !may_produce_spill(arg, registry)) {
      error_out = arr->cells[0];
      return false;
    }
    out.push_back(arr);
  }
  return true;
}

/// Fills the `rows` x `cols` block of `buffer` (row stride `out_cols`) whose
/// top-left is `(row_off, col_off)` with `src`'s cells, `pad` where the block
/// reaches past `src`.
void copy_padded_block(const ArrayValue& src, Value* buffer, std::uint32_t out_cols, std::uint32_t row_off,
                       std::uint32_t col_off, std::uint32_t rows, std::uint32_t cols, const Value& pad) {
  for (std::uint32_t r = 0; r < rows; ++r) {
    for (std::uint32_t c = 0; c < cols; ++c) {
      buffer[static_cast<std::size_t>(row_off + r) * out_cols + col_off + c] =
          (r < src.rows && c < src.cols)
              ? src.cells[static_cast<std::size_t>(r) * src.cols + c].promote_reference_blank_to_value_array()
              : pad;
    }
  }
}

Value materialise_stacked_arrays(const std::vector<const ArrayValue*>& arrays, bool horizontal, Arena& arena) {
  std::size_t out_rows_sz = 0;
  std::size_t out_cols_sz = 0;
  if (horizontal) {
    for (const ArrayValue* a : arrays) {
      out_rows_sz = std::max(out_rows_sz, static_cast<std::size_t>(a->rows));
      out_cols_sz += static_cast<std::size_t>(a->cols);
    }
  } else {
    for (const ArrayValue* a : arrays) {
      out_rows_sz += static_cast<std::size_t>(a->rows);
      out_cols_sz = std::max(out_cols_sz, static_cast<std::size_t>(a->cols));
    }
  }
  constexpr std::size_t kMaxExtent = std::numeric_limits<std::uint32_t>::max();
  if (out_rows_sz > kMaxExtent || out_cols_sz > kMaxExtent) {
    return Value::error(ErrorCode::Num);
  }

  const auto out_rows = static_cast<std::uint32_t>(out_rows_sz);
  const auto out_cols = static_cast<std::uint32_t>(out_cols_sz);
  Value* buffer = nullptr;
  ArrayValue* out = allocate_derived_array_value(out_rows, out_cols, arena, buffer);
  if (out == nullptr) {
    return Value::error(ErrorCode::Num);
  }

  const Value na = Value::error(ErrorCode::NA);
  std::uint32_t row_off = 0;
  std::uint32_t col_off = 0;
  for (const ArrayValue* a : arrays) {
    copy_padded_block(*a, buffer, out_cols, row_off, col_off, horizontal ? out_rows : a->rows,
                      horizontal ? a->cols : out_cols, na);
    if (horizontal) {
      col_off += a->cols;
    } else {
      row_off += a->rows;
    }
  }

  return Value::array(out);
}

Value eval_stack(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry, const EvalContext& ctx,
                 bool horizontal) {
  const std::uint32_t arity = call.as_call_arity();
  // Excel's documented HSTACK / VSTACK accept up to 254 array references;
  // reject 0-arg explicitly (no array context to spill into) and use 254
  // as the safety ceiling.
  if (arity < 1U || arity > kMaxCallArguments - 1U) {
    return Value::error(ErrorCode::Value);
  }

  std::vector<const ArrayValue*> arrays;
  Value err = Value::error(ErrorCode::Value);
  if (!resolve_stack_args(call, arity, arena, registry, ctx, arrays, err)) {
    return err;
  }
  return materialise_stacked_arrays(arrays, horizontal, arena);
}

}  // namespace

Value eval_hstack_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                       const EvalContext& ctx) {
  return eval_stack(call, arena, registry, ctx, /*horizontal=*/true);
}

Value eval_vstack_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                       const EvalContext& ctx) {
  return eval_stack(call, arena, registry, ctx, /*horizontal=*/false);
}

Value eval_expand_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                       const EvalContext& ctx) {
  const std::uint32_t arity = call.as_call_arity();
  Value err = Value::error(ErrorCode::Value);
  const ArrayValue* array =
      dynamic_array::resolve_array_prelude(call, 2U, 4U, /*reject_empty=*/false, arena, registry, ctx, err);
  if (array == nullptr) {
    return err;
  }
  if (const Value* lone = lone_error_cell(*array)) {
    return *lone;
  }

  // Resolve the new row count. An omitted `rows` slot keeps the source
  // height, matching Excel's optional-argument default.
  double rows_d = static_cast<double>(array->rows);
  if (!is_omitted_arg(call.as_call_arg(1)) &&
      !dynamic_array::eval_truncated_number_arg(call.as_call_arg(1), arena, registry, ctx, rows_d, err)) {
    return err;
  }
  if (rows_d < static_cast<double>(array->rows)) {
    return Value::error(ErrorCode::Value);
  }
  if (rows_d > static_cast<double>(Sheet::kMaxRows)) {
    return Value::error(ErrorCode::Num);
  }

  // Resolve the new column count. Optional; defaults to the existing
  // column count (no horizontal expansion).
  std::uint32_t out_cols = array->cols;
  if (call_arg_supplied(call, 2U)) {
    double cols_d = 0.0;
    if (!dynamic_array::eval_truncated_number_arg(call.as_call_arg(2), arena, registry, ctx, cols_d, err)) {
      return err;
    }
    if (cols_d < static_cast<double>(array->cols)) {
      return Value::error(ErrorCode::Value);
    }
    if (cols_d > static_cast<double>(Sheet::kMaxCols)) {
      return Value::error(ErrorCode::Num);
    }
    out_cols = static_cast<std::uint32_t>(cols_d);
  }
  const auto out_rows = static_cast<std::uint32_t>(rows_d);

  // Resolve the pad value. An absent `pad_with` defaults to #N/A. A present
  // empty slot evaluates to Blank, which remains Blank for nested consumers;
  // the same applies to a blank first cell selected from an array pad.
  // Explicit empty text remains text. If `pad_with` is supplied as an array
  // (range / range literal), Excel takes the scalar at cell 0 and pads with
  // that. Errors at the argument level propagate.
  Value pad_cell = Value::blank();
  Value pad_err = Value::blank();
  if (!dynamic_array::resolve_pad_arg(arity == 4U ? &call.as_call_arg(3) : nullptr, arena, registry, ctx, pad_cell,
                                      pad_err)) {
    return pad_err;
  }

  Value* buffer = nullptr;
  ArrayValue* out = dynamic_array::allocate_array_value(out_rows, out_cols, arena, buffer);
  if (out == nullptr) {
    return Value::error(ErrorCode::Num);
  }
  copy_padded_block(*array, buffer, out_cols, 0U, 0U, out_rows, out_cols, pad_cell);

  return Value::array(out);
}

}  // namespace eval
}  // namespace formulon
