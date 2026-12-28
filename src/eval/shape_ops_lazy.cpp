//
// Implementation of the shape / geometry-inspection lazy builtins
// (`ROWS`, `COLUMNS`, `ROW`, `COLUMN`, `SUMPRODUCT`, `TRANSPOSE`). Each dispatches on
// the raw AST of its argument(s) rather than a flattened `Value`, which
// is why these functions ride the lazy-dispatch seam rather than the
// eager path in `tree_walker::dispatch_call`.
//
// See `eval/shape_ops_lazy.h` for the dispatch-table contract and
// `eval/lazy_impls.h` for the shared `eval_node` / `LazyImpl` vocabulary.

#include "eval/shape_ops_lazy.h"

#include <algorithm>
#include <cmath>
#include <cstddef>
#include <cstdint>
#include <string_view>
#include <vector>

#include "eval/array_alloc.h"
#include "eval/array_context.h"
#include "eval/builtins/dynamic_array.h"
#include "eval/coerce.h"
#include "eval/declared_rect.h"
#include "eval/element_lift_scope.h"
#include "eval/eval_context.h"
#include "eval/external_ref.h"
#include "eval/function_registry.h"
#include "eval/group_element.h"
#include "eval/lambda_helpers_lazy.h"
#include "eval/lazy_impls.h"
#include "eval/lift_form.h"
#include "eval/name_env_resolve.h"
#include "eval/omitted_arg.h"
#include "eval/range_args.h"
#include "eval/range_resolvers.h"
#include "eval/reference/deref.h"
#include "eval/scalar_ops.h"
#include "eval/structured_ref_project.h"
#include "eval/tail_array.h"
#include "eval/tree_walker/dispatch.h"
#include "parser/ast.h"
#include "parser/reference.h"
#include "utils/arena.h"
#include "utils/error.h"
#include "utils/status_macros.h"
#include "utils/strings.h"
#include "utils/subnormal_flush.h"
#include "value.h"

namespace formulon {
namespace eval {
namespace {

using detail::array_value_or_num_error;
using detail::is_range_producing_call;
using detail::make_array_value;

enum class OperationShape : std::uint8_t {
  kUnknown,  ///< Needs evaluation to be sized.
  kSized,    ///< Sized without reading any cell value.
  kError,    ///< The operation evaluates to an error, or abandons its formula.
};

// Sizes a SEQUENCE, RANDARRAY or MAKEARRAY call from its validated
// arguments without building the grid or invoking MAKEARRAY's lambda. An
// argument error is the call's error; a grid past
// `kMaxEvaluatedArrayElements` abandons the formula. Any other call, or
// an array-valued argument, is `kUnknown`.
OperationShape generator_shape(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                               const EvalContext& ctx, std::uint32_t* out_rows, std::uint32_t* out_cols,
                               Value* out_err) {
  const std::string_view name = strip_future_prefix(call.as_call_name());
  const std::uint32_t arity = call.as_call_arity();
  if (strings::case_insensitive_eq(name, "MAKEARRAY")) {
    Value shape_err = Value::blank();
    if (makearray_shape(call, arena, registry, ctx, out_rows, out_cols, &shape_err) == nullptr) {
      if (!shape_err.is_error()) {
        return OperationShape::kUnknown;
      }
      *out_err = shape_err;
      return OperationShape::kError;
    }
  } else {
    const bool sequence = strings::case_insensitive_eq(name, "SEQUENCE");
    if ((!sequence && !strings::case_insensitive_eq(name, "RANDARRAY")) || arity < (sequence ? 1U : 0U) ||
        arity > (sequence ? 4U : 5U)) {
      return OperationShape::kUnknown;
    }
    const FunctionDef* def = registry.lookup(name);
    Value args[5] = {Value::blank(), Value::blank(), Value::blank(), Value::blank(), Value::blank()};
    for (std::uint32_t i = 0; i < arity; ++i) {
      // An omitted slot takes the default the dispatcher would pass.
      if (is_omitted_arg(call.as_call_arg(i))) {
        if (def == nullptr || !omitted_arg_value(*def, i, &args[i])) {
          return OperationShape::kUnknown;
        }
        continue;
      }
      args[i] = eval_node(call.as_call_arg(i), arena, registry, ctx);
      if (args[i].is_error()) {
        *out_err = args[i];
        return OperationShape::kError;
      }
      if (args[i].is_array()) {
        return OperationShape::kUnknown;
      }
    }
    ErrorCode err = ErrorCode::Value;
    GeneratorParams params;
    if (!generator_params(args, arity, sequence, &params, &err)) {
      *out_err = Value::error(err);
      return OperationShape::kError;
    }
    *out_rows = params.rows;
    *out_cols = params.cols;
  }
  if (abandons_formula(*out_rows, *out_cols)) {
    *out_err = Value::error(ErrorCode::Num);
    return OperationShape::kError;
  }
  return OperationShape::kSized;
}

// The row and column extent of a one-area reference.
void area_extent(const RefArea& area, std::uint32_t* out_rows, std::uint32_t* out_cols) {
  *out_rows = area.row_last - area.row_first + 1U;
  *out_cols = area.col_last - area.col_first + 1U;
}

// Sizes an elementwise operation over references, array constants and
// generator calls (`generator_shape`) from its operands' shapes alone, so no
// cell value is read: a reference contributes its declared rectangle, an
// operator the broadcast of its operands. A result past
// `kMaxEvaluatedArrayElements` abandons the formula, as evaluating it would.
// Anything else is `kUnknown`.
OperationShape operation_shape(const parser::AstNode& raw, Arena& arena, const FunctionRegistry& registry,
                               const EvalContext& ctx, std::uint32_t* out_rows, std::uint32_t* out_cols,
                               Value* out_err) {
  const parser::AstNode& node = resolve_name_ast(raw, ctx.name_env());
  switch (node.kind()) {
    case parser::NodeKind::Literal: {
      // A reference binding seen through `resolve_name_ast` is its one area.
      const Value& literal = node.as_literal();
      if (literal.is_ref()) {
        if (literal.ref_form() != RefForm::kArea) {
          return OperationShape::kUnknown;
        }
        area_extent(literal.as_ref().areas[0], out_rows, out_cols);
        return OperationShape::kSized;
      }
      *out_rows = 1U;
      *out_cols = 1U;
      return OperationShape::kSized;
    }
    case parser::NodeKind::ArrayLiteral:
      *out_rows = node.as_array_rows();
      *out_cols = node.as_array_cols();
      return OperationShape::kSized;
    case parser::NodeKind::Ref:
    case parser::NodeKind::RangeOp: {
      parser::Reference lhs{};
      parser::Reference rhs{};
      if (is_three_d_reference(node) || !reference_endpoint_pair(node, &lhs, &rhs, ctx)) {
        return OperationShape::kUnknown;
      }
      const auto rect = ctx.declared_range_rect(lhs, rhs);
      if (!rect) {
        *out_err = Value::error(rect.error());
        return OperationShape::kError;
      }
      *out_rows = rect.value().rows();
      *out_cols = rect.value().cols();
      return OperationShape::kSized;
    }
    case parser::NodeKind::UnaryOp: {
      const OperationShape operand =
          operation_shape(node.as_unary_operand(), arena, registry, ctx, out_rows, out_cols, out_err);
      if (operand == OperationShape::kSized && abandons_formula(*out_rows, *out_cols)) {
        *out_err = Value::error(ErrorCode::Num);
        return OperationShape::kError;
      }
      return operand;
    }
    case parser::NodeKind::BinaryOp: {
      const OperationShape first =
          operation_shape(node.as_binary_operand(0), arena, registry, ctx, out_rows, out_cols, out_err);
      if (first != OperationShape::kSized) {
        return first;
      }
      for (std::uint32_t i = 1; i < node.as_binary_arity(); ++i) {
        std::uint32_t rhs_rows = 0;
        std::uint32_t rhs_cols = 0;
        const OperationShape rhs =
            operation_shape(node.as_binary_operand(i), arena, registry, ctx, &rhs_rows, &rhs_cols, out_err);
        if (rhs != OperationShape::kSized) {
          return rhs;
        }
        *out_rows = std::max(*out_rows, rhs_rows);
        *out_cols = std::max(*out_cols, rhs_cols);
        if (abandons_formula(*out_rows, *out_cols)) {
          *out_err = Value::error(ErrorCode::Num);
          return OperationShape::kError;
        }
      }
      return OperationShape::kSized;
    }
    case parser::NodeKind::Call:
      return generator_shape(node, arena, registry, ctx, out_rows, out_cols, out_err);
    default:
      return OperationShape::kUnknown;
  }
}

// Reads `node`, which `evaluates_to_reference`, as a reference without reading a cell: a one-area `Ref` is its
// rectangle. Any other result is left in `*out_value` as the node's value, a multi-area `Ref` read as such.
bool reference_area(const parser::AstNode& node, Arena& arena, const FunctionRegistry& registry, const EvalContext& ctx,
                    RefArea* out_area, Value* out_value) {
  const Value result = eval_node_ref(node, arena, registry, ctx);
  if (!result.is_ref()) {
    *out_value = result;
    return false;
  }
  const RefView view = result.as_ref();
  if (view.form == RefForm::kArea) {
    *out_area = view.areas[0];
    return true;
  }
  // A 3-D span a call returns has no shape: #VALUE!, as the span measures when written in place.
  *out_value = view.form == RefForm::kSpan3D ? Value::error(ErrorCode::Value)
                                             : deref_shaped(result, arena, registry, ctx, ReadCount::kCounted).value;
  return false;
}

// The shape of a value: an error is the result, an array its dimensions, anything else 1x1.
bool value_shape(const Value& v, std::uint32_t* out_rows, std::uint32_t* out_cols, Value* out_err) {
  if (v.is_error()) {
    *out_err = v;
    return false;
  }
  *out_rows = v.is_array() ? v.as_array_rows() : 1U;
  *out_cols = v.is_array() ? v.as_array_cols() : 1U;
  return true;
}

// Measures `node`, which `evaluates_to_reference`, as the reference it evaluates to; a non-area result is measured
// as its value.
bool reference_shape(const parser::AstNode& node, Arena& arena, const FunctionRegistry& registry,
                     const EvalContext& ctx, std::uint32_t* out_rows, std::uint32_t* out_cols, Value* out_err) {
  RefArea area{};
  Value value = Value::blank();
  if (reference_area(node, arena, registry, ctx, &area, &value)) {
    area_extent(area, out_rows, out_cols);
    return true;
  }
  return value_shape(value, out_rows, out_cols, out_err);
}

// Fills `out_rows` / `out_cols` with the rectangle shape implied by
// `arg_node`. Returns `true` on success; on failure sets `*out_err` to
// the appropriate Excel error (e.g. expansion error -> `#REF!`) and
// returns `false`. Scalar / non-reference arguments degenerate to 1x1,
// matching Excel's treatment of `ROWS(scalar)` and SUMPRODUCT's scalar
// broadcast rule (where "broadcast" here means only "a scalar is 1x1",
// not the full v-array broadcasting Excel 365 implements for `--`).
//
// A static reference is measured, never expanded: the shape reported for
// `A:A` is the declared 1,048,576 rows on an empty sheet as much as on a
// full one, because `ROWS` asks what the reference names, not what the
// sheet holds. Expanding it would answer with `expand_range`'s used-range
// clamp, which exists to keep value enumeration affordable and is not a
// shape. The dynamic shapes below (OFFSET / INDIRECT / a dynamic-array
// producer) have no declared rectangle to read and must be resolved.
//
// For an `ArrayLiteral` both dimensions come from the AST directly. For
// any other kind we simply evaluate it to determine whether it is an
// error (and propagate if so); the shape is 1x1 otherwise.
bool resolve_shape(const parser::AstNode& arg_node, Arena& arena, const FunctionRegistry& registry,
                   const EvalContext& ctx, std::uint32_t* out_rows, std::uint32_t* out_cols, Value* out_err) {
  if (is_three_d_reference(arg_node)) {
    *out_err = Value::error(three_d_reference_error(arg_node));
    return false;
  }
  const parser::NodeKind k = arg_node.kind();
  // A union or intersection, or a name that may stand for one, measures as the reference it evaluates to.
  const Value united =
      k == parser::NodeKind::UnionOp || k == parser::NodeKind::IntersectOp || k == parser::NodeKind::NameRef
          ? eval_node_ref(arg_node, arena, registry, ctx)
          : Value::blank();
  if (united.is_error()) {
    *out_err = united;
    return false;
  }
  // An evaluated reference measures by its form: a grid by its own shape, a
  // union #REF!, a 3-D span #VALUE!.
  if (united.is_ref() || (k == parser::NodeKind::Literal && arg_node.as_literal().is_ref())) {
    const RefView view = united.is_ref() ? united.as_ref() : arg_node.as_literal().as_ref();
    switch (view.form) {
      case RefForm::kGrid:
        *out_rows = view.rows;
        *out_cols = view.cols;
        return true;
      case RefForm::kArea:
        *out_rows = view.areas[0].row_last - view.areas[0].row_first + 1U;
        *out_cols = view.areas[0].col_last - view.areas[0].col_first + 1U;
        return true;
      case RefForm::kUnion:
        *out_err = Value::error(ErrorCode::Ref);
        return false;
      case RefForm::kSpan3D:
        *out_err = Value::error(ErrorCode::Value);
        return false;
    }
  }
  const parser::Reference* external_lhs = nullptr;
  const parser::Reference* external_rhs = nullptr;
  if (external_ref_declared_endpoints(arg_node, &external_lhs, &external_rhs)) {
    // A supporting workbook's whole column is measured as written, not as
    // the cached extent its value is clipped to.
    const auto rect = resolve_external_rect(arg_node, ctx);
    if (!rect) {
      *out_err = Value::error(rect.error());
      return false;
    }
    *out_rows = rect.value().declared.rows();
    *out_cols = rect.value().declared.cols();
    return true;
  }
  if (k == parser::NodeKind::Ref || k == parser::NodeKind::RangeOp) {
    parser::Reference lhs{};
    parser::Reference rhs{};
    if (reference_endpoint_pair(arg_node, &lhs, &rhs, ctx)) {
      const auto rect = ctx.declared_range_rect(lhs, rhs);
      if (!rect) {
        *out_err = Value::error(rect.error());
        return false;
      }
      *out_rows = rect.value().rows();
      *out_cols = rect.value().cols();
      return true;
    }
    // A `RangeOp` composed from reference-returning calls (`A1:OFFSET(...)`) has no static rectangle; it is
    // measured as the reference it evaluates to.
    if (evaluates_to_reference(arg_node)) {
      return reference_shape(arg_node, arena, registry, ctx, out_rows, out_cols, out_err);
    }
    auto resolved = resolve_range_arg(arg_node, arena, registry, ctx);
    if (!resolved) {
      *out_err = Value::error(resolved.error());
      return false;
    }
    *out_rows = resolved.value().rows;
    *out_cols = resolved.value().cols;
    return true;
  }
  if (k == parser::NodeKind::ArrayLiteral) {
    *out_rows = arg_node.as_array_rows();
    *out_cols = arg_node.as_array_cols();
    return true;
  }
  if (k == parser::NodeKind::SpillRef || is_returned_reference(arg_node, ctx)) {
    // A reference-returning call, a name standing for a reference, or `X#`, is measured as that reference, which
    // reads none of its cells: `ROWS(INDIRECT("A1:B3"))` is 3. A name standing for a value is measured as that value.
    return reference_shape(arg_node, arena, registry, ctx, out_rows, out_cols, out_err);
  }
  if (k == parser::NodeKind::Call && is_reference_call_name(arg_node.as_call_name())) {
    std::string_view sheet;
    RefArea area{};
    Value err = Value::blank();
    // Only the shape is read, so the reference is no read of its cells.
    if (eval_reference_area(arg_node, arena, registry, ctx.without_dynamic_read_callback(), &sheet, &area, &err)) {
      area_extent(area, out_rows, out_cols);
      return true;
    }
    // Fall through to the scalar fallback below so subtree errors
    // propagate and non-reference calls degrade to 1x1.
  }
  // An array operation is sized from its operands' shapes, so reading only
  // that shape reads no cell value: `=ROWS(G:G+0)` in G1 is not circular. A
  // scalar result is evaluated below, so an error in it propagates.
  if (k == parser::NodeKind::BinaryOp || k == parser::NodeKind::UnaryOp || k == parser::NodeKind::Call) {
    std::uint32_t rows = 0;
    std::uint32_t cols = 0;
    switch (operation_shape(arg_node, arena, registry, ctx, &rows, &cols, out_err)) {
      case OperationShape::kSized:
        if (static_cast<std::uint64_t>(rows) * cols > 1U) {
          // An operator sized over an array operand lifts, though only its shape is read.
          if (k != parser::NodeKind::Call) {
            note_operator_lift(/*array_operand=*/true, arg_node, nullptr, ctx);
          }
          *out_rows = rows;
          *out_cols = cols;
          return true;
        }
        break;
      case OperationShape::kError:
        return false;
      case OperationShape::kUnknown:
        break;
    }
  }
  // Scalar fallback. We still evaluate so an error argument propagates
  // with the correct code instead of silently producing 1. A spill
  // reference is read for its extent alone, which Excel does not count
  // toward circularity: `=ROWS(A1#)` in A1 is not circular (Mac
  // Excel 365).
  const bool extent_only = k == parser::NodeKind::SpillRef;
  const Shaped shaped = eval_node_shaped(arg_node, arena, registry, extent_only ? ctx.without_read_observer() : ctx);
  if (shaped.tail_array != nullptr) {
    // A whole-axis array reports its declared size without being expanded.
    *out_rows = shaped.tail_array->rows;
    *out_cols = shaped.tail_array->cols;
    return true;
  }
  return value_shape(shaped.value, out_rows, out_cols, out_err);
}

// Resolves `arg_node` through `resolve_range_arg` into `out_cells` in
// row-major order, recording its `(rows, cols)` shape. On the first cell that
// is an error, returns `false` and reports the error via `*out_err` (callers
// treat the error as the overall result of SUMPRODUCT).
bool resolve_error_free_range(const parser::AstNode& arg_node, Arena& arena, const FunctionRegistry& registry,
                              const EvalContext& ctx, std::vector<Value>* out_cells, std::uint32_t* out_rows,
                              std::uint32_t* out_cols, Value* out_err) {
  auto resolved = resolve_range_arg(arg_node, arena, registry, ctx);
  if (!resolved) {
    *out_err = Value::error(resolved.error());
    return false;
  }
  RangeResult values = std::move(resolved.value());
  *out_rows = values.rows;
  *out_cols = values.cols;
  *out_cells = std::move(values.cells);
  for (const Value& value : *out_cells) {
    if (value.is_error()) {
      *out_err = value;
      return false;
    }
  }
  return true;
}

// SUMPRODUCT's per-cell coercion rule. `Number` contributes its value;
// every other type (including `Text` that happens to be numeric-looking,
// per Excel's long-standing behaviour for this function) contributes 0.
// Errors are handled one level up (they short-circuit the whole call in
// scan order); this helper must only be called on non-error values.
double sumproduct_coerce(const Value& v) {
  if (v.is_number()) {
    return v.as_number();
  }
  return 0.0;
}

// Shared body of ROWS / COLUMNS; `want_rows` picks the reported axis.
Value eval_rows_or_columns(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                           const EvalContext& ctx, bool want_rows) {
  if (call.as_call_arity() != 1U) {
    return Value::error(ErrorCode::Value);
  }
  std::uint32_t rows = 0;
  std::uint32_t cols = 0;
  Value err = Value::blank();
  if (!resolve_shape(call.as_call_arg(0), arena, registry, ctx, &rows, &cols, &err)) {
    return err;
  }
  return Value::number(static_cast<double>(want_rows ? rows : cols));
}

}  // namespace

Value eval_rows_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                     const EvalContext& ctx) {
  return eval_rows_or_columns(call, arena, registry, ctx, /*want_rows=*/true);
}

Value eval_columns_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                        const EvalContext& ctx) {
  return eval_rows_or_columns(call, arena, registry, ctx, /*want_rows=*/false);
}

// Shared helper for ROW / COLUMN. Picks the row or column axis via
// `want_row`. `References` are stored 0-based internally; Excel exposes
// them 1-based, hence the `+1` on the way out. An `ArrayLiteral` (or
// anything else that isn't a reference / RangeOp of refs) surfaces as
// `#VALUE!`: array literals in Excel are not references, and a bare
// `=ROW({1,2,3})` yields `#VALUE!`.
namespace {

Value eval_row_or_column(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                         const EvalContext& ctx, bool want_row) {
  if (call.as_call_arity() == 0U) {
    // ROW() / COLUMN() with no argument returns the formula cell's own
    // row / column (1-based). When no formula cell is bound — e.g. ad-hoc
    // `eval` CLI invocations with no anchoring address — surface `#VALUE!`
    // because the result is genuinely undefined in that context.
    if (!ctx.has_formula_cell()) {
      return Value::error(ErrorCode::Value);
    }
    const std::uint32_t idx = want_row ? ctx.formula_row() : ctx.formula_col();
    return Value::number(static_cast<double>(idx + 1U));
  }
  if (call.as_call_arity() != 1U) {
    return Value::error(ErrorCode::Value);
  }
  const auto index_array = [&](std::uint32_t top, std::uint32_t left, std::uint32_t bottom,
                               std::uint32_t right) -> Value {
    // Only the requested axis is projected: the other one collapses, so a
    // rectangle wider than it is tall still yields a single column of row
    // indices. A one-long projection is the scalar Excel reports, whatever
    // the rectangle's other dimension.
    const std::uint32_t base = want_row ? top : left;
    const std::uint32_t span = want_row ? (bottom - top + 1U) : (right - left + 1U);
    if (span == 1U) {
      return Value::number(static_cast<double>(base + 1U));
    }
    note_element_lift();
    std::vector<Value> cells;
    cells.reserve(span);
    for (std::uint32_t i = 0; i < span; ++i) {
      cells.push_back(Value::number(static_cast<double>(base + i + 1U)));
    }
    const std::uint32_t out_rows = want_row ? span : 1U;
    const std::uint32_t out_cols = want_row ? 1U : span;
    return array_value_or_num_error(make_array_value(arena, out_rows, out_cols, cells));
  };
  const parser::AstNode& arg = call.as_call_arg(0);
  const parser::NodeKind k = arg.kind();
  parser::Reference rect_lhs{};
  parser::Reference rect_rhs{};
  if (reference_endpoint_pair(arg, &rect_lhs, &rect_rhs, ctx)) {
    // A full-axis endpoint carries a meaningful coordinate only on its
    // bounded axis, so the rectangle comes from the shared derivation
    // rather than from the endpoints' raw row/col fields. Reading those
    // directly is what made `ROW(A:A)` answer 1 — the structure default
    // for the row a whole-column reference never names.
    const Expected<DeclaredRect, ErrorCode> rect = ctx.declared_range_rect_or_bare(rect_lhs, rect_rhs);
    if (!rect) {
      return Value::error(rect.error());
    }
    return index_array(rect.value().row_first, rect.value().col_first, rect.value().row_last, rect.value().col_last);
  }
  if (k == parser::NodeKind::SpillRef || is_returned_reference(arg, ctx)) {
    // `X#`, a reference-returning call, a `RangeOp` over one (`A1:INDEX(...)`) or a name standing for a reference
    // names its rectangle without a cell read: `ROW(INDIRECT("A5"))` is 5, `LET(r, A1:A3, ROW(r))` is 1.
    RefArea area{};
    Value value = Value::blank();
    if (reference_area(arg, arena, registry, ctx, &area, &value)) {
      return index_array(area.row_first, area.col_first, area.row_last, area.col_last);
    }
    return row_column_of_values(value, arena);
  }
  if (k == parser::NodeKind::RangeOp || k == parser::NodeKind::IntersectOp) {
    // A `RangeOp` over a name endpoint, or an intersection, names its rectangle once its operands are resolved.
    std::string_view sheet;
    RefArea area{};
    Value err = Value::blank();
    if (!eval_reference_area(arg, arena, registry, ctx.without_dynamic_read_callback(), &sheet, &area, &err)) {
      return err;
    }
    return index_array(area.row_first, area.col_first, area.row_last, area.col_last);
  }
  std::uint32_t ext_top = 0;
  std::uint32_t ext_left = 0;
  std::uint32_t ext_bottom = 0;
  std::uint32_t ext_right = 0;
  if (external_reference_rect(arg, &ext_top, &ext_left, &ext_bottom, &ext_right)) {
    // A reference into another workbook: its coordinates, not its (possibly uncached) cells.
    return index_array(ext_top, ext_left, ext_bottom, ext_right);
  }
  if (k == parser::NodeKind::Call && is_reference_call_name(arg.as_call_name())) {
    std::string_view sheet;
    RefArea area{};
    Value err = Value::blank();
    if (eval_reference_area(arg, arena, registry, ctx.without_dynamic_read_callback(), &sheet, &area, &err)) {
      return index_array(area.row_first, area.col_first, area.row_last, area.col_last);
    }
    // Fall through to the scalar fallback so subtree errors propagate
    // and non-reference calls still surface `#VALUE!`.
  }
  // A value that is no reference: errors surface, anything else is #VALUE!, element by element over an array. An
  // array constant is refused at entry, so it is one #VALUE!.
  if (k == parser::NodeKind::ArrayLiteral) {
    return Value::error(ErrorCode::Value);
  }
  return row_column_of_values(eval_node(arg, arena, registry, ctx), arena);
}

}  // namespace

Value eval_row_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                    const EvalContext& ctx) {
  return eval_row_or_column(call, arena, registry, ctx, /*want_row=*/true);
}

Value eval_column_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                       const EvalContext& ctx) {
  return eval_row_or_column(call, arena, registry, ctx, /*want_row=*/false);
}

// SUMPRODUCT(arr1, arr2, ...)
//
// Excel semantics implemented here:
//   * Every argument must resolve to the same (rows, cols) rectangle
//     (including the "all args are 1x1 scalars" edge). Any mismatch
//     returns `#VALUE!`.
//   * RangeOp / Ref args are expanded via `resolve_range_arg`.
//   * ArrayLiteral args are walked by `resolve_error_free_range`, which
//     evaluates each element through `eval_node` so nested calls /
//     literals behave correctly.
//   * BinaryOp / UnaryOp args are evaluated in array context via
//     `eval_node_as_array`, so `(A1:A5>2)*1` and `(A>2)*(B<10)` produce
//     a cellwise rectangle that participates in the SUMPRODUCT rather
//     than collapsing to a scalar at the top-level operator.
//   * Scalar (any other) args evaluate to a 1x1 vector.
//   * Errors propagate in row-major scan order: arrays are inspected
//     left-to-right, and within each array top-to-bottom row-major. The
//     scan runs before the shape check, as in Mac Excel.
//   * Non-numeric cells (Bool, Text, Blank) contribute zero. This is
//     the long-standing Excel SUMPRODUCT rule: non-numerics are *not*
//     coerced, they simply drop out of the product as 0.
//   * A GROUPBY / PIVOTBY group cell reads as a blank, so it contributes zero.
Value eval_sumproduct_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                           const EvalContext& ctx) {
  const std::uint32_t arity = call.as_call_arity();
  if (arity < 1U) {
    return Value::error(ErrorCode::Value);
  }

  // Materialise every argument as a flat row-major vector + shape.
  // `all_args[i]` is (rows, cols, cells) for the i-th argument.
  struct ArgArray {
    std::uint32_t rows;
    std::uint32_t cols;
    std::vector<Value> cells;
    // Set for a whole-axis argument: the declared size plus a repeated tail,
    // read in place (`cells` stays empty).
    const TailArray* tail = nullptr;
  };
  std::vector<ArgArray> all_args;
  all_args.reserve(arity);

  for (std::uint32_t i = 0; i < arity; ++i) {
    // A name reads through `eval_node_shaped`, keeping a whole column / row it stands for at its declared size.
    const parser::AstNode& arg_node = call.as_call_arg(i);
    const parser::NodeKind k = arg_node.kind();
    ArgArray a{};
    // A reference that names a whole column or row is read at its declared
    // size; every other reference keeps the used-range expansion below.
    bool spans_axis = false;
    if (k == parser::NodeKind::Ref || k == parser::NodeKind::RangeOp) {
      parser::Reference lhs{};
      parser::Reference rhs{};
      if (reference_endpoint_pair(arg_node, &lhs, &rhs, ctx)) {
        const auto rect = ctx.declared_range_rect(lhs, rhs);
        spans_axis = rect && (rect.value().rows() == Sheet::kMaxRows || rect.value().cols() == Sheet::kMaxCols);
      }
    }
    if (!spans_axis &&
        (k == parser::NodeKind::Ref || k == parser::NodeKind::RangeOp || k == parser::NodeKind::SpillRef ||
         k == parser::NodeKind::StructuredRef || k == parser::NodeKind::Call)) {
      // A Call (OFFSET / CHOOSE / IF after LET passthrough), a spill and a table
      // reference are expanded the same way as a literal `RangeOp` argument,
      // keeping their row/col shape.
      ASSIGN_OR_RETURN_WITH(auto resolved, resolve_range_arg(arg_node, arena, registry, ctx), Value::error);
      auto& rr = resolved;
      a.rows = rr.rows;
      a.cols = rr.cols;
      a.cells = std::move(rr.cells);
    } else if (k == parser::NodeKind::ArrayLiteral) {
      Value err = Value::blank();
      if (!resolve_error_free_range(arg_node, arena, registry, ctx, &a.cells, &a.rows, &a.cols, &err)) {
        return err;
      }
    } else {
      // Operators broadcast cellwise, so `(A:A="k2")*B:B` stays a tail array
      // and is never expanded to the declared size. Any other argument is the
      // value or the array it evaluates to; an error is one error cell.
      Shaped shaped;
      if (k == parser::NodeKind::IntersectOp) {
        // An overlap spanning a whole column or row is read whole too, not as its first cell.
        const Value ref = eval_node_ref(arg_node, arena, registry, ctx);
        shaped = ref.is_ref() ? deref_shaped(ref, arena, registry, ctx, ReadCount::kCounted) : Shaped{ref, nullptr};
      } else {
        shaped = eval_node_shaped(arg_node, arena, registry, ctx);
      }
      if (shaped.tail_array != nullptr) {
        a.rows = shaped.tail_array->rows;
        a.cols = shaped.tail_array->cols;
        a.tail = shaped.tail_array;
      } else if (shaped.value.is_array()) {
        const ArrayValue* arr = shaped.value.as_array();
        a.rows = arr->rows;
        a.cols = arr->cols;
        a.cells.assign(arr->cells, arr->cells + static_cast<std::size_t>(arr->rows) * arr->cols);
      } else {
        a.rows = 1U;
        a.cols = 1U;
        a.cells.push_back(shaped.value);
      }
    }
    all_args.push_back(std::move(a));
  }

  // Scan for errors in canonical Excel order: for each argument
  // (left-to-right), walk its cells in row-major order. The first
  // error encountered wins. This runs before the numeric accumulation
  // so the returned code matches Excel's leftmost-wins rule even if a
  // later numeric overflow would otherwise upstage it. A whole-row
  // argument interleaves each row's head with that row's repeated tail.
  for (ArgArray& a : all_args) {
    for (Value& v : a.cells) {
      v = nested_stand_in(NestedElement::kOpaque, v);
      if (v.is_error()) {
        return v;
      }
    }
    if (a.tail != nullptr) {
      const Value err = first_tail_error(*a.tail);
      if (err.is_error()) {
        return err;
      }
    }
  }

  // Shape check: all arrays must share the reference shape taken from
  // the first argument. Scalars (1x1) ride on this rule too — any
  // mismatch (e.g. 1x1 vs 3x1) is `#VALUE!`.
  const std::uint32_t ref_rows = all_args.front().rows;
  const std::uint32_t ref_cols = all_args.front().cols;
  for (std::size_t i = 1; i < all_args.size(); ++i) {
    if (all_args[i].rows != ref_rows || all_args[i].cols != ref_cols) {
      return Value::error(ErrorCode::Value);
    }
  }

  // Dense extent of the sum: rows [0, head_rows) and columns [0, head_cols)
  // are walked cell by cell. Past a whole column's head the remaining rows
  // repeat one row product; past a whole row's head the remaining columns
  // repeat one column product.
  std::uint32_t head_rows = 0;
  std::uint32_t head_cols = 0;
  bool any_tail = false;
  for (const ArgArray& a : all_args) {
    if (a.tail == nullptr) {
      continue;
    }
    any_tail = true;
    if (a.tail->axis == TailAxis::kRows) {
      head_rows = std::max(head_rows, a.tail->head);
      head_cols = ref_cols;
    } else {
      head_cols = std::max(head_cols, a.tail->head);
      head_rows = ref_rows;
    }
  }
  for (const ArgArray& a : all_args) {
    // A dense argument spans the declared size, so it extends the walk.
    if (!any_tail || a.tail == nullptr) {
      head_rows = ref_rows;
      head_cols = ref_cols;
    }
  }
  head_rows = std::min(head_rows, ref_rows);
  head_cols = std::min(head_cols, ref_cols);

  const auto product_at = [&all_args](std::uint32_t r, std::uint32_t c) {
    // The first factor is taken as is; each further multiply flushes a subnormal product.
    double product = 1.0;
    bool first = true;
    for (const ArgArray& a : all_args) {
      const Value& v =
          a.tail != nullptr ? tail_array_at(*a.tail, r, c) : a.cells[static_cast<std::size_t>(r) * a.cols + c];
      product = first ? sumproduct_coerce(v) : flush_subnormal(product * sumproduct_coerce(v));
      first = false;
    }
    return product;
  };

  // Element-wise product accumulated into total in row-major order. Tail
  // rows are added one by one rather than as product x count: the
  // sequential sum is what Excel produces for fractional tails.
  double total = 0.0;
  for (std::uint32_t r = 0; r < head_rows; ++r) {
    for (std::uint32_t c = 0; c < head_cols; ++c) {
      total += product_at(r, c);
    }
    if (head_cols < ref_cols) {
      const double column_product = product_at(r, head_cols);
      for (std::uint32_t c = head_cols; column_product != 0.0 && c < ref_cols; ++c) {
        total += column_product;
      }
    }
  }
  if (head_rows < ref_rows) {
    std::vector<double> tail_products;
    tail_products.reserve(ref_cols);
    for (std::uint32_t c = 0; c < ref_cols; ++c) {
      tail_products.push_back(product_at(ref_rows - 1U, c));
    }
    // Zero products, which blank cells give, leave the sum as it is.
    tail_products.erase(std::remove(tail_products.begin(), tail_products.end(), 0.0), tail_products.end());
    for (std::uint32_t r = head_rows; !tail_products.empty() && r < ref_rows; ++r) {
      for (const double p : tail_products) {
        total += p;
      }
    }
  }
  return finalize_arithmetic(total);
}

Value eval_transpose_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                          const EvalContext& ctx) {
  if (call.as_call_arity() != 1U) {
    return Value::error(ErrorCode::Value);
  }
  const parser::AstNode& arg = call.as_call_arg(0);

  // ArrayLiteral arg: materialise cells one-by-one preserving error cells
  // verbatim. The `resolve_error_free_range` helper shared with SUMPRODUCT
  // short-circuits on the first error to match SUMPRODUCT semantics, but
  // TRANSPOSE must keep error cells in place — Mac Excel returns
  // `=TRANSPOSE({1,#N/A;2,3})` as an array containing #N/A at the
  // corresponding transposed position.
  if (arg.kind() == parser::NodeKind::ArrayLiteral) {
    ASSIGN_OR_RETURN_WITH(auto resolved, resolve_range_arg(arg, arena, registry, ctx), Value::error);
    const RangeResult& values = resolved;
    const std::uint32_t in_rows = values.rows;
    const std::uint32_t in_cols = values.cols;
    const std::uint32_t out_rows = in_cols;
    const std::uint32_t out_cols = in_rows;
    return build_derived_array_value(out_rows, out_cols, arena, [&](Value* buffer) {
      for (std::uint32_t r = 0; r < in_rows; ++r) {
        for (std::uint32_t c = 0; c < in_cols; ++c) {
          const Value cell = values.cells[static_cast<std::size_t>(r) * in_cols + c];
          // Per-cell error pass-through: errors land at their transposed
          // position rather than short-circuiting the whole call.
          buffer[static_cast<std::size_t>(c) * in_rows + r] = cell;
        }
      }
    });
  }

  // For range-shaped args (Ref / RangeOp / reference-producing calls)
  // route through `eval_node_as_array` so the underlying 2D shape is
  // preserved. For every other arg shape (scalar literals, arithmetic,
  // calls returning scalars), evaluate directly via `eval_node` so a
  // scalar error short-circuits the whole TRANSPOSE — matching the eager
  // dispatcher's `propagate_errors=true` rule that would otherwise apply.
  Value v = Value::blank();
  if (arg.kind() == parser::NodeKind::Ref || arg.kind() == parser::NodeKind::RangeOp ||
      arg.kind() == parser::NodeKind::SpillRef || is_range_producing_call(arg)) {
    v = eval_node_as_array(arg, arena, registry, ctx);
  } else {
    v = eval_node(arg, arena, registry, ctx);
  }
  if (v.is_error()) {
    return v;
  }
  if (!v.is_array()) {
    // Defensive: the contract of `eval_node_as_array` is "Array or Error".
    // Treat any other shape as a 1x1 fall-through so TRANSPOSE remains
    // total over its input domain.
    ArrayValue* arr = array_from_values(1U, 1U, &v, 1U, arena);
    if (arr == nullptr) {
      return Value::error(ErrorCode::Num);
    }
    return Value::array(arr);
  }
  const ArrayValue* src = v.as_array();
  const std::uint32_t out_rows = src->cols;
  const std::uint32_t out_cols = src->rows;
  return build_derived_array_value(out_rows, out_cols, arena, [&](Value* buffer) {
    // Row-major fill: dst[c * src->rows + r] = src[r * src->cols + c]. The
    // scalar 1x1 case is degenerate (both dimensions are 1) so the loop runs
    // once and yields the same single cell back, consistent with Mac Excel.
    //
    // This is the copy that lands a worksheet cell in a derived array, so it
    // is where a blank's provenance changes: a blank read out of a range is
    // excluded from COUNTA, and a blank owned by a value array is an occupied
    // array cell (`BlankGridProjection`). Without the promotion
    // `COUNTA(TRANSPOSE(A1:D1))` and `COUNTA(FILTER(A1:D1, ...))` disagree
    // about the same empty source range. The call is idempotent and a no-op
    // for every non-blank cell.
    for (std::uint32_t r = 0; r < src->rows; ++r) {
      for (std::uint32_t c = 0; c < src->cols; ++c) {
        buffer[static_cast<std::size_t>(c) * src->rows + r] =
            src->cells[static_cast<std::size_t>(r) * src->cols + c].promote_reference_blank_to_value_array();
      }
    }
  });
}

}  // namespace eval
}  // namespace formulon
