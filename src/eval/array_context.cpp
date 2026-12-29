//
// Array-context evaluation seam: `eval_node_as_array` and the cellwise binary
// broadcaster. See `eval/array_context.h`.

#include "eval/array_context.h"

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <vector>

#include "eval/array_alloc.h"
#include "eval/defined_name_resolve.h"
#include "eval/eval_context.h"
#include "eval/group_element.h"
#include "eval/lazy_impls.h"
#include "eval/lift_form.h"
#include "eval/range_args.h"
#include "eval/range_resolvers.h"
#include "eval/scalar_args.h"
#include "eval/scalar_ops.h"
#include "eval/tree_walker/broadcast.h"
#include "parser/ast.h"
#include "sheet.h"
#include "utils/arena.h"
#include "utils/error.h"
#include "utils/status_macros.h"
#include "value.h"

namespace formulon {
namespace eval {
namespace detail {

// Builds a freshly arena-allocated `ArrayValue` from a flat row-major cell
// vector and shape. The cells are copied into a fresh arena buffer so the
// caller's vector can go out of scope safely; both the buffer and the
// `ArrayValue` header live in `arena` for the same lifetime contract as
// `Value::Text`. Returns `nullptr` when the shape is rejected or the arena
// is exhausted; every caller maps that to `#NUM!`.
const ArrayValue* make_array_value(Arena& arena, std::uint32_t rows, std::uint32_t cols,
                                   const std::vector<Value>& cells) {
  return array_from_values(rows, cols, cells.data(), cells.size(), arena);
}

// `Value::array(nullptr)` is not a legal value, so every `make_array_value`
// call site funnels its result through this guard rather than repeating the
// null check.
Value array_value_or_num_error(const ArrayValue* arr) {
  return arr == nullptr ? Value::error(ErrorCode::Num) : Value::array(arr);
}

// True for a call returning a reference, whose cells `resolve_range_arg`
// reads as a flat row-major rectangle.
bool is_range_producing_call(const parser::AstNode& call_node) {
  return call_node.kind() == parser::NodeKind::Call && evaluates_to_reference(call_node);
}

}  // namespace detail

namespace {
using detail::array_value_or_num_error;
using detail::is_range_producing_call;
using detail::make_array_value;

// Who reads `node` in array context: a function's array parameter takes an
// INDEX-selected group array whole; an operator's operand takes its top-left
// value, as the walker's operators do; a delimiter list reads an empty whole
// column or row as blank cells.
enum class ArrayReader : std::uint8_t { kParameter, kOperand, kDelimiters };

// `*form` (when non-null) reports what `node` gave before it was read as an array.
Value eval_as_array(const parser::AstNode& node, Arena& arena, const FunctionRegistry& registry, const EvalContext& ctx,
                    ArrayReader reader, ArrayArgForm* form = nullptr);

// The node to read `node` as when a name or an evaluated reference stands for a whole column or row that the call
// reads beside another one: read as the written `A:A` is, it takes the length they share. Otherwise nullptr.
const parser::AstNode* shared_axis_reference(const parser::AstNode& node, Arena& arena, const EvalContext& ctx) {
  if (node.kind() != parser::NodeKind::NameRef && !parser::is_self_book_name_ref(node) && !is_literal_reference(node)) {
    return nullptr;
  }
  const WholeAxisExtent shared = ctx.shared_whole_axis_extent();
  std::uint32_t rows = 0;
  std::uint32_t cols = 0;
  if (!shared.any() || !static_reference_shape(node, ctx, &rows, &cols)) {
    return nullptr;
  }
  const bool shares = (rows == Sheet::kMaxRows && shared.rows != 0U) || (cols == Sheet::kMaxCols && shared.cols != 0U);
  return shares ? &whole_axis_reference_node(node, arena, ctx) : nullptr;
}

// `eval_binop_array_ctx`, reporting in `*form` (when non-null) the widest form of its operands.
Value binop_as_array(const parser::AstNode& node, Arena& arena, const FunctionRegistry& registry,
                     const EvalContext& ctx, ArrayArgForm* form);
}  // namespace

Value eval_node_as_array(const parser::AstNode& node, Arena& arena, const FunctionRegistry& registry,
                         const EvalContext& ctx, ArrayArgForm* form) {
  return eval_as_array(node, arena, registry, ctx, ArrayReader::kParameter, form);
}

Value eval_delimiters_as_array(const parser::AstNode& node, Arena& arena, const FunctionRegistry& registry,
                               const EvalContext& ctx) {
  return eval_as_array(node, arena, registry, ctx, ArrayReader::kDelimiters);
}

namespace {

Value eval_as_array(const parser::AstNode& node, Arena& arena, const FunctionRegistry& registry, const EvalContext& ctx,
                    ArrayReader reader, ArrayArgForm* form) {
  const parser::AstNode* const shared_axis = shared_axis_reference(node, arena, ctx);
  const parser::AstNode& target = shared_axis != nullptr ? *shared_axis : node;
  const parser::NodeKind k = target.kind();

  // BinaryOp -> recurse into the cellwise broadcaster.
  if (k == parser::NodeKind::BinaryOp) {
    return binop_as_array(target, arena, registry, ctx, form);
  }

  // UnaryOp -> evaluate operand as array, then apply cellwise.
  if (k == parser::NodeKind::UnaryOp) {
    ArrayArgForm inner_form = ArrayArgForm::kScalar;
    const Value inner =
        eval_as_array(target.as_unary_operand(), arena, registry, ctx, ArrayReader::kOperand, &inner_form);
    if (inner.is_error()) {
      return inner;
    }
    // `eval_node_as_array` is contracted to return either an Array or a
    // scalar Error; any other shape would be a bug in this seam.
    if (!inner.is_array()) {
      return Value::error(ErrorCode::Value);
    }
    const ArrayValue* in_arr = inner.as_array();
    note_operator_lift(inner_form != ArrayArgForm::kScalar, target.as_unary_operand(), nullptr, ctx);
    if (form != nullptr) {
      *form = inner_form;
    }
    const parser::UnaryOp op = target.as_unary_op();
    return map_array_with(*in_arr, [op](const Value& cell) { return apply_unary(op, lifted_cell_value(cell)); }, arena);
  }

  // Range-shaped AST: Ref / SpillRef / RangeOp / one of the reference-producing Calls.
  // `resolve_range_arg` already knows how to expand each of these into a
  // flat row-major vector + shape, so reuse it to keep the expansion path
  // identical to the conditional-aggregator and lookup families. An
  // ArrayLiteral keeps its per-cell errors instead of short-circuiting.
  if (k == parser::NodeKind::Ref || k == parser::NodeKind::SpillRef || k == parser::NodeKind::RangeOp ||
      is_range_producing_call(target) || k == parser::NodeKind::ArrayLiteral || shared_axis != nullptr) {
    ASSIGN_OR_RETURN_WITH(auto resolved, resolve_range_arg(target, arena, registry, ctx), Value::error);
    auto& rr = resolved;
    if (form != nullptr) {
      *form = k == parser::NodeKind::ArrayLiteral || rr.value_array || rr.grid ? ArrayArgForm::kArray
                                                                               : ArrayArgForm::kReference;
    }
    if (rr.cells.empty() && reader == ArrayReader::kDelimiters) {
      // An empty whole column or row was walked to no cell: one blank line stands for its declared size.
      std::uint32_t rows = rr.declared_rows;
      std::uint32_t cols = rr.declared_cols;
      (void)static_reference_shape(target, ctx, &rows, &cols);
      rr.rows = rows == Sheet::kMaxRows ? 1U : rows;
      rr.cols = cols == Sheet::kMaxCols ? 1U : cols;
      rr.cells.assign(static_cast<std::size_t>(rr.rows) * rr.cols,
                      Value::blank(BlankGridProjection::kReferenceGridZero));
    }
    return array_value_or_num_error(make_array_value(arena, rr.rows, rr.cols, rr.cells));
  }

  // Scalar fallback. Evaluate normally, then wrap into a 1x1 array. Errors
  // stay scalar so they can short-circuit the broadcaster in the caller.
  // A pre-existing Array (some future array-producing builtin) is forwarded
  // unchanged so eval_node_as_array remains idempotent on its outputs.
  Value v = eval_node(target, arena, registry, ctx);
  v = reader == ArrayReader::kOperand ? read_one_value(v) : v.without_array_selected();
  if (v.is_error()) {
    return v;
  }
  if (v.is_array()) {
    if (form != nullptr) {
      *form = ArrayArgForm::kArray;
    }
    return v;
  }
  ArrayValue* out = array_from_values(1U, 1U, &v, 1U, arena);
  if (out == nullptr) {
    return Value::error(ErrorCode::Num);
  }
  if (form != nullptr) {
    *form = ArrayArgForm::kScalar;
  }
  return Value::array(out);
}

Value binop_as_array(const parser::AstNode& node, Arena& arena, const FunctionRegistry& registry,
                     const EvalContext& ctx, ArrayArgForm* form) {
  // Folded left to right; the left-most error wins between scalars, and a
  // scalar error against an array is broadcast error per position.
  ArrayArgForm lhs_form = ArrayArgForm::kScalar;
  Value lhs = eval_as_array(node.as_binary_operand(0), arena, registry, ctx, ArrayReader::kOperand, &lhs_form);
  for (std::uint32_t i = 1; i < node.as_binary_arity(); ++i) {
    ArrayArgForm rhs_form = ArrayArgForm::kScalar;
    const Value rhs = eval_as_array(node.as_binary_operand(i), arena, registry, ctx, ArrayReader::kOperand, &rhs_form);
    if (lhs.is_error() && !rhs.is_array()) {
      return lhs;
    }
    if (rhs.is_error() && !lhs.is_array()) {
      return rhs;
    }
    // Both operands are guaranteed Array post the array-context contract.
    // Delegate to the single Excel-broadcasting implementation shared with the
    // top-level BinaryOp dispatch (`tree_walker/broadcast.cpp`), which handles
    // size-1 broadcast, the outer product, RxC/Rx1/1xC combinations, and #N/A
    // padding for mismatched non-1 axes.
    // A scalar operand read as a 1x1 array is no array operand.
    note_operator_lift(
        (lhs.is_array() && lhs_form != ArrayArgForm::kScalar) || (rhs.is_array() && rhs_form != ArrayArgForm::kScalar),
        node.as_binary_operand(i), i == 1U ? &node.as_binary_operand(0) : nullptr, ctx);
    lhs = broadcast_binop(node.as_binary_op(i - 1U), lhs, rhs, arena);
    lhs_form = std::max(lhs_form, rhs_form);
  }
  if (form != nullptr) {
    *form = lhs_form;
  }
  return lhs;
}

}  // namespace

Value eval_binop_array_ctx(const parser::AstNode& node, Arena& arena, const FunctionRegistry& registry,
                           const EvalContext& ctx) {
  return binop_as_array(node, arena, registry, ctx, nullptr);
}

}  // namespace eval
}  // namespace formulon
