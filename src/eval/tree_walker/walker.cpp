//
// Recursive node visitor for the tree-walk evaluator. Holds the `eval_node`
// switch (declared with external linkage in `eval/lazy_impls.h` so lazy-impl
// TUs can recurse back into it). The public `evaluate()` overloads live in
// `tree_walker/evaluate_top.cpp`, the bare-range spill positions in
// `tree_walker/spill_position.cpp`.
//
// The function-call dispatch path (`dispatch_call`, range-argument
// expansion) lives in `tree_walker/dispatch.cpp`, the host-function call
// path in `tree_walker/host_dispatch.cpp`, the runtime lambda
// invocation (`invoke_lambda`) in `tree_walker/lambda_invoke.cpp`; the
// array-broadcasting helpers (`broadcast_binop`, `broadcast_unary`,
// `apply_binop_per_cell`) live in `tree_walker/broadcast.cpp`. The
// TUs split the original monolithic `tree_walker.cpp` while
// preserving file-local helpers and the existing `formulon::eval`
// namespace shape (anonymous helpers are local to each TU).
//
// See `tree_walker.h` for the public contract.

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <optional>
#include <string_view>

#include "eval/array_alloc.h"
#include "eval/coerce.h"
#include "eval/declared_rect.h"
#include "eval/defined_name_resolve.h"
#include "eval/dynamic_array/anchor.h"
#include "eval/error_origin.h"
#include "eval/eval_context.h"
#include "eval/external_ref.h"
#include "eval/function_registry.h"
#include "eval/implicit_intersection.h"
#include "eval/lambda_value.h"
#include "eval/lazy_impls.h"
#include "eval/lift_form.h"
#include "eval/name_env.h"
#include "eval/range_resolvers.h"
#include "eval/reference/deref.h"
#include "eval/reference/ops.h"
#include "eval/reference/ref_value.h"
#include "eval/spill_anchor.h"
#include "eval/structured_ref_project.h"
#include "eval/tree_walker.h"
#include "eval/tree_walker/broadcast.h"
#include "eval/tree_walker/depth_guard.h"
#include "eval/tree_walker/dispatch.h"
#include "eval/tree_walker/walker_internal.h"
#include "eval/tree_walker_lazy_table.h"
#include "parser/ast.h"
#include "utils/arena.h"
#include "utils/cancellation_snap.h"
#include "value.h"

namespace formulon {
namespace eval {
// Public entry point declared in `eval/tree_walker.h`. Routes through
// the lazy-table seam; the actual array is owned by
// `tree_walker_lazy_table.cpp`.
const char* const* lazy_form_names() {
  return lazy_table_names();
}

namespace {

// True when the unqualified, unbound `name` is no defined name but a function this host knows: that function as a
// value (`=TYPE(SUM)`).
bool names_builtin_value(std::string_view name, const FunctionRegistry& registry, const EvalContext& ctx) {
  return find_defined_name(ctx, name) == nullptr &&
         (lookup_on_current_host(registry, name) != nullptr || find_lazy_impl(strip_future_prefix(name)) != nullptr);
}

// Everything `eval_node_shaped` does not carry at declared size: the node
// kinds whose value is never a whole column / row.
Value eval_node_plain(const parser::AstNode& node, Arena& arena, const FunctionRegistry& registry,
                      const EvalContext& ctx) {
  switch (node.kind()) {
    case parser::NodeKind::Literal:
      return node.as_literal();

    case parser::NodeKind::ErrorLiteral:
      return Value::error(node.as_error_literal());

    case parser::NodeKind::ErrorPlaceholder:
      // Panic-mode skipped this subtree at parse time; we cannot do better
      // than #NAME? since the original tokens are unavailable.
      return Value::error(ErrorCode::Name);

    case parser::NodeKind::SpillRef: {
      // Excel's `=A1#` operator: yields the entire spill region anchored at
      // the referenced cell as a `Value::Array`. Resolution rules:
      //   * Unbound context (no current sheet)             -> #NAME?
      //   * Qualified anchor with no workbook bound        -> #REF!
      //   * Qualified anchor with missing target sheet     -> #REF!
      //   * Anchor row/col >= Sheet::kMax{Rows,Cols}       -> #REF!
      //   * Neither a spill region nor a formula anchored  -> #REF!
      //   * Computed anchor that names no single cell      -> #REF!
      //
      // The returned ArrayValue header lives in the eval `arena`; its cells
      // buffer holds shallow copies of the SpillRegion's `Value`s. Text
      // payloads point into `SpillRegion::owned_strings`, which lives on
      // Sheet and outlives any single evaluation arena (zero-copy reuse).
      std::string_view anchor_sheet;
      std::uint32_t anchor_row = 0;
      std::uint32_t anchor_col = 0;
      Value unresolved = Value::blank();
      if (!resolve_spill_anchor_node(node, arena, registry, ctx, &anchor_sheet, &anchor_row, &anchor_col,
                                     &unresolved)) {
        return unresolved;
      }
      ErrorCode spill_err = ErrorCode::Ref;
      ArrayValue* arr = project_spill_at_anchor(anchor_sheet, anchor_row, anchor_col, arena, registry, ctx, &spill_err);
      if (arr == nullptr) {
        return Value::error(spill_err);
      }
      // A one-cell region is a one-cell reference: it reads as that cell's value, as `Ref` does.
      if (arr->rows == 1U && arr->cols == 1U) {
        return arr->cells[0];
      }
      return Value::array(arr);
    }

    case parser::NodeKind::Ref3D:
      // A 3-D reference (`Sheet2:Sheet3!A1`) denotes one cell across a span
      // of sheets — a range shape. Read as a value, Excel answers `#REF!`
      // whether or not the endpoint sheets exist. Range-aware aggregators
      // intercept this node in `dispatch_call` before reaching here, and
      // `IF` / `CHOOSE` turn a selected 3-D arm into `#VALUE!` themselves.
      // Inside grouping parentheses it is no reference, and reads `#NAME?`.
      return Value::error(is_grouped_ref3d(node) ? ErrorCode::Name : ErrorCode::Ref);

    case parser::NodeKind::StructuredRef: {
      // Resolve the table reference (`Table[Col]`, `Table[#All]`, ...) to
      // a concrete rectangle and read it through the shared projection.
      return project_structured_ref(node.as_structured_ref_table(), node.as_structured_ref_column(), arena, registry,
                                    ctx);
    }

    case parser::NodeKind::Lambda: {
      // Build a runtime closure capturing the current name environment so a
      // body using outer LET-bound names (e.g. `LET(y, 100, LAMBDA(x, x+y))`)
      // sees `y` at call time even though the LET frame has gone out of
      // lexical scope. Param string_views are re-copied into the eval arena
      // even though the parser-arena view they reference also outlives the
      // value: the copy keeps the lifetime story uniform with the rest of
      // the LambdaValue payload.
      auto* lv = arena.create<LambdaValue>();
      if (lv == nullptr) {
        return Value::error(ErrorCode::Num);
      }
      const std::uint32_t n = node.as_lambda_param_count();
      std::string_view* params = nullptr;
      if (n > 0) {
        params = arena.create_array<std::string_view>(n);
        if (params == nullptr) {
          return Value::error(ErrorCode::Num);
        }
        for (std::uint32_t i = 0; i < n; ++i) {
          params[i] = node.as_lambda_param(i);
        }
      }
      lv->params = params;
      lv->param_count = n;
      lv->optional_count = node.as_lambda_optional_count();
      lv->body = &node.as_lambda_body();
      lv->name_scope_sheet = ctx.name_scope_sheet();
      // Copy the caller's NameEnv into the arena: the live `NameEnv` value at
      // `ctx.name_env()` typically lives on a parent eval_node frame that
      // disappears once that frame returns, but every `Binding*` it points
      // at is arena-allocated and survives. Cloning the small wrapper struct
      // into the arena keeps the closure's reach into the binding chain
      // valid for the lifetime of the LambdaValue.
      if (const NameEnv* parent = ctx.name_env(); parent != nullptr) {
        auto* env_copy = arena.create<NameEnv>();
        if (env_copy == nullptr) {
          return Value::error(ErrorCode::Num);
        }
        *env_copy = *parent;
        lv->captured_env = env_copy;
      } else {
        lv->captured_env = nullptr;
      }
      return Value::lambda(lv);
    }

    case parser::NodeKind::LambdaCall: {
      // The host table supplies the callable for an external-book name.
      if (parser::is_external_name_call(node)) {
        return dispatch_external_name_call(node, arena, registry, ctx);
      }
      const parser::AstNode& callee_node = node.as_lambda_call_callee();
      // Calling a reference (`A1(1)`, `Sheet1!LOG10(100)`, `(A1:A2)(1)`) is
      // #REF! in Excel, whatever the cells hold.
      if (is_reference_shape(callee_node)) {
        return Value::error(ErrorCode::Ref);
      }
      // A built-in's own bare name as the callee (`(SUM)(1)`, which entry refuses) is #NAME? when a file carries it.
      if (callee_node.kind() == parser::NodeKind::NameRef && callee_node.as_name_sheet().empty() &&
          (ctx.name_env() == nullptr || ctx.name_env()->lookup(callee_node.as_name()) == nullptr) &&
          names_builtin_value(callee_node.as_name(), registry, ctx)) {
        return Value::error(ErrorCode::Name);
      }
      // The callee is judged before any argument: an error propagates, a
      // reference or a boolean is #REF!, an array is #VALUE! per element.
      const std::uint32_t mark = error_handle_mark();
      const Value callee = eval_node_ref(callee_node, arena, registry, ctx);
      if (callee.is_error()) {
        enter_error_handles(mark, &callee_node, /*overwrite=*/false);
        return callee;
      }
      return apply_callee(callee, node.as_lambda_call_arity(), node.as_lambda_call_args(), arena, registry, ctx);
    }

    case parser::NodeKind::ArrayLiteral: {
      // A brace literal is a first-class dynamic array in modern Excel, so
      // the tree walker can spill it, broadcast it through an operator, and
      // let `@` reduce it through the common implicit-intersection path.
      const std::uint32_t rows = node.as_array_rows();
      const std::uint32_t cols = node.as_array_cols();
      Value* cells = nullptr;
      ArrayValue* array = allocate_derived_array_value(rows, cols, arena, cells);
      if (array == nullptr) {
        return Value::error(ErrorCode::Num);
      }
      for (std::uint32_t row = 0; row < rows; ++row) {
        for (std::uint32_t col = 0; col < cols; ++col) {
          cells[static_cast<std::size_t>(row) * cols + col] =
              eval_node(node.as_array_element(row, col), arena, registry, ctx);
        }
      }
      return Value::array(array);
    }

    // -- Unsupported range-producing operator ------------------------------
    case parser::NodeKind::UnionOp:
      return Value::error(ErrorCode::Value);

    default:
      break;
  }
  return Value::error(ErrorCode::Value);
}

// The rectangle from `top_left` to `bottom_right`; a one-cell rectangle reads as that cell.
Value read_rectangle(const parser::Reference& top_left, const parser::Reference& bottom_right, Arena& arena,
                     const FunctionRegistry& registry, const EvalContext& ctx) {
  if (top_left.row == bottom_right.row && top_left.col == bottom_right.col) {
    return ctx.resolve_ref(top_left, arena, registry);
  }
  return materialize_rectangle(top_left, bottom_right, arena, registry, ctx);
}

// A `:` whose endpoint is a reference-returning call (`A1:INDEX(...)`,
// `A1:OFFSET(...)`) names its rectangle only once resolved; the union then
// spills like any bounded range.
Value eval_range_of_calls(const parser::AstNode& range, Arena& arena, const FunctionRegistry& registry,
                          const EvalContext& ctx) {
  ErrorCode err = ErrorCode::Value;
  parser::Reference top_left{};
  parser::Reference bottom_right{};
  if (!resolve_range_endpoints(range, arena, registry, ctx, &top_left.sheet, &top_left.row, &top_left.col,
                               &bottom_right.row, &bottom_right.col, &err)) {
    return Value::error(err);
  }
  bottom_right.sheet = top_left.sheet;
  return read_rectangle(top_left, bottom_right, arena, registry, ctx);
}

}  // namespace

// First element of a shaped result, read without expanding it.
Value first_element(const Shaped& s) {
  if (s.tail_array != nullptr) {
    return tail_array_at(*s.tail_array, 0U, 0U);
  }
  return implicit_intersect_value(s.value);
}

namespace {

// Operand of a broadcast binary op at output cell (r, c), coerced to a
// number; empty when the operand cannot supply that cell or is not numeric.
std::optional<double> broadcast_operand_number(const ArrayView& view, std::uint32_t r, std::uint32_t c) {
  const Value* cell = broadcast_cell(view, r, c);
  if (cell == nullptr) {
    return std::nullopt;
  }
  const auto n = coerce_to_number(*cell);
  return n ? std::optional<double>(n.value()) : std::nullopt;
}

// The `+` / `-` result `out` with the cancellation snap applied to each
// numeric cell, the repeated tail of a whole column or row included.
Shaped snap_result(const Shaped& out, const Shaped& lhs, const Shaped& rhs, Arena& arena) {
  Value l_slot = Value::blank();
  Value r_slot = Value::blank();
  const ArrayView la = as_array_view(lhs, &l_slot);
  const ArrayView ra = as_array_view(rhs, &r_slot);
  const auto snapped = [&](const Value& v, std::uint32_t r, std::uint32_t c) {
    if (!v.is_number()) {
      return v;
    }
    const std::optional<double> a = broadcast_operand_number(la, r, c);
    const std::optional<double> b = broadcast_operand_number(ra, r, c);
    return a && b ? Value::number(snap_cancellation(*a, v.as_number())) : v;
  };
  if (out.tail_array != nullptr) {
    const TailArray& ta = *out.tail_array;
    const bool by_rows = ta.axis == TailAxis::kRows;
    const std::uint32_t head_rows = by_rows ? ta.head : ta.rows;
    const std::uint32_t head_cols = by_rows ? ta.cols : ta.head;
    const std::size_t count = static_cast<std::size_t>(head_rows) * head_cols;
    const std::uint32_t tail_len = by_rows ? ta.cols : ta.rows;
    Value* cells = count == 0U ? nullptr : arena.create_array<Value>(count);
    Value* tail = arena.create_array<Value>(tail_len);
    if ((count != 0U && cells == nullptr) || tail == nullptr) {
      return out;
    }
    for (std::uint32_t r = 0; r < head_rows; ++r) {
      for (std::uint32_t c = 0; c < head_cols; ++c) {
        const std::size_t i = static_cast<std::size_t>(r) * head_cols + c;
        cells[i] = snapped(ta.cells[i], r, c);
      }
    }
    for (std::uint32_t k = 0; k < tail_len; ++k) {
      tail[k] = by_rows ? snapped(ta.tail[k], ta.head, k) : snapped(ta.tail[k], k, ta.head);
    }
    const TailArray* made = make_tail_array(arena, ta.rows, ta.cols, ta.head, ta.axis, cells, tail, ta.from_reference);
    return made != nullptr ? Shaped{Value::blank(), made} : out;
  }
  if (!out.value.is_array()) {
    return Shaped{snapped(out.value, 0U, 0U), nullptr};
  }
  const ArrayValue* src = out.value.as_array();
  Value* cells = nullptr;
  ArrayValue* made = allocate_derived_array_value(src->rows, src->cols, arena, cells);
  if (made == nullptr) {
    return out;
  }
  for (std::uint32_t r = 0; r < src->rows; ++r) {
    for (std::uint32_t c = 0; c < src->cols; ++c) {
      const std::size_t i = static_cast<std::size_t>(r) * src->cols + c;
      cells[i] = snapped(src->cells[i], r, c);
    }
  }
  return Shaped{Value::array(made), nullptr};
}

// A left operand that already decides the result (an error, or text an
// arithmetic operator cannot coerce) wins whatever the right operand holds,
// so the right operand's evaluation leaves the left error's origin in place.
Shaped eval_operand_after_left_error(const parser::AstNode& operand, Arena& arena, const FunctionRegistry& registry,
                                     const EvalContext& ctx) {
  const ErrorOriginSnapshot left_origin = snapshot_error_origin();
  Shaped rhs = eval_node_shaped(operand, arena, registry, ctx);
  restore_error_origin(left_origin);
  return rhs;
}

// A binary operator chain, folded left to right. `snap_cancellation_result`
// applies Excel's near-zero cancellation snap to the last `+` / `-` result,
// cell by cell when it is an array.
Shaped eval_binary_op(const parser::AstNode& node, Arena& arena, const FunctionRegistry& registry,
                      const EvalContext& ctx, bool snap_cancellation_result) {
  // Left-most failure wins between scalars: a left error, or a left operand
  // an arithmetic operator cannot coerce (`"x"+1/0` is #VALUE!). A scalar
  // error against an array operand fills every position of the broadcast
  // instead (`ROWS(1/0+{1;2;3})` is 3).
  Shaped lhs = eval_node_shaped(node.as_binary_operand(0), arena, registry, ctx);
  lhs.value = read_one_value(lhs.value);
  const std::uint32_t arity = node.as_binary_arity();
  for (std::uint32_t i = 1; i < arity; ++i) {
    const bool lhs_array = lhs.tail_array != nullptr || lhs.value.is_array();
    const bool lhs_fails =
        !lhs_array && (lhs.value.is_error() || (lhs.value.is_text() && is_arithmetic_op(node.as_binary_op(i - 1U)) &&
                                                !coerce_to_number(lhs.value)));
    Shaped rhs = lhs_fails ? eval_operand_after_left_error(node.as_binary_operand(i), arena, registry, ctx)
                           : eval_node_shaped(node.as_binary_operand(i), arena, registry, ctx);
    rhs.value = read_one_value(rhs.value);
    const bool rhs_array = rhs.tail_array != nullptr || rhs.value.is_array();
    note_operator_lift(lhs_array || rhs_array, node.as_binary_operand(i),
                       i == 1U ? &node.as_binary_operand(0) : nullptr, ctx);
    const std::uint8_t binop = static_cast<std::uint8_t>(static_cast<std::uint8_t>(node.as_binary_op(i - 1U)) + 1U);
    if (!rhs_array && lhs.tail_array == nullptr && lhs.value.is_error()) {
      stamp_received_operator(binop);
      lhs.value = stamp_error_operator(lhs.value, binop);
      return lhs;
    }
    if (!lhs_array && rhs.tail_array == nullptr && rhs.value.is_error() && !lhs_fails) {
      stamp_received_operator(binop);
      Shaped out = rhs;
      out.value = stamp_error_operator(out.value, binop);
      return out;
    }
    // Cellwise broadcast when either operand is an array (SpillRef #,
    // TRANSPOSE, SEQUENCE, a whole column / row, ...); two scalars take
    // the per-cell fast path.
    Shaped out = broadcast_binop(node.as_binary_op(i - 1U), lhs, rhs, arena);
    if (lhs_array || rhs_array) {
      stamp_received_operator(binop);
      out.value = stamp_array_errors(
          out.value, [binop](const Value& cell) { return stamp_error_operator(cell, binop); }, arena);
    }
    if (snap_cancellation_result && i + 1U == arity) {
      out = snap_result(out, lhs, rhs, arena);
    }
    lhs = out;
  }
  return lhs;
}

}  // namespace

// The value of a formula's root node. An unparenthesised root `+` / `-` is
// the one operator position where Excel snaps a near-zero cancellation to 0.
Shaped eval_root_shaped(const parser::AstNode& node, Arena& arena, const FunctionRegistry& registry,
                        const EvalContext& ctx) {
  if (node.kind() == parser::NodeKind::BinaryOp && node.paren_depth() == 0U &&
      (node.as_binary_op(0) == parser::BinOp::Add || node.as_binary_op(0) == parser::BinOp::Sub)) {
    EvalDepthGuard depth_guard(ctx.eval_depth_counter(), kMaxEvalDepth);
    if (depth_guard.exceeded()) {
      note_unknown_error_origin();
      return Shaped{Value::error(ErrorCode::Calc), nullptr};
    }
    return eval_binary_op(node, arena, registry, ctx, /*snap_cancellation_result=*/true);
  }
  return eval_node_shaped(node, arena, registry, ctx);
}

// Defined with external linkage (declared in `eval/lazy_impls.h`) so the
// per-family lazy-impl TUs can recurse into the evaluator. The scalar
// operator helpers it calls below -- `apply_unary`, `apply_arithmetic`,
// `apply_concat`, `apply_comparison` -- live in `eval/scalar_ops.h` and are
// reachable via ordinary unqualified lookup. `dispatch_call` lives in
// `tree_walker/dispatch.cpp` (`dispatch_external_name_call` in
// `tree_walker/host_dispatch.cpp`), both declared in
// `eval/tree_walker/dispatch.h`; the broadcast helpers live in
// `tree_walker/broadcast.cpp` and are declared in
// `eval/tree_walker/broadcast.h`.
Value eval_node(const parser::AstNode& node, Arena& arena, const FunctionRegistry& registry, const EvalContext& ctx) {
  return densify(eval_node_shaped(node, arena, registry, ctx), arena);
}

namespace {

NameEnv bind_let_names(const parser::AstNode& node, Arena& arena, const FunctionRegistry& registry,
                       const EvalContext& ctx) {
  // Extending the caller's environment adds a head frame and keeps the parent chain.
  NameEnv env;
  if (ctx.name_env() != nullptr) {
    env = *ctx.name_env();
  }
  for (std::uint32_t i = 0; i < node.as_let_binding_count(); ++i) {
    const parser::AstNode& expr = node.as_let_binding_expr(i);
    const EvalContext binding_ctx = ctx.with_name_env(&env);
    const Value v = eval_binding_source(expr, arena, registry, binding_ctx);
    // An alias of a lift element is one too.
    env = lift_element_by_form(expr, binding_ctx) ? env.extend_lift_element(node.as_let_binding_name(i), v, arena)
                                                  : env.extend(node.as_let_binding_name(i), v, arena);
  }
  return env;
}

Shaped eval_node_shaped_body(const parser::AstNode& node, Arena& arena, const FunctionRegistry& registry,
                             const EvalContext& ctx) {
  // Bounds linear cell-chain recursion through `EvalContext::resolve_ref`
  // and any other re-entrant evaluator path. See `kMaxEvalDepth`.
  EvalDepthGuard depth_guard(ctx.eval_depth_counter(), kMaxEvalDepth);
  if (depth_guard.exceeded()) {
    note_unknown_error_origin();
    return Shaped{Value::error(ErrorCode::Calc), nullptr};
  }
  switch (node.kind()) {
    case parser::NodeKind::RangeOp: {
      // Excel 365 dynamic-array semantics: a bare bounded range used in a
      // value context spills. It evaluates to the whole rectangle as a
      // Value::Array, which bubbles up to the cell entry point (committing a
      // spill) or to an enclosing operator's cellwise broadcast, rather than
      // collapsing to a single implicit-intersection cell. Legacy implicit
      // intersection is reached only through the explicit `@` / SINGLE
      // wrapper (the ImplicitIntersection case below), never here.
      //
      // A rectangle spanning a whole grid axis (`A:C`, `1:3`, `A1:A1048576`)
      // is read at its declared size as a `TailArray`; a single-cell
      // (`A1:A1`) range degrades to the scalar.
      //
      // Verified Mac semantics: tests/oracle/cases/implicit_intersection.yaml.
      const auto& lhs = node.as_range_operand(0);
      const auto& rhs = node.as_range_operand(1);
      if (node.as_range_arity() != 2U || lhs.kind() != parser::NodeKind::Ref || rhs.kind() != parser::NodeKind::Ref) {
        return Shaped{eval_range_of_calls(node, arena, registry, ctx), nullptr};
      }
      const auto& lhs_ref = lhs.as_ref();
      const auto& rhs_ref = rhs.as_ref();
      if (has_whole_axis_endpoint(lhs_ref, rhs_ref) || is_full_axis_range(lhs_ref, rhs_ref)) {
        return read_whole_axis(lhs_ref, rhs_ref, arena, registry, ctx);
      }
      const Expected<std::string_view, ErrorCode> sheet =
          merge_sheet_qualifiers(lhs_ref.sheet, rhs_ref.sheet, ctx.workbook(), ctx.current_sheet());
      if (!sheet) {
        return Shaped{Value::error(sheet.error()), nullptr};
      }
      const std::uint32_t r1 = std::min(lhs_ref.row, rhs_ref.row);
      const std::uint32_t r2 = std::max(lhs_ref.row, rhs_ref.row);
      const std::uint32_t c1 = std::min(lhs_ref.col, rhs_ref.col);
      const std::uint32_t c2 = std::max(lhs_ref.col, rhs_ref.col);

      parser::Reference top_left{};
      parser::Reference bottom_right{};
      set_rect_corner_refs(sheet.value(), r1, c1, r2, c2, &top_left, &bottom_right);
      return Shaped{read_rectangle(top_left, bottom_right, arena, registry, ctx), nullptr};
    }

    case parser::NodeKind::ImplicitIntersection: {
      const auto& operand = node.as_implicit_intersection_operand();
      // Implicit intersection on a reference: project the formula cell onto
      // the declared rectangle. All three spellings that declare one --
      // bounded `Ref:Ref`, full-axis `Ref:Ref`, and the single `Ref` the
      // parser folds `A:A` / `1:1` into -- go through the projection shared
      // with `_xlfn.SINGLE`, so `=@A:B` and `=@A1:B3` agree wherever they
      // denote the same rectangle.
      if (ctx.projects_intersection()) {
        parser::Reference target{};
        switch (project_implicit_intersection(operand, ctx.formula_row(), ctx.formula_col(), &target, ctx.workbook())) {
          case IntersectionProjection::kCell:
            return Shaped{ctx.resolve_ref(target, arena, registry), nullptr};
          case IntersectionProjection::kNoCell:
            return Shaped{Value::error(ErrorCode::Value), nullptr};
          case IntersectionProjection::kNotStaticReference:
            break;
        }
        if (Value projected = Value::blank(); project_reference_result(operand, arena, registry, ctx, &projected)) {
          return Shaped{projected, nullptr};
        }
      }
      // Without a projection (no formula cell, or `with_intersection_at_top_left`
      // in force) an area takes its top-left cell. Dynamic arrays produced by a
      // call, spill reference, or expression no longer retain static range
      // coordinates, and Excel's `@` takes their top-left element too.
      return Shaped{first_element(eval_node_shaped(operand, arena, registry, ctx)), nullptr};
    }

    case parser::NodeKind::UnaryOp: {
      // Eager scalar unary; broadcast cellwise when the operand evaluates to
      // an array (e.g. `=-A1#`). The array result then bubbles up to the cell
      // entry point where dispatch_array_result decides whether to commit a
      // spill.
      Shaped operand = eval_node_shaped(node.as_unary_operand(), arena, registry, ctx);
      operand.value = read_one_value(operand.value);
      note_operator_lift(operand.tail_array != nullptr || operand.value.is_array(), node.as_unary_operand(), nullptr,
                         ctx);
      return broadcast_unary(node.as_unary_op(), operand, arena);
    }

    case parser::NodeKind::BinaryOp:
      return eval_binary_op(node, arena, registry, ctx, /*snap_cancellation_result=*/false);

    case parser::NodeKind::IntersectOp:
      return eval_intersect_op(node, arena, registry, ctx, /*spill_position=*/false);

    case parser::NodeKind::Call:
      return dispatch_call(node, arena, registry, ctx);

    case parser::NodeKind::Ref: {
      const parser::Reference& ref = node.as_ref();
      if (ref.is_full_col || ref.is_full_row) {
        return read_whole_axis(ref, ref, arena, registry, ctx);
      }
      return Shaped{ctx.resolve_ref(ref, arena, registry), nullptr};
    }

    case parser::NodeKind::NameRef: {
      // Resolution order: lexical scope (LET / LAMBDA bindings) wins over a
      // workbook / sheet-scoped defined name, so `=LET(Rate, 2, Rate)` reads
      // the binding, not a `Rate` defined name. When no binding matches, fall
      // through to defined-name resolution, which returns `#NAME?` itself when
      // the name is undefined in scope. `Sheet1!Name` is never a lexical
      // binding and is looked up in Sheet1's scope.
      if (const std::string_view sheet = node.as_name_sheet(); !sheet.empty()) {
        return resolve_sheet_defined_name_shaped(sheet, node.as_name(), arena, registry, ctx);
      }
      const NameEnv* env = ctx.name_env();
      if (env != nullptr) {
        const auto read = [&](const Value& ref) {
          return deref_shaped(ref, arena, registry, ctx, ReadCount::kCounted);
        };
        if (const auto* binding = env->lookup(node.as_name()); binding != nullptr) {
          return NameEnv::read_shaped(*binding, read);
        }
      }
      // An undefined built-in name is that function as a value (`=TYPE(SUM)`).
      if (names_builtin_value(node.as_name(), registry, ctx)) {
        auto* lv = arena.create<LambdaValue>();
        if (lv == nullptr) {
          return Shaped{Value::error(ErrorCode::Num), nullptr};
        }
        lv->builtin = node.as_name();
        return Shaped{Value::lambda(lv), nullptr};
      }
      return resolve_defined_name_shaped(node.as_name(), arena, registry, ctx);
    }

    case parser::NodeKind::LetBinding: {
      // Sequential (left-to-right) bind-then-body. Excel semantics:
      //   * Each binding initialiser evaluates in the scope of previously
      //     bound names, so `LET(x, 1, y, x+2, y)` returns 3.
      //   * Error values DO flow into the environment -- downstream
      //     expressions (including `IFERROR` inside the body) may catch
      //     them: `LET(x, 1/0, IFERROR(x, 99))` returns 99.
      //   * Names are ASCII-case-insensitive and a later binding with the
      //     same name shadows earlier ones in subsequent expressions.
      //   * A reference initialiser binds as a reference, by the rule every
      //     LAMBDA argument follows too (see `eval_binding_source`).
      const NameEnv env = bind_let_names(node, arena, registry, ctx);
      return eval_node_shaped(node.as_let_body(), arena, registry, ctx.with_name_env(&env));
    }

    case parser::NodeKind::ExternalRef:
      // `[0]!Name` names a defined name of this workbook itself.
      if (parser::is_self_book_name_ref(node)) {
        return resolve_self_book_defined_name_shaped(node.as_external_ref_name(), arena, registry, ctx);
      }
      // Read straight out of the external-link cache. Unlike `Ref3D` this
      // needs no sheet resolution against the workbook: the target lives
      // in another file whose grid the cache already holds, so a
      // rectangle materialises here rather than being routed through
      // `expand_range`.
      return resolve_external_ref_shaped(node, arena, ctx);

    default:
      return Shaped{eval_node_plain(node, arena, registry, ctx), nullptr};
  }
}

}  // namespace

namespace {

// The exit of `eval_node_shaped` for a value that may not leave evaluation as it is: a `Ref` a call or a
// literal yields is read by the one dereference rule, then anything still escaping is contained. Out of line
// so its temporaries stay off the frame every nesting level pays for.
[[gnu::noinline]] void settle_escaping(Shaped& out, Arena& arena, const FunctionRegistry& registry,
                                       const EvalContext& ctx) {
  if (out.value.is_ref() && out.value.ref_form() == RefForm::kSpan3D) {
    // A 3-D span a call returns (IF, CHOOSE) reads as #VALUE!, not the #REF! of the span written in place.
    out = Shaped{Value::error(ErrorCode::Value), nullptr};
  } else if (out.value.is_ref()) {
    out = deref_shaped(out.value, arena, registry, ctx, ReadCount::kCounted);
  }
  out.value = contain_escape(out.value);
}

// Whether `node` reads a value a cell or a name holds, where a received error enters a formula.
bool reads_cell_value(const parser::AstNode& node) {
  switch (node.kind()) {
    case parser::NodeKind::Ref:
    case parser::NodeKind::Ref3D:
    case parser::NodeKind::StructuredRef:
    case parser::NodeKind::NameRef:
    case parser::NodeKind::ExternalRef:
    case parser::NodeKind::SpillRef:
      return true;
    case parser::NodeKind::Literal:
      return node.as_literal().is_ref();
    default:
      return false;
  }
}

}  // namespace

Shaped eval_node_shaped(const parser::AstNode& node, Arena& arena, const FunctionRegistry& registry,
                        const EvalContext& ctx) {
  const bool reads = reads_cell_value(node);
  const std::uint32_t mark = reads ? error_handle_mark() : 0U;
  Shaped out = eval_node_shaped_body(node, arena, registry, ctx);
  if (escapes_boundary(out.value)) {
    settle_escaping(out, arena, registry, ctx);
  }
  if (out.value.is_error() && reads) {
    anchor_received_error(&node);
  }
  // A received error enters the formula at the outermost reference or name that read it.
  if (reads && error_handles_minted()) {
    enter_error_handles(mark, &node, /*overwrite=*/true);
    if (out.value.error_handle() > mark || out.value.error_handle() == 0U) {
      return out;
    }
    out.value = reenter_error(out.value, &node);
  }
  return out;
}

namespace {

// Whether `node` is a unary plus over a call that may give a reference: the plus passes a grid on unchanged.
bool is_plus_over_reference_call(const parser::AstNode& node) {
  return node.as_unary_op() == parser::UnaryOp::Plus && node.as_unary_operand().kind() == parser::NodeKind::Call &&
         evaluates_to_reference(node.as_unary_operand());
}

// Whether the call `node` passes on a grid of references some argument of it may give: a reshaping or
// grid-keeping position holding something that may be a reference.
bool keeps_reference_grid(const parser::AstNode& node) {
  const LazyEntry* entry = find_lazy_entry(strip_future_prefix(node.as_call_name()));
  if (entry == nullptr) {
    return false;
  }
  for (std::uint32_t i = 0; i < node.as_call_arity(); ++i) {
    const GridArg cls = param_in_set(entry->grid_params, i) ? entry->grid_sel : GridArg::kElementError;
    if ((reshapes(cls) || cls == GridArg::kKeepRef) && evaluates_to_reference(node.as_call_arg(i))) {
      return true;
    }
  }
  return false;
}

// A token spelled with a sheet qualifier is `kSpelled`; a bare one names the formula's own sheet.
RefOrigin token_origin(const parser::Reference& lhs, const parser::Reference& rhs) {
  return lhs.sheet.empty() && rhs.sheet.empty() ? RefOrigin::kImplicit : RefOrigin::kSpelled;
}

}  // namespace

bool evaluates_to_reference(const parser::AstNode& node) {
  switch (node.kind()) {
    case parser::NodeKind::Ref:
    case parser::NodeKind::Ref3D:
    case parser::NodeKind::StructuredRef:
    case parser::NodeKind::SpillRef:
      return true;
    case parser::NodeKind::RangeOp:
      for (std::uint32_t i = 0; i < node.as_range_arity(); ++i) {
        if (!evaluates_to_reference(node.as_range_operand(i))) {
          return false;
        }
      }
      return true;
    case parser::NodeKind::UnionOp:
      for (std::uint32_t i = 0; i < node.as_union_arity(); ++i) {
        if (!evaluates_to_reference(node.as_union_child(i))) {
          return false;
        }
      }
      return true;
    case parser::NodeKind::IntersectOp:
      return evaluates_to_reference(node.as_intersect_lhs()) && evaluates_to_reference(node.as_intersect_rhs());
    case parser::NodeKind::Call:
      if (const parser::AstNode* operand = intersection_operand(node); operand != nullptr) {
        return evaluates_to_reference(*operand);
      }
      return is_reference_call_name(node.as_call_name()) || keeps_reference_grid(node);
    case parser::NodeKind::UnaryOp:
      return is_plus_over_reference_call(node);
    case parser::NodeKind::Literal:
      return node.as_literal().is_ref();
    case parser::NodeKind::NameRef:
      return true;
    case parser::NodeKind::ExternalRef:
      return parser::is_self_book_name_ref(node);
    case parser::NodeKind::LambdaCall:
      return !parser::is_external_name_call(node);
    case parser::NodeKind::LetBinding:
      return evaluates_to_reference(node.as_let_body());
    case parser::NodeKind::ImplicitIntersection:
      return evaluates_to_reference(node.as_implicit_intersection_operand());
    default:
      return false;
  }
}

bool is_literal_reference(const parser::AstNode& node) {
  return node.kind() == parser::NodeKind::Literal && node.as_literal().is_ref();
}

bool is_evaluated_reference(const parser::AstNode& node) {
  switch (node.kind()) {
    case parser::NodeKind::NameRef:
    case parser::NodeKind::StructuredRef:
      return true;
    case parser::NodeKind::ExternalRef:
      return parser::is_self_book_name_ref(node);
    case parser::NodeKind::Literal:
      return node.as_literal().is_ref();
    case parser::NodeKind::LetBinding:
    case parser::NodeKind::LambdaCall:
    case parser::NodeKind::ImplicitIntersection:
      return evaluates_to_reference(node);
    case parser::NodeKind::Call:
      return intersection_operand(node) != nullptr && evaluates_to_reference(node);
    default:
      return false;
  }
}

bool is_returned_reference(const parser::AstNode& node, const EvalContext& ctx) {
  const parser::NodeKind k = node.kind();
  if (k == parser::NodeKind::Literal) {
    return node.as_literal().is_ref();
  }
  if (k != parser::NodeKind::Call && k != parser::NodeKind::RangeOp && k != parser::NodeKind::NameRef &&
      k != parser::NodeKind::ExternalRef && k != parser::NodeKind::LetBinding && k != parser::NodeKind::LambdaCall &&
      k != parser::NodeKind::ImplicitIntersection && k != parser::NodeKind::IntersectOp) {
    return false;
  }
  parser::Reference lhs{};
  parser::Reference rhs{};
  if (k == parser::NodeKind::RangeOp && reference_endpoint_pair(node, &lhs, &rhs, ctx)) {
    return false;
  }
  return evaluates_to_reference(node);
}

namespace {

// `:`, ` ` and `,` over operands that evaluate to references: the operator applied to their `Ref`s. Out of
// line so the folds' temporaries stay off `eval_node_ref`'s frame.
[[gnu::noinline]] Value fold_reference_operator(const parser::AstNode& node, Arena& arena,
                                                const FunctionRegistry& registry, const EvalContext& ctx) {
  // A spill operand of `:` or ` ` is dynamic, so the box it bounds is too, however the spill reached the operand.
  const auto box_operand = [&](const parser::AstNode& operand) { return eval_node_ref(operand, arena, registry, ctx); };
  switch (node.kind()) {
    case parser::NodeKind::RangeOp: {
      Value acc = box_operand(node.as_range_operand(0));
      for (std::uint32_t i = 1; i < node.as_range_arity() && !acc.is_error(); ++i) {
        acc = ref_range(acc, box_operand(node.as_range_operand(i)), arena, ctx);
      }
      return acc;
    }
    case parser::NodeKind::UnionOp: {
      Value acc = eval_node_ref(node.as_union_child(0), arena, registry, ctx);
      for (std::uint32_t i = 1; i < node.as_union_arity() && !acc.is_error(); ++i) {
        acc = ref_union(acc, eval_node_ref(node.as_union_child(i), arena, registry, ctx), arena, ctx);
      }
      return acc;
    }
    default: {
      const Value lhs = box_operand(node.as_intersect_lhs());
      if (lhs.is_error()) {
        return lhs;
      }
      return ref_intersect(lhs, box_operand(node.as_intersect_rhs()), arena, ctx);
    }
  }
}

// `X#` as the reference to the spill region anchored at X, dynamic: the region follows the anchor's current result.
[[gnu::noinline]] Value spill_region_ref(const parser::AstNode& node, Arena& arena, const FunctionRegistry& registry,
                                         const EvalContext& ctx) {
  std::string_view sheet;
  std::uint32_t row = 0;
  std::uint32_t col = 0;
  Value unresolved = Value::blank();
  if (!resolve_spill_anchor_node(node, arena, registry, ctx, &sheet, &row, &col, &unresolved)) {
    return unresolved;
  }
  ErrorCode err = ErrorCode::Ref;
  const ArrayValue* region = project_spill_at_anchor(sheet, row, col, arena, registry, ctx, &err);
  if (region == nullptr) {
    return Value::error(err);
  }
  const DeclaredRect rect{row, row + region->rows - 1U, col, col + region->cols - 1U};
  const Value ref = make_rect_ref(sheet, rect, sheet.empty() ? RefOrigin::kImplicit : RefOrigin::kSpelled, arena, ctx);
  return ref.is_ref() ? ref.with_ref_dynamic() : ref;
}

// A name as the reference it denotes: a LET / LAMBDA binding of a reference, or a defined name whose body
// evaluates to one. Any other name reads as its value.
[[gnu::noinline]] Value eval_name_ref(const parser::AstNode& node, Arena& arena, const FunctionRegistry& registry,
                                      const EvalContext& ctx) {
  if (const std::string_view sheet = node.as_name_sheet(); !sheet.empty()) {
    return resolve_sheet_defined_name_ref(sheet, node.as_name(), arena, registry, ctx);
  }
  if (const NameEnv* env = ctx.name_env(); env != nullptr) {
    if (const NameEnv::Binding* binding = env->lookup(node.as_name()); binding != nullptr) {
      if (const Value* ref = binding->reference(); ref != nullptr) {
        return *ref;
      }
      return eval_node(node, arena, registry, ctx);
    }
  }
  if (find_defined_name(ctx, node.as_name()) != nullptr) {
    return resolve_defined_name_ref(node.as_name(), arena, registry, ctx);
  }
  return eval_node(node, arena, registry, ctx);
}

}  // namespace

Value eval_node_ref(const parser::AstNode& node, Arena& arena, const FunctionRegistry& registry,
                    const EvalContext& ctx) {
  switch (node.kind()) {
    case parser::NodeKind::Ref: {
      const parser::Reference& ref = node.as_ref();
      return make_area_ref(ref, ref, token_origin(ref, ref), arena, ctx);
    }
    case parser::NodeKind::RangeOp: {
      if (node.as_range_arity() == 2U) {
        const auto& lhs = node.as_range_operand(0);
        const auto& rhs = node.as_range_operand(1);
        if (lhs.kind() == parser::NodeKind::Ref && rhs.kind() == parser::NodeKind::Ref) {
          return make_area_ref(lhs.as_ref(), rhs.as_ref(), token_origin(lhs.as_ref(), rhs.as_ref()), arena, ctx);
        }
      }
      if (evaluates_to_reference(node)) {
        return fold_reference_operator(node, arena, registry, ctx);
      }
      break;
    }
    case parser::NodeKind::IntersectOp:
      // The operator's value is read from this reference, so an operand that is none is judged here.
      return fold_reference_operator(node, arena, registry, ctx);
    case parser::NodeKind::UnionOp:
      if (evaluates_to_reference(node)) {
        return fold_reference_operator(node, arena, registry, ctx);
      }
      break;
    case parser::NodeKind::Ref3D:
      // Inside grouping parentheses a 3-D span is no reference: `#NAME?`, as its value reads.
      if (is_grouped_ref3d(node)) {
        return Value::error(ErrorCode::Name);
      }
      return make_span3d_ref(node.as_ref3d_sheet_begin(), node.as_ref3d_sheet_end(), node.as_ref3d_cell(),
                             node.as_ref3d_cell_end(), RefOrigin::kSpelled, arena, ctx);
    case parser::NodeKind::Literal:
      if (node.as_literal().is_ref()) {
        return node.as_literal();
      }
      break;
    case parser::NodeKind::Call:
    case parser::NodeKind::LambdaCall:
    case parser::NodeKind::LetBinding:
      return densify(eval_node_ref_shaped(node, arena, registry, ctx), arena);
    case parser::NodeKind::NameRef:
      return eval_name_ref(node, arena, registry, ctx);
    case parser::NodeKind::SpillRef:
      return spill_region_ref(node, arena, registry, ctx);
    case parser::NodeKind::StructuredRef: {
      parser::Reference lhs{};
      parser::Reference rhs{};
      ErrorCode err = ErrorCode::Ref;
      if (reference_endpoint_pair(node, &lhs, &rhs, ctx, &err)) {
        return make_area_ref(lhs, rhs, token_origin(lhs, rhs), arena, ctx);
      }
      break;
    }
    case parser::NodeKind::ExternalRef:
      if (parser::is_self_book_name_ref(node)) {
        return resolve_self_book_defined_name_ref(node.as_external_ref_name(), arena, registry, ctx);
      }
      break;
    case parser::NodeKind::ImplicitIntersection:
      if (evaluates_to_reference(node)) {
        // An array the operand computed instead of a reference gives its first element.
        const Value v = intersected_reference(node.as_implicit_intersection_operand(), arena, registry, ctx);
        return v.is_array() && v.as_array_rows() * v.as_array_cols() > 0U ? v.as_array()->cells[0] : v;
      }
      break;
    case parser::NodeKind::UnaryOp:
      // A grid passes through `+` unchanged; any other operand is read as the operator's value.
      if (is_plus_over_reference_call(node)) {
        const Value ref = eval_node_ref(node.as_unary_operand(), arena, registry, ctx);
        if (ref.is_ref() && ref.ref_form() == RefForm::kGrid) {
          return ref;
        }
        const Shaped read =
            ref.is_ref() ? deref_shaped(ref, arena, registry, ctx, ReadCount::kCounted) : Shaped{ref, nullptr};
        note_operator_lift(read.tail_array != nullptr || read.value.is_array(), node.as_unary_operand(), nullptr, ctx);
        return densify(broadcast_unary(parser::UnaryOp::Plus, read, arena), arena);
      }
      break;
    default:
      break;
  }
  return eval_node(node, arena, registry, ctx);
}

Shaped eval_node_ref_shaped(const parser::AstNode& node, Arena& arena, const FunctionRegistry& registry,
                            const EvalContext& ctx) {
  switch (node.kind()) {
    case parser::NodeKind::Call:
    case parser::NodeKind::LambdaCall: {
      // `SINGLE(x)` is `@x`.
      if (const parser::AstNode* operand = intersection_operand(node);
          operand != nullptr && evaluates_to_reference(*operand)) {
        return Shaped{intersected_reference(*operand, arena, registry, ctx), nullptr};
      }
      Shaped out = eval_node_shaped_body(node, arena, registry, ctx);
      if (!out.value.is_ref()) {
        out.value = contain_escape(out.value);
      }
      return out;
    }
    case parser::NodeKind::LetBinding: {
      const NameEnv env = bind_let_names(node, arena, registry, ctx);
      const EvalContext body_ctx = ctx.with_name_env(&env);
      const parser::AstNode& body = node.as_let_body();
      return evaluates_to_reference(body) ? eval_node_ref_shaped(body, arena, registry, body_ctx)
                                          : eval_node_shaped(body, arena, registry, body_ctx);
    }
    default:
      break;
  }
  return Shaped{eval_node_ref(node, arena, registry, ctx), nullptr};
}

}  // namespace eval
}  // namespace formulon
