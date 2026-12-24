//
// Function-call dispatch path of the tree-walk evaluator. Split out of
// `tree_walker.cpp` to keep the recursive walker compile unit small;
// see `tree_walker/dispatch.h` for the public contract.
//
// Lazy entries (`IF`, `IFERROR`, `IFNA`, the `*IF`/`*IFS` aggregators,
// the lookup family, ...) are routed through the central lazy dispatch
// table in `tree_walker_lazy_table.cpp`; each impl owns its own arity
// check and chooses which subtrees to evaluate.
//
// All other names are routed through `FunctionRegistry`, then through the
// workbook's host function table:
//   * Unknown name -> #NAME?
//   * Arity violation -> #VALUE!
//   * Otherwise every argument is pre-evaluated in order; by default the
//     left-most error short-circuits before the impl runs, but an entry
//     whose `propagate_errors` flag is `false` (the IS* type-predicate
//     family) opts out and receives raw error values among its arguments.
//
// Range-aware `accepts_ranges` entries expand range-shaped arguments
// (RangeOp, SpillRef, Ref3D, IntersectOp, StructuredRef, ArrayLiteral,
// and range-producing calls like OFFSET / CHOOSE / IF / ROW / COLUMN)
// into a flat values vector before invoking the impl. The expansion
// applies the per-cell `range_filter_*` rules so blank / text / bool
// cells are dropped or coerced consistently across input shapes.

#include "eval/tree_walker/dispatch.h"

#include <algorithm>
#include <cassert>
#include <cmath>
#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <string_view>
#include <vector>

#include "eval/array_alloc.h"
#include "eval/coerce.h"
#include "eval/conditional_aggregates.h"
#include "eval/declared_rect.h"
#include "eval/defined_name_resolve.h"
#include "eval/dynamic_array/anchor.h"
#include "eval/error_origin.h"
#include "eval/eval_context.h"
#include "eval/external_ref.h"
#include "eval/function_registry.h"
#include "eval/group_element.h"
#include "eval/host_call.h"
#include "eval/host_functions.h"
#include "eval/lambda_value.h"
#include "eval/lazy_impls.h"
#include "eval/lift_form.h"
#include "eval/name_env.h"
#include "eval/name_env_resolve.h"
#include "eval/omitted_arg.h"
#include "eval/range_args.h"
#include "eval/range_resolvers.h"
#include "eval/recalc_engine.h"
#include "eval/received_error_iftab.h"
#include "eval/reference/deref.h"
#include "eval/reference/ref_value.h"
#include "eval/scalar_args.h"
#include "eval/tail_array.h"
#include "eval/tree_walker/broadcast.h"
#include "eval/tree_walker/depth_guard.h"
#include "eval/tree_walker/dispatch_internal.h"
#include "eval/tree_walker_lazy_table.h"
#include "parser/ast.h"
#include "parser/formula_prefix.h"
#include "sheet.h"
#include "utils/a1_ref.h"
#include "utils/arena.h"
#include "utils/strings.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace eval {

std::string_view strip_future_prefix(std::string_view name) noexcept {
  constexpr std::string_view kXlws = parser::kFnWsPrefix;
  constexpr std::string_view kXlfn = parser::kFnPrefix;
  if (name.size() > kXlws.size() && strings::case_insensitive_eq(name.substr(0, kXlws.size()), kXlws)) {
    return name.substr(kXlws.size());
  }
  if (name.size() > kXlfn.size() && strings::case_insensitive_eq(name.substr(0, kXlfn.size()), kXlfn)) {
    return name.substr(kXlfn.size());
  }
  return name;
}

bool is_reference_shape(const parser::AstNode& node) noexcept {
  switch (node.kind()) {
    case parser::NodeKind::Ref:
    case parser::NodeKind::RangeOp:
    case parser::NodeKind::UnionOp:
    case parser::NodeKind::IntersectOp:
    case parser::NodeKind::SpillRef:
    case parser::NodeKind::StructuredRef:
      return true;
    case parser::NodeKind::Ref3D:
      return !is_grouped_ref3d(node);
    default:
      return false;
  }
}

bool is_full_axis_range(const parser::Reference& lhs, const parser::Reference& rhs) {
  const Expected<DeclaredRect, ErrorCode> rect = declared_rect(lhs, rhs);
  return rect && (rect.value().rows() == Sheet::kMaxRows || rect.value().cols() == Sheet::kMaxCols);
}

namespace {

// A scalar (non-range-aware) function applied to its collected arguments:
// element-wise over an array or whole column / row argument, else once.
Value call_scalar_function(const FunctionDef& def, std::vector<Value>& values, std::vector<const TailArray*>& tails,
                           Arena& arena, const TailArray** tail_out) {
  if (!tails.empty()) {
    tails.resize(values.size(), nullptr);
    const Shaped result = broadcast_scalar_call_shaped(def, values, tails, arena);
    *tail_out = result.tail_array;
    return result.value;
  }
  std::uint32_t out_rows = 1;
  std::uint32_t out_cols = 1;
  bool any_array = false;
  for (const Value& v : values) {
    if (v.is_array()) {
      any_array = true;
      const ArrayValue* a = v.as_array();
      out_rows = std::max(out_rows, a->rows);
      out_cols = std::max(out_cols, a->cols);
    }
  }
  if (any_array) {
    return broadcast_scalar_call(def, values, out_rows, out_cols, arena);
  }
  return call_scalar_impl(def, values.data(), static_cast<std::uint32_t>(values.size()), arena);
}

// A reference argument of the scalar function `def`, a grid read by `def`'s grid class.
Shaped read_classed_arg(const FunctionDef& def, const parser::AstNode& arg, Arena& arena,
                        const FunctionRegistry& registry, const EvalContext& ctx) {
  const Value ref = eval_node_ref(arg, arena, registry, ctx);
  if (!ref.is_ref()) {
    return Shaped{ref, nullptr};
  }
  if (ref.ref_form() == RefForm::kGrid) {
    return Shaped{materialise_grid(ref, def.grid_arg, &def, arena, registry, ctx, ReadCount::kCounted), nullptr};
  }
  return deref_shaped(ref, arena, registry, ctx, ReadCount::kCounted);
}

// The `#VALUE!` of a text literal that failed ahead of an error argument, with the origin slot as it stood then.
Value literal_text_failure(const std::optional<ErrorOriginSnapshot>& origin) {
  if (origin.has_value()) {
    restore_error_origin(*origin);
  }
  return Value::error(ErrorCode::Value);
}

// The error a lone value (neither a reference nor an array) answers at once
// in a parameter under `policy`, or nullopt when it is accepted or deferred.
std::optional<ErrorCode> lone_value_error(ScalarArg policy, const Value& v) {
  if (v.is_ref() || v.is_array() || v.is_error()) {
    return std::nullopt;
  }
  switch (policy) {
    case ScalarArg::kAccept:
      return std::nullopt;
    case ScalarArg::kRejectValue:
      return ErrorCode::Value;
    case ScalarArg::kRejectNA:
      return ErrorCode::NA;
    case ScalarArg::kRejectNum:
      return ErrorCode::Num;
    case ScalarArg::kRejectDiv0:
      return ErrorCode::Div0;
    case ScalarArg::kRejectNAOrTextValue:
      return v.is_text() ? ErrorCode::Value : ErrorCode::NA;
    case ScalarArg::kRejectTextValue:
    case ScalarArg::kDeferNAOrTextValue:
      return v.is_text() ? std::optional<ErrorCode>(ErrorCode::Value) : std::nullopt;
  }
  return std::nullopt;
}

// The error a lone value answers under a deferred `policy` once the impl, reading it as a 1x1 array, has
// succeeded; nullopt when nothing is deferred.
std::optional<ErrorCode> deferred_lone_value_error(ScalarArg policy, const Value& v) {
  if (policy != ScalarArg::kDeferNAOrTextValue || v.is_ref() || v.is_array() || v.is_error() || v.is_text()) {
    return std::nullopt;
  }
  return ErrorCode::NA;
}

// A node that names a reference where it is written, read by the impl itself.
bool is_written_reference(const parser::AstNode& node) {
  switch (node.kind()) {
    case parser::NodeKind::Ref3D:
    case parser::NodeKind::ExternalRef:
      return true;
    case parser::NodeKind::ImplicitIntersection:
      return is_reference_shape(node.as_implicit_intersection_operand());
    default:
      return is_reference_shape(node);
  }
}

// A node whose value is fixed where it is written: re-reading it reads no cell.
bool is_constant_node(const parser::AstNode& node) {
  return node.kind() == parser::NodeKind::Literal || node.kind() == parser::NodeKind::ArrayLiteral ||
         node.kind() == parser::NodeKind::ErrorLiteral;
}

// The class position `index` reads a grid with, `grid_params` resolved for the call.
GridArg grid_class(const LazyEntry& entry, ParamSet grid_params, std::uint32_t index) {
  return param_in_set(grid_params, index) ? entry.grid_sel : GridArg::kElementError;
}

// `entry.grid_params` for one call: a form-dependent set selected when the
// call's evaluated first argument `first` is a reference-form function number 1-13.
ParamSet resolve_grid_params(const LazyEntry& entry, const Value& first) {
  if (entry.grid_params != ParamSet::kFourthOnByForm) {
    return entry.grid_params;
  }
  const double form = first.is_number() ? std::trunc(first.as_number()) : 0.0;
  return form >= 1.0 && form <= 13.0 ? ParamSet::kFourthOn : ParamSet::kNone;
}

// Whether any argument of `entry` is evaluated before its impl runs.
bool prepares_args(const LazyEntry& entry) {
  return entry.scalar_params != ParamSet::kNone || entry.grid_params != ParamSet::kNone ||
         entry.lift_params != ParamSet::kNone || entry.pass_params != ParamSet::kNone ||
         entry.atp_params != ParamSet::kNone;
}

// Whether `v` is one element: a one-cell reference or a value that is no array. A grid of references is a computed
// array, one element or more.
bool is_one_element(const Value& v) {
  if (!v.is_ref()) {
    return !v.is_array();
  }
  const RefView view = v.as_ref();
  if (view.area_count != 1U || view.form != RefForm::kArea) {
    return false;
  }
  const RefArea& area = view.areas[0];
  return !area.whole_row && !area.whole_col && area.row_first == area.row_last && area.col_first == area.col_last &&
         area.sheet_first == area.sheet_last;
}

// A value substituted for an argument; an evaluated blank is a blank cell, not
// an omitted slot (`COUNTIF(A1:A5,B2)` with B2 empty).
const parser::AstNode* value_literal(Arena& arena, const Value& v) {
  return parser::make_literal(
      arena, v.is_blank() && !v.blank_projects_to_zero() ? Value::blank(BlankGridProjection::kValueArrayZero) : v);
}

// The node an Analysis-ToolPak function reads its single-value argument `arg` through, `arg` evaluated at most
// once: `arg` itself unless it may give a reference, else a literal of what it gave. A reference of more than one
// cell is no value to lift over: null, with `*refused` the plain `#VALUE!` the slot answers (`QUOTIENT(A1:A2,1)`).
const parser::AstNode* atp_value_slot(const parser::AstNode& arg, Arena& arena, const FunctionRegistry& registry,
                                      const EvalContext& ctx, Value* refused) {
  if ((!evaluates_to_reference(arg) && arg.kind() != parser::NodeKind::SpillRef) ||
      (arg.kind() == parser::NodeKind::Ref && !arg.as_ref().is_full_col && !arg.as_ref().is_full_row)) {
    return &arg;
  }
  const Value v = eval_node_ref(arg, arena, registry, ctx);
  if (v.is_ref() && v.ref_form() != RefForm::kGrid && !is_one_element(v)) {
    *refused = Value::error(ErrorCode::Value);
    return nullptr;
  }
  const parser::AstNode* read = value_literal(arena, v);
  if (read == nullptr) {
    *refused = Value::error(ErrorCode::Num);
  }
  return read;
}

// On leaving an argument's evaluation by any path, notes the handles it minted as coming out of it; one not
// yet entered (a cell the argument's reference result was read from) enters there.
struct ArgumentHandleNote {
  std::uint32_t mark;
  const parser::AstNode* arg;
  ~ArgumentHandleNote() {
    if (error_handle_mark() > mark) {
      enter_error_handles(mark, arg, /*overwrite=*/false);
      note_argument_handles(mark, arg);
    }
  }
};

// Whether `v` is one rectangle of two or more cells on one sheet.
bool is_cell_block(const Value& v) {
  if (!v.is_ref() || is_one_element(v)) {
    return false;
  }
  const RefView view = v.as_ref();
  return view.area_count == 1U && view.form == RefForm::kArea && view.areas[0].sheet_first == view.areas[0].sheet_last;
}

// The bottom-right cell of `block`, a one-area reference; a whole column's is its blank last row.
Value last_cell(const Value& block, Arena& arena, const FunctionRegistry& registry, const EvalContext& ctx) {
  const RefView view = block.as_ref();
  RefArea last = view.areas[0];
  last.row_first = last.row_last;
  last.col_first = last.col_last;
  last.whole_row = 0U;
  last.whole_col = 0U;
  return deref_top_left(make_ref(arena, RefForm::kArea, view.book, &last, 1U), arena, registry, ctx,
                        ReadCount::kCounted);
}

// Whether `node` is a reference form that pairs: a cell, a range of written endpoints (chained ones included, as
// their bounding box) or a spill reference, on this sheet or a named one (`A1:B2`, `Sheet1!A1:A3`, `A1:A2:B3`, `A1#`).
bool is_pairing_reference_form(const parser::AstNode& node) {
  if (node.kind() == parser::NodeKind::SpillRef) {
    return node.as_spill_ref_anchor_expr() == nullptr;
  }
  if (node.kind() != parser::NodeKind::RangeOp) {
    return node.kind() == parser::NodeKind::Ref;
  }
  for (std::uint32_t i = 0; i < node.as_range_arity(); ++i) {
    if (node.as_range_operand(i).kind() != parser::NodeKind::Ref) {
      return false;
    }
  }
  return true;
}

// Whether the callee, `lazy` or else `builtin`, lifts over an array in argument `index`.
bool callee_lifts_array_at(const LazyEntry* lazy, const FunctionDef* builtin, std::uint32_t index) {
  return lazy != nullptr ? lifts_array_at(*lazy, index) : lifts_array_at(*builtin, index);
}

// Whether `arg` may be the array side of a pairing: given and giving no reference, an array literal or computed
// (`{1;2}+0`, `SEQUENCE(4)`).
bool may_give_array_side(const parser::AstNode& arg) {
  return !is_omitted_arg(arg) && arg.kind() != parser::NodeKind::SpillRef && !evaluates_to_reference(arg);
}

// `call` with each reference of several cells in a `paired_params` position replaced by the elements it pairs with
// the call's array side, an argument giving an array in a position the callee lifts; null when nothing changed. An
// array elsewhere (a holiday list, SERIESSUM's coefficients) takes no part, and a one-cell reference is a value. When
// one array side has two or more elements, the result takes its shape (row-major): with one reference, element 1 is
// #VALUE!, element 2 reads the reference's first cell and every later one its last cell; with two or more, elements
// 1 and 2 are #VALUE! and every later one reads each reference's last cell. A computed argument the probe evaluates
// enters the returned call as its value, so it is evaluated once whether or not the call pairs.
const parser::AstNode* paired_reference_call(const parser::AstNode& call, const LazyEntry* lazy,
                                             const FunctionDef* builtin, ParamSet params, Arena& arena,
                                             const FunctionRegistry& registry, const EvalContext& ctx) {
  const std::uint32_t arity = call.as_call_arity();
  std::vector<Value> refs(arity, Value::blank());
  std::size_t ref_count = 0U;
  for (std::uint32_t i = 0; i < arity; ++i) {
    const parser::AstNode& arg = call.as_call_arg(i);
    // A list parameter (WORKDAY's holidays) reads its reference as given.
    if (!is_pairing_reference_form(arg) || !param_in_set(params, i)) {
      continue;
    }
    const Value v = eval_node_ref(arg, arena, registry, ctx);
    if (!v.is_ref() || is_one_element(v)) {
      continue;
    }
    if (!is_cell_block(v)) {
      return nullptr;
    }
    refs[i] = v;
    ++ref_count;
  }
  if (ref_count == 0U) {
    return nullptr;
  }
  std::vector<const parser::AstNode*> args(arity);
  bool substituted = false;
  std::uint32_t arrays = 0U;
  Value array = Value::blank();
  for (std::uint32_t i = 0; i < arity; ++i) {
    const parser::AstNode& arg = call.as_call_arg(i);
    args[i] = &arg;
    if (refs[i].is_ref() || !callee_lifts_array_at(lazy, builtin, i) || !may_give_array_side(arg)) {
      continue;
    }
    const bool computed = arg.kind() != parser::NodeKind::Literal && arg.kind() != parser::NodeKind::ArrayLiteral;
    Value v = Value::blank();
    {
      const ArgumentHandleNote handle_note{error_handle_mark(), &arg};
      v = eval_node(arg, arena, registry, ctx);
    }
    if (computed) {
      const parser::AstNode* literal = value_literal(arena, v);
      if (literal == nullptr) {
        return nullptr;
      }
      args[i] = literal;
      substituted = true;
    }
    if (v.is_array()) {
      ++arrays;
      array = v;
    }
  }
  const std::size_t count =
      arrays == 1U ? static_cast<std::size_t>(array.as_array()->rows) * array.as_array()->cols : 0U;
  if (count < 2U) {
    return substituted ? parser::make_call(arena, call.as_call_name(), args.data(), arity) : nullptr;
  }
  for (std::uint32_t i = 0; i < arity; ++i) {
    if (!refs[i].is_ref()) {
      continue;
    }
    Value* cells = nullptr;
    ArrayValue* paired = allocate_derived_array_value(array.as_array()->rows, array.as_array()->cols, arena, cells);
    if (paired == nullptr) {
      return nullptr;
    }
    cells[0] = Value::error(ErrorCode::Value);
    cells[1] = ref_count == 1U ? deref_top_left(refs[i], arena, registry, ctx, ReadCount::kCounted)
                               : Value::error(ErrorCode::Value);
    const Value last = count > 2U ? last_cell(refs[i], arena, registry, ctx) : Value::blank();
    for (std::size_t k = 2; k < count; ++k) {
      cells[k] = last;
    }
    if ((args[i] = value_literal(arena, Value::array(paired))) == nullptr) {
      return nullptr;
    }
  }
  return parser::make_call(arena, call.as_call_name(), args.data(), arity);
}

// One synthesized call of a lift: the prepared arguments, a lifted position
// taking its element.
struct LiftCall {
  const parser::AstNode& call;
  const LazyEntry& entry;
  const parser::AstNode* const* nodes;
  const std::uint8_t* lifted;
  Arena& arena;
  const FunctionRegistry& registry;
  const EvalContext& ctx;
};

Value run_lifted_call(const Value* elements, std::uint32_t arity, const void* state) {
  const LiftCall& lift = *static_cast<const LiftCall*>(state);
  std::vector<const parser::AstNode*> args(lift.nodes, lift.nodes + arity);
  for (std::uint32_t i = 0; i < arity; ++i) {
    if (lift.lifted[i] != 0U && (args[i] = value_literal(lift.arena, elements[i])) == nullptr) {
      return Value::error(ErrorCode::Num);
    }
  }
  const parser::AstNode* call = parser::make_call(lift.arena, lift.call.as_call_name(), args.data(), arity);
  if (call == nullptr) {
    return Value::error(ErrorCode::Num);
  }
  // Each element is its own call: no origin a sibling element's run noted reaches this one's result.
  forget_error_origin();
  // A lifted run's reads stay here: the lift's result is collected, not read from an argument.
  LazyCallReads reads;
  Value out = run_lazy_call(*call, lift.entry, lift.arena, lift.registry, lift.ctx, &reads);
  // The element's error keeps the origin its own call measured; the slot carries it to no sibling element.
  if (error_origin() == ErrorOrigin::kMeasured && out.is_error() && out.error_handle() == 0U &&
      noted_error_detail().code == out.as_error()) {
    const std::uint32_t handle = mint_error_handle(noted_error_detail());
    if (handle != 0U) {
      out = Value::error(out.as_error(), handle);
      forget_error_origin();
    }
  }
  return out;
}

// A value that stands as one element of a grid: its first cell for an array.
Value element_of(const Value& v) {
  return v.is_array() ? v.as_array()->cells[0] : v;
}

// `results` (rows x cols) as one grid: a one-area reference is an element,
// an error an error element, any other reference #VALUE!, and any other value
// a value element.
Value collect_grid(const std::vector<Value>& results, std::uint32_t rows, std::uint32_t cols, Arena& arena) {
  std::vector<RefArea> areas(results.size());
  std::vector<std::uint16_t> books(results.size(), 0U);
  std::vector<Value> values(results.size(), Value::blank());
  bool other_book = false;
  bool has_values = false;
  for (std::size_t i = 0; i < results.size(); ++i) {
    const Value& v = results[i];
    if (v.is_ref() && v.ref_form() == RefForm::kArea) {
      const RefView view = v.as_ref();
      areas[i] = view.areas[0];
      books[i] = view.book;
      other_book = other_book || view.book != 0U;
    } else if (v.is_ref() || v.is_error()) {
      areas[i] = RefArea::error_element(v.is_error() ? v.as_error() : ErrorCode::Value);
      // An error keeps its value, and so its handle, beside its element.
      if (v.is_error() && v.error_handle() != 0U) {
        values[i] = v;
        has_values = true;
      }
    } else {
      areas[i] = RefArea::value_element();
      values[i] = element_of(v);
      has_values = true;
    }
  }
  return make_ref(arena, RefForm::kGrid, 0U, areas.data(), static_cast<std::uint32_t>(areas.size()), rows, cols,
                  other_book ? books.data() : nullptr, has_values ? values.data() : nullptr);
}

// The per-position results of a lift as one value: a grid when any is a
// reference or the call builds references (`collect_grid`), an array otherwise
// (an array result keeps its top-left element).
Value collect_lifted(const std::vector<Value>& results, std::uint32_t rows, std::uint32_t cols, bool builds,
                     Arena& arena) {
  if (builds || std::any_of(results.begin(), results.end(), [](const Value& v) { return v.is_ref(); })) {
    return collect_grid(results, rows, cols, arena);
  }
  Value* cells = nullptr;
  ArrayValue* out = allocate_derived_array_value(rows, cols, arena, cells);
  if (out == nullptr) {
    return Value::error(ErrorCode::Num);
  }
  for (std::size_t i = 0; i < results.size(); ++i) {
    cells[i] = element_of(results[i]);
  }
  return Value::array(out);
}

// The elements of the grids a reshaping call was given, in the order their
// `Value::grid_element` indices count them.
struct ReshapeSource {
  std::vector<RefArea> areas;
  std::vector<std::uint16_t> books;
  std::vector<Value> values;
};

// The grid `ref`'s elements appended to `source`, as an array of
// `Value::grid_element` indices of the grid's shape.
Value index_grid_elements(const Value& ref, ReshapeSource* source, Arena& arena) {
  const RefView view = ref.as_ref();
  Value* cells = nullptr;
  ArrayValue* out = allocate_derived_array_value(view.rows, view.cols, arena, cells);
  if (out == nullptr) {
    return Value::error(ErrorCode::Num);
  }
  const std::size_t n = static_cast<std::size_t>(view.rows) * view.cols;
  for (std::size_t i = 0; i < n; ++i) {
    cells[i] = Value::grid_element(static_cast<std::uint32_t>(source->areas.size()));
    source->areas.push_back(view.areas[i]);
    source->books.push_back(view.element_books != nullptr ? view.element_books[i] : view.book);
    source->values.push_back(view.element_values != nullptr ? view.element_values[i] : Value::blank());
  }
  return Value::array(out);
}

// A reshaping call's result mapped back onto the elements of `source`: a grid
// of the result's shape, an index cell its element, any other cell a value
// element.
Value map_reshaped(const Value& result, const ReshapeSource& source, Arena& arena) {
  if (result.is_ref()) {
    return result;
  }
  const std::uint32_t rows = result.is_array() ? result.as_array()->rows : 1U;
  const std::uint32_t cols = result.is_array() ? result.as_array()->cols : 1U;
  const Value* cells = result.is_array() ? result.as_array()->cells : &result;
  const std::size_t n = static_cast<std::size_t>(rows) * cols;
  std::vector<RefArea> areas(n);
  std::vector<std::uint16_t> books(n, 0U);
  std::vector<Value> values(n, Value::blank());
  bool other_book = false;
  bool has_values = false;
  for (std::size_t i = 0; i < n; ++i) {
    const Value& v = cells[i];
    if (v.is_grid_element() && v.grid_element_index() < source.areas.size()) {
      const std::uint32_t k = v.grid_element_index();
      areas[i] = source.areas[k];
      books[i] = source.books[k];
      values[i] = source.values[k];
    } else if (v.is_error()) {
      areas[i] = RefArea::error_element(v.as_error());
      // An error keeps its value, and so its handle, beside its element.
      values[i] = v.error_handle() != 0U ? v : Value::blank();
    } else {
      areas[i] = RefArea::value_element();
      values[i] = v;
    }
    other_book = other_book || books[i] != 0U;
    has_values = has_values || areas[i].is_value_element() || values[i].is_error();
  }
  return make_ref(arena, RefForm::kGrid, 0U, areas.data(), static_cast<std::uint32_t>(n), rows, cols,
                  other_book ? books.data() : nullptr, has_values ? values.data() : nullptr);
}

void anchor_bulk_read(const parser::AstNode& arg, std::uint32_t mark, std::size_t elements);

// Evaluates the arguments of a lazy call that `entry` reads before its impl:
// a lone value under the lone-value policy is replaced by the error the
// policy answers, or, under a deferred policy, by a 1x1 array with the error
// left in `*deferred` for after the impl; a grid in a classed position is read by its class, and one
// in a `kPerRef` position, like an array in a lift position, lifts the call;
// one in a reshaping position is given as an array of element indices, its
// elements appended to `*reshape`. A constant, an omitted slot and a written
// reference stay in place. Returns the call to run, or null with `*result`
// holding the lifted call's value (or the error of an arena that cannot hold
// the new call). Bit i of `*one_element` is set when position i reads a one-element argument as a value; each such
// argument is evaluated once, here or by the impl, never by both.
[[gnu::noinline]] const parser::AstNode* prepare_lazy_args(const parser::AstNode& call, const LazyEntry& entry,
                                                           Arena& arena, const FunctionRegistry& registry,
                                                           const EvalContext& ctx, ReshapeSource* reshape,
                                                           std::optional<ErrorCode>* deferred, Value* result,
                                                           std::uint8_t* one_element) {
  const std::uint32_t arity = call.as_call_arity();
  std::vector<const parser::AstNode*> args(arity);
  for (std::uint32_t i = 0; i < arity; ++i) {
    args[i] = &call.as_call_arg(i);
  }
  std::vector<Value> lifting(arity, Value::blank());
  std::vector<std::uint8_t> lifted(arity, 0U);
  bool changed = false;
  bool lifts = false;
  auto replace = [&](std::uint32_t i, const Value& v) {
    args[i] = value_literal(arena, v);
    changed = true;
    return args[i] != nullptr;
  };
  ParamSet grid_params = entry.grid_params;
  if (grid_params == ParamSet::kFourthOnByForm && arity > 0U) {
    const parser::AstNode& first = call.as_call_arg(0);
    const Value v = is_constant_node(first) ? eval_node(first, arena, registry, ctx)
                                            : densify(eval_node_shaped(first, arena, registry, ctx), arena);
    grid_params = resolve_grid_params(entry, v);
    if (!is_constant_node(first) && !replace(0U, v)) {
      *result = Value::error(ErrorCode::Num);
      return nullptr;
    }
  }
  for (std::uint32_t i = 0; i < arity; ++i) {
    if (is_omitted_arg(*args[i])) {
      continue;
    }
    // An Analysis-ToolPak value argument is evaluated here once; what it gave stands in for it.
    bool atp_read = false;
    if (param_in_set(entry.atp_params, i)) {
      Value refused = Value::blank();
      const parser::AstNode* read = atp_value_slot(*args[i], arena, registry, ctx, &refused);
      if (read == nullptr && !replace(i, refused)) {
        break;
      }
      if (read != nullptr && read != args[i]) {
        args[i] = read;
        changed = true;
        atp_read = true;
      }
    }
    const parser::AstNode& arg = *args[i];
    if (param_in_set(entry.lift_params, i)) {
      note_element_argument(arg, ctx);
      const std::uint32_t mark = error_handle_mark();
      const Shaped shaped = eval_node_shaped(arg, arena, registry, ctx);
      const Value v = densify(shaped, arena);
      // The cells of a reference are read here, element by element for the lift.
      if (error_handle_mark() > mark) {
        anchor_bulk_read(arg, mark,
                         shaped.value.is_ref() && v.is_array()
                             ? static_cast<std::size_t>(v.as_array()->rows) * v.as_array()->cols
                             : 0U);
      }
      if (v.is_array()) {
        lifting[i] = v;
        lifted[i] = 1U;
        lifts = true;
      } else if (!is_constant_node(arg) && !replace(i, v)) {
        break;
      }
      continue;
    }
    const GridArg cls = grid_class(entry, grid_params, i);
    const bool scalar = param_in_set(entry.scalar_params, i);
    const bool reads_value = reads_one_element_as_value(entry, i);
    const auto mark = [&](const Value& v) {
      if (reads_value && is_one_element(v)) {
        *one_element = static_cast<std::uint8_t>(*one_element | (1U << i));
      }
    };
    // Outside the lone-value policy only something that may be a reference can be a grid; anything else stays
    // in place, so a derived whole column keeps its declared size (`A:A&""`).
    const bool kept_in_place =
        (!scalar && (cls == GridArg::kElementError || (!evaluates_to_reference(arg) && !atp_read))) ||
        is_written_reference(arg) || arg.kind() == parser::NodeKind::ArrayLiteral ||
        arg.kind() == parser::NodeKind::ErrorLiteral;
    if (reads_value && kept_in_place && arg.kind() != parser::NodeKind::ArrayLiteral) {
      if (arg.kind() == parser::NodeKind::ErrorLiteral) {
        mark(Value::error(arg.as_error_literal()));
      } else if (arg.kind() == parser::NodeKind::Literal) {
        mark(arg.as_literal());
      } else if (is_written_reference(arg)) {
        mark(eval_node_ref(arg, arena, registry, ctx));
      } else if (evaluates_to_reference(arg)) {
        // A computed argument is decided by its value, which then stands in for it.
        const Value v = eval_node_ref(arg, arena, registry, ctx);
        mark(v);
        if (!replace(i, v)) {
          break;
        }
      } else {
        // A whole column or row it derives is many elements and keeps its declared size: the impl reads it again.
        const Shaped shaped = eval_node_shaped(arg, arena, registry, ctx);
        if (shaped.tail_array == nullptr) {
          mark(shaped.value);
          if (!replace(i, shaped.value)) {
            break;
          }
        }
      }
    }
    if (kept_in_place) {
      continue;
    }
    const bool constant = arg.kind() == parser::NodeKind::Literal;
    const Value v = constant ? arg.as_literal() : eval_node_ref(arg, arena, registry, ctx);
    mark(v);
    if (v.is_ref() && v.ref_form() == RefForm::kGrid && cls != GridArg::kElementError) {
      if (cls == GridArg::kPerRef) {
        lifting[i] = v;
        lifted[i] = 1U;
        lifts = true;
        continue;
      }
      const bool kept = cls == GridArg::kKeepRef || cls == GridArg::kLambdaElement;
      const Value read =
          reshapes(cls) ? index_grid_elements(v, reshape, arena)
                        : (kept ? v : materialise_grid(v, cls, nullptr, arena, registry, ctx, ReadCount::kCounted));
      if (!replace(i, read)) {
        break;
      }
      continue;
    }
    // A per-ref position holding a value or an error, not a reference, is read by the impl as written.
    if (cls == GridArg::kPerRef && !scalar && !v.is_ref()) {
      continue;
    }
    const std::optional<ErrorCode> rejected = scalar ? lone_value_error(entry.scalar_error, v) : std::nullopt;
    if (const std::optional<ErrorCode> later =
            scalar && !rejected ? deferred_lone_value_error(entry.scalar_error, v) : std::nullopt) {
      if (!deferred->has_value()) {
        *deferred = later;
      }
      Value* cell = nullptr;
      ArrayValue* one = allocate_derived_array_value(1U, 1U, arena, cell);
      if (one == nullptr) {
        *result = Value::error(ErrorCode::Num);
        return nullptr;
      }
      *cell = v;
      if (!replace(i, Value::array(one))) {
        break;
      }
      continue;
    }
    if (constant && !rejected) {
      continue;
    }
    if (!replace(i, rejected ? Value::error(*rejected) : v)) {
      break;
    }
  }
  if (std::find(args.begin(), args.end(), nullptr) != args.end()) {
    *result = Value::error(ErrorCode::Num);
    return nullptr;
  }
  if (lifts) {
    // The call's result is collected from its lifted calls, not read from an argument.
    *one_element = 0U;
    std::uint32_t rows = 1U;
    std::uint32_t cols = 1U;
    lift_extent(lifting.data(), arity, nullptr, &rows, &cols);
    // Every other argument is read once, not once per element.
    for (std::uint32_t i = 0; i < arity; ++i) {
      const parser::AstNode& arg = *args[i];
      if (lifted[i] != 0U || is_constant_node(arg) || is_omitted_arg(arg)) {
        continue;
      }
      const Value read = eval_node_ref(arg, arena, registry, ctx);
      // A refused range parameter read as a value array refuses the call before any element is lifted.
      if (param_in_set(entry.value_array_refused, i) && read.is_array()) {
        *result = value_array_refusal(read.as_array_rows(), read.as_array_cols(), rows, cols, arena);
        return nullptr;
      }
      if (!replace(i, read)) {
        *result = Value::error(ErrorCode::Num);
        return nullptr;
      }
    }
    const LiftCall lift{call, entry, args.data(), lifted.data(), arena, registry, ctx};
    std::vector<Value> results(static_cast<std::size_t>(rows) * cols, Value::blank());
    // An error element of a lifted value is the impl's argument (a COUNTIF criterion); one of a grid is the answer.
    std::vector<std::uint8_t> errors_pass(arity, 0U);
    for (std::uint32_t i = 0; i < arity; ++i) {
      errors_pass[i] = param_in_set(entry.lift_params, i) ? 1U : 0U;
    }
    lift_positions(lifting.data(), arity, nullptr, rows, cols, arena, &run_lifted_call, &lift, results.data(),
                   errors_pass.data());
    *result = collect_lifted(results, rows, cols, entry.ref_result == RefResult::kBuilds, arena);
    return nullptr;
  }
  if (!changed) {
    return &call;
  }
  const parser::AstNode* prepared = parser::make_call(arena, call.as_call_name(), args.data(), arity);
  if (prepared == nullptr) {
    *result = Value::error(ErrorCode::Num);
  }
  return prepared;
}

// A reference of more than one area: a union of several areas or a 3-D span.
bool names_several_areas(const RefView& view) {
  if (view.form == RefForm::kSpan3D) {
    return true;
  }
  return view.form == RefForm::kUnion &&
         (view.area_count > 1U || (view.area_count == 1U && view.areas[0].sheet_first != view.areas[0].sheet_last));
}

// A VALUE or ARRAY argument: its value, a whole column / row kept as a `TailArray`.
HostInput host_value_input(const parser::AstNode& arg, Arena& arena, const FunctionRegistry& registry,
                           const EvalContext& ctx) {
  HostInput in;
  in.kind = HostInputKind::kValue;
  if (!evaluates_to_reference(arg)) {
    in.value = eval_node_shaped(arg, arena, registry, ctx);
    return in;
  }
  const Value v = eval_node_ref(arg, arena, registry, ctx);
  if (!v.is_ref()) {
    in.value.value = v;
  } else if (names_several_areas(v.as_ref())) {
    in.kind = HostInputKind::kMultiArea;
  } else {
    in.value = deref_shaped(v, arena, registry, ctx, ReadCount::kCounted);
  }
  return in;
}

// A REFERENCE argument: one area per sheet of each area of the reference, with
// the values it holds (a whole column / row: its populated head). A value, an
// error, an external reference or a grid of references is passed as a value,
// which the call refuses. `areas` keeps the areas for the call.
HostInput host_reference_input(const parser::AstNode& arg, Arena& arena, const FunctionRegistry& registry,
                               const EvalContext& ctx, std::vector<HostArea>* areas) {
  HostInput in;
  in.kind = HostInputKind::kValue;
  const Value v = eval_node_ref(arg, arena, registry, ctx);
  if (!v.is_ref()) {
    in.value.value = v;
    return in;
  }
  const RefView view = v.as_ref();
  const std::optional<std::uint32_t> home = ctx.current_sheet_index();
  if (view.book != 0U || view.form == RefForm::kGrid || !home.has_value()) {
    in.value.value = Value::error(ErrorCode::Value);
    return in;
  }
  const Workbook& wb = *ctx.workbook();
  for (std::uint32_t a = 0; a < view.area_count; ++a) {
    const RefArea& area = view.areas[a];
    const bool homed = area.sheet_first == RefArea::kHomeSheet;
    const std::uint32_t first = homed ? *home : area.sheet_first;
    const std::uint32_t last = homed ? *home : area.sheet_last;
    for (std::uint32_t sheet = first; sheet <= last; ++sheet) {
      RefArea one = area;
      one.sheet_first = static_cast<std::uint16_t>(sheet);
      one.sheet_last = static_cast<std::uint16_t>(sheet);
      const Shaped read = deref_shaped(make_union_ref(arena, &one, 1U), arena, registry, ctx, ReadCount::kCounted);
      HostArea out;
      out.sheet_index = sheet;
      out.sheet_name = wb.sheet(sheet).name();
      out.row_first = area.row_first;
      out.col_first = area.col_first;
      out.row_last = area.row_last;
      out.col_last = area.col_last;
      const ArrayView cells_view = shaped_view(read);
      out.value_rows = cells_view.rows;
      out.value_cols = cells_view.cols;
      out.values = cells_view.cells;
      if (cells_view.cells == &read.value) {
        out.values = arena.create<Value>(read.value);
        if (out.values == nullptr) {
          in.value.value = Value::error(ErrorCode::Num);
          return in;
        }
      }
      areas->push_back(out);
    }
  }
  in.kind = HostInputKind::kReference;
  in.areas = areas->data();
  in.area_count = static_cast<std::uint32_t>(areas->size());
  return in;
}

// Resolves the callee as a registered host function.
const HostFunctionEntry* called_host_function(const EvalContext& ctx, std::string_view written) {
  const Workbook* wb = ctx.workbook();
  return wb != nullptr ? wb->find_called_host_function(written) : nullptr;
}

// The callee a Call names, in dispatch precedence order; at most one member is set.
struct ResolvedCall {
  const NameEnv::Binding* binding = nullptr;
  bool defined_name = false;
  const LazyEntry* lazy = nullptr;
  const FunctionDef* builtin = nullptr;
  const HostFunctionEntry* host = nullptr;
};

// Resolves `name` (`written` with its storage prefix stripped) in dispatch precedence order: a built-in of the
// host first, then a LET / LAMBDA name, a defined name and a host function.
ResolvedCall resolve_call(std::string_view written, std::string_view name, const FunctionRegistry& registry,
                          const EvalContext& ctx) {
  ResolvedCall target;
  target.lazy = find_lazy_entry(name);
  if (target.lazy != nullptr) {
    return target;
  }
  target.builtin = lookup_on_current_host(registry, name);
  if (target.builtin != nullptr) {
    return target;
  }
  if (const NameEnv* env = ctx.name_env(); env != nullptr) {
    target.binding = env->lookup(name);
    if (target.binding != nullptr) {
      return target;
    }
  }
  target.defined_name = find_defined_name(ctx, name) != nullptr;
  if (!target.defined_name) {
    target.host = called_host_function(ctx, written);
  }
  return target;
}

// Evaluates the arguments as declared and invokes the host callback.
Value dispatch_host_call(const parser::AstNode* const* args, std::uint32_t arity, const HostFunctionEntry& entry,
                         Arena& arena, const FunctionRegistry& registry, const EvalContext& ctx) {
  const HostFunctionSpec& spec = entry.spec;
  if (!spec.accepts_arg_count(arity)) {
    return Value::error(ErrorCode::Value);
  }
  std::vector<HostInput> inputs(arity);
  std::vector<std::vector<HostArea>> areas(arity);
  for (std::uint32_t i = 0; i < arity; ++i) {
    const parser::AstNode& arg = *args[i];
    if (is_omitted_arg(arg)) {
      continue;
    }
    inputs[i] = spec.param_kind(i) == HostParamKind::kReference
                    ? host_reference_input(arg, arena, registry, ctx, &areas[i])
                    : host_value_input(arg, arena, registry, ctx);
  }
  const std::optional<std::uint32_t> home = ctx.current_sheet_index();
  const HostEvalScope* scope = HostEvalScope::current();
  const bool at_stored_cell = ctx.stored_formula_cell() && ctx.has_formula_cell();
  if (scope != nullptr && scope->owns_cell() && at_stored_cell) {
    assert(scope->owns_cell(ctx.current_sheet(), ctx.formula_row(), ctx.formula_col()));
  }
  std::optional<HostCaller> caller;
  if (spec.mode == HostFunctionMode::kSync && at_stored_cell && home.has_value() &&
      (scope == nullptr || !scope->substitution())) {
    caller = HostCaller{*home, ctx.formula_row(), ctx.formula_col()};
  }
  const Workbook& wb = *ctx.workbook();
  const bool allow_claim = at_stored_cell && home.has_value() && scope != nullptr && !scope->substitution() &&
                           scope->owns_cell(ctx.current_sheet(), ctx.formula_row(), ctx.formula_col());
  const HostCallResult result = call_host_function(entry, wb.date1904(), inputs.data(), arity, caller,
                                                   &wb.picture_table(), wb.host_tokens(), allow_claim, arena);
  if (result.failures != 0U) {
    const std::string cell =
        ctx.has_formula_cell() ? a1::encode_a1(ctx.formula_row(), ctx.formula_col()) : std::string();
    const std::string_view sheet = ctx.current_sheet() != nullptr ? ctx.current_sheet()->name() : std::string_view();
    wb.recalc_engine().host_failure_log().note(spec.name, sheet, cell, result.failures, result.first_failure_message);
  }
  return result.value;
}

// Anchors an unanchored received error at `arg`, an argument whose cells were read in bulk, as are the handles
// minted since `mark` that entered nowhere yet; `elements` counts the reference cells it read (0: an array value).
void anchor_bulk_read(const parser::AstNode& arg, std::uint32_t mark, std::size_t elements) {
  if (error_origin() == ErrorOrigin::kReceived && received_error_anchor() == nullptr) {
    anchor_received_error(&arg);
  }
  note_argument_read(mark, &arg, elements);
  note_bulk_read_handles(mark, &arg);
}

bool subtree_contains(const parser::AstNode& root, const parser::AstNode* target) {
  return &root == target ||
         parser::any_child_node(root, [&](const parser::AstNode& child) { return subtree_contains(child, target); });
}

// Whether `target` lies in the body of a LAMBDA written inside `root`.
bool inside_lambda(const parser::AstNode& root, const parser::AstNode* target) {
  if (root.kind() == parser::NodeKind::Lambda) {
    return subtree_contains(root, target);
  }
  return parser::any_child_node(root, [&](const parser::AstNode& child) { return inside_lambda(child, target); });
}

// Whether an error that came out of `arg` entered in a LAMBDA body: one written in `arg`, or one bound outside
// the formula's text (a defined name), whose reads are the only entries outside it.
bool entered_in_lambda_body(const parser::AstNode& arg, const parser::AstNode* entry, bool written_in) {
  return !written_in || inside_lambda(arg, entry);
}

// Stamps a received `#VALUE!` with the built-in `node` calls, at the argument it entered through.
void stamp_received_call(const parser::AstNode& node, const FunctionRegistry& registry, const EvalContext& ctx) {
  const parser::AstNode* anchor = received_error_anchor();
  if (anchor == nullptr) {
    return;
  }
  const ResolvedCall target =
      resolve_call(node.as_call_name(), strip_future_prefix(node.as_call_name()), registry, ctx);
  const std::string_view canonical = target.lazy != nullptr      ? std::string_view(target.lazy->name)
                                     : target.builtin != nullptr ? target.builtin->canonical_name
                                                                 : std::string_view();
  if (canonical.empty()) {
    return;
  }
  for (std::uint32_t i = 0; i < node.as_call_arity(); ++i) {
    const parser::AstNode& arg = node.as_call_arg(i);
    if (subtree_contains(arg, anchor)) {
      // A lazy callee passes a computed value through as it would a referenced one.
      const bool by_reference = target.lazy != nullptr || evaluates_to_reference(arg);
      stamp_received_function(received_error_iftab(canonical, i + 1U, by_reference));
      return;
    }
  }
}

// `value` with each received `#VALUE!` in it stamped by the built-in `node` calls, at the argument it entered through.
// `reads` holds what a lazy callee's impl was given.
Value stamp_call_errors(const parser::AstNode& node, const FunctionRegistry& registry, const EvalContext& ctx,
                        const Value& value, Arena& arena, const LazyCallReads& reads) {
  std::optional<ResolvedCall> target;
  std::string_view canonical;
  // What the call does to a received error: nothing, or the stamp its argument position gives.
  struct Decision {
    bool stamps = false;
    std::optional<std::uint32_t> iftab;
  };
  const auto decide = [&](std::uint32_t handle, const parser::AstNode* entry) -> Decision {
    if (!target.has_value()) {
      target = resolve_call(node.as_call_name(), strip_future_prefix(node.as_call_name()), registry, ctx);
      canonical = target->lazy != nullptr      ? std::string_view(target->lazy->name)
                  : target->builtin != nullptr ? target->builtin->canonical_name
                                               : std::string_view();
    }
    for (std::uint32_t i = 0; !canonical.empty() && i < node.as_call_arity(); ++i) {
      const parser::AstNode& arg = node.as_call_arg(i);
      // An error a LAMBDA bound outside the formula's text returns entered in no argument but came out of one;
      // one read from an argument evaluated in place of the written one entered there.
      const bool written_in = subtree_contains(arg, entry) || (reads.prepared != nullptr && reads.prepared != &node &&
                                                               &reads.prepared->as_call_arg(i) == entry);
      if (written_in || error_handle_through_arg(handle) == &arg) {
        // An error leaving a LAMBDA the callee invokes is that lambda's result, not an argument it received.
        if (written_in && arg.kind() == parser::NodeKind::Lambda) {
          return Decision{};
        }
        // An element the parameter passes into the call's array was not returned by it; one element read as a
        // value was.
        const bool read_as_value = i < 8U && ((reads.one_element >> i) & 1U) != 0U;
        if (target->lazy != nullptr && passes_error_elements(*target->lazy, i) && !read_as_value) {
          return Decision{};
        }
        // An eager callee's passing parameter does the same with an element of an array or of a range it read.
        if (target->builtin != nullptr && param_in_set(target->builtin->pass_params, i) &&
            (error_handle_bulk_arg(handle) == &arg || error_handle_many_arg(handle) == &arg)) {
          return Decision{};
        }
        // An error the call read among two or more elements of this argument passes unstamped, unless the call
        // (or the dispatcher lifting it) maps that argument element by element.
        if (error_handle_many_arg(handle) == &arg &&
            (target->lazy == nullptr ||
             (!param_in_set(target->lazy->value_lifts, i) && !param_in_set(target->lazy->lift_params, i)))) {
          return Decision{};
        }
        // A lazy callee passes a computed value through as it would a referenced one, an array element read
        // in bulk arrives as a cell of a range does, and so does an error a LAMBDA body returns as it read it.
        const bool by_reference = target->lazy != nullptr || evaluates_to_reference(arg) ||
                                  error_handle_bulk_arg(handle) == &arg ||
                                  (!error_handle_stamped(handle) && entered_in_lambda_body(arg, entry, written_in));
        return Decision{true, received_error_iftab(canonical, i + 1U, by_reference)};
      }
    }
    return Decision{};
  };
  // Elements read through one reference share what decides, so the last decision is kept.
  struct Key {
    const parser::AstNode* entry;
    const parser::AstNode* through_arg;
    const parser::AstNode* bulk_arg;
    const parser::AstNode* many_arg;
    bool stamped;
  };
  std::optional<Key> last_key;
  Decision last;
  const auto stamp = [&](const Value& cell) -> Value {
    const std::uint32_t handle = cell.error_handle();
    const parser::AstNode* entry = carries_stampable_error(cell) ? error_handle_entry(handle) : nullptr;
    if (entry == nullptr) {
      return cell;
    }
    const Key key{entry, error_handle_through_arg(handle), error_handle_bulk_arg(handle), error_handle_many_arg(handle),
                  error_handle_stamped(handle)};
    if (!last_key.has_value() || last_key->entry != key.entry || last_key->through_arg != key.through_arg ||
        last_key->bulk_arg != key.bulk_arg || last_key->many_arg != key.many_arg || last_key->stamped != key.stamped) {
      last = decide(handle, entry);
      last_key = key;
    }
    return last.stamps ? stamp_error_function(cell, last.iftab) : cell;
  };
  if (value.is_ref() && value.ref_form() == RefForm::kGrid) {
    // A grid's error elements keep their values, and so their handles, beside it.
    const RefView view = value.as_ref();
    const Value* values = view.element_values;
    const std::size_t count = static_cast<std::size_t>(view.rows) * view.cols;
    if (values == nullptr) {
      return value;
    }
    note_error_stamp_scan(count);
    if (std::none_of(values, values + count, [](const Value& v) { return carries_stampable_error(v); })) {
      return value;
    }
    return map_grid_element_values(value, stamp, arena);
  }
  return value.is_array() ? stamp_array_errors(value, stamp, arena) : stamp(value);
}

// The body of `dispatch_call`. A scalar function applied over a whole column /
// row returns through `*tail_out` (the returned value is then unused). A lazy call records `*reads` as
// `run_lazy_call` does.
Value dispatch_call_impl(const parser::AstNode& node, Arena& arena, const FunctionRegistry& registry,
                         const EvalContext& ctx, const TailArray** tail_out, LazyCallReads* reads) {
  const std::string_view name = strip_future_prefix(node.as_call_name());
  const std::uint32_t arity = node.as_call_arity();
  const ResolvedCall target = resolve_call(node.as_call_name(), name, registry, ctx);

  // Name-bound lambda dispatch: when the formula text reads `f(x)` and `f`
  // resolves to a runtime `LambdaValue` via the lexical name environment
  // (LET-bound or LAMBDA-parameter), invoke it as if the user had written
  // an explicit IIFE. The lookup runs *before* the registry / lazy table so
  // a LET binding can shadow a built-in name (matching Excel's semantics).
  // A name bound to a reference is `#REF!`, as calling a cell is; any other
  // bound value is applied by `apply_callee`.
  // Unbound names fall through to the existing registry path.
  if (const auto* binding = target.binding; binding != nullptr) {
    if (binding->reference() != nullptr) {
      return Value::error(ErrorCode::Ref);
    }
    const auto read = [&](const Value& ref) { return deref_shaped(ref, arena, registry, ctx, ReadCount::kCounted); };
    return apply_callee(NameEnv::binding_value(*binding, arena, read), arity, node.as_call_args(), arena, registry,
                        ctx);
  }

  // A visible defined name has precedence over the lazy table and the
  // function registry. This is the call-shaped counterpart of NameRef
  // resolution: a definition may evaluate to a LambdaValue and is then
  // invoked with the ordinary AST-backed lambda path; a body denoting a
  // reference is `#REF!`, as with a bound name, another book's cell included;
  // any other value is applied by `apply_callee`.
  // `resolve_defined_name_callee` returns the LambdaValue after its expansion
  // frame has been removed, so a named lambda may recurse by resolving itself
  // on each nested call without being mistaken for a circular defined-name
  // reference.
  if (target.defined_name) {
    return apply_callee(resolve_defined_name_callee(name, arena, registry, ctx), arity, node.as_call_args(), arena,
                        registry, ctx);
  }

  // A reference of several cells paired with an array literal reads its first and last cell, element by element.
  const ParamSet paired_params = target.lazy != nullptr      ? target.lazy->paired_params
                                 : target.builtin != nullptr ? target.builtin->paired_params
                                                             : ParamSet::kNone;
  if (paired_params != ParamSet::kNone) {
    if (const parser::AstNode* paired =
            paired_reference_call(node, target.lazy, target.builtin, paired_params, arena, registry, ctx);
        paired != nullptr) {
      return dispatch_call_impl(*paired, arena, registry, ctx, tail_out, reads);
    }
  }

  if (const LazyEntry* entry = target.lazy; entry != nullptr) {
    return run_lazy_call(node, *entry, arena, registry, ctx, reads);
  }

  const FunctionDef* def = target.builtin;
  if (def == nullptr) {
    if (const HostFunctionEntry* host = target.host; host != nullptr) {
      return dispatch_host_call(node.as_call_args(), arity, *host, arena, registry, ctx);
    }
    // A stored future-function prefix names a function Excel knows of but cannot call here.
    const std::string_view written = node.as_call_name();
    if (strings::case_insensitive_starts_with(written, parser::kFnPrefix) ||
        strings::case_insensitive_starts_with(written, parser::kWsPrefix)) {
      note_error_origin(CellErrorDetail{ErrorCode::Name, CellErrorDetail::Shape::kSubType, 1U, 0U});
    } else {
      note_unknown_error_origin();
    }
    return Value::error(ErrorCode::Name);
  }
  // The pre-expansion arity guards min_arity / max_arity. This happens to
  // align with Excel's behaviour for the range-aware aggregators:
  // `=SUM()` is rejected at parse time, and `=SUM(A1:A1)` passes the
  // `min_arity = 1` check even though its expansion might be empty (which
  // cannot happen with a finite valid rectangle today).
  if (arity < def->min_arity || arity > def->max_arity) {
    return Value::error(ErrorCode::Value);
  }

  // Pre-evaluate arguments left-to-right. A range-aware function stops at the
  // first error; a scalar one evaluates every argument and hands errors to
  // its impl, whose coercion reports the first failing argument
  // (`call_scalar_impl`). Functions that inspect error arguments (e.g.
  // `ISERROR`) clear `propagate_errors`. For a range-aware function, any
  // argument whose AST node is a simple RangeOp (Ref:Ref) is flattened into
  // the values vector in row-major order.
  std::vector<Value> values;
  values.reserve(arity);
  // Parallel to `values`: the whole column / row a scalar function's argument
  // evaluated to, whose `values` slot is then a placeholder.
  std::vector<const TailArray*> tails;
  // Derived whole column / row arguments of a reducer with `FoldOps`.
  std::vector<StreamedTail> streamed;
  // Tracks whether any argument slot was range-shaped (RangeOp / OFFSET-call
  // / ArrayLiteral). The deferred `RejectAllScalarsBlank` policy surfaces
  // #VALUE! for `=GCD(A1,B1,C1)` (all blank
  // scalar refs) when there is NO range-shaped arg in the call. The mixed
  // form `=GCD(A1:B1, C1)` over the same blank cells still returns 0,
  // because the range arg "rescues" the policy.
  bool had_range_shaped_arg = false;
  // Tracks whether a scalar reference resolved to a blank under the
  // `RejectAllScalarsBlank` policy. Such a reference is omitted from the
  // callee's values; the deferred error fires only when it was the entire
  // scalar argument set.
  bool saw_blank_scalar_ref = false;
  // Set once a direct text literal that does not coerce to a number has been
  // seen by a numeric or A-family aggregator.
  bool literal_text_not_numeric = false;
  // The origin slot when that literal failed: its #VALUE! is the left error and keeps that state.
  std::optional<ErrorOriginSnapshot> literal_text_origin;
  // Set when a `first_arg_scalar` / `last_arg_scalar` slot evaluated to an
  // array or grid; the call is then evaluated once per element.
  bool lift_scalar_slot = false;
  // A scalar function that propagates errors keeps an error argument in its
  // slot, as does a range-aware one that reads its values in order; the origin
  // of the one it reports is kept for the result.
  const bool in_order_ranges = reads_range_errors_in_order(*def);
  const bool passes_errors = def->propagate_errors && (!def->accepts_ranges || in_order_ranges);
  std::optional<ErrorOriginSnapshot> reported_origin;
  const auto pass_error = [&](const Value& err) {
    if (!reported_origin.has_value() || def->checks_args_last_first) {
      reported_origin = snapshot_error_origin();
    }
    values.push_back(err);
  };
  // Range cells and failed expansions reach `values` without `pass_error`; the
  // first such error keeps the origin left by the argument that produced it.
  const bool defers_cell_errors = defers_range_cell_errors(*def);
  // Set when the array slot itself evaluated to an error: it stands ahead of the last value, which never coerces.
  bool slot_error_held = false;
  std::size_t origin_scanned = 0;
  const auto note_collected_error = [&]() {
    if ((!in_order_ranges && !defers_cell_errors) || reported_origin.has_value()) {
      return;
    }
    for (; origin_scanned < values.size(); ++origin_scanned) {
      if (values[origin_scanned].is_error()) {
        reported_origin = snapshot_error_origin();
        return;
      }
    }
  };
  const std::uint32_t evaluated_arity =
      def->atp_params != ParamSet::kNone && !def->atp_omitted_optional_is_na
          ? atp_evaluated_arity(node, def->min_arity, def->max_arity)
          : (def->omitted_defaults != nullptr ? trim_absent_omitted_args(node, *def, arity) : arity);
  for (std::uint32_t i = 0; i < evaluated_arity; ++i) {
    note_collected_error();
    const std::uint32_t arg_mark = error_handle_mark();
    const parser::AstNode& raw_arg = node.as_call_arg(i);
    const ArgumentHandleNote handle_note{arg_mark, &raw_arg};
    // An omitted slot with a declared default takes it; a blank reference does not.
    Value omitted_default = Value::blank();
    if (def->omitted_defaults != nullptr && is_omitted_arg(raw_arg) && omitted_arg_value(*def, i, &omitted_default)) {
      values.push_back(omitted_default);
      continue;
    }
    if ((def->last_arg_scalar && i > 0U && i + 1U == evaluated_arity) || (def->first_arg_scalar && i == 0U)) {
      const parser::AstNode* read_node = &raw_arg;
      Value refused = Value::blank();
      if (param_in_set(def->atp_params, i) &&
          (read_node = atp_value_slot(raw_arg, arena, registry, ctx, &refused)) == nullptr) {
        if (!absorb_arg_error(*def, refused, &values)) {
          return refused;
        }
        continue;
      }
      Value v = read_one_value(densify(eval_node_shaped(*read_node, arena, registry, ctx), arena));
      if (read_node != &raw_arg && v.is_error()) {
        anchor_received_error(&raw_arg);
        v = reenter_error(v, &raw_arg);
      }
      if (v.is_array()) {
        anchor_bulk_read(raw_arg, arg_mark, 0U);
      }
      if (v.is_error()) {
        if (slot_error_held) {
          if (reported_origin.has_value()) {
            restore_error_origin(*reported_origin);
          }
          return values.front();
        }
        if (def->propagate_errors) {
          return literal_text_not_numeric ? literal_text_failure(literal_text_origin) : v;
        }
        forget_error_origin();
      }
      std::uint32_t lift_rows = 0;
      std::uint32_t lift_cols = 0;
      if (lift_extent(&v, 1U, nullptr, &lift_rows, &lift_cols)) {
        lift_scalar_slot = true;
      } else if (param_in_set(def->atp_params, i)) {
        const Value err = atp_arg_error(raw_arg, v, atp_slot_required(i, def->min_arity));
        if (err.is_error()) {
          if (!absorb_arg_error(*def, err, &values)) {
            return err;
          }
          continue;
        }
      }
      values.push_back(v);
      continue;
    }
    // A name bound to a reference (`SUM(r)` with `r` bound by LET) is read as
    // that reference, so its cells take the range filters; a name bound to a
    // value flows through the scalar branch below.
    const parser::AstNode& arg_node = resolve_name_ast(raw_arg, ctx.name_env());
    Value range_arg_result = Value::blank();
    std::size_t read_cells = 0;
    const bool range_shaped_before = had_range_shaped_arg;
    const std::size_t values_before = values.size();
    switch (collect_range_arg(*def, arg_node, arena, registry, ctx, values, had_range_shaped_arg, range_arg_result,
                              read_cells)) {
      case RangeArgOutcome::kCollected:
        anchor_bulk_read(raw_arg, arg_mark, read_cells);
        // A reference that read one blank cell is a blank scalar reference to `RejectAllScalarsBlank`.
        if (def->blank_scalar_policy == FunctionDef::BlankScalarPolicy::RejectAllScalarsBlank && read_cells == 1U &&
            values.size() == values_before + 1U && values.back().kind() == ValueKind::Blank) {
          values.pop_back();
          had_range_shaped_arg = range_shaped_before;
          saw_blank_scalar_ref = true;
        }
        continue;
      case RangeArgOutcome::kReturn:
        anchor_bulk_read(raw_arg, arg_mark, read_cells);
        return range_arg_result;
      case RangeArgOutcome::kNotRange:
        break;
    }
    // A scalar function with a grid class reads a reference call's grid by that class.
    const bool classed = !def->accepts_ranges && def->grid_arg != GridArg::kElementError &&
                         arg_node.kind() == parser::NodeKind::Call && evaluates_to_reference(arg_node);
    // A scalar function keeps a whole column / row at its declared size for
    // the element-wise broadcast below; a range-aware one takes it expanded.
    const parser::AstNode* read_node = &arg_node;
    if (param_in_set(def->atp_params, i) && !def->accepts_ranges && !classed) {
      Value refused = Value::blank();
      read_node = atp_value_slot(arg_node, arena, registry, ctx, &refused);
      if (read_node == nullptr) {
        if (passes_errors) {
          pass_error(refused);
        } else if (!absorb_arg_error(*def, refused, &values)) {
          return refused;
        }
        continue;
      }
    }
    const Shaped shaped_arg = classed ? read_classed_arg(*def, arg_node, arena, registry, ctx)
                                      : eval_node_shaped(*read_node, arena, registry, ctx);
    if (shaped_arg.tail_array != nullptr && !def->accepts_ranges) {
      tails.resize(values.size() + 1U, nullptr);
      tails[values.size()] = shaped_arg.tail_array;
      values.push_back(Value::blank());
      continue;
    }
    // A whole column / row read straight from a reference (a defined name
    // over `A:A`) passes only its populated head, as `SUM(A:A)` does; a
    // derived one (`A:A*1`) is expanded below.
    if (shaped_arg.tail_array != nullptr && shaped_arg.tail_array->from_reference) {
      had_range_shaped_arg = true;
      const TailArray& ta = *shaped_arg.tail_array;
      const std::size_t span = ta.axis == TailAxis::kRows ? ta.cols : ta.rows;
      Value range_err = Value::blank();
      if (!append_range_sourced_values(*def, ta.cells, static_cast<std::size_t>(ta.head) * span, &values, &range_err)) {
        return range_err;
      }
      continue;
    }
    // A reducer that takes values one at a time streams a derived one
    // (`-A:BB`), which can hold more cells than an array may.
    if (shaped_arg.tail_array != nullptr && def->accepts_ranges && def->fold != nullptr) {
      had_range_shaped_arg = true;
      if (def->propagate_errors) {
        const Value err = first_tail_error(*shaped_arg.tail_array);
        if (err.is_error()) {
          return err;
        }
      }
      streamed.push_back(StreamedTail{values.size(), shaped_arg.tail_array});
      continue;
    }
    Value v = read_one_value(densify(shaped_arg, arena));
    if (read_node != &raw_arg && v.is_error()) {
      // The error came through a name or a reference read once: it enters this call at the argument as written.
      anchor_received_error(&raw_arg);
      v = reenter_error(v, &raw_arg);
    } else if (v.is_array()) {
      anchor_bulk_read(raw_arg, arg_mark, 0U);
    }
    if (v.is_error() && passes_errors) {
      pass_error(v);
      continue;
    }
    // A cell reference in the array slot holds its error until the last value has coerced.
    if (v.is_error() && defers_cell_errors && arg_node.kind() == parser::NodeKind::Ref) {
      values.push_back(v);
      continue;
    }
    // The array slot's own error is held for the last value's shape.
    if (v.is_error() && defers_cell_errors && values.empty()) {
      slot_error_held = true;
      values.push_back(v);
      continue;
    }
    if (v.is_error()) {
      // A text literal that cannot be a number already failed ahead of this
      // error, and the earlier failure is the one reported.
      if (def->propagate_errors) {
        return literal_text_not_numeric ? literal_text_failure(literal_text_origin) : v;
      }
      // A function that inspects its error arguments consumes this one.
      forget_error_origin();
    }
    if ((def->range_filter_numeric_only || def->range_filter_a_coerce || defers_cell_errors) &&
        arg_node.kind() == parser::NodeKind::Literal && v.is_text() && !coerce_to_number(v)) {
      if (!literal_text_not_numeric) {
        literal_text_origin = snapshot_error_origin();
      }
      literal_text_not_numeric = true;
    }
    // Generic Array-result flatten for range-aware aggregators. Lazy
    // builtins (`ANCHORARRAY`, `SEQUENCE`, `TRANSPOSE`, `MUNIT`, ...)
    // return `Value::Array`; without this branch SUM / AVERAGE / MIN /
    // MAX would receive the Array as a single scalar slot and fail with
    // `#VALUE!` from `coerce_to_number`. Flattening row-major mirrors the
    // SpillRef / RangeOp branches above, applying the same provenance
    // filters so blank / text / bool cells are dropped or coerced
    // consistently. Calls returning a reference reach `continue` in
    // `collect_range_arg` before getting here, so this branch catches the
    // Array-returning calls.
    if (def->accepts_ranges && v.is_array()) {
      had_range_shaped_arg = true;
      const ArrayValue* arr = v.as_array();
      const std::size_t n = static_cast<std::size_t>(arr->rows) * static_cast<std::size_t>(arr->cols);
      Value range_err = Value::blank();
      if (!append_array_sourced_values(*def, arr->cells, n, &values, &range_err)) {
        return range_err;
      }
      continue;
    }
    // RangeOp / OFFSET-call / ArrayLiteral args were handled above and
    // `continue`'d, so reaching this point implies a scalar arg slot
    // (Literal, Ref, BinaryOp, ...). The Analysis-ToolPak rule fires
    // eagerly so the left-most offending slot wins.
    if (param_in_set(def->atp_params, i)) {
      const bool required = def->atp_omitted_optional_is_na || atp_slot_required(i, def->min_arity);
      if (!required && is_omitted_arg(arg_node)) {
        continue;
      }
      const Value err = atp_arg_error(arg_node, v, required);
      if (err.is_error()) {
        if (passes_errors) {
          pass_error(err);
        } else if (!absorb_arg_error(*def, err, &values)) {
          return err;
        }
        continue;
      }
    }
    // `RejectAllScalarsBlank` (GCD / LCM) omits blank scalar references so
    // a blank mixed with a numeric literal or reference cannot become zero
    // inside the callee. Range-shaped blanks are handled above and remain
    // zero, preserving the range form's semantics.
    if (def->blank_scalar_policy == FunctionDef::BlankScalarPolicy::RejectAllScalarsBlank &&
        arg_node.kind() == parser::NodeKind::Ref && v.kind() == ValueKind::Blank) {
      saw_blank_scalar_ref = true;
      continue;
    }
    if (def->blank_scalar_policy == FunctionDef::BlankScalarPolicy::RejectAnyScalarBlank &&
        arg_node.kind() == parser::NodeKind::Ref && v.kind() == ValueKind::Blank) {
      return Value::error(def->blank_scalar_error);
    }
    // Provenance-aware filter also applies to a single-cell `Ref` argument
    // for range-aware aggregators. Excel treats `MIN(A1, A2, A3)` the same
    // way it treats `MIN(A1:A3)`: Text / Bool / Blank cells are silently
    // skipped for `range_filter_numeric_only`, coerced for the A-family,
    // etc. Direct scalar literals (numbers, bool literals, text literals)
    // still use strict coercion in the impl.
    if (def->accepts_ranges && arg_node.kind() == parser::NodeKind::Ref) {
      Value range_err = Value::blank();
      if (!append_range_sourced_value(*def, v, &values, &range_err)) {
        return range_err;
      }
      continue;
    }
    // An omitted slot of a range-aware aggregator is a counted 0 (COUNTA(3,,4) = 3).
    if (def->accepts_ranges && v.kind() == ValueKind::Blank && is_omitted_arg(arg_node)) {
      values.push_back(Value::blank(BlankGridProjection::kValueArrayZero));
      continue;
    }
    values.push_back(v);
  }
  // Deferred fire-point for `RejectAllScalarsBlank`: only surface the error
  // when blank scalar references were the entire scalar argument set. A
  // numeric literal or reference mixed with a blank therefore proceeds with
  // the blank omitted, while any range-shaped argument keeps its existing
  // blank-as-zero behavior.
  if (def->blank_scalar_policy == FunctionDef::BlankScalarPolicy::RejectAllScalarsBlank && saw_blank_scalar_ref &&
      values.empty() && !had_range_shaped_arg) {
    return Value::error(def->blank_scalar_error);
  }
  note_collected_error();
  if (defers_cell_errors) {
    const auto deferred = std::find_if(values.begin(), values.end(), [](const Value& v) { return v.is_error(); });
    if (deferred != values.end()) {
      const Value cell_error = *deferred;
      forget_error_origin();
      bool reported_cell_error = false;
      // The last value coerces first; its failure is reported ahead of the cell's error.
      const auto after_last_value = [&](const Value* cell_args, std::uint32_t n) {
        auto last = coerce_to_number(cell_args[n - 1U]);
        reported_cell_error = reported_cell_error || static_cast<bool>(last);
        return last ? cell_error : Value::error(last.error());
      };
      const auto size = static_cast<std::uint32_t>(values.size());
      // The array slot's own error fills an array last value's shape, element errors included.
      if (slot_error_held) {
        std::uint32_t slot_rows = 0;
        std::uint32_t slot_cols = 0;
        if (reported_origin.has_value()) {
          restore_error_origin(*reported_origin);
        }
        if (!lift_scalar_slot || !lift_extent(values.data() + size - 1U, 1U, nullptr, &slot_rows, &slot_cols)) {
          return cell_error;
        }
        return build_derived_array_value(slot_rows, slot_cols, arena, [&](Value* cells) {
          std::fill(cells, cells + static_cast<std::size_t>(slot_rows) * slot_cols, cell_error);
        });
      }
      // Only the last value lifts: the held error is the same at every element.
      const Value result = lift_scalar_slot
                               ? lift_over_array_args(values.data() + size - 1U, 1U, arena, after_last_value)
                               : after_last_value(values.data(), size);
      if (result.is_error() && reported_cell_error && reported_origin.has_value()) {
        restore_error_origin(*reported_origin);
      }
      return result;
    }
  }
  // Dynamic-array spill for scalar (non-range-aware) functions: when any
  // collected argument is an Array — a bounded range materialised above,
  // or a nested array-returning call (`=ROUND(SEQUENCE(3),0)`) — Excel 365
  // evaluates the function element-wise over the broadcast rectangle and
  // spills the result. Range-aware aggregators already flattened their
  // array arguments into `values`, so they never take this path.
  if (!def->accepts_ranges) {
    note_element_arguments(node, ctx);
    if (reported_origin.has_value()) {
      forget_error_origin();
    }
    const Value result = call_scalar_function(*def, values, tails, arena, tail_out);
    // The impl's own failure keeps what it noted; a reported error argument
    // keeps the origin it arrived with.
    restore_reported_origin(result, values.data(), static_cast<std::uint32_t>(values.size()),
                            def->checks_args_last_first, reported_origin);
    return result;
  }
  if (!streamed.empty()) {
    return fold_with_tails(*def, values, streamed);
  }
  if (lift_scalar_slot) {
    return lift_over_array_args(
        values.data(), static_cast<std::uint32_t>(values.size()), arena,
        [&](const Value* cell_args, std::uint32_t n) { return def->impl(cell_args, n, arena); });
  }
  // Hand the post-expansion size to the impl; aggregator bodies walk the
  // flattened vector directly.
  if (!in_order_ranges) {
    return def->impl(values.data(), static_cast<std::uint32_t>(values.size()), arena);
  }
  if (reported_origin.has_value()) {
    forget_error_origin();
  }
  const auto size = static_cast<std::uint32_t>(values.size());
  const Value result = report_error_arg(def->impl(values.data(), size, arena), values.data(), size, false);
  restore_reported_origin(result, values.data(), size, false, reported_origin);
  return result;
}

// `result` with every value that is not an error, element by element over an array, answering `code`.
Value with_deferred_error(const Value& result, ErrorCode code, Arena& arena) {
  if (!result.is_array()) {
    return result.is_error() ? result : Value::error(code);
  }
  const ArrayValue* in = result.as_array();
  Value* cells = nullptr;
  ArrayValue* out = allocate_derived_array_value(in->rows, in->cols, arena, cells);
  if (out == nullptr) {
    return Value::error(ErrorCode::Num);
  }
  const std::size_t n = static_cast<std::size_t>(in->rows) * in->cols;
  for (std::size_t i = 0; i < n; ++i) {
    cells[i] = in->cells[i].is_error() ? in->cells[i] : Value::error(code);
  }
  return Value::array(out);
}

}  // namespace

CallTarget resolve_call_target(const parser::AstNode& node, const FunctionRegistry& registry, const EvalContext& ctx) {
  const std::string_view written = node.as_call_name();
  const ResolvedCall target = resolve_call(written, strip_future_prefix(written), registry, ctx);
  if (target.binding != nullptr) {
    return CallTarget::kBinding;
  }
  if (target.defined_name) {
    return CallTarget::kDefinedName;
  }
  if (target.lazy != nullptr) {
    return CallTarget::kLazy;
  }
  if (target.builtin != nullptr) {
    return CallTarget::kBuiltin;
  }
  return target.host != nullptr ? CallTarget::kHost : CallTarget::kNone;
}

Value run_lazy_call(const parser::AstNode& node, const LazyEntry& entry, Arena& arena, const FunctionRegistry& registry,
                    const EvalContext& ctx, LazyCallReads* reads) {
  const parser::AstNode* call = &node;
  ReshapeSource reshape;
  std::optional<ErrorCode> deferred;
  if (prepares_args(entry)) {
    Value prepared = Value::blank();
    call = prepare_lazy_args(node, entry, arena, registry, ctx, &reshape, &deferred, &prepared, &reads->one_element);
    if (call == nullptr) {
      return deferred.has_value() ? with_deferred_error(prepared, *deferred, arena) : prepared;
    }
  }
  // Lazy callees read their arguments as rectangles, so whole-axis
  // references among them are walked to one shared length and agree on
  // shape however far each is populated. Eager callees flatten ranges and
  // have no shape to agree on.
  reads->prepared = call;
  WholeAxisScope scope;
  scope.call = call;
  const Value result = entry.impl(*call, arena, registry, ctx.with_whole_axis_scope(&scope));
  const Value out = reshape.areas.empty() ? result : map_reshaped(result, reshape, arena);
  return deferred.has_value() ? with_deferred_error(out, *deferred, arena) : out;
}

Shaped dispatch_call(const parser::AstNode& node, Arena& arena, const FunctionRegistry& registry,
                     const EvalContext& ctx) {
  // A whole-axis scope belongs to the arguments of the call that installed
  // it; a nested call starts from its own references.
  if (ctx.whole_axis_scope() != nullptr) {
    return dispatch_call(node, arena, registry, ctx.with_whole_axis_scope(nullptr));
  }
  Shaped out;
  LazyCallReads reads;
  out.value = dispatch_call_impl(node, arena, registry, ctx, &out.tail_array, &reads);
  if ((out.value.is_error() || out.value.is_array() || out.tail_array != nullptr) &&
      error_origin() == ErrorOrigin::kReceived) {
    stamp_received_call(node, registry, ctx);
  }
  if (error_handles_minted() && out.tail_array == nullptr) {
    out.value = stamp_call_errors(node, registry, ctx, out.value, arena, reads);
  }
  return out;
}

Value dispatch_external_name_call(const parser::AstNode& node, Arena& arena, const FunctionRegistry& registry,
                                  const EvalContext& ctx) {
  if (ctx.whole_axis_scope() != nullptr) {
    return dispatch_external_name_call(node, arena, registry, ctx.with_whole_axis_scope(nullptr));
  }
  const HostFunctionEntry* host = called_host_function(ctx, node.as_lambda_call_callee().as_external_ref_name());
  if (host == nullptr) {
    return Value::error(ErrorCode::Name);
  }
  return dispatch_host_call(node.as_lambda_call_args(), node.as_lambda_call_arity(), *host, arena, registry, ctx);
}

}  // namespace eval
}  // namespace formulon
