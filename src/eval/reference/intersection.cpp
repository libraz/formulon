//
// Implementation of the rectangle-resolution routines
// (`eval_reference_area`, `resolve_range_endpoint`,
// `compute_intersect_rect`) that the intersect operator, ROWS/COLUMNS,
// CELL("address",...), AREAS, and spill-anchor recovery all share. These
// routines walk a reference-shaped AST (`Ref`, `RangeOp`, a
// reference-returning `Call`) into a bare rectangle WITHOUT
// dereferencing the cells; the contract lives in
// `eval/range_resolvers.h`.

#include "eval/reference/intersection.h"

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <optional>
#include <string_view>
#include <utility>

#include "defined_name.h"
#include "eval/coerce.h"
#include "eval/declared_rect.h"
#include "eval/defined_name_resolve.h"
#include "eval/eval_context.h"
#include "eval/external_ref.h"
#include "eval/function_registry.h"
#include "eval/lazy_impls.h"
#include "eval/name_env.h"
#include "eval/name_env_resolve.h"
#include "eval/reference/common.h"
#include "eval/reference/deref.h"
#include "eval/reference/ops.h"
#include "eval/reference/ref_value.h"
#include "eval/structured_ref_project.h"
#include "eval/tree_walker/dispatch.h"
#include "eval/tree_walker_lazy_table.h"
#include "parser/ast.h"
#include "parser/reference.h"
#include "sheet.h"
#include "sheet_name.h"
#include "utils/arena.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace eval {

namespace {

// Which argument slots can hand their reference through as the call's result, per `RefResult`.

constexpr bool carries_first(std::uint32_t index) {
  return index == 0U;
}
constexpr bool carries_if_branch(std::uint32_t index) {
  return index == 1U || index == 2U;
}
constexpr bool carries_choose_value(std::uint32_t index) {
  return index >= 1U;
}
constexpr bool carries_ifs_value(std::uint32_t index) {
  return index % 2U == 1U;
}
// SWITCH(expr, value1, result1, ..., [default]): results sit at even indices
// from 2, and an even arity leaves a trailing default.
constexpr bool carries_switch_result(std::uint32_t index, std::uint32_t arity) {
  return (index >= 2U && index % 2U == 0U) || (arity % 2U == 0U && index + 1U == arity);
}
// XLOOKUP returns a slice of return_array, or if_not_found when nothing matches.
constexpr bool carries_xlookup_result(std::uint32_t index) {
  return index == 2U || index == 3U;
}

}  // namespace

bool is_reference_call_name(std::string_view name) noexcept {
  const LazyEntry* entry = find_lazy_entry(strip_future_prefix(name));
  return entry != nullptr && entry->ref_result != RefResult::kNone && entry->ref_result != RefResult::kProjected;
}

// A call that may return a reference, known only once evaluated: a LAMBDA a name or a parameter holds, or an unknown
// name. A built-in answers by its kind; a host function returns values only.
bool calls_user_function(std::string_view name, const FunctionRegistry& registry, const EvalContext& ctx) noexcept {
  const std::string_view bare = strip_future_prefix(name);
  if (find_lazy_entry(bare) != nullptr || lookup_on_current_host(registry, bare) != nullptr) {
    return false;
  }
  const NameEnv* env = ctx.name_env();
  if ((env != nullptr && env->lookup(bare) != nullptr) || find_defined_name(ctx, bare) != nullptr) {
    return true;
  }
  const Workbook* wb = ctx.workbook();
  return wb == nullptr || wb->find_called_host_function(name) == nullptr;
}

bool is_reference_producer(const parser::AstNode& node) {
  return node.kind() == parser::NodeKind::SpillRef ||
         (node.kind() == parser::NodeKind::Call && is_reference_call_name(node.as_call_name())) ||
         is_evaluated_reference(node);
}

bool is_reference_carrying_arg(std::string_view call_name, std::uint32_t arg_index, std::uint32_t arity) noexcept {
  const LazyEntry* entry = find_lazy_entry(strip_future_prefix(call_name));
  if (entry == nullptr || arg_index >= arity) {
    return false;
  }
  switch (entry->ref_result) {
    case RefResult::kArg0:
      return carries_first(arg_index);
    case RefResult::kIfBranch:
      return carries_if_branch(arg_index);
    case RefResult::kChooseValue:
      return carries_choose_value(arg_index);
    case RefResult::kIfsValue:
      return carries_ifs_value(arg_index);
    case RefResult::kSwitchResult:
      return carries_switch_result(arg_index, arity);
    case RefResult::kXlookupResult:
      return carries_xlookup_result(arg_index);
    case RefResult::kNone:
    case RefResult::kBuilds:
    case RefResult::kTrimmed:
    case RefResult::kProjected:
      break;
  }
  return false;
}

namespace {

// Why an operand of `:` or ` ` gave no rectangle: `own` when it evaluated to the error `code`, else it is a value or
// a shape that is no usable reference. An own error answers before any operand's kind (`5:NA()` is #N/A), and keeps
// the origin handle it was evaluated with.
struct OperandFault {
  ErrorCode code = ErrorCode::Value;
  bool own = false;
  std::uint32_t handle = 0U;

  // The fault of an operand that evaluated to `v`: its own error, else `kind` as a kind fault.
  static OperandFault of(const Value& v, ErrorCode kind) {
    return v.is_error() ? OperandFault{v.as_error(), true, v.error_handle()} : OperandFault{kind, false};
  }
};

bool reference_area(const parser::AstNode& node, Arena& arena, const FunctionRegistry& registry, const EvalContext& ctx,
                    std::string_view* out_sheet, RefArea* out_area, OperandFault* fault) {
  const Value ref = eval_node_ref(node, arena, registry, ctx);
  if (!ref.is_ref()) {
    *fault = OperandFault::of(ref, ErrorCode::Value);
    return false;
  }
  if (!one_area_of(ref, ctx, out_sheet, out_area)) {
    *fault = OperandFault{ErrorCode::Ref, false};
    return false;
  }
  return true;
}

// A shape that is no reference: the error it evaluates to, else `code` as a kind fault. Not evaluated under
// `EndpointRead::kKindOnly`.
bool non_reference_operand(const parser::AstNode& node, ErrorCode code, Arena& arena, const FunctionRegistry& registry,
                           const EvalContext& ctx, OperandFault* fault, EndpointRead read = EndpointRead::kEvaluate) {
  if (read == EndpointRead::kKindOnly) {
    *fault = OperandFault{code, false};
    return false;
  }
  const Value v = eval_node(node, arena, registry, ctx);
  *fault = OperandFault::of(v, code);
  return false;
}

bool resolve_endpoint(const parser::AstNode& endpoint, Arena& arena, const FunctionRegistry& registry,
                      const EvalContext& ctx, std::string_view* out_sheet, std::uint32_t* out_top_row,
                      std::uint32_t* out_left_col, std::uint32_t* out_bottom_row, std::uint32_t* out_right_col,
                      OperandFault* fault, EndpointRead read = EndpointRead::kEvaluate);
bool resolve_endpoints(const parser::AstNode& range, Arena& arena, const FunctionRegistry& registry,
                       const EvalContext& ctx, std::string_view* out_sheet, std::uint32_t* out_top_row,
                       std::uint32_t* out_left_col, std::uint32_t* out_bottom_row, std::uint32_t* out_right_col,
                       OperandFault* fault, EndpointRead read = EndpointRead::kEvaluate);

}  // namespace

bool eval_reference_area(const parser::AstNode& node, Arena& arena, const FunctionRegistry& registry,
                         const EvalContext& ctx, std::string_view* out_sheet, RefArea* out_area, Value* out_err) {
  OperandFault fault;
  if (!reference_area(node, arena, registry, ctx, out_sheet, out_area, &fault)) {
    *out_err = Value::error(fault.code, fault.handle);
    return false;
  }
  return true;
}

bool eval_reference_sheet(const parser::AstNode& node, Arena& arena, const FunctionRegistry& registry,
                          const EvalContext& ctx, std::string_view* out_sheet, Value* out_err) {
  const Value ref = eval_node_ref(node, arena, registry, ctx);
  if (!ref.is_ref()) {
    const OperandFault fault = OperandFault::of(ref, ErrorCode::Value);
    *out_err = Value::error(fault.code, fault.handle);
    return false;
  }
  RefArea area{};
  if (one_area_of(ref, ctx, out_sheet, &area)) {
    return true;
  }
  const RefView view = ref.as_ref();
  if (view.form != RefForm::kUnion || view.book != 0U || view.area_count == 0U ||
      !ref_sheet_name(ctx, view.areas[0].sheet_first, out_sheet)) {
    *out_err = Value::error(ErrorCode::Ref);
    return false;
  }
  // A bare area and one qualified with the formula's own sheet lie on the same sheet; two sheets are #VALUE!.
  const auto sheet_of = [&ctx](const RefArea& member) -> const Sheet* {
    if (member.sheet_first != member.sheet_last) {
      return nullptr;
    }
    std::string_view name;
    if (!ref_sheet_name(ctx, member.sheet_first, &name)) {
      return nullptr;
    }
    return name.empty() ? ctx.current_sheet() : &ctx.workbook()->sheet(member.sheet_first);
  };
  const Sheet* const sheet = sheet_of(view.areas[0]);
  for (std::uint32_t i = 0; i < view.area_count; ++i) {
    if (sheet == nullptr || sheet_of(view.areas[i]) != sheet) {
      *out_err = Value::error(ErrorCode::Value);
      return false;
    }
  }
  if (ref.ref_is_dynamic()) {
    for (std::uint32_t i = 0; i < view.area_count; ++i) {
      ctx.note_dynamic_read(*out_sheet, ref_area_rect(view.areas[i]));
    }
  }
  return true;
}

namespace {

// A name standing as an endpoint (`A1:MyName`, `A1:[0]!MyName`) denotes the reference its
// value is. On Excel 365 an undefined name is #NAME?, an
// error-valued name surfaces its error, and any other non-reference value
// (a constant, an expression, text) is #VALUE!.
bool resolve_name_endpoint(const parser::AstNode& node, Arena& arena, const FunctionRegistry& registry,
                           const EvalContext& ctx, std::string_view* out_sheet, std::uint32_t* out_top_row,
                           std::uint32_t* out_left_col, std::uint32_t* out_bottom_row, std::uint32_t* out_right_col,
                           OperandFault* fault) {
  const Workbook* wb = ctx.workbook();
  if (wb == nullptr) {
    *fault = OperandFault{ErrorCode::Name, true};
    return false;
  }
  const DefinedName* def = nullptr;
  if (parser::is_self_book_name_ref(node)) {
    def = find_self_book_defined_name(*wb, node.as_external_ref_name());
  } else if (const std::string_view sheet = node.as_name_sheet(); !sheet.empty()) {
    if (wb->sheet_index_by_name(sheet) >= wb->sheet_count()) {
      *fault = OperandFault{ErrorCode::Ref, true};
      return false;
    }
    def = find_sheet_defined_name(*wb, sheet, node.as_name());
  } else {
    // `resolve_name_ast` already looked through a LET binding with a
    // reference; one reaching here is bound to a plain value.
    if (ctx.name_env() != nullptr) {
      if (const auto* binding = ctx.name_env()->lookup(node.as_name()); binding != nullptr) {
        const auto read = [&](const Value& ref) {
          return deref_shaped(ref, arena, registry, ctx, ReadCount::kCounted);
        };
        const Value bound = NameEnv::binding_value(*binding, arena, read);
        *fault = OperandFault::of(bound, ErrorCode::Value);
        return false;
      }
    }
    def = find_defined_name(ctx, node.as_name());
  }
  DefinedNameFrame frame;
  EvalContext body_ctx = ctx;
  const parser::AstNode* body = prepare_defined_name_body(def, arena, ctx, &frame, &body_ctx, &fault->code);
  if (body == nullptr) {
    fault->own = true;
    return false;
  }
  const parser::NodeKind k = body->kind();
  if (k == parser::NodeKind::Ref || k == parser::NodeKind::RangeOp || k == parser::NodeKind::NameRef ||
      k == parser::NodeKind::SpillRef || k == parser::NodeKind::StructuredRef || parser::is_self_book_name_ref(*body) ||
      (k == parser::NodeKind::Call && is_reference_call_name(body->as_call_name()))) {
    return resolve_endpoint(*body, arena, registry, body_ctx, out_sheet, out_top_row, out_left_col, out_bottom_row,
                            out_right_col, fault);
  }
  return non_reference_operand(*body, ErrorCode::Value, arena, registry, body_ctx, fault);
}

// Forwards a read to the observer it wraps and records that one happened.
struct ReadTap {
  DynamicReadCallback next = nullptr;
  void* next_data = nullptr;
  bool hit = false;
};

void tap_read(void* user_data, std::string_view sheet, const DeclaredRect& rect) {
  auto* tap = static_cast<ReadTap*>(user_data);
  tap->hit = true;
  tap->next(tap->next_data, sheet, rect);
}

}  // namespace

namespace {

// Whether the sheet spelling `sheet` resolves to `target`; without a workbook, the case fold of its name.
bool names_sheet(const EvalContext& ctx, std::string_view sheet, const Sheet& target) {
  const Workbook* wb = ctx.workbook();
  return wb == nullptr ? sheet_names::equal(target.name(), sheet) : wb->sheet_by_name(sheet) == &target;
}

}  // namespace

bool merge_range_endpoint_sheets(const parser::AstNode& lhs, std::string_view lhs_sheet, const parser::AstNode& rhs,
                                 std::string_view rhs_sheet, const EvalContext& ctx, std::string_view* out_sheet,
                                 ErrorCode* out_err) {
  if (lhs_sheet.empty() && rhs_sheet.empty()) {
    *out_sheet = {};
    return true;
  }
  if (!lhs_sheet.empty() && !rhs_sheet.empty()) {
    if (!same_sheet_spelling(ctx.workbook(), lhs_sheet, rhs_sheet)) {
      *out_err = ErrorCode::Value;
      return false;
    }
    *out_sheet = lhs_sheet;
    return true;
  }
  const parser::AstNode& qualified = lhs_sheet.empty() ? rhs : lhs;
  const std::string_view sheet = lhs_sheet.empty() ? rhs_sheet : lhs_sheet;
  *out_sheet = sheet;
  // `Sheet2!A1:B2` qualifies both corners; a right qualifier, one that came out of a name or a call, or one beside a
  // union (`Sheet2!A1:(B1,C1)`) does not reach the bare side, which stays on the formula's own sheet.
  const bool literal = !lhs_sheet.empty() &&
                       (qualified.kind() == parser::NodeKind::Ref || qualified.kind() == parser::NodeKind::RangeOp) &&
                       rhs.kind() != parser::NodeKind::UnionOp;
  if (literal || ctx.current_sheet() == nullptr || names_sheet(ctx, sheet, *ctx.current_sheet())) {
    return true;
  }
  *out_err = ErrorCode::Value;
  return false;
}

namespace {

// The rectangle of the one-area reference `node` evaluates to (a reference binding, a reference-returning call); a
// whole-axis one only with `allow_whole_axis`, else #VALUE! as a whole-axis token gives.
bool evaluated_ref_rect(const parser::AstNode& node, bool allow_whole_axis, Arena& arena,
                        const FunctionRegistry& registry, const EvalContext& ctx, std::string_view* out_sheet,
                        std::uint32_t* out_top_row, std::uint32_t* out_left_col, std::uint32_t* out_bottom_row,
                        std::uint32_t* out_right_col, OperandFault* fault) {
  RefArea area{};
  if (!reference_area(node, arena, registry, ctx, out_sheet, &area, fault)) {
    return false;
  }
  if (!allow_whole_axis && (area.whole_col != 0U || area.whole_row != 0U)) {
    *fault = OperandFault{ErrorCode::Value, false};
    return false;
  }
  *out_top_row = area.row_first;
  *out_left_col = area.col_first;
  *out_bottom_row = area.row_last;
  *out_right_col = area.col_last;
  return true;
}

// The book an operand of `:` lies in, as the spelling states it: another book's path and name, or empty for this one.
std::pair<std::string_view, std::string_view> operand_book(const parser::AstNode& operand) {
  if (operand.kind() == parser::NodeKind::ExternalRef && !parser::is_self_book_name_ref(operand)) {
    return {operand.as_external_ref_path(), operand.as_external_ref_book()};
  }
  return {};
}

// True when two operands of the `:` chain `range` name different books.
bool spans_books(const parser::AstNode& range) {
  const auto first = operand_book(range.as_range_operand(0));
  for (std::uint32_t i = 1; i < range.as_range_arity(); ++i) {
    if (operand_book(range.as_range_operand(i)) != first) {
      return true;
    }
  }
  return false;
}

bool resolve_endpoint(const parser::AstNode& endpoint, Arena& arena, const FunctionRegistry& registry,
                      const EvalContext& ctx, std::string_view* out_sheet, std::uint32_t* out_top_row,
                      std::uint32_t* out_left_col, std::uint32_t* out_bottom_row, std::uint32_t* out_right_col,
                      OperandFault* fault, EndpointRead read) {
  // A LET-bound endpoint (`A1:r`) stands for the reference it was bound to.
  const parser::AstNode& node = resolve_name_ast(endpoint, ctx.name_env());
  if (is_literal_reference(node)) {
    return evaluated_ref_rect(node, /*allow_whole_axis=*/false, arena, registry, ctx, out_sheet, out_top_row,
                              out_left_col, out_bottom_row, out_right_col, fault);
  }
  if (node.kind() == parser::NodeKind::Ref) {
    const parser::Reference& r = node.as_ref();
    // Whole-column / whole-row refs cannot anchor an endpoint composition
    // because the union rectangle would be unbounded; surface #VALUE! to
    // match `expand_range`'s existing degradation for these shapes.
    if (r.is_full_col || r.is_full_row) {
      *fault = OperandFault{ErrorCode::Value, false};
      return false;
    }
    const Expected<DeclaredRect, ErrorCode> rect = ctx.declared_range_rect_or_bare(r, r);
    if (!rect) {
      *fault = OperandFault{rect.error(), false};
      return false;
    }
    *out_sheet = r.sheet;
    *out_top_row = rect.value().row_first;
    *out_left_col = rect.value().col_first;
    *out_bottom_row = rect.value().row_last;
    *out_right_col = rect.value().col_last;
    return true;
  }
  if (node.kind() == parser::NodeKind::RangeOp) {
    // CHOOSE / IF can pick a range-shaped child (e.g. `CHOOSE(1, A1:B2,
    // A1:B3)` or `IF(TRUE, A1:B3, A1:B3)`). Resolve each side as an
    // endpoint and union the rectangles so callers see the full picked
    // range, matching Excel's `ROWS(IF(...))` / `COLUMNS(CHOOSE(...))`
    // semantics. Plain intersect-operand callers don't reach this branch
    // because they split RangeOp themselves before recursing.
    return resolve_endpoints(node, arena, registry, ctx, out_sheet, out_top_row, out_left_col, out_bottom_row,
                             out_right_col, fault, read);
  }
  if (node.kind() == parser::NodeKind::Call) {
    if (!is_reference_call_name(node.as_call_name()) && !calls_user_function(node.as_call_name(), registry, ctx)) {
      return non_reference_operand(node, ErrorCode::Value, arena, registry, ctx, fault, read);
    }
    return evaluated_ref_rect(node, /*allow_whole_axis=*/true, arena, registry, ctx, out_sheet, out_top_row,
                              out_left_col, out_bottom_row, out_right_col, fault);
  }
  // A call on an external-book name cannot return a reference.
  if (parser::is_external_name_call(node)) {
    return non_reference_operand(node, ErrorCode::Value, arena, registry, ctx, fault, read);
  }
  // A LET, a lambda call, an `@`, an intersection or a spill reference names its rectangle once evaluated, as a
  // reference-returning call does.
  if (node.kind() == parser::NodeKind::LetBinding || node.kind() == parser::NodeKind::LambdaCall ||
      node.kind() == parser::NodeKind::ImplicitIntersection || node.kind() == parser::NodeKind::IntersectOp ||
      node.kind() == parser::NodeKind::SpillRef) {
    if (!evaluated_ref_rect(node, /*allow_whole_axis=*/true, arena, registry, ctx, out_sheet, out_top_row, out_left_col,
                            out_bottom_row, out_right_col, fault)) {
      return false;
    }
    // The spill region grows and shrinks with its anchor's formula.
    if (node.kind() == parser::NodeKind::SpillRef) {
      ctx.note_dynamic_read(*out_sheet, DeclaredRect{*out_top_row, *out_bottom_row, *out_left_col, *out_right_col});
    }
    return true;
  }
  // A union endpoint stands for the box of its areas.
  if (node.kind() == parser::NodeKind::UnionOp) {
    const Value ref = eval_node_ref(node, arena, registry, ctx);
    const Value box = ref.is_ref() ? ref_range(ref, ref, arena, ctx) : ref;
    RefArea area{};
    if (!box.is_ref() || !one_area_of(box, ctx, out_sheet, &area)) {
      *fault = OperandFault::of(box, ErrorCode::Value);
      return false;
    }
    *out_top_row = area.row_first;
    *out_left_col = area.col_first;
    *out_bottom_row = area.row_last;
    *out_right_col = area.col_last;
    return true;
  }
  if (node.kind() == parser::NodeKind::NameRef || parser::is_self_book_name_ref(node)) {
    return resolve_name_endpoint(node, arena, registry, ctx, out_sheet, out_top_row, out_left_col, out_bottom_row,
                                 out_right_col, fault);
  }
  if (node.kind() == parser::NodeKind::StructuredRef) {
    parser::Reference lhs{};
    parser::Reference rhs{};
    if (!reference_endpoint_pair(node, &lhs, &rhs, ctx, &fault->code)) {
      fault->own = true;
      return false;
    }
    *out_sheet = lhs.sheet;
    *out_top_row = lhs.row;
    *out_left_col = lhs.col;
    *out_bottom_row = rhs.row;
    *out_right_col = rhs.col;
    return true;
  }
  // A sheet-span reference cannot anchor a `:` chain, like a whole-axis reference.
  if (node.kind() == parser::NodeKind::Ref3D) {
    *fault = OperandFault{three_d_reference_error(node), false};
    return false;
  }
  // Anything else (BinaryOp, ArrayLiteral, etc.) is not a recognized range
  // endpoint shape.
  return non_reference_operand(node, ErrorCode::Ref, arena, registry, ctx, fault, read);
}

// Every operand is evaluated once, left to right. The first one that evaluates to an error answers; a kind fault
// before it (a value, a whole axis, sheets that differ) stands only when no later operand errs.
bool resolve_endpoints(const parser::AstNode& range, Arena& arena, const FunctionRegistry& registry,
                       const EvalContext& ctx, std::string_view* out_sheet, std::uint32_t* out_top_row,
                       std::uint32_t* out_left_col, std::uint32_t* out_bottom_row, std::uint32_t* out_right_col,
                       OperandFault* fault, EndpointRead read) {
  // Ends in different books make no range (#VALUE!), as `ref_range` rules for evaluated references; an
  // other-book name that does not resolve reports its own error (`A1:[1]!nm` through a link with no cache is #NAME?).
  const bool books_differ = spans_books(range);
  std::optional<OperandFault> kind;
  std::string_view sheet;
  std::uint32_t top = 0;
  std::uint32_t left = 0;
  std::uint32_t bottom = 0;
  std::uint32_t right = 0;
  // An endpoint that noted a dynamic read makes the whole box one.
  ReadTap tap{ctx.dynamic_read_callback(), ctx.dynamic_read_user_data()};
  const EvalContext operand_ctx = tap.next != nullptr ? ctx.with_dynamic_read_callback(&tap_read, &tap) : ctx;
  for (std::uint32_t i = 0; i < range.as_range_arity(); ++i) {
    const parser::AstNode& operand = range.as_range_operand(i);
    std::string_view op_sheet;
    std::uint32_t op_top = 0;
    std::uint32_t op_left = 0;
    std::uint32_t op_bottom = 0;
    std::uint32_t op_right = 0;
    OperandFault op_fault;
    bool resolved = false;
    if (books_differ && operand.kind() == parser::NodeKind::ExternalRef) {
      const Value name =
          operand.as_external_ref_name().empty() ? Value::blank() : eval_node(operand, arena, registry, operand_ctx);
      op_fault = OperandFault::of(name, ErrorCode::Value);
    } else {
      resolved = resolve_endpoint(operand, arena, registry, operand_ctx, &op_sheet, &op_top, &op_left, &op_bottom,
                                  &op_right, &op_fault, read);
    }
    if (!resolved) {
      if (op_fault.own || read == EndpointRead::kKindOnly) {
        *fault = op_fault;
        return false;
      }
      kind = kind.value_or(op_fault);
      continue;
    }
    if (kind) {
      continue;
    }
    if (i == 0U) {
      sheet = op_sheet;
      top = op_top;
      left = op_left;
      bottom = op_bottom;
      right = op_right;
      continue;
    }
    // Past the first link the left side is the chain written so far.
    const parser::AstNode& lhs = i == 1U ? range.as_range_operand(0) : range;
    if (!merge_range_endpoint_sheets(lhs, sheet, operand, op_sheet, ctx, &sheet, &op_fault.code)) {
      kind = OperandFault{op_fault.code, false};
      continue;
    }
    top = std::min(top, op_top);
    left = std::min(left, op_left);
    bottom = std::max(bottom, op_bottom);
    right = std::max(right, op_right);
  }
  if (kind) {
    *fault = *kind;
    return false;
  }
  if (tap.hit) {
    ctx.note_dynamic_read(sheet, DeclaredRect{top, bottom, left, right});
  }
  *out_sheet = sheet;
  *out_top_row = top;
  *out_left_col = left;
  *out_bottom_row = bottom;
  *out_right_col = right;
  return true;
}

bool intersect_rect(const parser::AstNode& lhs, const parser::AstNode& rhs, Arena& arena,
                    const FunctionRegistry& registry, const EvalContext& ctx, std::string_view* out_sheet,
                    std::uint32_t* out_top_row, std::uint32_t* out_left_col, std::uint32_t* out_bottom_row,
                    std::uint32_t* out_right_col, bool* out_disjoint, OperandFault* fault);

// Resolves an `IntersectOp` operand AST into a rectangle. Accepts the
// same shapes the `:` operator produces: a `RangeOp` over two
// `resolve_range_endpoint`-compatible endpoints, a single `Ref`, or a
// reference-returning `Call`. Whole-column / whole-row inputs surface
// `#VALUE!`; mismatched cross-sheet endpoints surface `#REF!`. Returns
// true on success and writes the inclusive 0-based rectangle.
bool resolve_intersect_operand(const parser::AstNode& node, Arena& arena, const FunctionRegistry& registry,
                               const EvalContext& ctx, std::string_view* out_sheet, std::uint32_t* out_top_row,
                               std::uint32_t* out_left_col, std::uint32_t* out_bottom_row, std::uint32_t* out_right_col,
                               OperandFault* fault) {
  if (node.kind() == parser::NodeKind::IntersectOp) {
    // Left-associative chain: `(lhs rhs)` is itself an intersection
    // rectangle. A disjoint inner intersection has no overlapping cells,
    // so an enclosing intersection is necessarily empty too -> #NULL!.
    bool inner_disjoint = false;
    if (!intersect_rect(node.as_intersect_lhs(), node.as_intersect_rhs(), arena, registry, ctx, out_sheet, out_top_row,
                        out_left_col, out_bottom_row, out_right_col, &inner_disjoint, fault)) {
      return false;
    }
    if (inner_disjoint) {
      *fault = OperandFault{ErrorCode::Null, true};
      return false;
    }
    return true;
  }
  if (is_literal_reference(node)) {
    return evaluated_ref_rect(node, /*allow_whole_axis=*/true, arena, registry, ctx, out_sheet, out_top_row,
                              out_left_col, out_bottom_row, out_right_col, fault);
  }
  // A full-axis endpoint carries a meaningful coordinate only on its bounded
  // axis, so its rectangle comes from the shared derivation rather than from
  // the endpoints' raw row/col fields. Both spellings reach here: the single
  // `Ref` the parser folds `A:A` / `1:1` into, and the `RangeOp` over two
  // same-axis whole `Ref`s that `A:C` produces. The latter is a valid
  // intersect operand in Excel (`A:C B:B`) that the endpoint-union path below
  // cannot express, because a full-axis endpoint has no bounded corner to
  // union. Every other shape — a bounded pair, or one the derivation names no
  // rectangle for — falls through to its existing resolution.
  parser::Reference rect_lhs{};
  parser::Reference rect_rhs{};
  if (reference_endpoint_pair(node, &rect_lhs, &rect_rhs, ctx)) {
    const Expected<DeclaredRect, ErrorCode> rect = declared_rect(rect_lhs, rect_rhs);
    if (rect && rect.value().whole_axis) {
      // The parser keeps the sheet qualifier on the left endpoint.
      *out_sheet = rect_lhs.sheet;
      *out_top_row = rect.value().row_first;
      *out_left_col = rect.value().col_first;
      *out_bottom_row = rect.value().row_last;
      *out_right_col = rect.value().col_last;
      return true;
    }
  }
  if (node.kind() == parser::NodeKind::RangeOp) {
    return resolve_endpoints(node, arena, registry, ctx, out_sheet, out_top_row, out_left_col, out_bottom_row,
                             out_right_col, fault);
  }
  // Single `Ref` or reference-returning `Call` -> 1x1 rectangle (or the
  // synthesized rectangle from OFFSET / INDIRECT).
  return resolve_endpoint(node, arena, registry, ctx, out_sheet, out_top_row, out_left_col, out_bottom_row,
                          out_right_col, fault);
}

// Both operands are evaluated; the first error operand answers before either one's kind fault.
bool intersect_rect(const parser::AstNode& lhs, const parser::AstNode& rhs, Arena& arena,
                    const FunctionRegistry& registry, const EvalContext& ctx, std::string_view* out_sheet,
                    std::uint32_t* out_top_row, std::uint32_t* out_left_col, std::uint32_t* out_bottom_row,
                    std::uint32_t* out_right_col, bool* out_disjoint, OperandFault* fault) {
  *out_disjoint = false;
  std::string_view lhs_sheet;
  std::string_view rhs_sheet;
  std::uint32_t lhs_top = 0;
  std::uint32_t lhs_left = 0;
  std::uint32_t lhs_bottom = 0;
  std::uint32_t lhs_right = 0;
  std::uint32_t rhs_top = 0;
  std::uint32_t rhs_left = 0;
  std::uint32_t rhs_bottom = 0;
  std::uint32_t rhs_right = 0;
  OperandFault lhs_fault;
  if (!resolve_intersect_operand(lhs, arena, registry, ctx, &lhs_sheet, &lhs_top, &lhs_left, &lhs_bottom, &lhs_right,
                                 &lhs_fault)) {
    if (lhs_fault.own ||
        resolve_intersect_operand(rhs, arena, registry, ctx, &rhs_sheet, &rhs_top, &rhs_left, &rhs_bottom, &rhs_right,
                                  fault) ||
        !fault->own) {
      *fault = lhs_fault;
    }
    return false;
  }
  if (!resolve_intersect_operand(rhs, arena, registry, ctx, &rhs_sheet, &rhs_top, &rhs_left, &rhs_bottom, &rhs_right,
                                 fault)) {
    return false;
  }
  const auto merged = merge_sheet_qualifiers(lhs_sheet, rhs_sheet, ctx.workbook());
  if (!merged) {
    *fault = OperandFault{merged.error(), false};
    return false;
  }
  *out_sheet = merged.value();
  const std::uint32_t r1 = std::max(lhs_top, rhs_top);
  const std::uint32_t r2 = std::min(lhs_bottom, rhs_bottom);
  const std::uint32_t c1 = std::max(lhs_left, rhs_left);
  const std::uint32_t c2 = std::min(lhs_right, rhs_right);
  if (r1 > r2 || c1 > c2) {
    *out_disjoint = true;
    return true;
  }
  *out_top_row = r1;
  *out_left_col = c1;
  *out_bottom_row = r2;
  *out_right_col = c2;
  return true;
}

}  // namespace

bool resolve_range_endpoint(const parser::AstNode& node, Arena& arena, const FunctionRegistry& registry,
                            const EvalContext& ctx, std::string_view* out_sheet, std::uint32_t* out_top_row,
                            std::uint32_t* out_left_col, std::uint32_t* out_bottom_row, std::uint32_t* out_right_col,
                            ErrorCode* out_err) {
  OperandFault fault;
  if (!resolve_endpoint(node, arena, registry, ctx, out_sheet, out_top_row, out_left_col, out_bottom_row, out_right_col,
                        &fault)) {
    *out_err = fault.code;
    return false;
  }
  return true;
}

bool resolve_range_endpoints(const parser::AstNode& range, Arena& arena, const FunctionRegistry& registry,
                             const EvalContext& ctx, std::string_view* out_sheet, std::uint32_t* out_top_row,
                             std::uint32_t* out_left_col, std::uint32_t* out_bottom_row, std::uint32_t* out_right_col,
                             ErrorCode* out_err, EndpointRead read) {
  OperandFault fault;
  if (!resolve_endpoints(range, arena, registry, ctx, out_sheet, out_top_row, out_left_col, out_bottom_row,
                         out_right_col, &fault, read)) {
    *out_err = fault.code;
    return false;
  }
  return true;
}

bool compute_intersect_rect(const parser::AstNode& lhs, const parser::AstNode& rhs, Arena& arena,
                            const FunctionRegistry& registry, const EvalContext& ctx, std::string_view* out_sheet,
                            std::uint32_t* out_top_row, std::uint32_t* out_left_col, std::uint32_t* out_bottom_row,
                            std::uint32_t* out_right_col, bool* out_disjoint, ErrorCode* out_err) {
  OperandFault fault;
  if (!intersect_rect(lhs, rhs, arena, registry, ctx, out_sheet, out_top_row, out_left_col, out_bottom_row,
                      out_right_col, out_disjoint, &fault)) {
    *out_err = fault.code;
    return false;
  }
  return true;
}

namespace {

bool union_has_ref3d(const parser::AstNode& node) {
  switch (node.kind()) {
    case parser::NodeKind::Ref3D:
      return true;
    case parser::NodeKind::UnionOp:
    case parser::NodeKind::RangeOp:
    case parser::NodeKind::IntersectOp:
      return parser::any_child_node(node, [](const parser::AstNode& child) { return union_has_ref3d(child); });
    default:
      return false;
  }
}

// The sheet an area spells: a `Ref`'s qualifier, the first qualifier of a `:`
// chain, else the formula's sheet. False for an area whose sheet is not spelled.
bool spelled_area_sheet(const parser::AstNode& area, std::string_view home, std::string_view* out) {
  if (area.kind() == parser::NodeKind::Ref) {
    *out = area.as_ref().sheet.empty() ? home : area.as_ref().sheet;
    return true;
  }
  if (area.kind() != parser::NodeKind::RangeOp) {
    return false;
  }
  *out = home;
  for (std::uint32_t i = 0; i < area.as_range_arity(); ++i) {
    const parser::AstNode& operand = area.as_range_operand(i);
    if (operand.kind() != parser::NodeKind::Ref) {
      return false;
    }
    if (!operand.as_ref().sheet.empty()) {
      *out = operand.as_ref().sheet;
      return true;
    }
  }
  return true;
}

// Writes the first spelled sheet to `*first`; false once an area names another sheet.
bool union_areas_share_sheet(const parser::AstNode& node, const EvalContext& ctx, std::string_view home,
                             std::string_view* first, bool* have_first) {
  if (node.kind() == parser::NodeKind::UnionOp) {
    for (std::uint32_t i = 0; i < node.as_union_arity(); ++i) {
      if (!union_areas_share_sheet(node.as_union_child(i), ctx, home, first, have_first)) {
        return false;
      }
    }
    return true;
  }
  std::string_view sheet;
  if (!spelled_area_sheet(node, home, &sheet)) {
    return true;
  }
  if (!*have_first) {
    *first = sheet;
    *have_first = true;
    return true;
  }
  return same_sheet_spelling(ctx.workbook(), *first, sheet);
}

}  // namespace

bool names_other_sheet(const Workbook* wb, std::string_view sheet, const Sheet* own) noexcept {
  const Sheet* named = wb == nullptr || sheet.empty() ? nullptr : wb->sheet_by_name(sheet);
  return named != nullptr && named != own;
}

bool same_sheet_spelling(const Workbook* wb, std::string_view a, std::string_view b) noexcept {
  if (a == b) {
    return true;
  }
  if (wb == nullptr) {
    return sheet_names::equal(a, b);
  }
  const std::size_t index = wb->sheet_index_by_name(a);
  return index != Workbook::kNoSheet && index == wb->sheet_index_by_name(b);
}

std::optional<ErrorCode> union_reference_error(const parser::AstNode& union_node, const EvalContext& ctx) {
  if (union_has_ref3d(union_node)) {
    return ErrorCode::Name;
  }
  const std::string_view home =
      ctx.current_sheet() != nullptr ? std::string_view(ctx.current_sheet()->name()) : std::string_view();
  std::string_view first;
  bool have_first = false;
  if (!union_areas_share_sheet(union_node, ctx, home, &first, &have_first)) {
    return ErrorCode::Value;
  }
  return std::nullopt;
}

}  // namespace eval
}  // namespace formulon
