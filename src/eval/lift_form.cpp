#include "eval/lift_form.h"

#include <cstdint>
#include <string_view>

#include "eval/element_lift_scope.h"
#include "eval/eval_context.h"
#include "eval/name_env.h"
#include "eval/tree_walker/dispatch.h"
#include "parser/ast.h"
#include "utils/strings.h"

namespace formulon {
namespace eval {
namespace {

// True for an expression whose value is an array by its form: an array
// constant, a range, an operator over one, or a selector with one among its
// arguments.
bool array_by_form(const parser::AstNode& node);

// True for IF / IFS / CHOOSE / SWITCH with an argument that is an array by its
// form. An operator over such a call lifts whichever branch it picks.
bool selector_with_array_argument(const parser::AstNode& node) {
  if (node.kind() != parser::NodeKind::Call) {
    return false;
  }
  const std::string_view name = strip_future_prefix(node.as_call_name());
  if (!strings::case_insensitive_eq(name, "IF") && !strings::case_insensitive_eq(name, "IFS") &&
      !strings::case_insensitive_eq(name, "CHOOSE") && !strings::case_insensitive_eq(name, "SWITCH")) {
    return false;
  }
  return parser::any_child_node(node, [](const parser::AstNode& arg) { return array_by_form(arg); });
}

bool array_by_form(const parser::AstNode& node) {
  switch (node.kind()) {
    case parser::NodeKind::ArrayLiteral:
    case parser::NodeKind::RangeOp:
      return true;
    case parser::NodeKind::Ref:
      return node.as_ref().is_full_col || node.as_ref().is_full_row;
    case parser::NodeKind::UnaryOp:
    case parser::NodeKind::BinaryOp:
      return parser::any_child_node(node, [](const parser::AstNode& operand) { return array_by_form(operand); });
    default:
      return selector_with_array_argument(node);
  }
}

// True for a name bound to a parameter of a lambda helper's callback.
bool helper_element_name(const parser::AstNode& node, const EvalContext& ctx) {
  if (node.kind() != parser::NodeKind::NameRef || !node.as_name_sheet().empty() || ctx.name_env() == nullptr) {
    return false;
  }
  const NameEnv::Binding* binding = ctx.name_env()->lookup(node.as_name());
  return binding != nullptr && binding->is_lift_element;
}

bool lifts_by_form(const parser::AstNode& node, const EvalContext& ctx) {
  return selector_with_array_argument(node) || helper_element_name(node, ctx);
}

}  // namespace

void note_operator_lift(bool array_operand, const parser::AstNode& operand, const parser::AstNode* other_operand,
                        const EvalContext& ctx) {
  if (!element_lift_active()) {
    return;
  }
  if (array_operand || lifts_by_form(operand, ctx) ||
      (other_operand != nullptr && lifts_by_form(*other_operand, ctx))) {
    note_element_lift();
  }
}

void note_element_argument(const parser::AstNode& arg, const EvalContext& ctx) {
  if (element_lift_active() && helper_element_name(arg, ctx)) {
    note_element_lift();
  }
}

void note_element_arguments(const parser::AstNode& call, const EvalContext& ctx) {
  if (!element_lift_active()) {
    return;
  }
  for (std::uint32_t i = 0; i < call.as_call_arity(); ++i) {
    note_element_argument(call.as_call_arg(i), ctx);
  }
}

}  // namespace eval
}  // namespace formulon
