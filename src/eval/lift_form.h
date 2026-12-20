// The formula forms that make a one-value read an element-wise lift while a
// GROUPBY / PIVOTBY group's function runs (see `element_lift_scope.h`).
//
// An operand lifts by its form, whatever value it produced this time, when it
// is IF / IFS / CHOOSE / SWITCH with an argument that is an array by its form,
// or a lift element by its form: a name bound as a lift element (a LET alias
// of one included), INDEX into one by a single index, or a selector with one
// among its value arms. A lambda helper (MAP, REDUCE, SCAN, BYROW,
// BYCOL, MAKEARRAY) binds each callback parameter as a lift element; an
// unnamed LAMBDA call binds each parameter whose value is not an array. An
// operator over such an operand lifts; a one-value function argument, lookup
// value, INDEX position or size argument lifts for a lift element alone.
// Outside a group's function call nothing is checked.

#ifndef FORMULON_EVAL_LIFT_FORM_H_
#define FORMULON_EVAL_LIFT_FORM_H_

namespace formulon {

namespace parser {
class AstNode;
}  // namespace parser

namespace eval {

class EvalContext;

/// Notes the lift of an operator reading `operand`: when an operand value is
/// an array (`array_operand`), or when `operand` or `other_operand` (may be
/// null) lifts by its form.
void note_operator_lift(bool array_operand, const parser::AstNode& operand, const parser::AstNode* other_operand,
                        const EvalContext& ctx);

/// True for a name bound as a lift element, INDEX into one by a single index, or IF / IFS /
/// CHOOSE / SWITCH / IFERROR with such an expression among its value arms.
bool lift_element_by_form(const parser::AstNode& node, const EvalContext& ctx);

/// Notes the lift of a one-value argument written as a lift element by its
/// form (`lift_element_by_form`).
void note_element_argument(const parser::AstNode& arg, const EvalContext& ctx);

/// `note_element_argument` over each argument of `call`.
void note_element_arguments(const parser::AstNode& call, const EvalContext& ctx);

}  // namespace eval
}  // namespace formulon

#endif  // FORMULON_EVAL_LIFT_FORM_H_
