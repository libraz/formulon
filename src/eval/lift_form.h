// The formula forms that make a one-value read an element-wise lift while a
// GROUPBY / PIVOTBY group's function runs (see `element_lift_scope.h`).
//
// An operand lifts by its form, whatever value it produced this time, when it
// is IF / IFS / CHOOSE / SWITCH with an argument that is an array by its form,
// or a name a lambda helper (MAP, REDUCE, SCAN, BYROW, BYCOL, MAKEARRAY) bound
// to a parameter of its callback. An operator over such an operand lifts; a
// one-value function argument, lookup value or INDEX position lifts for the
// helper parameter alone. Outside a group's function call nothing is checked.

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

/// Notes the lift of a one-value argument written as a lambda helper's
/// callback parameter.
void note_element_argument(const parser::AstNode& arg, const EvalContext& ctx);

/// `note_element_argument` over each argument of `call`.
void note_element_arguments(const parser::AstNode& call, const EvalContext& ctx);

}  // namespace eval
}  // namespace formulon

#endif  // FORMULON_EVAL_LIFT_FORM_H_
