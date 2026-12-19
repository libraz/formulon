//
// ARRAYTOTEXT and VALUETOTEXT — a value or array rendered as text.
//
// `ARRAYTOTEXT(array, [format])` keeps the 2-D shape of a range or inline
// array argument to emit the concise list or the strict array literal, so it
// evaluates its own argument; a lone error argument is the result.
// `VALUETOTEXT(value, [format])` renders an error value as text, quoted in
// strict form when it carries a rich detail, so it reads that detail as the
// value argument makes the error, before the format argument runs.

#ifndef FORMULON_EVAL_VALUE_TEXT_LAZY_H_
#define FORMULON_EVAL_VALUE_TEXT_LAZY_H_

#include "utils/arena.h"
#include "value.h"

namespace formulon {

namespace parser {
class AstNode;
}  // namespace parser

namespace eval {

class EvalContext;
class FunctionRegistry;

/// `ARRAYTOTEXT`: the array argument as concise or strict text.
Value eval_arraytotext_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                            const EvalContext& ctx);

/// `VALUETOTEXT`: the value argument as concise or strict text.
Value eval_valuetotext_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                            const EvalContext& ctx);

}  // namespace eval
}  // namespace formulon

#endif  // FORMULON_EVAL_VALUE_TEXT_LAZY_H_
