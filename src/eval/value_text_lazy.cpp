//
// The lazy value-text forms; see value_text_lazy.h.

#include "eval/value_text_lazy.h"

#include <cstdint>
#include <string>

#include "eval/array_context.h"
#include "eval/builtins/text_format_detail.h"
#include "eval/error_origin.h"
#include "eval/lazy_impls.h"
#include "parser/ast.h"
#include "utils/status_macros.h"

namespace formulon {
namespace eval {

namespace {

using text_format_detail::append_error_text;
using text_format_detail::append_value_text;
using text_format_detail::arraytotext_from_array;
using text_format_detail::arraytotext_from_array_literal;
using text_format_detail::arraytotext_scalar;
using text_format_detail::decode_text_format;
using text_format_detail::is_rich_error;

Value parse_arraytotext_format(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                               const EvalContext& ctx, bool* strict) {
  *strict = false;
  if (call.as_call_arity() < 2U) {
    return Value::blank();
  }
  const Value fmt = eval_node(call.as_call_arg(1), arena, registry, ctx);
  if (fmt.is_error()) {
    return fmt;
  }
  ASSIGN_OR_RETURN_WITH(auto decoded, decode_text_format(fmt), Value::error);
  *strict = decoded;
  return Value::blank();
}

}  // namespace

Value eval_arraytotext_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                            const EvalContext& ctx) {
  const std::uint32_t arity = call.as_call_arity();
  if (arity < 1U || arity > 2U) {
    return Value::error(ErrorCode::Value);
  }
  const parser::AstNode& array_arg = call.as_call_arg(0);
  if (array_arg.kind() == parser::NodeKind::ArrayLiteral) {
    bool strict = false;
    const Value fmt_status = parse_arraytotext_format(call, arena, registry, ctx, &strict);
    if (fmt_status.is_error()) {
      return fmt_status;
    }
    return arraytotext_from_array_literal(array_arg, strict, arena, registry, ctx);
  }
  // A lone error argument propagates, ahead of the format, rather than
  // rendering as the error's display text.
  const Value array_v = eval_node_as_array(array_arg, arena, registry, ctx);
  if (array_v.is_error()) {
    return array_v;
  }
  if (array_v.is_array()) {
    if (const Value* lone = lone_error_cell(*array_v.as_array())) {
      return *lone;
    }
  }
  bool strict = false;
  const Value fmt_status = parse_arraytotext_format(call, arena, registry, ctx, &strict);
  if (fmt_status.is_error()) {
    return fmt_status;
  }
  if (array_v.is_array()) {
    const ArrayValue& arr = *array_v.as_array();
    // A lone blank cell is #VALUE! in either format.
    if (arr.rows == 1U && arr.cols == 1U && arr.cells[0].is_blank()) {
      return Value::error(ErrorCode::Value);
    }
    return arraytotext_from_array(arr, strict, arena);
  }
  return arraytotext_scalar(array_v, strict, arena);
}

Value eval_valuetotext_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                            const EvalContext& ctx) {
  const std::uint32_t arity = call.as_call_arity();
  if (arity < 1U || arity > 2U) {
    return Value::error(ErrorCode::Value);
  }
  const Value value = eval_node(call.as_call_arg(0), arena, registry, ctx);
  // Read before the format argument can overwrite the detail its producer noted.
  const bool rich = value.is_error() && is_rich_error(value);
  if (value.is_error()) {
    // The error becomes text, so no origin reaches the result through it.
    forget_error_origin();
  }
  bool strict = false;
  if (arity == 2U) {
    // An error format is the result as received, keeping its origin.
    const Value fmt = eval_node(call.as_call_arg(1), arena, registry, ctx);
    if (fmt.is_error()) {
      return fmt;
    }
    ASSIGN_OR_RETURN_WITH(strict, decode_text_format(fmt), Value::error);
  }
  std::string out;
  if (value.is_error()) {
    append_error_text(value, strict && rich, out);
    return Value::text(arena.intern(out));
  }
  ErrorCode error = ErrorCode::Value;
  if (!append_value_text(value, strict, out, &error)) {
    return Value::error(error);
  }
  return Value::text(arena.intern(out));
}

}  // namespace eval
}  // namespace formulon
