//
// The ARRAYTOTEXT / VALUETOTEXT text emission shared by the eager text-format
// family (text_format.cpp) and the lazy value-text forms (value_text_lazy.cpp).

#ifndef FORMULON_EVAL_BUILTINS_TEXT_FORMAT_DETAIL_H_
#define FORMULON_EVAL_BUILTINS_TEXT_FORMAT_DETAIL_H_

#include <string>
#include <string_view>

#include "utils/arena.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "value.h"

namespace formulon {

namespace parser {
class AstNode;
}  // namespace parser

namespace eval {

class EvalContext;
class FunctionRegistry;

namespace text_format_detail {

/// Appends `src` in double quotes, doubling each embedded quote.
void append_quoted_text(std::string_view src, std::string& out);

/// True for an error strict text quotes: a #SPILL! or #CALC!, or an error read with a rich detail.
bool is_rich_error(const Value& v);

/// Appends error `v`'s text, quoted when `quoted`.
void append_error_text(const Value& v, bool quoted, std::string& out);

/// The `format` argument of VALUETOTEXT / ARRAYTOTEXT: false for 0 (concise),
/// true for 1 (strict); an error argument or any other value is the error.
Expected<bool, ErrorCode> decode_text_format(const Value& evaluated_value);

/// Appends a value's text, as VALUETOTEXT shows its value and ARRAYTOTEXT an element; false with `*error` set when
/// it cannot be text.
bool append_value_text(const Value& v, bool strict, std::string& out, ErrorCode* error);

/// VALUETOTEXT / ARRAYTOTEXT of a single non-array value.
Value arraytotext_scalar(const Value& v, bool strict, Arena& arena);

/// ARRAYTOTEXT of an evaluated array, in its rows x cols layout.
Value arraytotext_from_array(const ArrayValue& arr, bool strict, Arena& arena);

/// ARRAYTOTEXT of an inline array literal, evaluating its elements in order.
Value arraytotext_from_array_literal(const parser::AstNode& literal, bool strict, Arena& arena,
                                     const FunctionRegistry& registry, const EvalContext& ctx);

}  // namespace text_format_detail
}  // namespace eval
}  // namespace formulon

#endif  // FORMULON_EVAL_BUILTINS_TEXT_FORMAT_DETAIL_H_
