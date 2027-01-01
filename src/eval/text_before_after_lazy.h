//
// TEXTBEFORE / TEXTAFTER — the text before or after the Nth delimiter hit.
//
// `TEXTBEFORE(text, delimiter, [instance_num], [match_mode], [match_end], [if_not_found])`
// `TEXTAFTER(text, delimiter, [instance_num], [match_mode], [match_end], [if_not_found])`
//
// The delimiter is a set: a scalar, an array or a reference of any shape whose
// elements all count as delimiters, so the forms are lazy and the delimiter does
// not join the lift. Every other argument lifts.

#ifndef FORMULON_EVAL_TEXT_BEFORE_AFTER_LAZY_H_
#define FORMULON_EVAL_TEXT_BEFORE_AFTER_LAZY_H_

#include <cstddef>
#include <string>
#include <string_view>
#include <vector>

#include "utils/arena.h"
#include "value.h"

namespace formulon {

namespace parser {
class AstNode;
}  // namespace parser

namespace eval {

class EvalContext;
class FunctionRegistry;

struct DelimiterSet {
  std::vector<std::string> needles;  // the non-empty elements
  bool has_empty = false;
};

/// Adds the `n` delimiter cells to `out`. Returns the first error by position, blank when there is none.
Value collect_delimiters(const Value* cells, std::size_t n, DelimiterSet& out);

/// Next hit of any of `needles` (none empty) in `hay` at or after `scan`, or npos; the longest needle at the earliest
/// position wins and `scan` advances past it. With `fold`, code points compare under simple case folding.
std::size_t next_delimiter_hit(std::string_view hay, const std::vector<std::string>& needles, bool fold,
                               std::size_t& scan);

/// `TEXTBEFORE`: the text before the selected delimiter hit.
Value eval_textbefore_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                           const EvalContext& ctx);

/// `TEXTAFTER`: the text after the selected delimiter hit.
Value eval_textafter_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                          const EvalContext& ctx);

}  // namespace eval
}  // namespace formulon

#endif  // FORMULON_EVAL_TEXT_BEFORE_AFTER_LAZY_H_
