#include "eval/text_before_after_lazy.h"

#include <cmath>
#include <cstddef>
#include <cstdint>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "eval/array_context.h"
#include "eval/builtins/numeric_helpers.h"
#include "eval/coerce.h"
#include "eval/lazy_impls.h"
#include "eval/omitted_arg.h"
#include "parser/ast.h"
#include "utils/arena.h"
#include "utils/case_map.h"
#include "utils/expected.h"
#include "utils/status_macros.h"
#include "utils/text_ops.h"
#include "utils/utf8_length.h"
#include "value.h"

namespace formulon {
namespace eval {
namespace {

// Semantics (Excel 365):
//
//   * `instance_num` defaults to 1. 0 -> `#VALUE!`. Negative counts from
//     the end: -1 is the last hit, -2 the second-to-last, etc.
//   * `match_mode` 0 (default) = case-sensitive, 1 = case-insensitive by
//     simple per-code-point case folding (no width or kana folding); any
//     other value -> `#VALUE!`.
//   * `match_end` 0 (default) = only delimiter hits count; 1 = the start and
//     end of `text` also participate as virtual hits. Any other value ->
//     `#VALUE!`.
//   * Hits are scanned forward: at each step the earliest position any
//     delimiter matches wins, the longest delimiter at that position, and the
//     scan resumes past it, so hits never overlap.
//   * An empty delimiter, or one empty element (an empty string or a blank
//     cell) in the set, matches at the start of a text of two or more units for
//     a positive `instance_num` and at its end otherwise; `match_end` has no
//     effect on it.

struct TextMatchResult {
  bool found = false;
  std::size_t match_start_byte = 0;
  std::size_t match_end_byte = 0;  // one past the last byte of the match
};

struct DelimiterSet {
  std::vector<std::string> needles;  // the non-empty elements
  bool has_empty = false;
};

// Case-folded code point at `text[i]`; a malformed byte folds to a value no code point takes.
std::uint32_t folded_code_point(std::string_view text, std::size_t i, std::size_t* bytes) {
  const std::uint32_t cp = decode_utf8_step(text, i, bytes);
  if (cp == 0xFFFDU && *bytes == 1U) {
    return 0x110000U + static_cast<unsigned char>(text[i]);
  }
  return case_map_upper(cp);
}

// End of a case-insensitive match of `needle` at `hay[pos]`, or npos.
std::size_t folded_match_end(std::string_view hay, std::size_t pos, std::string_view needle) {
  std::size_t h = pos;
  for (std::size_t n = 0; n < needle.size();) {
    if (h >= hay.size()) {
      return std::string_view::npos;
    }
    std::size_t hb = 0;
    std::size_t nb = 0;
    if (folded_code_point(hay, h, &hb) != folded_code_point(needle, n, &nb)) {
      return std::string_view::npos;
    }
    h += hb;
    n += nb;
  }
  return h;
}

// Next hit of any needle at or after `scan`, or npos; the longest needle at the earliest position wins and
// `scan` advances past it. With `fold`, code points compare under simple case folding.
std::size_t next_hit(std::string_view hay, const std::vector<std::string>& needles, bool fold, std::size_t& scan) {
  if (scan > hay.size()) {
    return std::string_view::npos;
  }
  if (!fold) {
    std::size_t best = std::string_view::npos;
    std::size_t best_end = 0;
    for (const std::string& needle : needles) {
      const std::size_t pos = hay.find(needle, scan);
      if (pos != std::string_view::npos && (pos < best || (pos == best && pos + needle.size() > best_end))) {
        best = pos;
        best_end = pos + needle.size();
      }
    }
    if (best != std::string_view::npos) {
      scan = best_end;
    }
    return best;
  }
  for (std::size_t pos = scan; pos < hay.size();) {
    std::size_t best_end = std::string_view::npos;
    for (const std::string& needle : needles) {
      const std::size_t end = folded_match_end(hay, pos, needle);
      if (end != std::string_view::npos && (best_end == std::string_view::npos || end > best_end)) {
        best_end = end;
      }
    }
    if (best_end != std::string_view::npos) {
      scan = best_end;
      return pos;
    }
    std::size_t bytes = 0;
    decode_utf8_step(hay, pos, &bytes);
    pos += bytes;
  }
  return std::string_view::npos;
}

// Locates the `instance_num`th hit of `delims` in `text`. Sets `*out_err_value` on a malformed
// argument; returns `{found=false}` when the instance does not exist.
TextMatchResult find_text_instance(std::string_view text, const DelimiterSet& delims, int instance_num, int match_mode,
                                   int match_end, bool* out_err_value) {
  if (instance_num == 0 || (match_mode != 0 && match_mode != 1) || (match_end != 0 && match_end != 1)) {
    *out_err_value = true;
    return {};
  }
  *out_err_value = false;
  if (delims.has_empty || delims.needles.empty()) {
    const std::size_t at = instance_num > 0 && utf16_units_in(text) >= 2U ? 0U : text.size();
    return TextMatchResult{true, at, at};
  }

  const std::vector<std::string>& needles = delims.needles;
  const bool fold = match_mode == 1;
  // Virtual sentinels are directional: positive instances add the end of
  // text, negative instances the start.
  const bool use_virtual_end = match_end == 1 && instance_num > 0;
  const bool use_virtual_start = match_end == 1 && instance_num < 0;

  if (instance_num > 0) {
    const std::size_t wanted = static_cast<std::size_t>(instance_num);
    std::size_t ordinal = 0;
    std::size_t scan = 0;
    for (std::size_t pos = next_hit(text, needles, fold, scan); pos != std::string_view::npos;
         pos = next_hit(text, needles, fold, scan)) {
      ++ordinal;
      if (ordinal == wanted) {
        return TextMatchResult{true, pos, scan};
      }
    }
    if (use_virtual_end && ordinal + 1u == wanted) {
      return TextMatchResult{true, text.size(), text.size()};
    }
    return {};
  }

  // Widened before negating: unary minus on INT_MIN is undefined.
  const std::size_t wanted_from_end = static_cast<std::size_t>(-(static_cast<std::int64_t>(instance_num)));
  if (wanted_from_end == 1u) {
    TextMatchResult last;
    std::size_t scan = 0;
    for (std::size_t pos = next_hit(text, needles, fold, scan); pos != std::string_view::npos;
         pos = next_hit(text, needles, fold, scan)) {
      last = TextMatchResult{true, pos, scan};
    }
    return last.found ? last : (use_virtual_start ? TextMatchResult{true, 0u, 0u} : TextMatchResult{});
  }

  // The forward hit windows, kept so a general negative instance reads them back without a second scan.
  std::vector<std::pair<std::size_t, std::size_t>> hits;
  std::size_t scan = 0;
  for (std::size_t pos = next_hit(text, needles, fold, scan); pos != std::string_view::npos;
       pos = next_hit(text, needles, fold, scan)) {
    hits.emplace_back(pos, scan);
  }
  if (wanted_from_end <= hits.size()) {
    const auto& hit = hits[hits.size() - wanted_from_end];
    return TextMatchResult{true, hit.first, hit.second};
  }
  if (use_virtual_start && wanted_from_end - 1u == hits.size()) {
    return TextMatchResult{true, 0u, 0u};
  }
  return {};
}

// Reads the delimiter argument as a set of any shape. The first error element by position is the result.
Value read_delimiter_set(const parser::AstNode& node, Arena& arena, const FunctionRegistry& registry,
                         const EvalContext& ctx, DelimiterSet& out) {
  const Value v = eval_node_as_array(node, arena, registry, ctx);
  const Value* cells = &v;
  std::size_t n = 1;
  if (v.is_array()) {
    const ArrayValue* arr = v.as_array();
    cells = arr->cells;
    n = static_cast<std::size_t>(arr->rows) * static_cast<std::size_t>(arr->cols);
  }
  for (std::size_t i = 0; i < n; ++i) {
    if (cells[i].is_error()) {
      return cells[i];
    }
    auto text = coerce_to_text(cells[i]);
    if (!text) {
      return Value::error(text.error());
    }
    if (text.value().empty()) {
      out.has_empty = true;
    } else {
      out.needles.push_back(std::move(text.value()));
    }
  }
  return Value::blank();
}

// The optional (instance_num, match_mode, match_end, if_not_found) arguments.
struct TextBeforeAfterOpts {
  int instance_num = 1;
  int match_mode = 0;
  int match_end = 0;
  bool has_if_not_found = false;
  Value if_not_found = Value::error(ErrorCode::NA);
};

// Reads the options from `args`, the evaluated call arguments with omitted slots at their defaults.
Expected<TextBeforeAfterOpts, ErrorCode> read_tba_opts(const Value* args, std::uint32_t arity) {
  TextBeforeAfterOpts opts;
  if (arity >= 3) {
    // instance_num snaps to a near integer, then floors (Excel INT semantics):
    // -1.6 -> -2 selects the second-to-last hit.
    ASSIGN_OR_RETURN(auto coerced, coerce_to_number(args[2]));
    // Saturated: find_text_instance treats an out-of-range instance as not found.
    opts.instance_num = truncate_saturated_int(std::floor(snap_near_integer(coerced)));
  }
  ASSIGN_OR_RETURN(auto match_mode, builtins_detail::read_optional_int(args, arity, 3u, 0));
  opts.match_mode = match_mode;
  ASSIGN_OR_RETURN(auto match_end, builtins_detail::read_optional_int(args, arity, 4u, 0));
  opts.match_end = match_end;
  if (arity >= 6) {
    // A passthrough fallback, an error included, surfaced only when the match fails.
    // A blank cell falls back to empty text, not to 0.
    opts.has_if_not_found = true;
    opts.if_not_found = args[5].is_blank() ? Value::text("") : args[5];
  }
  return opts;
}

Value text_before_after(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                        const EvalContext& ctx, bool after) {
  std::uint32_t arity = call.as_call_arity();
  if (arity < 2U || arity > 6U) {
    return Value::error(ErrorCode::Value);
  }
  // An omitted if_not_found is absent; the other omitted slots take their defaults.
  if (arity == 6U && !call_arg_supplied(call, 5U)) {
    arity = 5U;
  }
  constexpr double kOmittedDefaults[] = {0.0, 0.0, 1.0, 0.0, 0.0};
  Value args[6] = {Value::blank(), Value::blank(), Value::blank(), Value::blank(), Value::blank(), Value::blank()};
  for (std::uint32_t i = 0; i < arity; ++i) {
    if (i == 1U) {
      continue;
    }
    args[i] = call_arg_supplied(call, i) || i == 0U ? eval_node(call.as_call_arg(i), arena, registry, ctx)
                                                    : Value::number(kOmittedDefaults[i]);
  }
  // Errors in signature order; the delimiter set reports its first error element.
  if (args[0].is_error()) {
    return args[0];
  }
  DelimiterSet delims;
  const Value delim_err = read_delimiter_set(call.as_call_arg(1), arena, registry, ctx, delims);
  if (delim_err.is_error()) {
    return delim_err;
  }
  for (std::uint32_t i = 2; i < arity && i < 5; ++i) {
    if (args[i].is_error()) {
      return args[i];
    }
  }
  ASSIGN_OR_RETURN_WITH(auto text, coerce_to_text(args[0]), Value::error);
  ASSIGN_OR_RETURN_WITH(auto opts, read_tba_opts(args, arity), Value::error);
  // A delimiter that cannot fit the text is #VALUE! once any optional argument
  // is given; the two-argument form reports it as not found. Lengths are UTF-16 units.
  if (arity >= 3 && !delims.has_empty && !delims.needles.empty()) {
    const std::size_t text_units = utf16_units_in(text);
    bool fits = false;
    for (const std::string& needle : delims.needles) {
      fits = fits || utf16_units_in(needle) <= text_units;
    }
    if (!fits) {
      return Value::error(ErrorCode::Value);
    }
  }
  bool arg_err = false;
  const TextMatchResult hit =
      find_text_instance(text, delims, opts.instance_num, opts.match_mode, opts.match_end, &arg_err);
  if (arg_err) {
    return Value::error(ErrorCode::Value);
  }
  if (!hit.found) {
    return opts.has_if_not_found ? opts.if_not_found : Value::error(ErrorCode::NA);
  }
  const std::string_view view = text;
  const std::string_view result = after ? view.substr(hit.match_end_byte) : view.substr(0, hit.match_start_byte);
  return Value::text(arena.intern(result));
}

}  // namespace

Value eval_textbefore_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                           const EvalContext& ctx) {
  return text_before_after(call, arena, registry, ctx, false);
}

Value eval_textafter_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                          const EvalContext& ctx) {
  return text_before_after(call, arena, registry, ctx, true);
}

}  // namespace eval
}  // namespace formulon
