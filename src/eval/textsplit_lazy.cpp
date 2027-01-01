
#include "eval/textsplit_lazy.h"

#include <cstddef>
#include <cstdint>
#include <string>
#include <string_view>
#include <vector>

#include "eval/array_alloc.h"
#include "eval/array_context.h"
#include "eval/coerce.h"
#include "eval/dynamic_array/common.h"
#include "eval/error_origin.h"
#include "eval/lazy_impls.h"
#include "eval/omitted_arg.h"
#include "eval/scalar_args.h"
#include "eval/text_before_after_lazy.h"
#include "parser/ast.h"
#include "utils/arena.h"
#include "utils/error.h"
#include "utils/strings.h"
#include "value.h"

namespace formulon {
namespace eval {

namespace {

// Reads a delimiter argument (col or row) into `out`, whose empty element the caller refuses once every delimiter error
// has had its turn. 2D delimiter arrays surface `#VALUE!` because the orientation is ambiguous.
Value read_split_delimiters(const parser::AstNode& node, Arena& arena, const FunctionRegistry& registry,
                            const EvalContext& ctx, DelimiterSet& out) {
  const Value v = eval_delimiters_as_array(node, arena, registry, ctx);
  if (v.is_error()) {
    return v;
  }
  const ArrayValue* arr = v.as_array();
  // Reject 2D delimiter arrays. A degenerate 1x1 is fine (it's how a
  // scalar reaches us through `eval_node_as_array`); 1xN or Mx1 are also
  // fine and represent "any of these strings".
  if (arr->rows > 1U && arr->cols > 1U) {
    return Value::error(ErrorCode::Value);
  }
  return collect_delimiters(arr->cells, static_cast<std::size_t>(arr->rows) * static_cast<std::size_t>(arr->cols), out);
}

// Splits `text` at every hit of `needles`, compared under simple case folding with `fold`; no needles leave one token.
// `skip_empty` leaves the empty tokens out.
std::vector<std::string> split_by_any(std::string_view text, const std::vector<std::string>& needles, bool fold,
                                      bool skip_empty) {
  std::vector<std::string> tokens;
  const auto keep = [&](std::string_view token) {
    if (!skip_empty || !token.empty()) {
      tokens.emplace_back(token);
    }
  };
  std::size_t start = 0;
  std::size_t scan = 0;
  if (!needles.empty()) {
    for (std::size_t hit = next_delimiter_hit(text, needles, fold, scan); hit != std::string_view::npos;
         hit = next_delimiter_hit(text, needles, fold, scan)) {
      keep(text.substr(start, hit - start));
      start = scan;
    }
  }
  keep(text.substr(start));
  return tokens;
}

}  // namespace

Value eval_textsplit_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                          const EvalContext& ctx) {
  const std::uint32_t arity = call.as_call_arity();
  if (arity < 2U || arity > 6U) {
    return Value::error(ErrorCode::Value);
  }

  // text: a scalar, as dispatch lifts the call over an array. Errors propagate.
  std::string text;
  Value text_err = Value::blank();
  if (!eval_text_arg(call.as_call_arg(0), arena, registry, ctx, text, text_err)) {
    return text_err;
  }

  // An omitted delimiter is absent; an empty element in a given one, or
  // both delimiters absent, is #VALUE! once both have been read.
  Value err = Value::blank();
  const bool has_col = !is_omitted_arg(call.as_call_arg(1));
  DelimiterSet col_delims;
  if (has_col) {
    err = read_split_delimiters(call.as_call_arg(1), arena, registry, ctx, col_delims);
    if (err.is_error()) {
      return err;
    }
  }

  const bool has_row = call_arg_supplied(call, 2U);
  DelimiterSet row_delims;
  if (has_row) {
    err = read_split_delimiters(call.as_call_arg(2), arena, registry, ctx, row_delims);
    if (err.is_error()) {
      return err;
    }
  }
  if (col_delims.has_empty || row_delims.has_empty || (!has_col && !has_row)) {
    return Value::error(ErrorCode::Value);
  }

  bool ignore_empty = false;
  if (arity >= 4U && !eval_bool_arg(call.as_call_arg(3), arena, registry, ctx, ignore_empty, err)) {
    return err;
  }

  int match_mode = 0;
  if (arity >= 5U) {
    double mode = 0.0;
    if (!eval_number_arg(call.as_call_arg(4), arena, registry, ctx, mode, err)) {
      return err;
    }
    // Saturated before the whitelist check, so a huge argument narrows defined.
    match_mode = truncate_saturated_int(mode);
    if (match_mode != 0 && match_mode != 1) {
      return Value::error(ErrorCode::Value);
    }
  }
  const bool case_insensitive = match_mode == 1;

  // An omitted slot is a value like any other here: a blank, which pads with 0.
  Value pad = Value::blank();
  if (!dynamic_array::resolve_pad_arg(arity > 5U ? &call.as_call_arg(5) : nullptr, arena, registry, ctx, pad, err)) {
    return err;
  }

  // An empty source text is #VALUE! unless ignore_empty turns it into the empty-grid #CALC!.
  if (text.empty() && !ignore_empty) {
    return Value::error(ErrorCode::Value);
  }

  // Split into rows first. When the row delimiter is omitted, we have a
  // single row containing the whole text.
  const std::vector<std::string> raw_rows = split_by_any(text, row_delims.needles, case_insensitive, ignore_empty);

  // Then split each row into columns. Track each row's column tokens; the
  // output column count is the widest row.
  std::vector<std::vector<std::string>> grid;
  grid.reserve(raw_rows.size());
  for (const auto& row : raw_rows) {
    std::vector<std::string> cols = split_by_any(row, col_delims.needles, case_insensitive, ignore_empty);
    // Only `ignore_empty` can leave a row with no column; such a row is dropped.
    if (!cols.empty()) {
      grid.push_back(std::move(cols));
    }
  }

  // Mac Excel surfaces #CALC! when ignore_empty wipes the grid clean.
  if (grid.empty()) {
    note_calc_sub_type(3U);
    return Value::error(ErrorCode::Calc);
  }

  std::size_t out_cols = 0;
  for (const auto& row : grid) {
    if (row.size() > out_cols) {
      out_cols = row.size();
    }
  }
  const std::size_t out_rows = grid.size();

  return array_by_cell(static_cast<std::uint32_t>(out_rows), static_cast<std::uint32_t>(out_cols), arena,
                       [&](std::uint32_t r, std::uint32_t c) {
                         return c < grid[r].size() ? Value::text(arena.intern(grid[r][c])) : pad;
                       });
}

}  // namespace eval
}  // namespace formulon
