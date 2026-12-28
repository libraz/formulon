#include "eval/trimrange_lazy.h"

#include <cmath>
#include <cstddef>
#include <cstdint>
#include <optional>
#include <string_view>

#include "eval/array_alloc.h"
#include "eval/array_context.h"
#include "eval/coerce.h"
#include "eval/declared_rect.h"
#include "eval/eval_context.h"
#include "eval/lazy_impls.h"
#include "eval/omitted_arg.h"
#include "eval/range_resolvers.h"
#include "eval/reference/ref_value.h"
#include "eval/scalar_args.h"
#include "eval/tree_walker/dispatch.h"
#include "parser/ast.h"
#include "sheet.h"
#include "utils/arena.h"
#include "utils/error.h"
#include "utils/strings.h"
#include "value.h"

namespace formulon {
namespace eval {

namespace {

// Reads an optional integer trim-mode argument with a default. Validates that
// the coerced integer lies in [0, 3]; anything else surfaces #VALUE! through
// *out_err. Argument errors propagate verbatim.
int read_mode_opt(const parser::AstNode& node, Arena& arena, const FunctionRegistry& registry, const EvalContext& ctx,
                  int default_value, Value* out_err) {
  double mode_d = 0.0;
  if (!eval_truncated_number_arg(node, arena, registry, ctx, mode_d, *out_err)) {
    return default_value;
  }
  if (mode_d < 0.0 || mode_d > 3.0) {
    *out_err = Value::error(ErrorCode::Value);
    return default_value;
  }
  return static_cast<int>(mode_d);
}

// The row and column trim modes of a TRIMRANGE or `_TRO_*` call; false with
// the error in `*out_err` for a bad arity or mode argument.
bool read_modes(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry, const EvalContext& ctx,
                int* trim_rows, int* trim_cols, Value* out_err) {
  const std::uint32_t arity = call.as_call_arity();
  const std::string_view name = strip_future_prefix(call.as_call_name());
  if (!strings::case_insensitive_eq(name, "TRIMRANGE")) {
    if (arity != 1U) {
      *out_err = Value::error(ErrorCode::Value);
      return false;
    }
    for (const parser::TrimRefMode m :
         {parser::TrimRefMode::Leading, parser::TrimRefMode::Trailing, parser::TrimRefMode::Both}) {
      if (strings::case_insensitive_eq(name, parser::trim_ref_function_name(m))) {
        *trim_rows = *trim_cols = static_cast<int>(m);
      }
    }
    return true;
  }
  if (arity < 1U || arity > 3U) {
    *out_err = Value::error(ErrorCode::Value);
    return false;
  }
  *trim_rows = 3;
  *trim_cols = 3;
  if (call_arg_supplied(call, 1U)) {
    *trim_rows = read_mode_opt(call.as_call_arg(1), arena, registry, ctx, 3, out_err);
    if (out_err->is_error()) {
      return false;
    }
  }
  if (call_arg_supplied(call, 2U)) {
    *trim_cols = read_mode_opt(call.as_call_arg(2), arena, registry, ctx, 3, out_err);
    if (out_err->is_error()) {
      return false;
    }
  }
  return true;
}

// Returns true iff every cell in row `r` of `arr` is the Blank variant. Empty
// text / 0 / FALSE / errors all count as non-blank, matching Mac Excel.
bool row_is_blank(const ArrayValue& arr, std::uint32_t r) {
  const std::size_t cols = static_cast<std::size_t>(arr.cols);
  const std::size_t base = static_cast<std::size_t>(r) * cols;
  for (std::size_t c = 0; c < cols; ++c) {
    if (!arr.cells[base + c].is_blank()) {
      return false;
    }
  }
  return true;
}

bool col_is_blank(const ArrayValue& arr, std::uint32_t c) {
  const std::size_t cols = static_cast<std::size_t>(arr.cols);
  const std::size_t rows = static_cast<std::size_t>(arr.rows);
  for (std::size_t r = 0; r < rows; ++r) {
    if (!arr.cells[r * cols + static_cast<std::size_t>(c)].is_blank()) {
      return false;
    }
  }
  return true;
}

// TRIMRANGE over a value that is no reference (an array literal, an
// expression): drops the Blank edges `trim_rows` / `trim_cols` select.
Value trim_array_value(const parser::AstNode& source, const parser::AstNode& call, Arena& arena,
                       const FunctionRegistry& registry, const EvalContext& ctx) {
  // Evaluate the source in array context so 2D shape is preserved. Errors
  // propagate as a scalar.
  const Value src = eval_node_as_array(source, arena, registry, ctx);
  if (src.is_error()) {
    return src;
  }
  // `eval_node_as_array` is contracted to return either an Array or a scalar
  // Error; the is_array() check is defensive against future API drift.
  if (!src.is_array()) {
    return Value::error(ErrorCode::Value);
  }
  const ArrayValue* in = src.as_array();
  // A scalar expression that errored (e.g. `1/0`) reaches us as a 1x1 array
  // with a single error cell because `eval_node_as_array` broadcasts arithmetic
  // cellwise. Surface that as a scalar error so callers see Mac Excel's
  // visible spill (`=TRIMRANGE(1/0)` shows `#DIV/0!`, not an array).
  if (in->rows == 1U && in->cols == 1U && in->cells[0].is_error()) {
    return in->cells[0];
  }

  Value err = Value::blank();
  int trim_rows = 3;
  int trim_cols = 3;
  if (!read_modes(call, arena, registry, ctx, &trim_rows, &trim_cols, &err)) {
    return err;
  }

  const bool trim_leading_rows = (trim_rows & 1) != 0;
  const bool trim_trailing_rows = (trim_rows & 2) != 0;
  const bool trim_leading_cols = (trim_cols & 1) != 0;
  const bool trim_trailing_cols = (trim_cols & 2) != 0;

  const std::uint32_t rows_in = in->rows;
  const std::uint32_t cols_in = in->cols;

  // Defensive: a 0-row or 0-col input cannot be trimmed any further, and an
  // empty array surfaces #REF! to match Mac Excel 365 (ja-JP).
  if (rows_in == 0U || cols_in == 0U) {
    return Value::error(ErrorCode::Ref);
  }

  std::uint32_t row_start = 0;
  if (trim_leading_rows) {
    while (row_start < rows_in && row_is_blank(*in, row_start)) {
      ++row_start;
    }
  }
  std::uint32_t row_end = rows_in;  // exclusive
  if (trim_trailing_rows) {
    while (row_end > row_start && row_is_blank(*in, row_end - 1U)) {
      --row_end;
    }
  }

  std::uint32_t col_start = 0;
  if (trim_leading_cols) {
    while (col_start < cols_in && col_is_blank(*in, col_start)) {
      ++col_start;
    }
  }
  std::uint32_t col_end = cols_in;  // exclusive
  if (trim_trailing_cols) {
    while (col_end > col_start && col_is_blank(*in, col_end - 1U)) {
      --col_end;
    }
  }

  if (row_end <= row_start || col_end <= col_start) {
    return Value::error(ErrorCode::Ref);
  }

  const std::uint32_t kept_rows = row_end - row_start;
  const std::uint32_t kept_cols = col_end - col_start;
  return build_derived_array_value(kept_rows, kept_cols, arena, [&](Value* buffer) {
    const std::size_t in_cols = static_cast<std::size_t>(cols_in);
    for (std::uint32_t r = 0; r < kept_rows; ++r) {
      const std::size_t src_row_base = (static_cast<std::size_t>(row_start) + r) * in_cols;
      const std::size_t dst_row_base = static_cast<std::size_t>(r) * static_cast<std::size_t>(kept_cols);
      for (std::uint32_t c = 0; c < kept_cols; ++c) {
        buffer[dst_row_base + c] = in->cells[src_row_base + col_start + c];
      }
    }
  });
}

// Narrows the already-resolved rectangle in place to the populated extent
// under the call's trim modes; false with the error in `*out_err`.
bool trim_resolved_rect(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                        const EvalContext& ctx, std::string_view sheet, std::uint32_t* top, std::uint32_t* left,
                        std::uint32_t* bottom, std::uint32_t* right, ErrorCode* out_err) {
  int trim_rows = 3;
  int trim_cols = 3;
  Value mode_err = Value::blank();
  if (!read_modes(call, arena, registry, ctx, &trim_rows, &trim_cols, &mode_err)) {
    *out_err = mode_err.as_error();
    return false;
  }
  const Sheet* target = ctx.sheet_for_qualifier(sheet);
  if (target == nullptr) {
    *out_err = ErrorCode::Ref;
    return false;
  }
  // Blankness is whether a cell holds anything, a formula included, so no
  // cell is evaluated to find the edges: a formula inside its own range
  // (`=COLUMNS(1:.1)` in row 1) is no circular read.
  const std::optional<Sheet::PopulatedExtent> extent = ctx.populated_extent(*target, *top, *left, *bottom, *right);
  if (!extent) {
    *out_err = ErrorCode::Ref;
    return false;
  }
  *top = (trim_rows & 1) != 0 ? extent->first_row : *top;
  *bottom = (trim_rows & 2) != 0 ? extent->last_row : *bottom;
  *left = (trim_cols & 1) != 0 ? extent->first_col : *left;
  *right = (trim_cols & 2) != 0 ? extent->last_col : *right;
  return true;
}

// Reports the area of a dynamic `ref` as read, unless it holds the formula cell: finding the filled cells evaluates
// none, so a formula inside its own range stays outside a cycle.
void note_filled_cells_read(const Value& ref, std::string_view sheet, const RefArea& area, const EvalContext& ctx) {
  const bool holds_formula = ctx.has_formula_cell() && ctx.sheet_for_qualifier(sheet) == ctx.current_sheet() &&
                             ctx.formula_row() >= area.row_first && ctx.formula_row() <= area.row_last &&
                             ctx.formula_col() >= area.col_first && ctx.formula_col() <= area.col_last;
  if (ref.ref_is_dynamic() && !holds_formula) {
    ctx.note_dynamic_read(sheet, ref_area_rect(area));
  }
}

// TRIMRANGE and the trim operators: a reference source gives its trimmed
// rectangle as a reference, anything else is trimmed by value.
Value eval_trim(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry, const EvalContext& ctx) {
  if (call.as_call_arity() < 1U) {
    return Value::error(ErrorCode::Value);
  }
  std::string_view sheet;
  RefArea area{};
  const parser::AstNode& source = call.as_call_arg(0);
  if (!evaluates_to_reference(source)) {
    return trim_array_value(source, call, arena, registry, ctx);
  }
  // Evaluated once: a value it gives is trimmed as that value.
  const Value given = eval_node_ref(source, arena, registry, ctx);
  if (!given.is_ref() || !one_area_of(given, ctx, &sheet, &area)) {
    const parser::AstNode* literal = given.is_ref() ? &source : parser::make_literal(arena, given);
    return literal != nullptr ? trim_array_value(*literal, call, arena, registry, ctx) : Value::error(ErrorCode::Num);
  }
  // Which cells are filled decides the result even where only the position of the result is used.
  note_filled_cells_read(given, sheet, area, ctx);
  ErrorCode err = ErrorCode::Value;
  std::uint32_t top = area.row_first;
  std::uint32_t left = area.col_first;
  std::uint32_t bottom = area.row_last;
  std::uint32_t right = area.col_last;
  if (!trim_resolved_rect(call, arena, registry, ctx, sheet, &top, &left, &bottom, &right, &err)) {
    return Value::error(err);
  }
  return make_rect_ref(sheet, DeclaredRect{top, bottom, left, right, /*whole_axis=*/false}, RefOrigin::kDerived, arena,
                       ctx);
}

}  // namespace

Value eval_trimrange_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                          const EvalContext& ctx) {
  if (call.as_call_arity() < 1U || call.as_call_arity() > 3U) {
    return Value::error(ErrorCode::Value);
  }
  return eval_trim(call, arena, registry, ctx);
}

Value eval_trim_ref_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                         const EvalContext& ctx) {
  if (call.as_call_arity() != 1U) {
    return Value::error(ErrorCode::Value);
  }
  return eval_trim(call, arena, registry, ctx);
}

}  // namespace eval
}  // namespace formulon
