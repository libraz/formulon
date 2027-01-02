//
// Implementation of `resolve_range_arg`. See `range_args.h` for the
// public contract.

#include "eval/range_args.h"

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <optional>
#include <string_view>
#include <utility>
#include <vector>

#include "eval/array_context.h"
#include "eval/coerce.h"
#include "eval/declared_rect.h"
#include "eval/defined_name_resolve.h"
#include "eval/dynamic_array/anchor.h"
#include "eval/error_origin.h"
#include "eval/eval_context.h"
#include "eval/external_ref.h"
#include "eval/function_registry.h"
#include "eval/group_element.h"
#include "eval/lazy_impls.h"
#include "eval/name_env_resolve.h"
#include "eval/range_resolvers.h"
#include "eval/reference/deref.h"
#include "eval/reference/ref_value.h"
#include "eval/spill_anchor.h"
#include "eval/structured_ref_project.h"
#include "eval/tree_walker/dispatch.h"
#include "eval/tree_walker_lazy_table.h"
#include "parser/ast.h"
#include "parser/reference.h"
#include "sheet.h"
#include "utils/arena.h"
#include "utils/error.h"
#include "utils/resource_budget.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace eval {
namespace {

// `propagate_errors = false` is what lets `COUNT` / `IS*` inspect an error
// argument instead of inheriting it, and it has a consequence worth stating
// where the filter applies it: an error that reached the value list because
// an *expansion* failed is indistinguishable here from one that was in the
// data, and both are simply dropped as "not a number". A function with this
// flag therefore converts a failed argument expansion into a plausible wrong
// count rather than into a visible error, so a gap in the expanders surfaces
// as silence on exactly these functions.
bool filter_range_sourced_value(const FunctionDef& def, const Value& value, Value* out, bool* keep, Value* out_err) {
  // A picture in a range is a #VALUE! argument, not a skipped cell.
  if (value.is_picture()) {
    return filter_range_sourced_value(def, Value::error(ErrorCode::Value), out, keep, out_err);
  }
  // An Analysis-ToolPak function answers an error it reads among a range's cells itself, plainly.
  if (def.atp_params != ParamSet::kNone && value.is_error() && value.error_handle() != 0U) {
    forget_error_origin();
    return filter_range_sourced_value(def, Value::error(value.as_error()), out, keep, out_err);
  }
  if (def.propagate_errors && value.is_error()) {
    if (!reads_range_errors_in_order(def) && !defers_range_cell_errors(def)) {
      *out_err = value;
      return false;
    }
    *out = value;
    *keep = true;
    return true;
  }
  if (def.range_filter_numeric_only && value.kind() != ValueKind::Number) {
    *keep = false;
    return true;
  }
  if (def.range_filter_bool_coercible && value.kind() != ValueKind::Number && value.kind() != ValueKind::Bool) {
    *keep = false;
    return true;
  }
  if (def.range_filter_a_coerce) {
    if (value.kind() == ValueKind::Blank) {
      *keep = false;
      return true;
    }
    if (value.kind() == ValueKind::Bool) {
      *out = Value::number(value.as_boolean() ? 1.0 : 0.0);
      *keep = true;
      return true;
    }
    if (value.kind() == ValueKind::Text) {
      *out = Value::number(0.0);
      *keep = true;
      return true;
    }
  }
  *out = value;
  *keep = true;
  return true;
}

// Expands `[lhs : rhs]` into `out_cells` and records the rectangle's shape.
bool assign_expanded(const EvalContext& ctx, const parser::Reference& lhs, const parser::Reference& rhs, Arena& arena,
                     const FunctionRegistry& registry, std::vector<Value>* out_cells, ErrorCode* out_err_code,
                     std::uint32_t& out_rows, std::uint32_t& out_cols, LargeRead large) {
  auto expanded = large == LargeRead::kFilledCells ? ctx.expand_filled(lhs, rhs, arena, registry, &out_rows, &out_cols)
                                                   : ctx.expand_range(lhs, rhs, arena, registry, &out_rows, &out_cols);
  if (!expanded) {
    *out_err_code = expanded.error();
    return false;
  }
  *out_cells = std::move(expanded.value());
  return true;
}

/// `node` is `@` over a written reference, which Excel reads as one cell.
bool IsIntersectedReference(const parser::AstNode& node) {
  using parser::NodeKind;
  if (node.kind() != NodeKind::ImplicitIntersection) {
    return false;
  }
  switch (node.as_implicit_intersection_operand().kind()) {
    case NodeKind::Ref:
    case NodeKind::RangeOp:
    case NodeKind::SpillRef:
    case NodeKind::StructuredRef:
      return true;
    default:
      return false;
  }
}

// Reads the walked part of another book's range, or refuses it when that part is too large as well.
bool read_external_walked(const ExternalRect& range, Arena& arena, RangeResult* out, ErrorCode* out_err_code) {
  const DeclaredRect& walked = range.walked;
  if (exceeds_one_read(walked)) {
    note_refused_read();
    *out_err_code = ErrorCode::Calc;
    return false;
  }
  out->rows = walked.rows();
  out->cols = walked.cols();
  out->declared_rows = range.declared.rows();
  out->declared_cols = range.declared.cols();
  out->cells.reserve(static_cast<std::size_t>(out->rows) * out->cols);
  for (std::uint32_t row = walked.row_first; row <= walked.row_last; ++row) {
    for (std::uint32_t col = walked.col_first; col <= walked.col_last; ++col) {
      out->cells.push_back(read_external_cell(*range.book, range.sheet, row, col, arena));
    }
  }
  return true;
}

// Fills `out`, which the caller has just made, or sets `*out_err_code` and returns false.
bool resolve_range_arg_into(const parser::AstNode& raw_arg, Arena& arena, const FunctionRegistry& registry,
                            const EvalContext& ctx, RangeResult& out, ErrorCode* out_err_code, LargeRead large) {
  // A name bound to a reference (`VLOOKUP(key, t, 2, FALSE)` with `t` bound by
  // LET) is read as that reference; a name bound to a value is read as that
  // value by the generic fallback.
  const parser::AstNode& arg_node = resolve_name_ast(raw_arg, ctx.name_env());
  // 3-D reference: the cells of the span, flattened (no rectangle shape).
  if (arg_node.kind() == parser::NodeKind::Ref3D) {
    if (is_grouped_ref3d(arg_node)) {
      *out_err_code = ErrorCode::Name;
      return false;
    }
    if (!expand_ref3d_cells(arg_node, arena, registry, ctx, &out.cells, out_err_code)) {
      return false;
    }
    out.rows = static_cast<std::uint32_t>(out.cells.size());
    out.cols = 1U;
    return true;
  }
  // A returned reference (a call, a name, a `:` over a call) reads that
  // reference's cells; any other result of it takes the value path below.
  Value call_value = Value::blank();
  const bool reference_call = is_returned_reference(arg_node, ctx);
  bool call_value_array = false;
  if (reference_call) {
    RangeResult read;
    if (read_reference_call(arg_node, arena, registry, ctx, &read, &call_value, nullptr, large)) {
      out.cells = std::move(read.cells);
      out.rows = read.rows;
      out.cols = read.cols;
      out.declared_rows = read.declared_rows;
      out.declared_cols = read.declared_cols;
      return true;
    }
    call_value_array = read.value_array;
    out.grid = read.grid;
  }
  if (arg_node.kind() == parser::NodeKind::RangeOp) {
    const parser::AstNode& lhs_ast = arg_node.as_range_operand(0);
    const parser::AstNode& rhs_ast = arg_node.as_range_operand(1);
    // Multi-column (`A:C`) / multi-row (`1:3`) whole references parse as a
    // RangeOp over two whole-column / whole-row Refs. `resolve_range_endpoint`
    // deliberately rejects whole references (they have no bounded rectangle
    // on their own), so route the pair straight to `expand_range`, which
    // clamps the unbounded axis to the sheet's used range and reports the
    // concrete shape.
    if (arg_node.as_range_arity() == 2U && lhs_ast.kind() == parser::NodeKind::Ref &&
        rhs_ast.kind() == parser::NodeKind::Ref) {
      const parser::Reference& lhs_ref = lhs_ast.as_ref();
      const parser::Reference& rhs_ref = rhs_ast.as_ref();
      const bool lhs_full = lhs_ref.is_full_col || lhs_ref.is_full_row;
      const bool rhs_full = rhs_ref.is_full_col || rhs_ref.is_full_row;
      if (lhs_full || rhs_full) {
        return assign_expanded(ctx, lhs_ref, rhs_ref, arena, registry, &out.cells, out_err_code, out.rows, out.cols,
                               large);
      }
    } else {
      // A `:` chain of three or more endpoints, or one with a non-`Ref`
      // endpoint, is no bare pair and the test above does not see it. The chain
      // names one rectangle -- the bounding box of every endpoint -- and
      // the shared reduction spells it as the endpoint pair that
      // `expand_range` already knows how to enumerate. A chain containing
      // a reference-returning call reduces to nothing and falls through to
      // the endpoint union below.
      parser::Reference chain_lhs{};
      parser::Reference chain_rhs{};
      if (reference_endpoint_pair(arg_node, &chain_lhs, &chain_rhs, ctx)) {
        return assign_expanded(ctx, chain_lhs, chain_rhs, arena, registry, &out.cells, out_err_code, out.rows, out.cols,
                               large);
      }
    }
    // Endpoints may be plain Refs, reference-producing calls
    // (`OFFSET(...)` / `INDIRECT(...)`) or names standing for either.
    // `resolve_range_endpoint` normalises every shape to a rectangle so we
    // can union them and feed `expand_range` two synthetic Refs on the
    // sheet `merge_range_endpoint_sheets` settles.
    ErrorCode endpoint_err = ErrorCode::Ref;
    std::string_view union_sheet;
    std::uint32_t union_top = 0;
    std::uint32_t union_left = 0;
    std::uint32_t union_bottom = 0;
    std::uint32_t union_right = 0;
    if (!resolve_range_endpoints(arg_node, arena, registry, ctx, &union_sheet, &union_top, &union_left, &union_bottom,
                                 &union_right, &endpoint_err)) {
      *out_err_code = endpoint_err;
      return false;
    }
    return expand_resolved_rect_cells(union_sheet, union_top, union_left, union_bottom, union_right, arena, registry,
                                      ctx, &out.cells, out_err_code, &out.rows, &out.cols, large);
  }
  // A table reference reads as the A1 area it denotes; one that does not resolve keeps its error below.
  parser::Reference table_first{};
  parser::Reference table_last{};
  const bool table_area = arg_node.kind() == parser::NodeKind::StructuredRef &&
                          reference_endpoint_pair(arg_node, &table_first, &table_last, ctx);
  if (table_area && (table_first.row != table_last.row || table_first.col != table_last.col)) {
    return assign_expanded(ctx, table_first, table_last, arena, registry, &out.cells, out_err_code, out.rows, out.cols,
                           large);
  }
  if (table_area || arg_node.kind() == parser::NodeKind::Ref) {
    const parser::Reference& ref = table_area ? table_first : arg_node.as_ref();
    if (ref.is_full_col || ref.is_full_row) {
      // Whole-column (`A:A`) / whole-row (`1:1`) reference: expand against
      // the sheet's used range so range-aware consumers (SUM / COUNTIF /
      // lookup / dynamic-array) see the populated cells. `expand_range`
      // clamps the unbounded axis and reports the concrete shape.
      return assign_expanded(ctx, ref, ref, arena, registry, &out.cells, out_err_code, out.rows, out.cols, large);
    }
    // Single-cell Ref: treat as a 1-element range so COUNTIF(A1, ">0") is
    // well-defined. Error / blank surface via `resolve_ref` as a Value and
    // are forwarded unchanged; the matcher handles them correctly.
    const Value cell = ctx.resolve_ref(ref, arena, registry);
    out.cells.push_back(cell.is_blank() ? Value::blank(BlankGridProjection::kReferenceGridZero) : cell);
    out.rows = 1U;
    out.cols = 1U;
    return true;
  }
  if (arg_node.kind() == parser::NodeKind::SpillRef) {
    // Spilled-range `A1#`: resolve the spill region anchored at the
    // reference and copy its row-major cells into the output buffer.
    // Mirrors the dispatcher's SpillRef branch in `tree_walker.cpp` so any
    // range-aware consumer (lookup, conditional aggregator, regression,
    // workdays, …) accepts a SpillRef passed through a LET binding without
    // collapsing to its anchor scalar.
    std::string_view anchor_sheet;
    std::uint32_t anchor_row = 0;
    std::uint32_t anchor_col = 0;
    Value unresolved = Value::blank();
    if (!resolve_spill_anchor_node(arg_node, arena, registry, ctx, &anchor_sheet, &anchor_row, &anchor_col,
                                   &unresolved)) {
      // This path reports a code only.
      *out_err_code = unresolved.as_error();
      return false;
    }
    return read_spill_at_anchor(anchor_sheet, anchor_row, anchor_col, arena, registry, ctx, out.cells, &out.rows,
                                &out.cols, out_err_code);
  }
  if (arg_node.kind() == parser::NodeKind::ArrayLiteral) {
    const std::uint32_t rows = arg_node.as_array_rows();
    const std::uint32_t cols = arg_node.as_array_cols();
    out.cells.reserve(static_cast<std::size_t>(rows) * cols);
    for (std::uint32_t row = 0; row < rows; ++row) {
      for (std::uint32_t col = 0; col < cols; ++col) {
        out.cells.push_back(eval_node(arg_node.as_array_element(row, col), arena, registry, ctx));
      }
    }
    out.rows = rows;
    out.cols = cols;
    return true;
  }
  if (arg_node.kind() == parser::NodeKind::ExternalRef && !parser::is_self_book_name_ref(arg_node)) {
    // Another book's range too large to be read whole gives its filled part, as one of this book does.
    const auto external = resolve_external_rect(arg_node, ctx);
    if (external && exceeds_one_read(external.value().declared)) {
      return read_external_walked(external.value(), arena, &out, out_err_code);
    }
  }
  // Generic fallback: evaluate the expression and inspect the resulting
  // `Value`. Dynamic-array producers (MUNIT, SEQUENCE, ROW / COLUMN over a
  // range, MAP, LAMBDA invocations, ...) return a `Value::Array` here, which
  // is unpacked row-major into `out_cells` so INDEX / SUMPRODUCT / MATCH /
  // aggregators navigate the rectangle as if it had been written as a
  // literal range. Errors propagate; bare scalars (Number / Bool / Text /
  // Blank) collapse to a 1x1 range, so `=SUM(<scalar>)` takes the value.
  const Value result = reference_call ? call_value : eval_node(arg_node, arena, registry, ctx);
  if (result.is_error()) {
    *out_err_code = result.as_error();
    return false;
  }
  if (result.is_array()) {
    const std::uint32_t rows = result.as_array_rows();
    const std::uint32_t cols = result.as_array_cols();
    const Value* src = result.as_array_cells();
    const std::size_t total = static_cast<std::size_t>(rows) * static_cast<std::size_t>(cols);
    out.cells.assign(src, src + total);
    out.rows = rows;
    out.cols = cols;
    out.value_array = !reference_call || call_value_array;
    return true;
  }
  // Scalar value (Number / Bool / Text / Blank / Lambda): treat as a 1x1
  // range so single-argument aggregators (`=SUM(7)`, `=AVERAGE(A1+1)`)
  // behave as Excel does instead of failing. An `@` over a reference and one
  // cell of another workbook are a reference's one cell, not a lone value
  // (`MATCH(1,@A1:A5,0)` matches).
  out.from_scalar = !IsIntersectedReference(arg_node) && !is_external_cell(arg_node);
  out.cells.push_back(result);
  out.rows = 1U;
  out.cols = 1U;
  return true;
}

}  // namespace

bool read_reference_call(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                         const EvalContext& ctx, RangeResult* out, Value* out_value, const FunctionDef* def,
                         LargeRead large) {
  const Value result = eval_node_ref(call, arena, registry, ctx);
  if (!result.is_ref()) {
    *out_value = result;
    out->value_array = result.is_array();
    return false;
  }
  if (result.ref_form() == RefForm::kGrid) {
    out->grid = true;
    const GridArg cls = def != nullptr ? def->grid_arg : GridArg::kElementError;
    const Value read = materialise_grid(result, cls, def, arena, registry, ctx, ReadCount::kCounted);
    // A class the dispatcher handles itself leaves the grid; an eager impl reads it element by element as a value.
    *out_value = read.is_ref() ? deref_shaped(result, arena, registry, ctx, ReadCount::kCounted).value : read;
    return false;
  }
  auto read = deref_cells(result, /*allow_span3d=*/true, arena, registry, ctx, ReadCount::kCounted, large);
  if (!read) {
    *out_value = Value::error(read.error());
    return false;
  }
  out->cells = std::move(read.value().cells);
  const bool one_area = read.value().rows != 0U;
  out->rows = one_area ? read.value().rows : static_cast<std::uint32_t>(out->cells.size());
  out->cols = one_area ? read.value().cols : 1U;
  out->from_scalar = false;
  out->multi_area = result.ref_form() != RefForm::kArea;
  if (!out->multi_area) {
    const RefArea& area = result.as_ref().areas[0];
    out->declared_rows = area.row_last - area.row_first + 1U;
    out->declared_cols = area.col_last - area.col_first + 1U;
  }
  return true;
}

bool expand_resolved_rect_cells(std::string_view sheet, std::uint32_t top, std::uint32_t left, std::uint32_t bottom,
                                std::uint32_t right, Arena& arena, const FunctionRegistry& registry,
                                const EvalContext& ctx, std::vector<Value>* out_cells, ErrorCode* out_err_code,
                                std::uint32_t* out_rows, std::uint32_t* out_cols, LargeRead large) {
  parser::Reference lhs{};
  parser::Reference rhs{};
  set_rect_corner_refs(sheet, top, left, bottom, right, &lhs, &rhs);
  std::uint32_t rows = 0;
  std::uint32_t cols = 0;
  return assign_expanded(ctx, lhs, rhs, arena, registry, out_cells, out_err_code,
                         out_rows != nullptr ? *out_rows : rows, out_cols != nullptr ? *out_cols : cols, large);
}

LargeRead large_read_of(const FunctionDef& def) {
  return def.range_filter_numeric_only || def.range_filter_bool_coercible || def.range_filter_a_coerce ||
                 def.canonical_name == "COUNTA"
             ? LargeRead::kFilledCells
             : LargeRead::kRefused;
}

bool append_range_sourced_value(const FunctionDef& def, const Value& value, std::vector<Value>* values,
                                Value* out_err) {
  Value filtered = Value::blank();
  bool keep = false;
  if (!filter_range_sourced_value(def, value, &filtered, &keep, out_err)) {
    return false;
  }
  if (keep) {
    values->push_back(filtered);
  }
  return true;
}

bool append_range_sourced_values(const FunctionDef& def, const Value* cells, std::size_t count,
                                 std::vector<Value>* values, Value* out_err) {
  for (std::size_t i = 0; i < count; ++i) {
    if (!append_range_sourced_value(def, cells[i], values, out_err)) {
      return false;
    }
  }
  return true;
}

bool append_array_sourced_value(const FunctionDef& def, const Value& value, std::vector<Value>* values,
                                Value* out_err) {
  if (value.is_picture()) {
    return append_array_sourced_value(def, Value::error(ErrorCode::Value), values, out_err);
  }
  if (const ArrayValue* group = value.error_group_value(); group != nullptr) {
    if (def.nested_element == NestedElement::kWalk) {
      return append_array_sourced_values(def, group->cells, static_cast<std::size_t>(group->rows) * group->cols, values,
                                         out_err);
    }
    if (def.nested_element != NestedElement::kAsValueError) {
      return append_array_sourced_value(def, nested_stand_in(def.nested_element, value), values, out_err);
    }
  }
  // An array element's error is held like a cell's, until the last value has coerced.
  if (value.is_error() && defers_range_cell_errors(def)) {
    values->push_back(value);
    return true;
  }
  if (def.range_filter_a_coerce && !value.is_error() && !value.is_number()) {
    // Logical elements are skipped; text elements are skipped too, except
    // that AVERAGEA still counts a text element as zero.
    if (value.is_text() && def.canonical_name == "AVERAGEA") {
      values->push_back(Value::number(0.0));
    }
    return true;
  }
  return append_range_sourced_value(def, value, values, out_err);
}

bool append_array_sourced_values(const FunctionDef& def, const Value* cells, std::size_t count,
                                 std::vector<Value>* values, Value* out_err) {
  for (std::size_t i = 0; i < count; ++i) {
    if (!append_array_sourced_value(def, cells[i], values, out_err)) {
      return false;
    }
  }
  return true;
}

bool expand_ref3d_cells(const parser::AstNode& node, Arena& arena, const FunctionRegistry& registry,
                        const EvalContext& ctx, std::vector<Value>* out, ErrorCode* out_err) {
  *out_err = ErrorCode::Ref;
  const Workbook* wb = ctx.workbook();
  if (wb == nullptr) {
    return false;
  }
  const parser::Reference& cell = node.as_ref3d_cell();
  const bool is_range = node.as_ref3d_is_range();
  const parser::Reference& cell_end = node.as_ref3d_cell_end();
  const std::size_t begin_idx = wb->sheet_index_by_name(node.as_ref3d_sheet_begin());
  const std::size_t end_idx = wb->sheet_index_by_name(node.as_ref3d_sheet_end());
  const bool full_col = cell.is_full_col || (is_range && cell_end.is_full_col);
  const bool full_row = cell.is_full_row || (is_range && cell_end.is_full_row);
  const bool incompatible_whole_shape =
      (full_col && full_row) ||
      (is_range && (cell.is_full_col != cell_end.is_full_col || cell.is_full_row != cell_end.is_full_row));
  const bool corners_out_of_bounds =
      (full_col && (cell.col >= Sheet::kMaxCols || (is_range && cell_end.col >= Sheet::kMaxCols))) ||
      (full_row && (cell.row >= Sheet::kMaxRows || (is_range && cell_end.row >= Sheet::kMaxRows))) ||
      (!full_col && !full_row &&
       (!Sheet::coord_in_grid(cell.row, cell.col) || (is_range && !Sheet::coord_in_grid(cell_end.row, cell_end.col))));
  if (begin_idx != Workbook::kNoSheet && end_idx == Workbook::kNoSheet) {
    *out_err = ErrorCode::Name;
    return false;
  }
  if (begin_idx == Workbook::kNoSheet || end_idx == Workbook::kNoSheet || incompatible_whole_shape ||
      corners_out_of_bounds) {
    return false;
  }
  const std::size_t lo = std::min(begin_idx, end_idx);
  const std::size_t hi = std::max(begin_idx, end_idx);
  // Tail rectangle: a single cell, or the normalised `cell:cell_end`
  // area. Excel aggregates the same rectangle from every sheet in the
  // span, so the cross-product (sheets * area cells) flows into the
  // range-aware function.
  for (std::size_t s = lo; s <= hi; ++s) {
    // A chartsheet or macro sheet inside the span is left out of it.
    if (wb->sheet(s).kind() == SheetKind::kChartsheet || wb->sheet(s).kind() == SheetKind::kMacrosheet) {
      continue;
    }
    const std::string_view sheet_name = wb->sheet(s).name();
    // Each sheet walks through EvalContext, so whole-axis bounds follow the 2-D extent and overlay rules.
    parser::Reference lhs = cell;
    parser::Reference rhs = is_range ? cell_end : cell;
    lhs.sheet = sheet_name;
    rhs.sheet = sheet_name;
    const auto walked = ctx.walked_range_rect(lhs, rhs);
    if (!walked) {
      return false;
    }
    if (!walked.value().has_value()) {
      continue;
    }
    const DeclaredRect& rect = *walked.value();
    const std::uint64_t total = out->size() + static_cast<std::uint64_t>(rect.rows()) * rect.cols();
    // The cap a 2-D range has, on the cells of the whole span.
    if (total > kMaxRangeExpansionCells) {
      note_refused_read();
      *out_err = ErrorCode::Calc;
      return false;
    }
    const std::size_t needed = static_cast<std::size_t>(total);
    if (needed > out->capacity()) {
      out->reserve(std::max(needed, out->capacity() * 2U));
    }
    for (std::uint32_t r = rect.row_first; r <= rect.row_last; ++r) {
      for (std::uint32_t c = rect.col_first; c <= rect.col_last; ++c) {
        parser::Reference per_sheet{};
        per_sheet.sheet = sheet_name;
        per_sheet.row = r;
        per_sheet.col = c;
        out->push_back(ctx.resolve_ref(per_sheet, arena, registry));
      }
    }
  }
  return true;
}

Expected<RangeResult, ErrorCode> resolve_range_arg(const parser::AstNode& arg_node, Arena& arena,
                                                   const FunctionRegistry& registry, const EvalContext& ctx,
                                                   LargeRead large) {
  RangeResult result;
  ErrorCode err = ErrorCode::Value;
  const std::uint32_t mark = error_handle_mark();
  const bool resolved = resolve_range_arg_into(arg_node, arena, registry, ctx, result, &err, large);
  // A cell error read here enters the formula at the argument, as one read through `eval_node` does.
  if (error_handle_mark() > mark) {
    note_argument_read(mark, &arg_node, resolved ? result.cells.size() : 0U);
  }
  if (!resolved) {
    return err;
  }
  return result;
}

namespace {

// A reference by its syntax never collapses to a lone value in `resolve_range_arg`.
bool reference_by_syntax(const parser::AstNode& node) {
  switch (node.kind()) {
    case parser::NodeKind::Ref:
    case parser::NodeKind::Ref3D:
    case parser::NodeKind::RangeOp:
    case parser::NodeKind::IntersectOp:
      return true;
    default:
      return false;
  }
}

}  // namespace

UnionAreas::UnionAreas(const parser::AstNode& union_node, Arena& arena, const FunctionRegistry& registry,
                       const EvalContext& ctx, LargeRead large)
    : union_node_(union_node), arena_(arena), registry_(registry), ctx_(ctx), large_(large) {
  bool by_syntax = true;
  for (std::uint32_t area = 0; by_syntax && area < union_node.as_union_arity(); ++area) {
    by_syntax = reference_by_syntax(union_node.as_union_child(area));
  }
  if (by_syntax) {
    return;
  }
  resolved_.reserve(union_node.as_union_arity());
  origins_.reserve(union_node.as_union_arity());
  for (std::uint32_t area = 0; area < union_node.as_union_arity(); ++area) {
    resolved_.push_back(resolve_range_arg(union_node.as_union_child(area), arena, registry, ctx, large));
    origins_.push_back(snapshot_error_origin());
  }
  const auto lone_value = [](const Expected<RangeResult, ErrorCode>& area) { return area && area.value().from_scalar; };
  if (std::none_of(resolved_.begin(), resolved_.end(), lone_value)) {
    return;
  }
  for (std::size_t area = 0; area < resolved_.size(); ++area) {
    if (!resolved_[area]) {
      whole_error_ = resolved_[area].error();
      restore_error_origin(origins_[area]);
      return;
    }
  }
  // The union itself makes this #VALUE!, saved plain until Excel's detail for it is measured.
  whole_error_ = ErrorCode::Value;
  note_unknown_error_origin();
}

std::uint32_t UnionAreas::size() const noexcept {
  return union_node_.as_union_arity();
}

Expected<RangeResult, ErrorCode> UnionAreas::take(std::uint32_t index) {
  if (resolved_.empty()) {
    return resolve_range_arg(union_node_.as_union_child(index), arena_, registry_, ctx_, large_);
  }
  restore_error_origin(origins_[index]);
  return std::move(resolved_[index]);
}

Expected<RangeResult, ErrorCode> resolve_range_arg_na(const parser::AstNode& arg_node, Arena& arena,
                                                      const FunctionRegistry& registry, const EvalContext& ctx) {
  auto resolved = resolve_range_arg(arg_node, arena, registry, ctx);
  // A literal is a value substituted by the lazy table's lone-value policy, whose #VALUE! is the answer.
  if (!resolved && resolved.error() == ErrorCode::Value && arg_node.kind() != parser::NodeKind::Literal) {
    return ErrorCode::NA;
  }
  return resolved;
}

const Value* first_error(const std::vector<Value>& cells) {
  for (const Value& v : cells) {
    if (v.is_error()) {
      return &v;
    }
  }
  return nullptr;
}

void append_numbers(const std::vector<Value>& cells, std::vector<double>* out) {
  out->reserve(out->size() + cells.size());
  for (const Value& v : cells) {
    if (v.is_number()) {
      out->push_back(v.as_number());
    }
  }
}

bool resolve_array_value(const parser::AstNode& arg, Arena& arena, const FunctionRegistry& registry,
                         const EvalContext& ctx, const ArrayValue** out, Value* out_err, ArrayArgForm* form) {
  const Value v = eval_node_as_array(arg, arena, registry, ctx, form);
  if (v.is_error()) {
    *out_err = v;
    return false;
  }
  if (!v.is_array()) {
    *out_err = Value::error(ErrorCode::Value);
    return false;
  }
  *out = v.as_array();
  return true;
}

bool literal_ref_endpoints(const parser::AstNode& node, const EvalContext& ctx, parser::Reference* out_lhs,
                           parser::Reference* out_rhs) {
  if (node.kind() != parser::NodeKind::Literal || !node.as_literal().is_ref()) {
    return false;
  }
  const RefView view = node.as_literal().as_ref();
  std::string_view sheet;
  if (view.form != RefForm::kArea || view.book != 0U || !ref_sheet_name(ctx, view.areas[0].sheet_first, &sheet)) {
    return false;
  }
  const RefArea& area = view.areas[0];
  *out_lhs = parser::Reference{};
  *out_rhs = parser::Reference{};
  out_lhs->sheet = sheet;
  out_lhs->row = area.row_first;
  out_lhs->col = area.col_first;
  out_rhs->row = area.row_last;
  out_rhs->col = area.col_last;
  out_lhs->is_full_col = out_rhs->is_full_col = area.whole_col != 0U;
  out_lhs->is_full_row = out_rhs->is_full_row = area.whole_row != 0U;
  return true;
}

namespace {

// A static reference among a call's arguments whose declared rectangle spans
// a whole grid axis or is read by its filled part.
struct AxisSpan {
  parser::Reference lhs;
  parser::Reference rhs;
  bool column = false;
  bool whole_axis = false;
  bool filled_part = false;
};

void collect_axis_spans(const parser::AstNode& node, Arena& arena, const EvalContext& ctx, std::uint32_t depth,
                        std::vector<AxisSpan>* out);

// The spans of a call that lifts over them (`LEN(A:A)`): its result has an element for every declared cell, so each
// span counts as one that covers its axis.
void collect_lifted_axis_spans(const parser::AstNode& call, Arena& arena, const EvalContext& ctx, std::uint32_t depth,
                               std::vector<AxisSpan>* out) {
  const std::string_view name = strip_future_prefix(call.as_call_name());
  const LazyEntry* lazy = find_lazy_entry(name);
  const FunctionDef* builtin = lazy == nullptr ? lookup_on_current_host(default_registry(), name) : nullptr;
  if (lazy == nullptr && builtin == nullptr) {
    return;
  }
  const std::size_t first = out->size();
  for (std::uint32_t i = 0; i < call.as_call_arity(); ++i) {
    if (lazy != nullptr ? lifts_array_at(*lazy, i) : lifts_array_at(*builtin, i)) {
      collect_axis_spans(call.as_call_arg(i), arena, ctx, depth + 1U, out);
    }
  }
  for (std::size_t i = first; i < out->size(); ++i) {
    (*out)[i].filled_part = false;
  }
}

// Collects the axis-spanning static references `node` reads without a call
// dispatch of its own: operands of operators, LET-bound names, and the
// reference-shaped calls `resolve_range_arg` expands in place, plus those a
// lifting call maps cell by cell. Any other call is dispatched, and so
// computes its own shared extent.
void collect_axis_spans(const parser::AstNode& node, Arena& arena, const EvalContext& ctx, std::uint32_t depth,
                        std::vector<AxisSpan>* out) {
  constexpr std::uint32_t kMaxDepth = 32U;
  if (depth > kMaxDepth) {
    return;
  }
  if (node.kind() == parser::NodeKind::NameRef || parser::is_self_book_name_ref(node)) {
    const parser::AstNode& bound = whole_axis_reference_node(node, arena, ctx);
    if (&bound != &node) {
      collect_axis_spans(bound, arena, ctx, depth + 1U, out);
    }
    return;
  }
  AxisSpan span;
  if (reference_endpoint_pair(node, &span.lhs, &span.rhs, ctx) ||
      literal_ref_endpoints(node, ctx, &span.lhs, &span.rhs)) {
    const auto rect = declared_rect(span.lhs, span.rhs);
    if (!rect) {
      return;
    }
    span.whole_axis = rect.value().whole_axis;
    span.filled_part = reads_filled_part(rect.value());
    span.column = filled_part_ends_by_row(rect.value());
    if (span.filled_part || rect.value().rows() == Sheet::kMaxRows || rect.value().cols() == Sheet::kMaxCols) {
      out->push_back(span);
    }
    return;
  }
  switch (node.kind()) {
    case parser::NodeKind::BinaryOp:
      for (std::uint32_t i = 0; i < node.as_binary_arity(); ++i) {
        collect_axis_spans(node.as_binary_operand(i), arena, ctx, depth + 1U, out);
      }
      return;
    case parser::NodeKind::UnaryOp:
      collect_axis_spans(node.as_unary_operand(), arena, ctx, depth + 1U, out);
      return;
    case parser::NodeKind::Call:
      if (is_range_shaped_ast(node)) {
        for (std::uint32_t i = 0; i < node.as_call_arity(); ++i) {
          collect_axis_spans(node.as_call_arg(i), arena, ctx, depth + 1U, out);
        }
        return;
      }
      collect_lifted_axis_spans(node, arena, ctx, depth, out);
      return;
    default:
      return;
  }
}

// Walks the spans on one axis to their longest length, recording in
// `*shared` where that length was measured. A bounded span within the cell
// limit already covers the whole axis; a larger one is measured by itself,
// from its first line. Whole-axis spans are measured once per sheet, over the
// bounding band of that sheet's spans: the band's populated extent is the
// longest of theirs, or longer only by cells blank in all of them.
void share_longest_walk(const std::vector<AxisSpan>& spans, bool column, const EvalContext& ctx,
                        WholeAxisExtent* shared) {
  std::uint32_t& length = column ? shared->rows : shared->cols;
  std::vector<AxisSpan> bands;
  for (const AxisSpan& span : spans) {
    if (span.column != column) {
      continue;
    }
    if (!span.filled_part) {
      length = column ? Sheet::kMaxRows : Sheet::kMaxCols;
      return;
    }
    if (!span.whole_axis) {
      const auto walked = ctx.walked_range_rect(span.lhs, span.rhs);
      if (walked && walked.value().has_value()) {
        length = std::max(length, column ? walked.value()->rows() : walked.value()->cols());
      }
      continue;
    }
    const std::string_view sheet = span.lhs.sheet.empty() ? span.rhs.sheet : span.lhs.sheet;
    const auto same_sheet = [sheet](const AxisSpan& band) { return band.lhs.sheet == sheet; };
    const auto band = std::find_if(bands.begin(), bands.end(), same_sheet);
    const std::uint32_t first = column ? std::min(span.lhs.col, span.rhs.col) : std::min(span.lhs.row, span.rhs.row);
    const std::uint32_t last = column ? std::max(span.lhs.col, span.rhs.col) : std::max(span.lhs.row, span.rhs.row);
    if (band == bands.end()) {
      AxisSpan fresh = span;
      fresh.lhs.sheet = sheet;
      fresh.rhs.sheet = sheet;
      (column ? fresh.lhs.col : fresh.lhs.row) = first;
      (column ? fresh.rhs.col : fresh.rhs.row) = last;
      bands.push_back(fresh);
      continue;
    }
    std::uint32_t& band_first = column ? band->lhs.col : band->lhs.row;
    std::uint32_t& band_last = column ? band->rhs.col : band->rhs.row;
    band_first = std::min(band_first, first);
    band_last = std::max(band_last, last);
  }
  for (const AxisSpan& band : bands) {
    // A reference that cannot be walked reports its own error when the
    // callee resolves it.
    const Sheet* sheet = nullptr;
    const auto walked = ctx.walked_range_rect(band.lhs, band.rhs, &sheet);
    if (!walked) {
      continue;
    }
    const std::uint32_t band_length =
        !walked.value().has_value() ? 0U : (column ? walked.value()->rows() : walked.value()->cols());
    length = std::max(length, band_length);
    if (bands.size() == 1U) {
      (column ? shared->rows_sheet : shared->cols_sheet) = sheet;
      (column ? shared->rows_band_first : shared->cols_band_first) = column ? band.lhs.col : band.lhs.row;
      (column ? shared->rows_band_last : shared->cols_band_last) = column ? band.rhs.col : band.rhs.row;
    }
  }
}

}  // namespace

bool static_reference_shape(const parser::AstNode& arg_node, const EvalContext& ctx, std::uint32_t* out_rows,
                            std::uint32_t* out_cols) {
  parser::Reference lhs{};
  parser::Reference rhs{};
  Arena body;
  const parser::AstNode& node = whole_axis_reference_node(arg_node, body, ctx);
  if (!reference_endpoint_pair(node, &lhs, &rhs, ctx) && !literal_ref_endpoints(node, ctx, &lhs, &rhs)) {
    return false;
  }
  const auto rect = ctx.declared_range_rect(lhs, rhs);
  if (!rect) {
    return false;
  }
  *out_rows = rect.value().rows();
  *out_cols = rect.value().cols();
  return true;
}

const parser::AstNode* evaluate_reference_args(const parser::AstNode& call, std::uint32_t first, std::uint32_t last,
                                               Arena& arena, const FunctionRegistry& registry, const EvalContext& ctx) {
  std::vector<const parser::AstNode*> args(call.as_call_arity());
  bool replaced = false;
  for (std::uint32_t i = 0; i < args.size(); ++i) {
    const parser::AstNode& arg = call.as_call_arg(i);
    args[i] = &arg;
    const parser::NodeKind k = arg.kind();
    if (i < first || i > last || k == parser::NodeKind::Literal || k == parser::NodeKind::NameRef ||
        k == parser::NodeKind::ExternalRef || !is_returned_reference(arg, ctx)) {
      continue;
    }
    const Value v = eval_node_ref(arg, arena, registry, ctx);
    if (v.is_ref() && v.ref_form() != RefForm::kArea) {
      continue;
    }
    if (const parser::AstNode* literal = parser::make_literal(arena, v); literal != nullptr) {
      args[i] = literal;
      replaced = true;
    }
  }
  return replaced ? parser::make_call(arena, call.as_call_name(), args.data(), call.as_call_arity()) : nullptr;
}

WholeAxisExtent shared_whole_axis_extent(const parser::AstNode& call, const EvalContext& ctx) {
  Arena bodies;  // The spans view the sheet names of the trees in it.
  std::vector<AxisSpan> spans;
  for (std::uint32_t i = 0; i < call.as_call_arity(); ++i) {
    collect_axis_spans(call.as_call_arg(i), bodies, ctx, 0U, &spans);
  }
  const auto columns = std::count_if(spans.begin(), spans.end(), [](const AxisSpan& span) { return span.column; });
  const auto rows = static_cast<std::ptrdiff_t>(spans.size()) - columns;
  // A lone span has nothing to agree with; its own extent is walked as is.
  WholeAxisExtent shared;
  if (columns >= 2) {
    share_longest_walk(spans, /*column=*/true, ctx, &shared);
  }
  if (rows >= 2) {
    share_longest_walk(spans, /*column=*/false, ctx, &shared);
  }
  return shared;
}

}  // namespace eval
}  // namespace formulon
