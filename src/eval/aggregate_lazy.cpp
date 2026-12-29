
#include "eval/aggregate_lazy.h"

#include <algorithm>
#include <cmath>
#include <cstdint>
#include <iterator>
#include <optional>
#include <string_view>
#include <utility>
#include <vector>

#include "auto_filter.h"
#include "eval/aggregate_filter.h"
#include "eval/array_alloc.h"
#include "eval/builtin_names.h"
#include "eval/builtins/numeric_helpers.h"
#include "eval/builtins/subtotal.h"
#include "eval/coerce.h"
#include "eval/conditional_aggregates.h"
#include "eval/declared_rect.h"
#include "eval/eval_context.h"
#include "eval/external_ref.h"
#include "eval/lazy_impls.h"
#include "eval/name_env_resolve.h"
#include "eval/range_args.h"
#include "eval/range_resolvers.h"
#include "eval/reference/deref.h"
#include "eval/reference/ref_value.h"
#include "eval/structured_ref_project.h"
#include "eval/tail_array.h"
#include "eval/tree_walker/dispatch.h"
#include "numeric_aggregate_kernels.h"
#include "parser/ast.h"
#include "parser/reference.h"
#include "sheet.h"
#include "utils/arena.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "utils/formula_text.h"
#include "utils/status_macros.h"
#include "utils/strings.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace eval {
namespace {

using builtins_detail::to_finite_value;

// 1..13 are the SUBTOTAL-aligned modes; 14..19 are the AGGREGATE-only "k-
// arg" modes. Storing the integer code rather than an enum keeps the
// k-arg validation switch easy to read against the Excel docs. The plain
// numeric aggregators (1, 4..11) dispatch through `run_aggregate_code`.
constexpr int kCodeCount = 2;
constexpr int kCodeCountA = 3;
constexpr int kCodeMedian = 12;
constexpr int kCodeModeSngl = 13;
constexpr int kCodeLarge = 14;
constexpr int kCodeSmall = 15;
constexpr int kCodePercentileInc = 16;
constexpr int kCodeQuartileInc = 17;
constexpr int kCodePercentileExc = 18;
constexpr int kCodeQuartileExc = 19;

constexpr int kFnMin = 1;
constexpr int kFnMax = 19;
constexpr int kFnKArgFirst = 14;  // 14..19 take a trailing k arg.

// Reads a required scalar metadata argument (function_num / options /
// k). Errors propagate verbatim; non-coercible values surface
// `#VALUE!`; non-finite results (e.g. coercion overflow) surface
// `#NUM!`. The Expected return type avoids the previous in-band
// `0.0`-on-error sentinel, which collided with legitimate zero
// arguments (e.g. `AGGREGATE(2, 0, range)` -> COUNT mode + clear-flags
// option) and risked silent-wrong-result bugs.
Expected<double, ErrorCode> scalar_number(const Value& v) {
  if (v.is_error()) {
    return v.as_error();
  }
  ASSIGN_OR_RETURN(auto coerced, coerce_to_number(v));
  const double x = coerced;
  if (!std::isfinite(x)) {
    return ErrorCode::Num;
  }
  return x;
}

// The number `node` reads; an error it reads is returned as received.
Expected<double, Value> read_scalar(const parser::AstNode& node, Arena& arena, const FunctionRegistry& registry,
                                    const EvalContext& ctx) {
  const Value v = eval_node(node, arena, registry, ctx);
  if (v.is_error()) {
    return v;
  }
  ASSIGN_OR_RETURN_WITH(const double number, scalar_number(v), Value::error);
  return number;
}

// --- Row visibility ------------------------------------------------------
//
// `SUBTOTAL(100+n)` and `AGGREGATE` with the hidden-row option bit skip cells
// that sit on any hidden row. Visibility is a property of the sheet
// (`Sheet::layout().row_overrides`), so it is only knowable for an argument
// that still carries the rows its cells came from.
//
// A plain `Ref`, a `Ref:Ref` RangeOp, a spilled-range reference (`F11#`) and
// the reference a call returns (`OFFSET`, `INDIRECT`, `INDEX`, ...) do carry
// that provenance. An inline array literal, a computed array (`SORT(...)`) and
// a scalar do not: their cells have no sheet row behind them. Those arguments
// contribute every cell, as Excel does for a literal array.
//
// `SUBTOTAL(1..11)` skips only filter-hidden rows. OOXML stores no filtered
// flag, so the class is derived the way Excel does after a reload: while any
// AutoFilter on the sheet (its own or a table's) carries a criterion, every
// hidden row of that sheet counts as filtered; otherwise none does.

/// Which hidden rows an aggregate skips.
enum class HiddenScope : std::uint8_t {
  kAll,       ///< Every hidden row (`SUBTOTAL(101..111)`, AGGREGATE's hidden option).
  kFiltered,  ///< Only filter-hidden rows (`SUBTOTAL(1..11)`).
};

// The endpoints of a static reference argument (a `Ref`, a `Ref:Ref` range or
// a structured reference). False for any other node, including OFFSET /
// INDIRECT endpoints, which carry no static provenance.
bool static_ref_endpoints(const parser::AstNode& node, const EvalContext& ctx, parser::Reference* first,
                          parser::Reference* second) {
  return reference_endpoint_pair(node, first, second, ctx);
}

// Resolves the sheet a reference-shaped argument reads from, together with
// the 0-based row its first (top-left) cell occupies. Returns nullptr when
// the argument carries no row provenance.
//
// The top row mirrors `EvalContext::expand_range`: a whole-column reference
// keeps its natural origin at row 0, every other shape starts at the
// rectangle's smallest row index.
const Sheet* reference_arg_origin(const parser::AstNode& node, const EvalContext& ctx, std::uint32_t* out_top_row) {
  parser::Reference first{};
  parser::Reference second{};
  if (!static_ref_endpoints(node, ctx, &first, &second)) {
    return nullptr;
  }

  const bool whole_column = first.is_full_col || second.is_full_col;
  const std::uint32_t top = whole_column ? 0U : std::min(first.row, second.row);

  // The parser keeps a `:` operator's qualifier on the left endpoint, so
  // `Sheet2!A1:B2` arrives as RangeOp(Ref{sheet=Sheet2}, Ref{sheet=""}) and
  // the right one inherits; `expand_range` also accepts the mirrored shape,
  // so read whichever endpoint carries a name. A pair that names two
  // different sheets is a `#REF!` the range resolver already rejected.
  std::string_view sheet_name = first.sheet;
  if (sheet_name.empty()) {
    sheet_name = second.sheet;
  }
  const Sheet* sheet = ctx.sheet_for_qualifier(sheet_name);
  if (sheet == nullptr) {
    return nullptr;
  }
  *out_top_row = top;
  return sheet;
}

// Appends one visibility flag per cell of a `rows` x `cols` block whose first
// row is `top` on `sheet` (null: no row provenance, nothing flagged). Cells on
// a hidden row within `scope` are marked true.
void append_row_visibility(const Sheet* sheet, std::uint32_t top, const EvalContext& ctx, HiddenScope scope,
                           std::uint32_t rows, std::uint32_t cols, std::vector<bool>* out_hidden) {
  const std::size_t count = static_cast<std::size_t>(rows) * static_cast<std::size_t>(cols);
  if (sheet == nullptr || rows == 0U || cols == 0U ||
      (scope == HiddenScope::kFiltered && !sheet_has_filter_criteria(ctx.workbook(), *sheet))) {
    out_hidden->resize(out_hidden->size() + count, false);
    return;
  }
  // One pass over the sheet's overrides rather than a lookup per row: the
  // override list holds only rows that differ from the sheet default, so it
  // is short even on a large range.
  const bool default_hidden = sheet->format_defaults().zero_height;
  std::vector<bool> hidden_row(rows, default_hidden);
  for (const RowLayout& row : sheet->layout().row_overrides) {
    if (row.row < top) {
      continue;
    }
    const std::uint32_t offset = row.row - top;
    if (offset < rows) {
      hidden_row[offset] = row.hidden;
    }
  }
  out_hidden->reserve(out_hidden->size() + count);
  for (std::uint32_t r = 0; r < rows; ++r) {
    out_hidden->resize(out_hidden->size() + cols, hidden_row[r]);
  }
}

// Appends the visibility flags of a static reference argument, given its
// resolved shape.
void append_visibility(const parser::AstNode& node, const EvalContext& ctx, HiddenScope scope, std::uint32_t rows,
                       std::uint32_t cols, std::vector<bool>* out_hidden) {
  std::uint32_t top = 0;
  const Sheet* sheet = reference_arg_origin(node, ctx, &top);
  append_row_visibility(sheet, top, ctx, scope, rows, cols, out_hidden);
}

// --- Nested SUBTOTAL / AGGREGATE exclusion --------------------------------
//
// SUBTOTAL (every function number) and AGGREGATE options 0..3 skip a cell
// whose own formula contains a SUBTOTAL or AGGREGATE call anywhere in its
// AST: inside LET / LAMBDA bodies, in an unevaluated IF branch, in any case.
// A defined name, a string literal, INDIRECT or a cell that merely references
// a subtotal cell does not count. Every cell of a spill whose anchor
// qualifies is skipped too.
//
// The check is two-staged. Formula text is a cheap case-insensitive substring
// candidate test; only candidates are parsed and walked. It runs once per
// formula cell inside a reference argument, so a range without subtotal text
// costs one substring scan per formula cell and no parsing.

constexpr std::string_view kNestedCallNames[] = {"SUBTOTAL", "AGGREGATE"};

bool is_nested_call_name(std::string_view name) noexcept {
  for (const std::string_view nested : kNestedCallNames) {
    if (strings::case_insensitive_eq(name, nested)) {
      return true;
    }
  }
  return false;
}

bool ast_has_nested_call(const parser::AstNode& node) {
  if (node.kind() == parser::NodeKind::Call && is_nested_call_name(node.as_call_name())) {
    return true;
  }
  return parser::any_child_node(node, [](const parser::AstNode& child) { return ast_has_nested_call(child); });
}

bool text_may_hold_nested_call(std::string_view text) noexcept {
  for (const std::string_view needle : kNestedCallNames) {
    if (strings::case_insensitive_contains(text, needle)) {
      return true;
    }
  }
  return false;
}

// True when the formula cell at (row, col) of `sheet` calls SUBTOTAL or
// AGGREGATE anywhere in its AST.
bool cell_formula_has_nested_call(const Sheet& sheet, std::uint32_t row, std::uint32_t col) {
  Sheet::CellRead read;
  sheet.read_formula_cell(row, col, read);
  if (!read.exists() || !read.is_formula() || !text_may_hold_nested_call(read.formula_text())) {
    return false;
  }
  Arena arena;
  const parser::AstNode* root = parse_formula_entry(strip_formula_prefix(read.formula_text()), arena);
  return root != nullptr && ast_has_nested_call(*root);
}

// Marks the cells of `rect` on `sheet` that are nested subtotals in
// `out_nested`, which holds `rect`'s cells row-major from `base` on.
void mark_nested_cells(const Sheet& sheet, const DeclaredRect& rect, std::size_t base, std::vector<bool>* out_nested) {
  const std::uint32_t cols = rect.cols();
  const auto mark = [&](std::uint32_t row, std::uint32_t col) {
    (*out_nested)[base + static_cast<std::size_t>(row - rect.row_first) * cols + (col - rect.col_first)] = true;
  };

  for (const CellAddress addr : sheet.formula_cells_in(rect.row_first, rect.col_first, rect.row_last, rect.col_last)) {
    if (cell_formula_has_nested_call(sheet, addr.row, addr.col)) {
      mark(addr.row, addr.col);
    }
  }
  // A spill's phantom cells carry no formula of their own; the anchor's
  // formula decides for the whole footprint, even when the anchor lies
  // outside the rectangle.
  for (const SpillFootprint& fp : sheet.committed_spill_footprints()) {
    if (fp.rows == 0U || fp.cols == 0U || fp.anchor_row > rect.row_last || fp.anchor_col > rect.col_last ||
        fp.anchor_row + fp.rows - 1U < rect.row_first || fp.anchor_col + fp.cols - 1U < rect.col_first) {
      continue;
    }
    if (!cell_formula_has_nested_call(sheet, fp.anchor_row, fp.anchor_col)) {
      continue;
    }
    const std::uint32_t r0 = std::max(fp.anchor_row, rect.row_first);
    const std::uint32_t r1 = std::min(fp.anchor_row + fp.rows - 1U, rect.row_last);
    const std::uint32_t c0 = std::max(fp.anchor_col, rect.col_first);
    const std::uint32_t c1 = std::min(fp.anchor_col + fp.cols - 1U, rect.col_last);
    for (std::uint32_t r = r0; r <= r1; ++r) {
      for (std::uint32_t c = c0; c <= c1; ++c) {
        mark(r, c);
      }
    }
  }
}

// Appends one flag per cell of the static reference argument `node`, true for
// cells that must be excluded as nested subtotals. Arguments without sheet
// provenance (literals, computed arrays, `A1#`) are never flagged.
void append_nested_flags(const parser::AstNode& node, const EvalContext& ctx, std::uint32_t rows, std::uint32_t cols,
                         std::vector<bool>* out_nested) {
  const std::size_t count = static_cast<std::size_t>(rows) * static_cast<std::size_t>(cols);
  const std::size_t base = out_nested->size();
  out_nested->resize(base + count, false);

  parser::Reference first{};
  parser::Reference second{};
  if (count == 0U || !static_ref_endpoints(node, ctx, &first, &second)) {
    return;
  }
  const Sheet* sheet = nullptr;
  const auto rect_or = ctx.walked_range_rect(first, second, &sheet);
  if (!rect_or || !rect_or.value().has_value() || sheet == nullptr) {
    return;
  }
  const DeclaredRect& rect = *rect_or.value();
  if (rect.rows() != rows || rect.cols() != cols) {
    return;  // Shape disagrees with the resolver: flag nothing.
  }
  mark_nested_cells(*sheet, rect, base, out_nested);
}

// Appends `n` unflagged (visible, not nested) entries to the flag vectors.
void append_unflagged(std::vector<bool>* out_hidden, std::vector<bool>* out_nested, std::size_t n) {
  out_hidden->resize(out_hidden->size() + n, false);
  if (out_nested != nullptr) {
    out_nested->resize(out_nested->size() + n, false);
  }
}

// Appends the cells of a value with no row provenance, unflagged. An array is
// flattened in row-major order so AGGREGATE's code-3 COUNTA path sees the same
// marker-bearing cells as the eager COUNTA dispatcher; a scalar is one cell.
void append_value_cells(const Value& v, std::vector<Value>* out_cells, std::vector<bool>* out_hidden,
                        std::vector<bool>* out_nested) {
  if (v.is_array()) {
    const ArrayValue* array = v.as_array();
    const std::size_t n = static_cast<std::size_t>(array->rows) * static_cast<std::size_t>(array->cols);
    out_cells->insert(out_cells->end(), array->cells, array->cells + n);
    append_unflagged(out_hidden, out_nested, n);
    return;
  }
  out_cells->push_back(v);
  append_unflagged(out_hidden, out_nested, 1U);
}

// Appends the cells of `ref`, the `Ref` a call or a `:` over one returned. A
// one-area reference into this workbook keeps the rows its cells sit on, so its
// hidden-row and nested-subtotal flags are those of the same typed range; any
// other `Ref` reads as its value does.
void append_ref_cells(const Value& ref, Arena& arena, const FunctionRegistry& registry, const EvalContext& ctx,
                      HiddenScope scope, std::vector<Value>* out_cells, std::vector<bool>* out_hidden,
                      std::vector<bool>* out_nested) {
  // A whole column or row contributes its filled head: the blanks after it add nothing to any aggregate.
  const Shaped read = deref_shaped(ref, arena, registry, ctx, ReadCount::kCounted);
  const TailArray* const tail = read.tail_array;
  const Value& v = read.value;
  std::uint32_t rows = 1U;
  std::uint32_t cols = 1U;
  const Value* cells = &v;
  if (tail != nullptr) {
    rows = tail->axis == TailAxis::kRows ? tail->head : tail->rows;
    cols = tail->axis == TailAxis::kRows ? tail->cols : tail->head;
    cells = tail->cells;
  } else if (v.is_array()) {
    rows = v.as_array_rows();
    cols = v.as_array_cols();
    cells = v.as_array_cells();
  }
  const std::size_t count = static_cast<std::size_t>(rows) * cols;
  if (count == 0U) {
    return;
  }
  const RefView view = ref.as_ref();
  std::string_view sheet_name;
  const Sheet* sheet = nullptr;
  if (view.form == RefForm::kArea && view.book == 0U && (tail != nullptr || !v.is_error()) &&
      ref_sheet_name(ctx, view.areas[0].sheet_first, &sheet_name)) {
    sheet = ctx.sheet_for_qualifier(sheet_name);
  }
  const std::size_t base = out_hidden->size();
  out_cells->insert(out_cells->end(), cells, cells + count);
  append_unflagged(out_hidden, out_nested, count);
  if (sheet == nullptr) {
    return;
  }
  const RefArea& area = view.areas[0];
  out_hidden->resize(base);
  append_row_visibility(sheet, area.row_first, ctx, scope, rows, cols, out_hidden);
  if (out_nested != nullptr) {
    mark_nested_cells(
        *sheet, DeclaredRect{area.row_first, area.row_first + rows - 1U, area.col_first, area.col_first + cols - 1U},
        base, out_nested);
  }
}

// Appends every scalar Value produced by `arg_node` to `out_cells`, mirroring
// PERCENTOF's `sum_arg_for_percentof` provenance walk. A name standing for a
// reference is read as that reference. On any expansion failure
// (e.g. `#REF!` from a missing sheet) returns false with the propagating
// error in `*out_err`. Returns true on a clean walk.
//
// `out_hidden` grows in lockstep with `out_cells`, one flag per appended
// cell (hidden rows within `scope`), so a later filter can drop them without
// re-deriving where each one came from. `out_nested` (nullable) grows the same
// way with the nested SUBTOTAL / AGGREGATE flags; null skips the detection.
//
// Unlike PERCENTOF this helper does NOT filter by Value kind: AGGREGATE's
// per-mode rules (numeric branches drop non-numerics; COUNTA counts them;
// the error-ignore bit decides whether errors short-circuit) are applied
// later by `apply_filters`.
bool collect_arg(const parser::AstNode& node, Arena& arena, const FunctionRegistry& registry, const EvalContext& ctx,
                 HiddenScope scope, std::vector<Value>* out_cells, std::vector<bool>* out_hidden,
                 std::vector<bool>* out_nested, Value* out_err) {
  const parser::NodeKind k = node.kind();

  // SUBTOTAL and AGGREGATE take no 3-D reference.
  if (is_three_d_reference(node)) {
    *out_err = Value::error(three_d_reference_error(node));
    return false;
  }
  if (k == parser::NodeKind::UnionOp) {
    if (const std::optional<ErrorCode> invalid = union_reference_error(node, ctx)) {
      *out_err = Value::error(*invalid);
      return false;
    }
    for (std::uint32_t i = 0; i < node.as_union_arity(); ++i) {
      if (!collect_arg(node.as_union_child(i), arena, registry, ctx, scope, out_cells, out_hidden, out_nested,
                       out_err)) {
        return false;
      }
    }
    return true;
  }

  // A spilled range, an intersection, a reference a call returns, a `:` over one (`A1:OFFSET(...)`), a name standing
  // for one, or one already evaluated in place is read as that reference, so `SUBTOTAL(109, F11#)` skips hidden rows.
  if (k == parser::NodeKind::SpillRef || k == parser::NodeKind::IntersectOp || is_returned_reference(node, ctx)) {
    const Value ref = eval_node_ref(node, arena, registry, ctx);
    // Neither a grid of references read as a whole nor a 3-D reference is a range.
    if (ref.is_ref() && (ref.ref_form() == RefForm::kGrid || ref.ref_form() == RefForm::kSpan3D)) {
      *out_err = Value::error(ErrorCode::Value);
      return false;
    }
    if (ref.is_ref() && ref.ref_form() == RefForm::kUnion) {
      const RefView view = ref.as_ref();
      for (std::uint32_t i = 0; i < view.area_count; ++i) {
        const Value area = make_ref(arena, RefForm::kArea, view.book, &view.areas[i], 1U);
        append_ref_cells(ref.ref_is_dynamic() ? area.with_ref_dynamic() : area, arena, registry, ctx, scope, out_cells,
                         out_hidden, out_nested);
      }
    } else if (ref.is_ref()) {
      append_ref_cells(ref, arena, registry, ctx, scope, out_cells, out_hidden, out_nested);
    } else if ((k == parser::NodeKind::RangeOp || k == parser::NodeKind::SpillRef ||
                k == parser::NodeKind::IntersectOp) &&
               ref.is_error()) {
      // A range that fails to resolve fails the aggregate, as a typed one does.
      *out_err = ref;
      return false;
    } else {
      append_value_cells(ref, out_cells, out_hidden, out_nested);
    }
    return true;
  }

  // Range / Ref / RangeOp -> use the canonical resolver.
  if (k == parser::NodeKind::Ref || k == parser::NodeKind::RangeOp || k == parser::NodeKind::StructuredRef) {
    auto resolved = resolve_range_arg(node, arena, registry, ctx);
    if (!resolved) {
      *out_err = Value::error(resolved.error());
      return false;
    }
    auto& rr = resolved.value();
    // Trust the resolver's own shape report only when it accounts for every
    // cell; anything else means the argument was reshaped on the way out and
    // the row mapping would be a guess.
    const std::size_t n = rr.cells.size();
    if (static_cast<std::size_t>(rr.rows) * static_cast<std::size_t>(rr.cols) == n) {
      append_visibility(node, ctx, scope, rr.rows, rr.cols, out_hidden);
      if (out_nested != nullptr) {
        append_nested_flags(node, ctx, rr.rows, rr.cols, out_nested);
      }
    } else {
      append_unflagged(out_hidden, out_nested, n);
    }
    out_cells->insert(out_cells->end(), std::make_move_iterator(rr.cells.begin()),
                      std::make_move_iterator(rr.cells.end()));
    return true;
  }

  // Inline array literal `{a;b;c}` walked in row-major order.
  if (k == parser::NodeKind::ArrayLiteral) {
    const std::uint32_t rows = node.as_array_rows();
    const std::uint32_t cols = node.as_array_cols();
    for (std::uint32_t r = 0; r < rows; ++r) {
      for (std::uint32_t c = 0; c < cols; ++c) {
        const Value v = eval_node(node.as_array_element(r, c), arena, registry, ctx);
        out_cells->push_back(v);
        append_unflagged(out_hidden, out_nested, 1U);
      }
    }
    return true;
  }

  // Anything else (literal scalar, arithmetic expression, function call) is
  // evaluated normally.
  append_value_cells(eval_node(node, arena, registry, ctx), out_cells, out_hidden, out_nested);
  return true;
}

// Moves cells[i] down to slot `*kept` and advances it.
void keep_cell(std::vector<Value>* cells, std::size_t* kept, std::size_t i) {
  if (*kept != i) {
    (*cells)[*kept] = std::move((*cells)[i]);
  }
  ++*kept;
}

void truncate_cells(std::vector<Value>* cells, std::size_t kept) {
  cells->erase(cells->begin() + static_cast<std::vector<Value>::difference_type>(kept), cells->end());
}

// Filters `cells` in place according to the options bit and the function
// code's expected provenance:
//
//   * Errors: dropped silently when ignore_errors == true. Otherwise COUNT
//     skips them, COUNTA counts them, and for every other code the first
//     error short-circuits the call and is written to `*out_err`.
//   * COUNTA (code 3): keep every non-blank, plus blanks owned by a derived
//     value array; raw-reference blanks are dropped.
//   * Numeric modes (everything else): keep only Numbers; drop Bool / Text /
//     Blank.
//
// Returns true on a clean filter, false (with `*out_err` populated) when an
// un-ignored error short-circuits.
bool apply_filters(std::vector<Value>* cells, int code, bool ignore_errors, Value* out_err) {
  std::size_t kept = 0;
  for (std::size_t i = 0; i < cells->size(); ++i) {
    const Value& v = (*cells)[i];
    // A picture is filtered as a #VALUE! cell.
    if (v.is_error() || v.is_picture()) {
      if (ignore_errors || code == kCodeCount) {
        continue;
      }
      if (code == kCodeCountA) {
        keep_cell(cells, &kept, i);  // an error cell is a non-blank cell
        continue;
      }
      *out_err = v.is_picture() ? Value::error(ErrorCode::Value) : v;
      return false;
    }
    if (code == kCodeCountA) {
      if (!v.is_blank() || v.blank_counts_for_counta()) {
        keep_cell(cells, &kept, i);
      }
      continue;
    }
    // Numeric branches: drop everything that is not a Number.
    if (v.is_number()) {
      keep_cell(cells, &kept, i);
    }
  }
  truncate_cells(cells, kept);
  return true;
}

// Helper: extract the numeric slice once we know every kept cell is a
// Number (true for codes 1, 2, 4..19).
std::vector<double> to_numbers(const std::vector<Value>& cells) {
  std::vector<double> out;
  out.reserve(cells.size());
  for (const Value& v : cells) {
    out.push_back(v.as_number());
  }
  return out;
}

// ---------------------------------------------------------------------------
// Mode runners (codes 1..13). The numeric-aggregator slots (SUM / PRODUCT /
// MIN / MAX / AVERAGE / VAR.* / STDEV.*) all delegate to the shared kernels
// in `numeric_aggregate_kernels.h` so SUBTOTAL and AGGREGATE cannot drift. Empty-
// range behaviour matches Excel's convention for SUBTOTAL / AGGREGATE:
// SUM/PRODUCT/MIN/MAX -> 0, AVERAGE/VAR/STDEV -> #DIV/0!, MEDIAN -> #DIV/0!,
// COUNT/COUNTA -> 0, MODE.SNGL -> #N/A.

// COUNT and COUNTA: `apply_filters` keeps only Numbers for COUNT and drops
// plain and raw-reference Blanks for COUNTA, so every remaining cell counts.
Value run_count_kept(const std::vector<Value>& cells) {
  return Value::number(static_cast<double>(cells.size()));
}

// LARGE / SMALL share the standalone functions' k rule
// (`builtins_detail::kth_ascending_position`).
Value run_large_small(std::vector<double> xs, double k_raw, bool want_large) {
  ASSIGN_OR_RETURN_WITH(const auto idx, builtins_detail::kth_ascending_position(k_raw, xs.size(), want_large),
                        Value::error);
  numeric_aggregate_kernels::select_kth_preserving_sort_bits(xs, idx - 1U);
  return to_finite_value(xs[idx - 1U]);
}

// PERCENTILE.INC / PERCENTILE.EXC. Domain / position-formula logic lives in
// `numeric_aggregate_kernels::percentile_sorted_{inc,exc}`; this wrapper sorts in
// place and lifts the kernel result to `Value`.
Value run_percentile(std::vector<double> xs, double p, bool exclusive) {
  std::sort(xs.begin(), xs.end());
  return numeric_aggregate_kernels::value_from_kernel_result(
      exclusive ? numeric_aggregate_kernels::percentile_sorted_exc(xs, p)
                : numeric_aggregate_kernels::percentile_sorted_inc(xs, p));
}

// Shared body of QUARTILE.INC / QUARTILE.EXC: `quart` is truncated, must lie
// in [lo, hi], and selects the percentile `quart / 4` (exact in binary).
// INC accepts [0, 4]; EXC accepts [1, 3].
Value run_quartile(std::vector<double> xs, double quart_raw, double lo, double hi, bool exclusive) {
  const double q_trunc = std::trunc(quart_raw);
  if (!std::isfinite(q_trunc) || q_trunc < lo || q_trunc > hi) {
    return Value::error(ErrorCode::Num);
  }
  const double p = q_trunc / 4.0;
  return run_percentile(std::move(xs), p, exclusive);
}

// SUBTOTAL's function code selects the aggregator in 1..11 and repeats it in
// 101..111 with hidden rows excluded. Returns false for anything outside
// those two windows; `subtotal_apply` rejects it again on the same rule, so
// the two cannot disagree about what is valid.
bool subtotal_code_skips_hidden(double raw) noexcept {
  return std::isfinite(raw) && raw >= 101.0 && raw < 112.0;
}

}  // namespace

void aggregate_filter_detail::compact_by_flags(std::vector<Value>* cells, const std::vector<bool>& hidden,
                                               bool use_hidden, const std::vector<bool>& nested, bool use_nested) {
  std::size_t kept = 0;
  for (std::size_t i = 0; i < cells->size(); ++i) {
    const bool drop_hidden = use_hidden && i < hidden.size() && hidden[i];
    const bool drop_nested = use_nested && i < nested.size() && nested[i];
    if (drop_hidden || drop_nested) {
      continue;
    }
    keep_cell(cells, &kept, i);
  }
  truncate_cells(cells, kept);
}

Value eval_subtotal_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                         const EvalContext& ctx) {
  const std::uint32_t arity = call.as_call_arity();
  // function_num + at least one data arg.
  if (arity < 2U) {
    return Value::error(ErrorCode::Value);
  }

  const Value code_value = eval_node(call.as_call_arg(0), arena, registry, ctx);
  if (code_value.is_error()) {
    return code_value;
  }
  // The code is coerced twice — here to learn whether hidden rows are in
  // play, and again inside `subtotal_apply` to pick the mode. Coercion is
  // pure, so the second read cannot disagree with the first.
  auto code = coerce_to_number(code_value);
  if (!code) {
    return Value::error(code.error());
  }
  const HiddenScope scope = subtotal_code_skips_hidden(code.value()) ? HiddenScope::kAll : HiddenScope::kFiltered;

  std::vector<Value> cells;
  std::vector<bool> hidden;
  std::vector<bool> nested;
  Value err = Value::blank();
  for (std::uint32_t i = 1; i < arity; ++i) {
    if (!collect_arg(call.as_call_arg(i), arena, registry, ctx, scope, &cells, &hidden, &nested, &err)) {
      return err;
    }
  }
  aggregate_filter_detail::compact_by_flags(&cells, hidden, /*use_hidden=*/true, nested, /*use_nested=*/true);

  // Hand the mode dispatch the same shape the eager dispatcher would have
  // built: the function code followed by the flattened data cells.
  std::vector<Value> argv;
  argv.reserve(cells.size() + 1U);
  argv.push_back(code_value);
  argv.insert(argv.end(), std::make_move_iterator(cells.begin()), std::make_move_iterator(cells.end()));
  return subtotal_apply(argv.data(), static_cast<std::uint32_t>(argv.size()), arena);
}

namespace {

// The array form's k: a reference reads as its one cell (a larger one is #VALUE!), and a grid of references
// lifts the call over its elements' top-left cells.
Value read_k(const parser::AstNode& node, Arena& arena, const FunctionRegistry& registry, const EvalContext& ctx) {
  if (!evaluates_to_reference(node)) {
    return eval_node(node, arena, registry, ctx);
  }
  const Value ref = eval_node_ref(node, arena, registry, ctx);
  if (!ref.is_ref()) {
    return ref;
  }
  if (ref.ref_form() == RefForm::kGrid) {
    return materialise_grid(ref, GridArg::kTopLeft, nullptr, arena, registry, ctx, ReadCount::kCounted);
  }
  const Value read = deref_shaped(ref, arena, registry, ctx, ReadCount::kCounted).value;
  return read.is_array() ? Value::error(ErrorCode::Value) : read;
}

}  // namespace

Value eval_aggregate_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                          const EvalContext& ctx) {
  const std::uint32_t arity = call.as_call_arity();
  // function_num + options + at least one data arg.
  if (arity < 3U) {
    return Value::error(ErrorCode::Value);
  }

  Value err = Value::blank();
  const Expected<double, Value> fn_read = read_scalar(call.as_call_arg(0), arena, registry, ctx);
  if (!fn_read) {
    return fn_read.error();
  }
  const double fn_raw_or = fn_read.value();
  const double code_d = std::trunc(fn_raw_or);
  const Expected<double, Value> opts_read = read_scalar(call.as_call_arg(1), arena, registry, ctx);
  if (!opts_read) {
    return opts_read.error();
  }
  const double options_d = std::trunc(opts_read.value());
  const bool known_function = code_d >= static_cast<double>(kFnMin) && code_d <= static_cast<double>(kFnMax);
  if (!known_function || options_d < 0.0 || options_d > 7.0) {
    // A data reference that fails to resolve answers ahead of an out-of-range function number or option.
    std::vector<Value> cells;
    std::vector<bool> hidden;
    for (std::uint32_t i = 2; i < arity; ++i) {
      if (!collect_arg(call.as_call_arg(i), arena, registry, ctx, HiddenScope::kAll, &cells, &hidden, nullptr, &err)) {
        return err;
      }
    }
    return Value::error(ErrorCode::Value);
  }
  const int code = static_cast<int>(code_d);
  const int options = static_cast<int>(options_d);
  // Bit 0 (mask 1) is the hidden-row bit and bit 1 (mask 2) the error-ignore
  // bit. Bit 2 set (options 4..7) keeps nested SUBTOTAL / AGGREGATE cells.
  const bool ignore_hidden = (options & 1) != 0;
  const bool ignore_errors = (options & 2) != 0;
  const bool ignore_nested = options < 4;

  std::vector<Value> cells;
  std::vector<bool> hidden;
  std::vector<bool> nested;
  std::vector<bool>* nested_out = ignore_nested ? &nested : nullptr;

  if (code >= kFnKArgFirst) {
    // 14..19 — Excel requires exactly one data range plus a trailing k.
    // Anything other than `(fn, options, data, k)` -> #VALUE!.
    if (arity != 4U) {
      return Value::error(ErrorCode::Value);
    }
    if (!collect_arg(call.as_call_arg(2), arena, registry, ctx, HiddenScope::kAll, &cells, &hidden, nested_out, &err)) {
      return err;
    }
    const Value k_arg = read_k(call.as_call_arg(3), arena, registry, ctx);
    // A GROUPBY / PIVOTBY group cell among the data is #N/A under every option, once k (each element of an array
    // k) has coerced.
    if (std::any_of(cells.begin(), cells.end(), [](const Value& v) { return v.error_group_value() != nullptr; })) {
      const auto group_at_k = [](const Value& k) {
        const auto k_number = scalar_number(k);
        return Value::error(k_number ? ErrorCode::NA : k_number.error());
      };
      return k_arg.is_array() ? map_array_with(*k_arg.as_array(), group_at_k, arena) : group_at_k(k_arg);
    }
    aggregate_filter_detail::compact_by_flags(&cells, hidden, ignore_hidden, nested, ignore_nested);
    if (!apply_filters(&cells, code, ignore_errors, &err)) {
      // An array k fails per element with the data error.
      if (k_arg.is_array()) {
        return map_array_with(*k_arg.as_array(), [&err](const Value&) { return err; }, arena);
      }
      return err;
    }
    // k is a scalar metadata arg: errors propagate regardless of the
    // options bit (matches the function_num / options contract). An array k
    // evaluates the function once per element.
    std::vector<double> xs = to_numbers(cells);
    // The runners sort their copy; the last (or only) evaluation hands `xs` over.
    const auto at_k = [&](const Value& k_value, bool last) -> Value {
      ASSIGN_OR_RETURN_WITH(auto k_raw_or, scalar_number(k_value), Value::error);
      const double k_raw = k_raw_or;
      const auto data = [&]() -> std::vector<double> {
        if (last) {
          return std::move(xs);
        }
        return xs;
      };
      switch (code) {
        case kCodeLarge:
          return run_large_small(data(), k_raw, /*want_large=*/true);
        case kCodeSmall:
          return run_large_small(data(), k_raw, /*want_large=*/false);
        case kCodePercentileInc:
          return run_percentile(data(), k_raw, /*exclusive=*/false);
        case kCodeQuartileInc:
          return run_quartile(data(), k_raw, 0.0, 4.0, /*exclusive=*/false);
        case kCodePercentileExc:
          return run_percentile(data(), k_raw, /*exclusive=*/true);
        case kCodeQuartileExc:
          return run_quartile(data(), k_raw, 1.0, 3.0, /*exclusive=*/true);
        default:
          // Unreachable: code is constrained to [14, 19] in this branch.
          return Value::error(ErrorCode::Value);
      }
    };
    if (k_arg.is_array()) {
      return map_array_with(*k_arg.as_array(), [&](const Value& k) { return at_k(k, /*last=*/false); }, arena);
    }
    return at_k(k_arg, /*last=*/true);
  }

  // Codes 1..13 take references only: a value argument is #VALUE!, and an
  // array fourth argument evaluates the call per element, each one a value.
  for (std::uint32_t i = 2; i < arity; ++i) {
    const parser::AstNode& arg = evaluated_reference_node(call.as_call_arg(i), arena, registry, ctx);
    const parser::AstNode* ref = is_reference_shape(arg) ? &arg : resolve_binding_reference(arg, arena, registry, ctx);
    if (ref == nullptr) {
      const Value v = i == 3U ? eval_node(arg, arena, registry, ctx) : Value::blank();
      if (v.is_array()) {
        return map_array_with(*v.as_array(), [](const Value&) { return Value::error(ErrorCode::Value); }, arena);
      }
      return Value::error(ErrorCode::Value);
    }
    if (!collect_arg(*ref, arena, registry, ctx, HiddenScope::kAll, &cells, &hidden, nested_out, &err)) {
      return err;
    }
  }
  aggregate_filter_detail::compact_by_flags(&cells, hidden, ignore_hidden, nested, ignore_nested);
  if (!apply_filters(&cells, code, ignore_errors, &err)) {
    return err;
  }

  switch (code) {
    case kCodeCount:
    case kCodeCountA:
      return run_count_kept(cells);
    case kCodeMedian:
      // The shared kernel sorts internally; do NOT pre-sort. Its empty-slice
      // code is `#NUM!`, which is what standalone MEDIAN reports.
      return numeric_aggregate_kernels::value_from_kernel_result(
          numeric_aggregate_kernels::run_median(to_numbers(cells)));
    case kCodeModeSngl:
      // First-occurrence tie-break (Excel MODE.SNGL): the shared kernel
      // consumes the cells in input order, so do NOT sort first.
      return numeric_aggregate_kernels::value_from_kernel_result(
          numeric_aggregate_kernels::mode_first_occurrence(to_numbers(cells)));
    default:
      return numeric_aggregate_kernels::run_aggregate_code(code, to_numbers(cells));
  }
}

Value eval_countblank_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                           const EvalContext& ctx) {
  const std::uint32_t arity = call.as_call_arity();
  if (arity < 1U) {
    return Value::error(ErrorCode::Value);
  }
  const auto is_empty = [](const Value& v) { return v.is_blank() || (v.is_text() && v.as_text().empty()); };
  // An array no reference produced answers the call with `value_array_refusal`.
  const auto refused = [&](std::uint32_t rows, std::uint32_t cols) {
    return value_array_refusal(rows, cols, 1U, 1U, arena);
  };
  double total = 0.0;
  // A value with no rectangle behind it counts its empty elements.
  const auto count_value_blanks = [&](const Value& v) {
    if (v.is_array()) {
      const ArrayValue* array = v.as_array();
      const std::size_t n = static_cast<std::size_t>(array->rows) * static_cast<std::size_t>(array->cols);
      for (std::size_t j = 0; j < n; ++j) {
        if (is_empty(array->cells[j])) {
          total += 1.0;
        }
      }
    } else if (is_empty(v)) {
      total += 1.0;
    }
  };
  for (std::uint32_t i = 0; i < arity; ++i) {
    const parser::AstNode& node = call.as_call_arg(i);
    // One rectangle only: a 3-D reference and a union are refused.
    if (is_three_d_reference(node)) {
      return Value::error(three_d_reference_error(node));
    }
    const parser::NodeKind k = node.kind();
    if (k == parser::NodeKind::UnionOp) {
      return Value::error(union_reference_error(node, ctx).value_or(ErrorCode::Value));
    }
    if (k == parser::NodeKind::ExternalRef && !parser::is_self_book_name_ref(node)) {
      // A supporting-workbook rectangle counts every declared cell its cache does not hold a value for.
      const Expected<ExternalRect, ErrorCode> rect = resolve_external_rect(node, ctx);
      if (!rect) {
        return Value::error(rect.error());
      }
      const ExternalRect& r = rect.value();
      double occupied = 0.0;
      for (std::uint32_t row = r.walked.row_first; row <= r.walked.row_last; ++row) {
        for (std::uint32_t col = r.walked.col_first; col <= r.walked.col_last; ++col) {
          if (!is_empty(read_external_cell(*r.book, r.sheet, row, col, arena))) {
            occupied += 1.0;
          }
        }
      }
      total += static_cast<double>(r.declared.rows()) * static_cast<double>(r.declared.cols()) - occupied;
      continue;
    }
    if (is_returned_reference(node, ctx)) {
      // A returned reference counts every cell of its rectangle, populated or not: `COUNTBLANK(INDIRECT("C:C"))`.
      const Value ref = eval_node_ref(node, arena, registry, ctx);
      if (ref.is_error()) {
        return ref;
      }
      if (ref.is_ref() && ref.as_ref().form == RefForm::kArea) {
        ASSIGN_OR_RETURN_WITH(auto read,
                              deref_cells(ref, /*allow_span3d=*/false, arena, registry, ctx, ReadCount::kCounted),
                              Value::error);
        const RefArea& area = ref.as_ref().areas[0];
        double occupied = 0.0;
        for (const Value& cell : read.cells) {
          if (!is_empty(cell)) {
            occupied += 1.0;
          }
        }
        total += static_cast<double>(area.row_last - area.row_first + 1U) *
                     static_cast<double>(area.col_last - area.col_first + 1U) -
                 occupied;
        continue;
      }
      if (ref.is_ref() && (ref.ref_form() == RefForm::kUnion || ref.ref_form() == RefForm::kSpan3D)) {
        return Value::error(ErrorCode::Value);
      }
      if (ref.is_array()) {
        return refused(ref.as_array_rows(), ref.as_array_cols());
      }
      count_value_blanks(ref.is_ref() ? densify(deref_shaped(ref, arena, registry, ctx, ReadCount::kCounted), arena)
                                      : ref);
      continue;
    }
    if (k == parser::NodeKind::Ref || k == parser::NodeKind::StructuredRef || k == parser::NodeKind::IntersectOp ||
        is_range_shaped_ast(node)) {
      ASSIGN_OR_RETURN_WITH(auto resolved, resolve_range_arg(node, arena, registry, ctx), Value::error);
      if (resolved.value_array) {
        return refused(resolved.rows, resolved.cols);
      }
      const std::vector<Value>& cells = resolved.cells;
      std::uint32_t declared_rows = 0;
      std::uint32_t declared_cols = 0;
      double declared = static_cast<double>(cells.size());
      if (static_reference_shape(node, ctx, &declared_rows, &declared_cols)) {
        declared = std::max(declared, static_cast<double>(declared_rows) * static_cast<double>(declared_cols));
      }
      double occupied = 0.0;
      for (const Value& cell : cells) {
        if (!is_empty(cell)) {
          occupied += 1.0;
        }
      }
      total += declared - occupied;
      continue;
    }
    const Value v = eval_node(node, arena, registry, ctx);
    if (v.is_array() && k != parser::NodeKind::ArrayLiteral) {
      return refused(v.as_array_rows(), v.as_array_cols());
    }
    // A reference argument that failed is given as a literal of its error.
    if (v.is_error() && k == parser::NodeKind::Literal) {
      return v;
    }
    count_value_blanks(v);
  }
  return Value::number(total);
}

}  // namespace eval
}  // namespace formulon
