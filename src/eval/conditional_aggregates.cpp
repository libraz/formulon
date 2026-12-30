//
// Implementation of the `*IF` / `*IFS` conditional aggregator lazy
// impls. See `conditional_aggregates.h` for the dispatch-table contract
// and `eval/lazy_impls.h` for the shared vocabulary.

#include "eval/conditional_aggregates.h"

#include <algorithm>
#include <cmath>
#include <cstddef>
#include <cstdint>
#include <memory>
#include <string_view>
#include <utility>
#include <vector>

#include "eval/array_alloc.h"
#include "eval/coerce.h"
#include "eval/criteria.h"
#include "eval/declared_rect.h"
#include "eval/error_origin.h"
#include "eval/eval_context.h"
#include "eval/external_ref.h"
#include "eval/function_registry.h"
#include "eval/lazy_impls.h"
#include "eval/name_env_resolve.h"
#include "eval/range_args.h"
#include "eval/range_resolvers.h"
#include "eval/reference/deref.h"
#include "eval/reference/ref_value.h"
#include "eval/structured_ref_project.h"
#include "eval/tree_walker/broadcast.h"
#include "parser/ast.h"
#include "parser/reference.h"
#include "utils/arena.h"
#include "utils/resource_budget.h"
#include "utils/status_macros.h"
#include "value.h"

namespace formulon {
namespace eval {
namespace {

// ---------------------------------------------------------------------------
// COUNTIFS / SUMIFS / AVERAGEIFS / MAXIFS / MINIFS support
// ---------------------------------------------------------------------------
//
// The five multi-criteria aggregators share the shape "N parallel (range,
// criterion) pairs, each range the same shape". Shape mismatches are
// `#VALUE!` in Excel 365 — stricter than SUMIF's clamp-to-min behaviour,
// which we also match here.

/// A range argument read once: its cells, and the rectangle it declares when it
/// is a reference, typed (`A:A`, `B1:B5`) or returned by a call
/// (`INDIRECT("A:A")`, `OFFSET(B1,0,0,5)`).
struct ConditionalRange {
  RangeResult range;
  bool declared = false;
  std::uint32_t declared_rows = 0;
  std::uint32_t declared_cols = 0;
};

/// The shape every range in one `*IFS` call has to agree on.
///
/// Cell count alone does not decide it: a 3x1 column and a 1x3 row hold the
/// same three cells, and Excel rejects that pair rather than zipping the
/// two by position. `rows` / `cols` are only comparable when they account
/// for every cell the resolver produced — a range-shaped call that was
/// flattened on the way out reports dimensions that do not multiply back to
/// `size`, and comparing those would reject pairs Excel accepts — so
/// `rectangular` records whether this shape can support the dimension test.
struct CriteriaShape {
  std::size_t size = 0;
  std::uint32_t rows = 0;
  std::uint32_t cols = 0;
  bool rectangular = false;
  // The declared shape, when the range is a reference.
  bool declared = false;
  std::uint32_t declared_rows = 0;
  std::uint32_t declared_cols = 0;

  /// Two references compare declared shapes, so `A:A` and `B1:B5`
  /// disagree even when column A holds five values. A whole-axis reference a
  /// call returned is walked to its own populated length, so the cell counts of
  /// two that agree can differ until `level_ranges` pads them.
  static CriteriaShape of(const ConditionalRange& read) {
    const RangeResult& resolved = read.range;
    CriteriaShape shape;
    shape.size = resolved.cells.size();
    shape.rows = resolved.rows;
    shape.cols = resolved.cols;
    shape.rectangular = static_cast<std::size_t>(resolved.rows) * static_cast<std::size_t>(resolved.cols) == shape.size;
    shape.declared = read.declared;
    shape.declared_rows = read.declared_rows;
    shape.declared_cols = read.declared_cols;
    return shape;
  }

  bool agrees_with(const CriteriaShape& other) const {
    if (declared && other.declared) {
      return declared_rows == other.declared_rows && declared_cols == other.declared_cols;
    }
    if (size != other.size) {
      return false;
    }
    if (rectangular && other.rectangular) {
      return rows == other.rows && cols == other.cols;
    }
    return true;
  }
};

/// The `rows` x `cols` grid `cells` grown to `to_rows` x `to_cols`; the added cells are blank.
std::vector<Value> grown_cells(const std::vector<Value>& cells, std::uint32_t rows, std::uint32_t cols,
                               std::uint32_t to_rows, std::uint32_t to_cols) {
  std::vector<Value> grown(static_cast<std::size_t>(to_rows) * to_cols, Value::blank());
  for (std::uint32_t r = 0; r < rows; ++r) {
    for (std::uint32_t c = 0; c < cols; ++c) {
      grown[static_cast<std::size_t>(r) * to_cols + c] = cells[static_cast<std::size_t>(r) * cols + c];
    }
  }
  return grown;
}

/// Pads the ranges of one `*IFS` call, whose shapes agree, to the longest walked length among them.
void level_ranges(std::vector<RangeResult>* ranges) {
  std::uint32_t rows = 0;
  std::uint32_t cols = 0;
  bool same_size = true;
  for (const RangeResult& range : *ranges) {
    rows = std::max(rows, range.rows);
    cols = std::max(cols, range.cols);
    same_size = same_size && range.cells.size() == ranges->front().cells.size();
  }
  if (same_size) {
    return;
  }
  for (RangeResult& range : *ranges) {
    if (static_cast<std::size_t>(range.rows) * range.cols == range.cells.size()) {
      range.cells = grown_cells(range.cells, range.rows, range.cols, rows, cols);
    } else {
      range.cells.resize(static_cast<std::size_t>(rows) * cols, Value::blank());
    }
    range.rows = rows;
    range.cols = cols;
  }
}

/// True when the range argument is a reference into a supporting workbook,
/// which the range-taking conditional aggregates reject as a closed book.
bool is_external_range_arg(const parser::AstNode& arg, const EvalContext& ctx) {
  const parser::AstNode& node = resolve_name_ast(arg, ctx.name_env());
  return (node.kind() == parser::NodeKind::ExternalRef && !parser::is_self_book_name_ref(node)) ||
         (node.kind() == parser::NodeKind::Literal && node.as_literal().is_ref() &&
          node.as_literal().as_ref().book != 0U);
}

/// Reads a range argument of the range-taking conditional aggregates, which
/// reject a 3-D reference with `#VALUE!` (`#NAME?` when grouped). A returned
/// one-area reference declares its rectangle as a typed one does.
Expected<ConditionalRange, ErrorCode> resolve_conditional_range(const parser::AstNode& arg, Arena& arena,
                                                                const FunctionRegistry& registry,
                                                                const EvalContext& ctx) {
  if (arg.kind() == parser::NodeKind::Ref3D) {
    return three_d_reference_error(arg);
  }
  ConditionalRange out;
  if (is_returned_reference(arg, ctx)) {
    const Value ref = eval_node_ref(arg, arena, registry, ctx);
    if (ref.is_error()) {
      return ref.as_error();
    }
    if (ref.is_ref() && ref.as_ref().form == RefForm::kArea) {
      ASSIGN_OR_RETURN(auto read, deref_cells(ref, /*allow_span3d=*/false, arena, registry, ctx, ReadCount::kCounted));
      const RefArea& area = ref.as_ref().areas[0];
      out.range.cells = std::move(read.cells);
      out.range.rows = read.rows;
      out.range.cols = read.cols;
      out.declared = true;
      out.declared_rows = area.row_last - area.row_first + 1U;
      out.declared_cols = area.col_last - area.col_first + 1U;
      return out;
    }
  }
  ASSIGN_OR_RETURN(auto resolved, resolve_range_arg(arg, arena, registry, ctx));
  out.range = std::move(resolved);
  out.declared = static_reference_shape(arg, ctx, &out.declared_rows, &out.declared_cols);
  return out;
}

/// The extent the criteria of `call` lift it over: every argument from `first_criterion`, stepping by two. The leading
/// ones already evaluated are in `read`.
void criteria_extent(const parser::AstNode& call, std::uint32_t first_criterion, const std::vector<Value>& read,
                     Arena& arena, const FunctionRegistry& registry, const EvalContext& ctx, std::uint32_t* rows,
                     std::uint32_t* cols) {
  *rows = 1U;
  *cols = 1U;
  for (std::uint32_t i = first_criterion; i < call.as_call_arity(); i += 2U) {
    const std::size_t k = (i - first_criterion) / 2U;
    const Value v = k < read.size() ? read[k] : eval_node(call.as_call_arg(i), arena, registry, ctx);
    if (v.is_array()) {
      *rows = std::max(*rows, v.as_array_rows());
      *cols = std::max(*cols, v.as_array_cols());
    }
  }
}

/// `value_array_refusal` for a range parameter holding a `rows` x `cols` array no reference produced, broadcast with
/// the criteria of `call` from `first_criterion`, of which `criteria` holds the leading ones already evaluated. False,
/// `*out` untouched, for any other range.
bool refuses_value_array(const ConditionalRange& range, const parser::AstNode& call, std::uint32_t first_criterion,
                         const std::vector<Value>& criteria, Arena& arena, const FunctionRegistry& registry,
                         const EvalContext& ctx, Value* out) {
  if (!range.range.value_array) {
    return false;
  }
  std::uint32_t lift_rows = 1U;
  std::uint32_t lift_cols = 1U;
  criteria_extent(call, first_criterion, criteria, arena, registry, ctx, &lift_rows, &lift_cols);
  *out = value_array_refusal(range.range.rows, range.range.cols, lift_rows, lift_cols, arena);
  return true;
}

/// True when any argument of `call` in `[first, arity)`, stepping by `step`,
/// is an external range.
bool any_external_range_arg(const parser::AstNode& call, std::uint32_t first, std::uint32_t step,
                            const EvalContext& ctx) {
  for (std::uint32_t i = first; i < call.as_call_arity(); i += step) {
    if (is_external_range_arg(call.as_call_arg(i), ctx)) {
      return true;
    }
  }
  return false;
}

/// Cells a reference of `shape` declares beyond the `walked` ones read: the
/// unpopulated tail of a whole-axis range. Zero for any other argument.
double unpopulated_tail(const CriteriaShape& shape, std::size_t walked) {
  if (!shape.declared) {
    return 0.0;
  }
  const double declared = static_cast<double>(shape.declared_rows) * static_cast<double>(shape.declared_cols);
  return std::max(declared - static_cast<double>(walked), 0.0);
}

/// Resolves `pair_count` consecutive (range, criterion) pairs starting at
/// argument index `first_pair_index` in `call`. Each criteria range is
/// resolved through `resolve_range_arg` and must agree with `expected`
/// under `CriteriaShape::agrees_with`; otherwise the helper fails with
/// `#VALUE!`. Each criterion sub-expression is evaluated once, and its value
/// is parsed later by `lift_criteria`. A criteria range holding an array no
/// reference produced answers the call with `value_array_refusal`, broadcast
/// with the call's criteria from `first_criterion`.
///
/// On success, appends the resolved ranges (in pair order) to
/// `*out_ranges` and the criterion values to `*out_criteria`, then
/// returns `true`.
///
/// On failure, writes the error Value to propagate into `*out_err_value`
/// and returns `false`. `*out_ranges` / `*out_criteria` may have
/// partially-accumulated state on failure; callers must not read them in
/// that case.
bool resolve_criteria_pairs(const parser::AstNode& call, std::uint32_t first_pair_index, std::uint32_t pair_count,
                            const CriteriaShape& expected, std::uint32_t first_criterion, Arena& arena,
                            const FunctionRegistry& registry, const EvalContext& ctx,
                            std::vector<RangeResult>* out_ranges, std::vector<Value>* out_criteria,
                            Value* out_err_value) {
  out_ranges->reserve(out_ranges->size() + pair_count);
  out_criteria->reserve(out_criteria->size() + pair_count);
  for (std::uint32_t k = 0; k < pair_count; ++k) {
    const std::uint32_t range_idx = first_pair_index + (k * 2);
    const std::uint32_t crit_idx = range_idx + 1;
    auto resolved = resolve_conditional_range(call.as_call_arg(range_idx), arena, registry, ctx);
    if (!resolved) {
      *out_err_value = Value::error(resolved.error());
      return false;
    }
    if (refuses_value_array(resolved.value(), call, first_criterion, *out_criteria, arena, registry, ctx,
                            out_err_value)) {
      return false;
    }
    if (!CriteriaShape::of(resolved.value()).agrees_with(expected)) {
      *out_err_value = Value::error(ErrorCode::Value);
      return false;
    }
    // An error-valued criterion is NOT propagated: Excel's *IFS functions
    // accept an error criterion as a filter over error cells with the
    // matching code (see `parse_criterion` ValueKind::Error branch).
    out_ranges->push_back(std::move(resolved.value().range));
    out_criteria->push_back(eval_node(call.as_call_arg(crit_idx), arena, registry, ctx));
  }
  return true;
}

/// Parsed scalar criteria, one per criteria argument. `unique_ptr` keeps each
/// `ParsedCriterion::rhs_storage` string in place, so its `rhs_text` view
/// survives vector growth.
using ParsedCriteria = std::vector<std::unique_ptr<ParsedCriterion>>;

/// The one place a criteria argument is parsed. Excel lifts an array
/// criterion: the call then returns an array shaped by its criteria under
/// the operator broadcast rule, element (r, c) computed with each
/// criterion's broadcast element -- `COUNTIF(A1:A3,A1:A2)` is a 2x1 count.
/// A position a criterion cannot supply takes `#N/A` as that criterion, as
/// the operator broadcast fills it (Mac Excel 365 then counts `#N/A` cells
/// there). `aggregate(parsed)`
/// computes one result from scalar criteria; with no array criterion it is
/// the call's result.
using CriteriaAggregate = Value (*)(const ParsedCriteria& parsed, void* context);

Value lift_criteria(const std::vector<Value>& criteria, Arena& arena, CriteriaAggregate aggregate, void* context) {
  std::uint32_t rows = 1U;
  std::uint32_t cols = 1U;
  bool lifted = false;
  for (const Value& criterion : criteria) {
    if (criterion.is_array()) {
      lifted = true;
      rows = std::max(rows, criterion.as_array_rows());
      cols = std::max(cols, criterion.as_array_cols());
    }
  }
  if (!lifted) {
    ParsedCriteria parsed;
    for (const Value& criterion : criteria) {
      parsed.push_back(std::make_unique<ParsedCriterion>(parse_criterion(criterion)));
    }
    return aggregate(parsed, context);
  }
  std::vector<Value> scalar_slots(criteria.size(), Value::blank());
  std::vector<ArrayView> views;
  views.reserve(criteria.size());
  for (std::size_t k = 0; k < criteria.size(); ++k) {
    views.push_back(as_array_view(criteria[k], &scalar_slots[k]));
  }
  return array_by_cell(rows, cols, arena, [&](std::uint32_t r, std::uint32_t c) -> Value {
    ParsedCriteria parsed;
    for (const ArrayView& view : views) {
      const Value* element = broadcast_cell(view, r, c);
      parsed.push_back(std::make_unique<ParsedCriterion>(
          parse_criterion(element != nullptr ? *element : Value::error(ErrorCode::NA))));
    }
    return aggregate(parsed, context);
  });
}

/// Tests whether position `i` in the parallel criteria ranges, which start at
/// index `first` of `ranges`, satisfies every parsed criterion. Short-circuits
/// on the first failure.
bool all_criteria_match(const std::vector<RangeResult>& ranges, std::size_t first, const ParsedCriteria& parsed,
                        std::size_t i, ExcelProfile profile) {
  const std::size_t n = parsed.size();
  for (std::size_t k = 0; k < n; ++k) {
    if (!matches_criterion(ranges[first + k].cells[i], *parsed[k], profile)) {
      return false;
    }
  }
  return true;
}

/// The criteria range of SUMIF / AVERAGEIF as read, with the shape its reference declares.
struct IfCriteriaRange {
  std::vector<Value> cells;
  std::uint32_t rows = 0;
  std::uint32_t cols = 0;
  std::uint32_t declared_rows = 0;
  std::uint32_t declared_cols = 0;
  // Read shorter than declared: a whole-axis range walked to its populated length.
  bool trimmed = false;
  // Whether the criterion accepts the blank cells a trimmed range leaves out.
  bool blank_matches = false;

  bool rectangular() const {
    return trimmed || (rows > 0U && cols > 0U && static_cast<std::size_t>(rows) * cols == cells.size());
  }

  /// Grows the range to `to_rows` x `to_cols`; the cells beyond the walked ones are blank. False past the cell limit
  /// of a range read.
  bool pad(std::uint32_t to_rows, std::uint32_t to_cols) {
    if (to_rows == rows && to_cols == cols) {
      return true;
    }
    if (static_cast<std::uint64_t>(to_rows) * to_cols > kMaxRangeExpansionCells) {
      return false;
    }
    cells = grown_cells(cells, rows, cols, to_rows, to_cols);
    rows = to_rows;
    cols = to_cols;
    return true;
  }
};

/// Reads the value range anchored at (`row`, `col`) in the criteria range's shape. A trimmed criteria range whose
/// criterion accepts blanks is first padded to the populated length of the value range; under any other criterion the
/// rows past its end cannot match and are not read.
bool read_anchored_value_range(std::string_view sheet, std::uint32_t row, std::uint32_t col, IfCriteriaRange* criteria,
                               Arena& arena, const FunctionRegistry& registry, const EvalContext& ctx,
                               std::vector<Value>* out_cells, Value* out_err_value) {
  if (criteria->trimmed && criteria->blank_matches) {
    const std::uint32_t last_row = std::min(criteria->declared_rows, Sheet::kMaxRows - row) + row - 1U;
    const std::uint32_t last_col = std::min(criteria->declared_cols, Sheet::kMaxCols - col) + col - 1U;
    ctx.note_dynamic_read(sheet, DeclaredRect{row, last_row, col, last_col});
    const Sheet* target = sheet.empty() ? ctx.current_sheet() : ctx.sheet_for_qualifier(sheet);
    if (target != nullptr) {
      if (const auto extent = ctx.populated_extent(*target, row, col, last_row, last_col)) {
        if (!criteria->pad(std::max(criteria->rows, extent->last_row - row + 1U),
                           std::max(criteria->cols, extent->last_col - col + 1U))) {
          note_unknown_error_origin();
          *out_err_value = Value::error(ErrorCode::Calc);
          return false;
        }
      }
    }
  }
  if (criteria->cells.empty()) {
    out_cells->clear();
    return true;
  }
  // The shape comes from the criteria range, which can be a spill, so the rectangle is noted for a spelled anchor too.
  if (!criteria->trimmed || !criteria->blank_matches) {
    ctx.note_dynamic_read(sheet, DeclaredRect{row, row + criteria->rows - 1U, col, col + criteria->cols - 1U});
  }
  ErrorCode err = ErrorCode::Ref;
  if (!expand_resolved_rect_cells(sheet, row, col, row + criteria->rows - 1U, col + criteria->cols - 1U, arena,
                                  registry, ctx, out_cells, &err, nullptr, nullptr)) {
    *out_err_value = Value::error(err);
    return false;
  }
  return true;
}

bool resolve_optional_value_range(const parser::AstNode& call, const Value& criterion, IfCriteriaRange* criteria,
                                  Arena& arena, const FunctionRegistry& registry, const EvalContext& ctx,
                                  std::vector<Value>* out_cells, Value* out_err_value) {
  const parser::AstNode& arg = call.as_call_arg(2);
  // A static reference value range, of any size, is anchored at its top-left
  // cell and takes the criteria range's shape.
  parser::Reference lhs{};
  parser::Reference rhs{};
  const bool criteria_rectangular = criteria->rectangular();
  if (criteria_rectangular && reference_endpoint_pair(arg, &lhs, &rhs, ctx)) {
    const auto rect = ctx.declared_range_rect(lhs, rhs);
    const auto sheet = merge_sheet_qualifiers(lhs.sheet, rhs.sheet, ctx.workbook(), ctx.current_sheet());
    // A one-wide whole column or row keeps the pairing below.
    if (rect && sheet && (!rect.value().whole_axis || (rect.value().rows() > 1U && rect.value().cols() > 1U))) {
      return read_anchored_value_range(sheet.value(), rect.value().row_first, rect.value().col_first, criteria, arena,
                                       registry, ctx, out_cells, out_err_value);
    }
    // A one-wide whole-axis value range pairs its leading cells with a criteria range of fixed size.
    DeclaredRect lead;
    if (rect && sheet && !criteria->trimmed &&
        leading_cells_of_whole_line(rect.value(), criteria->cells.size(), &lead)) {
      ErrorCode err = ErrorCode::Ref;
      if (!expand_resolved_rect_cells(sheet.value(), lead.row_first, lead.col_first, lead.row_last, lead.col_last,
                                      arena, registry, ctx, out_cells, &err, nullptr, nullptr)) {
        *out_err_value = Value::error(err);
        return false;
      }
      return true;
    }
  }
  // A returned one-area reference, or a name standing for one, is anchored the same way:
  // `SUMIF(A1:A3,"x",OFFSET(B1,0,0))` and `LET(b, B1, SUMIF(A1:A3,"x",b))` read B1:B3.
  if (criteria_rectangular && is_returned_reference(arg, ctx)) {
    const Value ref = eval_node_ref(arg, arena, registry, ctx);
    if (ref.is_error()) {
      *out_err_value = ref;
      return false;
    }
    std::string_view sheet;
    if (ref.is_ref() && ref.as_ref().form == RefForm::kArea && ref.as_ref().book == 0U &&
        ref.as_ref().areas[0].whole_col == 0U && ref.as_ref().areas[0].whole_row == 0U &&
        ref_sheet_name(ctx, ref.as_ref().areas[0].sheet_first, &sheet)) {
      const RefArea& area = ref.as_ref().areas[0];
      return read_anchored_value_range(sheet, area.row_first, area.col_first, criteria, arena, registry, ctx, out_cells,
                                       out_err_value);
    }
  }

  auto resolved = resolve_conditional_range(arg, arena, registry, ctx);
  if (!resolved) {
    *out_err_value = Value::error(resolved.error());
    return false;
  }
  if (refuses_value_array(resolved.value(), call, 1U, {criterion}, arena, registry, ctx, out_err_value)) {
    return false;
  }
  *out_cells = std::move(resolved.value().range.cells);
  return true;
}

struct IfsInputs {
  /// The value range, then each criteria range, all of one length.
  std::vector<RangeResult> ranges;
  std::vector<Value> criteria;
};

bool resolve_ifs_inputs(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                        const EvalContext& ctx, IfsInputs* out, Value* out_err_value) {
  auto value_resolved = resolve_conditional_range(call.as_call_arg(0), arena, registry, ctx);
  if (!value_resolved) {
    *out_err_value = Value::error(value_resolved.error());
    return false;
  }
  if (refuses_value_array(value_resolved.value(), call, 2U, {}, arena, registry, ctx, out_err_value)) {
    return false;
  }
  const CriteriaShape expected = CriteriaShape::of(value_resolved.value());
  out->ranges.push_back(std::move(value_resolved.value().range));

  const std::uint32_t pair_count = (call.as_call_arity() - 1U) / 2U;
  if (!resolve_criteria_pairs(call, /*first_pair_index=*/1, pair_count, expected, /*first_criterion=*/2U, arena,
                              registry, ctx, &out->ranges, &out->criteria, out_err_value)) {
    return false;
  }
  level_ranges(&out->ranges);
  return true;
}

enum class IfsNumericAggregate { Sum, Average, Max, Min };

Value aggregate_matching_numbers(const IfsInputs& inputs, const ParsedCriteria& parsed, ExcelProfile profile,
                                 IfsNumericAggregate aggregate) {
  bool any = false;
  double sum = 0.0;
  double count = 0.0;
  double best = 0.0;
  const std::vector<Value>& value_cells = inputs.ranges.front().cells;
  for (std::size_t i = 0; i < value_cells.size(); ++i) {
    if (!all_criteria_match(inputs.ranges, /*first=*/1U, parsed, i, profile)) {
      continue;
    }
    const Value& value = value_cells[i];
    if (value.is_error()) {
      return value;
    }
    if (!value.is_number()) {
      continue;
    }
    const double x = value.as_number();
    if (!std::isfinite(x)) {
      return Value::error(ErrorCode::Num);
    }
    switch (aggregate) {
      case IfsNumericAggregate::Sum:
      case IfsNumericAggregate::Average:
        sum += x;
        break;
      case IfsNumericAggregate::Max:
        if (!any || x > best) {
          best = x;
        }
        break;
      case IfsNumericAggregate::Min:
        if (!any || x < best) {
          best = x;
        }
        break;
    }
    any = true;
    count += 1.0;
  }

  switch (aggregate) {
    case IfsNumericAggregate::Sum:
      return std::isfinite(sum) ? Value::number(sum) : Value::error(ErrorCode::Num);
    case IfsNumericAggregate::Average:
      if (count == 0.0) {
        return Value::error(ErrorCode::Div0);
      }
      return std::isfinite(sum / count) ? Value::number(sum / count) : Value::error(ErrorCode::Num);
    case IfsNumericAggregate::Max:
    case IfsNumericAggregate::Min:
      return any ? Value::number(best) : Value::number(0.0);
  }
  return Value::error(ErrorCode::Value);
}

/// Shared body of SUMIFS / AVERAGEIFS / MAXIFS / MINIFS. The four differ
/// only in which reduction `aggregate_matching_numbers` applies; the arity
/// rule (odd, >= 3) and the range/criteria resolution are identical.
Value eval_ifs_numeric_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                            const EvalContext& ctx, IfsNumericAggregate aggregate) {
  const std::uint32_t arity = call.as_call_arity();
  if (arity < 3 || (arity % 2) != 1) {
    return Value::error(ErrorCode::Value);
  }
  if (is_external_range_arg(call.as_call_arg(0), ctx) || any_external_range_arg(call, 1, 2, ctx)) {
    return Value::error(ErrorCode::Value);
  }
  Value err = Value::number(0.0);
  IfsInputs inputs;
  if (!resolve_ifs_inputs(call, arena, registry, ctx, &inputs, &err)) {
    return err;
  }
  struct State {
    const IfsInputs& inputs;
    ExcelProfile profile;
    IfsNumericAggregate aggregate;
  } state{inputs, ctx.excel_profile(), aggregate};
  return lift_criteria(
      inputs.criteria, arena,
      [](const ParsedCriteria& parsed, void* context) {
        const State& s = *static_cast<const State*>(context);
        return aggregate_matching_numbers(s.inputs, parsed, s.profile, s.aggregate);
      },
      &state);
}

/// Resolved inputs of SUMIF / AVERAGEIF: the criteria range, the criterion
/// value and the value range (the criteria range itself when omitted).
struct IfInputs {
  IfCriteriaRange criteria;
  std::vector<Value> explicit_value_cells;
  bool has_value_range = false;
  Value criterion = Value::blank();

  const std::vector<Value>& value_cells() const { return has_value_range ? explicit_value_cells : criteria.cells; }
};

bool resolve_if_inputs(const parser::AstNode& call, std::uint32_t arity, Arena& arena, const FunctionRegistry& registry,
                       const EvalContext& ctx, IfInputs* out, Value* out_err) {
  auto crit_resolved = resolve_conditional_range(call.as_call_arg(0), arena, registry, ctx);
  if (!crit_resolved) {
    *out_err = Value::error(crit_resolved.error());
    return false;
  }
  if (refuses_value_array(crit_resolved.value(), call, 1U, {}, arena, registry, ctx, out_err)) {
    return false;
  }
  ConditionalRange& crit = crit_resolved.value();
  out->criteria = IfCriteriaRange{
      std::move(crit.range.cells),
      crit.range.rows,
      crit.range.cols,
      crit.declared_rows,
      crit.declared_cols,
      crit.declared && (crit.range.rows != crit.declared_rows || crit.range.cols != crit.declared_cols)};
  // Error criterion is NOT propagated; `parse_criterion` converts it to a
  // filter over error cells with the same code.
  out->criterion = eval_node(call.as_call_arg(1), arena, registry, ctx);
  out->has_value_range = arity == 3;
  Value criterion_slot = Value::blank();
  const ArrayView criteria = as_array_view(out->criterion, &criterion_slot);
  const std::size_t count = static_cast<std::size_t>(criteria.rows) * criteria.cols;
  out->criteria.blank_matches = std::any_of(criteria.cells, criteria.cells + count, [&ctx](const Value& criterion) {
    return matches_criterion(Value::blank(), parse_criterion(criterion), ctx.excel_profile());
  });
  return !out->has_value_range || resolve_optional_value_range(call, out->criterion, &out->criteria, arena, registry,
                                                               ctx, &out->explicit_value_cells, out_err);
}

/// Shared body of SUMIF / AVERAGEIF: sums the matching numeric cells of the
/// value range. Errors at matching positions propagate; a non-finite running
/// sum is #NUM!.
bool sum_matching_if(const IfInputs& in, const ParsedCriterion& parsed, ExcelProfile profile, double* out_sum,
                     double* out_count, Value* out_err) {
  const std::vector<Value>& criteria_cells = in.criteria.cells;
  const std::vector<Value>& value_cells = in.value_cells();
  const std::size_t n = criteria_cells.size() < value_cells.size() ? criteria_cells.size() : value_cells.size();
  double sum = 0.0;
  double count = 0.0;
  for (std::size_t i = 0; i < n; ++i) {
    if (!matches_criterion(criteria_cells[i], parsed, profile)) {
      continue;
    }
    const Value& v = value_cells[i];
    // Non-matching errors are ignored, and non-numeric matches (text /
    // bool / blank) are silently skipped, same as Excel.
    if (v.is_error()) {
      *out_err = v;
      return false;
    }
    if (!v.is_number()) {
      continue;
    }
    sum += v.as_number();
    if (!std::isfinite(sum)) {
      *out_err = Value::error(ErrorCode::Num);
      return false;
    }
    count += 1.0;
  }
  *out_sum = sum;
  *out_count = count;
  return true;
}

// Shared SUMIF / AVERAGEIF driver; `average` selects the final reduction.
Value eval_sum_or_average_if(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                             const EvalContext& ctx, bool average) {
  const std::uint32_t arity = call.as_call_arity();
  if (arity != 2 && arity != 3) {
    return Value::error(ErrorCode::Value);
  }
  if (is_external_range_arg(call.as_call_arg(0), ctx) ||
      (arity == 3 && is_external_range_arg(call.as_call_arg(2), ctx))) {
    return Value::error(ErrorCode::Value);
  }
  IfInputs inputs;
  Value err = Value::blank();
  if (!resolve_if_inputs(call, arity, arena, registry, ctx, &inputs, &err)) {
    return err;
  }
  struct State {
    const IfInputs& inputs;
    ExcelProfile profile;
    bool average;
  } state{inputs, ctx.excel_profile(), average};
  return lift_criteria(
      {inputs.criterion}, arena,
      [](const ParsedCriteria& parsed, void* context) {
        const State& s = *static_cast<const State*>(context);
        double sum = 0.0;
        double count = 0.0;
        Value match_err = Value::blank();
        if (!sum_matching_if(s.inputs, *parsed[0], s.profile, &sum, &count, &match_err)) {
          return match_err;
        }
        if (!s.average) {
          return Value::number(sum);
        }
        if (count == 0.0) {
          return Value::error(ErrorCode::Div0);
        }
        const double mean = sum / count;
        return std::isfinite(mean) ? Value::number(mean) : Value::error(ErrorCode::Num);
      },
      &state);
}

}  // namespace

Value value_array_refusal(std::uint32_t rows, std::uint32_t cols, std::uint32_t lift_rows, std::uint32_t lift_cols,
                          Arena& arena) {
  const std::uint32_t out_rows = std::max(rows, lift_rows);
  const std::uint32_t out_cols = std::max(cols, lift_cols);
  return array_by_cell(
      out_rows, out_cols, arena,
      [&](std::uint32_t r, std::uint32_t c) {
        const bool reached = (rows == 1U || r < rows) && (cols == 1U || c < cols);
        return Value::error(reached ? ErrorCode::Value : ErrorCode::NA);
      },
      kMaxDynamicArrayCells);
}

// ---------------------------------------------------------------------------
// COUNTIF / SUMIF / AVERAGEIF support
// ---------------------------------------------------------------------------
//
// The three conditional aggregators share a lot of shape: arg 0 is a
// criteria range, arg 1 is the criterion, and `SUMIF` / `AVERAGEIF`
// additionally take an optional parallel range. The helpers below split
// that shape into reusable building blocks so the three impls themselves
// read as straight-line code.

// COUNTIF(range, criterion)
//
// The single-pair case of COUNTIFS: same range checks, error handling and
// blank-tail rule. An error criterion is NOT propagated, and per-cell errors
// in the range are skipped.
Value eval_countif_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                        const EvalContext& ctx) {
  if (call.as_call_arity() != 2) {
    return Value::error(ErrorCode::Value);
  }
  return eval_countifs_lazy(call, arena, registry, ctx);
}

// SUMIF(range, criterion [, sum_range])
//
// When `sum_range` is omitted, the sum is taken over `range` itself. When
// provided, `sum_range` must also be a range/Ref; the two are iterated in
// parallel.
//
// sum_range resize: Excel anchors a reference `sum_range` at its top-left
// cell and gives it `range`'s shape (rows x cols), whatever its own size, so
// `=SUMIF(A1:B2, "x", C1:C2)` sums over C1:D2. A whole-axis or non-reference
// `sum_range` keeps the `min(range.size(), sum_range.size())` clamp.
//
// Matching cells whose sum-side value is not numeric (text, bool, blank)
// are excluded from the sum. Matches Excel — SUMIF sums only numbers even
// when the criterion itself passed on a non-numeric cell.
Value eval_sumif_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                      const EvalContext& ctx) {
  return eval_sum_or_average_if(call, arena, registry, ctx, /*average=*/false);
}

// AVERAGEIF(range, criterion [, average_range])
//
// Returns the arithmetic mean of the matching numeric cells on the
// averaging side, or `#DIV/0!` when no matches qualify. Non-numeric
// matches (text, bool, blank) are excluded from both the numerator and
// the denominator, matching Excel.
//
// average_range is resized to `range`'s shape exactly as SUMIF's sum_range.
Value eval_averageif_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                          const EvalContext& ctx) {
  return eval_sum_or_average_if(call, arena, registry, ctx, /*average=*/true);
}

// COUNTIFS(range1, crit1 [, range2, crit2, ...])
//
// Counts cells where every `(range_k[i], crit_k)` pair matches in lockstep.
// Arity must be even and >= 2. All criteria ranges must have the same
// shape, not merely the same cell count: Excel 365 raises `#VALUE!` when a
// column range is paired with a row range of equal length, and is stricter
// throughout than SUMIF's clamp-to-min behaviour.
Value eval_countifs_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                         const EvalContext& ctx) {
  const std::uint32_t arity = call.as_call_arity();
  if (arity < 2 || (arity % 2) != 0) {
    return Value::error(ErrorCode::Value);
  }
  if (any_external_range_arg(call, 0, 2, ctx)) {
    return Value::error(ErrorCode::Value);
  }
  // Resolve the first criteria range to fix the expected shape.
  std::vector<RangeResult> criteria_ranges;
  std::vector<Value> criteria;
  ASSIGN_OR_RETURN_WITH(auto first_resolved, resolve_conditional_range(call.as_call_arg(0), arena, registry, ctx),
                        Value::error);
  Value refused = Value::blank();
  if (refuses_value_array(first_resolved, call, 1U, {}, arena, registry, ctx, &refused)) {
    return refused;
  }
  const CriteriaShape expected = CriteriaShape::of(first_resolved);
  // Error criterion is NOT propagated; it filters error cells (see
  // `parse_criterion` ValueKind::Error).
  criteria_ranges.push_back(std::move(first_resolved.range));
  criteria.push_back(eval_node(call.as_call_arg(1), arena, registry, ctx));

  const std::uint32_t remaining_pairs = (arity - 2) / 2;
  if (remaining_pairs > 0) {
    Value err = Value::number(0.0);
    if (!resolve_criteria_pairs(call, /*first_pair_index=*/2, remaining_pairs, expected, /*first_criterion=*/1U, arena,
                                registry, ctx, &criteria_ranges, &criteria, &err)) {
      return err;
    }
    level_ranges(&criteria_ranges);
  }

  const std::size_t walked = criteria_ranges.front().cells.size();
  struct State {
    const std::vector<RangeResult>& ranges;
    std::size_t size;
    double tail;
    ExcelProfile profile;
  } state{criteria_ranges, walked, unpopulated_tail(expected, walked), ctx.excel_profile()};
  return lift_criteria(
      criteria, arena,
      [](const ParsedCriteria& parsed, void* context) {
        const State& s = *static_cast<const State*>(context);
        double count = 0.0;
        for (std::size_t i = 0; i < s.size; ++i) {
          if (all_criteria_match(s.ranges, /*first=*/0U, parsed, i, s.profile)) {
            count += 1.0;
          }
        }
        // The tail common to every range is blank; it counts only when every
        // criterion matches a blank.
        if (s.tail > 0.0) {
          bool blank_matches_all = true;
          for (const auto& criterion : parsed) {
            blank_matches_all = blank_matches_all && matches_criterion(Value::blank(), *criterion, s.profile);
          }
          if (blank_matches_all) {
            count += s.tail;
          }
        }
        return Value::number(count);
      },
      &state);
}

// SUMIFS(sum_range, range1, crit1 [, range2, crit2, ...])
//
// Sums cells of `sum_range` where every parallel `(range_k[i], crit_k)`
// pair matches. Arity must be odd and >= 3. `sum_range` and every criteria
// range must share the same cell count; mismatch -> `#VALUE!`. Non-numeric
// cells in `sum_range` at matching positions are skipped. Empty match
// pool -> `0`.
Value eval_sumifs_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                       const EvalContext& ctx) {
  return eval_ifs_numeric_lazy(call, arena, registry, ctx, IfsNumericAggregate::Sum);
}

// AVERAGEIFS(avg_range, range1, crit1 [, range2, crit2, ...])
//
// Returns the mean of the numeric cells in `avg_range` at positions where
// every parallel criterion matches. Empty match pool -> `#DIV/0!`. Non-
// numeric cells in `avg_range` at matching positions are excluded from
// both the numerator and the denominator, matching Excel.
Value eval_averageifs_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                           const EvalContext& ctx) {
  return eval_ifs_numeric_lazy(call, arena, registry, ctx, IfsNumericAggregate::Average);
}

// MAXIFS(max_range, range1, crit1 [, range2, crit2, ...])
//
// Returns the maximum numeric value in `max_range` at positions where
// every parallel criterion matches. Non-numeric cells at matching
// positions are skipped. Empty numeric pool -> `0` (Excel's quirk — no
// `#NUM!` even though "max of empty" is mathematically undefined).
Value eval_maxifs_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                       const EvalContext& ctx) {
  return eval_ifs_numeric_lazy(call, arena, registry, ctx, IfsNumericAggregate::Max);
}

// MINIFS(min_range, range1, crit1 [, range2, crit2, ...])
//
// Symmetric to MAXIFS: returns the minimum numeric value. Empty numeric
// pool -> `0`.
Value eval_minifs_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                       const EvalContext& ctx) {
  return eval_ifs_numeric_lazy(call, arena, registry, ctx, IfsNumericAggregate::Min);
}

}  // namespace eval
}  // namespace formulon
