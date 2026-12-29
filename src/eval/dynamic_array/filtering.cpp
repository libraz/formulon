
#include "eval/dynamic_array/filtering.h"

#include <algorithm>
#include <cmath>
#include <cstddef>
#include <cstdint>
#include <string>
#include <unordered_map>
#include <utility>
#include <vector>

#include "eval/array_context.h"
#include "eval/builtin_names.h"
#include "eval/coerce.h"
#include "eval/dynamic_array/common.h"
#include "eval/error_origin.h"
#include "eval/eval_profile_scope.h"
#include "eval/lazy_impls.h"
#include "eval/omitted_arg.h"
#include "eval/range_args.h"
#include "eval/reference/ref_value.h"
#include "eval/scalar_args.h"
#include "eval/value_identity.h"
#include "parser/ast.h"
#include "sheet.h"
#include "utils/arena.h"
#include "utils/error.h"
#include "value.h"

namespace formulon {
namespace eval {

namespace {

// The grid of references the dispatcher passed on as `node`, or a blank.
Value passed_grid(const parser::AstNode& node) {
  if (node.kind() == parser::NodeKind::Literal && node.as_literal().is_ref() &&
      node.as_literal().ref_form() == RefForm::kGrid) {
    return node.as_literal();
  }
  return Value::blank();
}

// An array of `grid`'s shape holding the key SORT orders each element by: a
// value or error element is itself, a reference sorts by its sheet (later
// sheets first), then by its top row.
const ArrayValue* grid_sort_keys(const Value& grid, Arena& arena) {
  constexpr double kRowSpan = 2.0 * Sheet::kMaxRows;  // above every row number
  const RefView view = grid.as_ref();
  Value* cells = nullptr;
  ArrayValue* out = allocate_array_value(view.rows, view.cols, arena, cells);
  if (out == nullptr) {
    return nullptr;
  }
  const std::size_t n = static_cast<std::size_t>(view.rows) * view.cols;
  for (std::size_t i = 0; i < n; ++i) {
    if (!grid_element_value(view, i, &cells[i])) {
      const RefArea& a = view.areas[i];
      const auto sheet = static_cast<double>(RefArea::kHomeSheet - std::min(a.sheet_first, a.sheet_last));
      cells[i] = Value::number(sheet * kRowSpan + static_cast<double>(a.row_first));
    }
  }
  return out;
}

void append_u32(std::uint32_t v, std::string* out) {
  for (int shift = 0; shift < 32; shift += 8) {
    out->push_back(static_cast<char>((v >> shift) & 0xFFU));
  }
}

// The identity UNIQUE compares lane `lane` of the grid `view` by: a reference
// element is its book and area, any other element its value.
bool grid_lane_key(const RefView& view, std::uint32_t lane, bool by_col, std::string* out) {
  out->clear();
  const ExcelProfile profile = current_eval_profile();
  const std::uint32_t n = by_col ? view.rows : view.cols;
  for (std::uint32_t k = 0; k < n; ++k) {
    const std::size_t i =
        by_col ? static_cast<std::size_t>(k) * view.cols + lane : static_cast<std::size_t>(lane) * view.cols + k;
    Value v = Value::blank();
    if (grid_element_value(view, i, &v)) {
      if (!append_value_identity_key(v, profile, CollationStrength::kDynamic, out)) {
        return false;
      }
      continue;
    }
    const RefArea& a = view.areas[i];
    out->push_back(static_cast<char>(0xFF));
    append_u32(view.element_books != nullptr ? view.element_books[i] : view.book, out);
    append_u32((static_cast<std::uint32_t>(a.sheet_first) << 16U) | a.sheet_last, out);
    append_u32(a.row_first, out);
    append_u32(a.row_last, out);
    append_u32((static_cast<std::uint32_t>(a.col_first) << 16U) | a.col_last, out);
  }
  return true;
}

}  // namespace

Value eval_filter_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                       const EvalContext& ctx) {
  // Resolve `array` and `include` as Value::Array via the array-context seam
  // so range-shaped args (Ref / RangeOp / OFFSET / CHOOSE / IF / SpillRef)
  // keep their 2D shape. Errors short-circuit before we touch shape logic.
  Value err = Value::error(ErrorCode::Value);
  const ArrayValue* array =
      dynamic_array::resolve_array_prelude(call, 2U, 3U, /*reject_empty=*/false, arena, registry, ctx, err);
  const ArrayValue* include = nullptr;
  if (array == nullptr || !resolve_array_value(call.as_call_arg(1), arena, registry, ctx, &include, &err)) {
    return err;
  }

  // Axis decision. `include` must be a 1D vector matching one of `array`'s
  // dimensions. Both shapes equal -> filter rows (the column-vector form is
  // the dominant Excel idiom). Otherwise either an exact column-vector
  // match (rows-axis) or row-vector match (cols-axis); anything else is
  // ambiguous / mismatched.
  enum class Axis { Rows, Cols };
  Axis axis = Axis::Rows;
  if (include->rows == array->rows && include->cols == 1U) {
    axis = Axis::Rows;
  } else if (include->cols == array->cols && include->rows == 1U) {
    axis = Axis::Cols;
  } else {
    return Value::error(ErrorCode::Value);
  }

  // Coerce each include cell to bool, recording the kept indices. Coercion
  // errors and explicit Error cells short-circuit the whole call -- Mac
  // Excel's conservative behaviour for mixed-shape spill candidates.
  const std::uint32_t mask_n = (axis == Axis::Rows) ? include->rows : include->cols;
  std::vector<std::uint32_t> kept;
  kept.reserve(mask_n);
  for (std::uint32_t i = 0; i < mask_n; ++i) {
    bool keep = false;
    Value mask_err = Value::blank();
    if (!bool_from_value(include->cells[i], keep, mask_err)) {
      return mask_err;
    }
    if (keep) {
      kept.push_back(i);
    }
  }

  // Empty-result handling: return `if_empty` if provided (scalar, NOT
  // spilled), otherwise #CALC! per Mac Excel's documented surface.
  if (kept.empty()) {
    if (call.as_call_arity() == 3U) {
      return eval_node(call.as_call_arg(2), arena, registry, ctx);
    }
    note_calc_sub_type(3U);
    return Value::error(ErrorCode::Calc);
  }

  return dynamic_array::materialise_selected_lanes(*array, kept, axis == Axis::Cols, arena);
}

Value eval_unique_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                       const EvalContext& ctx) {
  const std::uint32_t arity = call.as_call_arity();

  // The array keeps its 2D shape through the array-context seam. A grid of
  // references keeps its elements, compared by the references themselves.
  Value err = Value::error(ErrorCode::Value);
  const Value grid = arity >= 1U ? passed_grid(call.as_call_arg(0)) : Value::blank();
  const ArrayValue* array = nullptr;
  if (!grid.is_ref()) {
    ArrayArgForm form = ArrayArgForm::kScalar;
    array = dynamic_array::resolve_array_prelude(call, 1U, 3U, true, arena, registry, ctx, err, &form);
    if (array == nullptr) {
      return err;
    }
    if (const Value* lone = dynamic_array::lone_scalar_error(*array, form)) {
      return *lone;
    }
  }

  // Optional flags. Both default to FALSE; both go through `coerce_to_bool`
  // so that 0/1, "TRUE"/"FALSE", and Blank scalars behave as Excel does
  // (Blank coerces to FALSE per `coerce_to_bool`).
  bool by_col = false;
  if (arity >= 2U) {
    if (!dynamic_array::eval_bool_arg(call.as_call_arg(1), arena, registry, ctx, by_col, err)) {
      return err;
    }
  }
  bool exactly_once = false;
  if (arity >= 3U) {
    if (!dynamic_array::eval_bool_arg(call.as_call_arg(2), arena, registry, ctx, exactly_once, err)) {
      return err;
    }
  }

  // Walk lanes (rows or columns) once, keyed by each lane's identity.
  // `distinct` records first-occurrence lane indices in input order;
  // `count[k]` totals how many input lanes matched `distinct[k]` (used by
  // exactly_once filtering).
  const std::uint32_t rows = grid.is_ref() ? grid.as_ref().rows : array->rows;
  const std::uint32_t cols = grid.is_ref() ? grid.as_ref().cols : array->cols;
  const std::uint32_t lanes = by_col ? cols : rows;
  std::vector<std::uint32_t> distinct;
  std::vector<std::uint32_t> count;
  distinct.reserve(lanes);
  count.reserve(lanes);
  std::unordered_map<std::string, std::uint32_t> slot_of_key;
  slot_of_key.reserve(lanes);
  std::string key;
  for (std::uint32_t i = 0; i < lanes; ++i) {
    if (grid.is_ref() ? grid_lane_key(grid.as_ref(), i, by_col, &key)
                      : dynamic_array::unique_lane_key(*array, i, by_col, &key)) {
      const auto inserted = slot_of_key.try_emplace(key, static_cast<std::uint32_t>(distinct.size()));
      if (!inserted.second) {
        ++count[inserted.first->second];
        continue;
      }
    }
    distinct.push_back(i);
    count.push_back(1U);
  }

  // Select output lanes. Default mode keeps all distinct lanes in
  // first-occurrence order; exactly-once mode keeps only those with
  // count == 1. Empty selection -> #CALC! (Excel's documented surface).
  std::vector<std::uint32_t> kept;
  kept.reserve(distinct.size());
  for (std::uint32_t k = 0; k < distinct.size(); ++k) {
    if (!exactly_once || count[k] == 1U) {
      kept.push_back(distinct[k]);
    }
  }
  if (kept.empty()) {
    note_calc_sub_type(3U);
    return Value::error(ErrorCode::Calc);
  }
  if (grid.is_ref()) {
    return grid_lanes(grid, kept, by_col, arena);
  }

  return dynamic_array::materialise_selected_lanes(*array, kept, by_col, arena);
}

namespace {

// The elements of a SORT key argument, one per sort key: a scalar, or a one-row or one-column array.
bool read_key_elements(const parser::AstNode& node, Arena& arena, const FunctionRegistry& registry,
                       const EvalContext& ctx, std::vector<Value>* out, Value* out_err) {
  const Value v = eval_node(node, arena, registry, ctx);
  if (!v.is_array()) {
    out->push_back(v);
    return true;
  }
  if (v.as_array_rows() > 1U && v.as_array_cols() > 1U) {
    *out_err = Value::error(ErrorCode::Value);
    return false;
  }
  const std::size_t count = static_cast<std::size_t>(v.as_array_rows()) * v.as_array_cols();
  const Value* const cells = v.as_array_cells();
  // An error among several keys is #VALUE!, whatever the error.
  if (count > 1U && std::any_of(cells, cells + count, [](const Value& cell) { return cell.is_error(); })) {
    *out_err = Value::error(ErrorCode::Value);
    return false;
  }
  out->assign(cells, cells + count);
  return true;
}

}  // namespace

Value eval_sort_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                     const EvalContext& ctx) {
  const std::uint32_t arity = call.as_call_arity();

  // A grid of references keeps its elements, ordered by their positions.
  Value err = Value::error(ErrorCode::Value);
  const Value grid = arity >= 1U ? passed_grid(call.as_call_arg(0)) : Value::blank();
  ArrayArgForm form = ArrayArgForm::kArray;
  const ArrayValue* array =
      grid.is_ref() ? grid_sort_keys(grid, arena)
                    : dynamic_array::resolve_array_prelude(call, 1U, 4U, true, arena, registry, ctx, err, &form);
  if (array == nullptr) {
    return grid.is_ref() ? Value::error(ErrorCode::Num) : err;
  }
  if (const Value* lone = dynamic_array::lone_scalar_error(*array, form)) {
    return *lone;
  }

  // Optional args. by_col is parsed first because it determines the valid
  // range of sort_index (column-bound for row-sort, row-bound for col-sort).
  bool by_col = false;
  if (call_arg_supplied(call, 3U)) {
    if (!dynamic_array::eval_bool_arg(call.as_call_arg(3), arena, registry, ctx, by_col, err)) {
      return err;
    }
  }

  // sort_index defaults to 1 (1-based). Out-of-range -> #VALUE!. The
  // upper bound depends on the axis: row-sort uses a column index, so
  // limit is `cols`; col-sort uses a row index, so limit is `rows`.
  const std::uint32_t key_max = by_col ? array->rows : array->cols;
  std::vector<std::uint32_t> key_indices{0U};
  if (call_arg_supplied(call, 1U)) {
    std::vector<Value> elements;
    if (!read_key_elements(call.as_call_arg(1), arena, registry, ctx, &elements, &err)) {
      return err;
    }
    key_indices.clear();
    for (const Value& element : elements) {
      double n = 0.0;
      if (!number_from_value(element, n, err)) {
        return err;
      }
      // A fractional index truncates toward zero before the bounds check, so 2.5 picks the second lane.
      n = std::trunc(n);
      if (!std::isfinite(n) || n < 1.0 || n > static_cast<double>(key_max)) {
        return Value::error(ErrorCode::Value);
      }
      key_indices.push_back(static_cast<std::uint32_t>(n) - 1U);
    }
    // More keys than lanes to choose from are refused, however many lanes they name.
    if (key_indices.size() > key_max) {
      return Value::error(ErrorCode::Value);
    }
  }

  // sort_order, rounded down: 1 ascending (default), -1 descending, anything else #VALUE!. One order applies to every
  // key; an array of orders pairs with an array of keys of the same length.
  std::vector<bool> descending{false};
  if (call_arg_supplied(call, 2U)) {
    std::vector<Value> elements;
    if (!read_key_elements(call.as_call_arg(2), arena, registry, ctx, &elements, &err)) {
      return err;
    }
    descending.clear();
    for (const Value& element : elements) {
      double n = 0.0;
      if (!number_from_value(element, n, err)) {
        return err;
      }
      n = std::floor(n);
      if (n != 1.0 && n != -1.0) {
        return Value::error(ErrorCode::Value);
      }
      descending.push_back(n < 0.0);
    }
    if (descending.size() != 1U && descending.size() != key_indices.size()) {
      return Value::error(ErrorCode::Value);
    }
  }

  // Sort a permutation of lane indices stably by the chosen key columns / rows,
  // then materialise the output by gathering lanes.
  const std::uint32_t lanes = by_col ? array->cols : array->rows;
  const ArrayValue& arr_ref = *array;
  std::vector<dynamic_array::SortKey> keys;
  // A lane named again never breaks a tie its first mention left.
  std::vector<bool> keyed(key_max);
  for (std::size_t k = 0; k < key_indices.size(); ++k) {
    if (keyed[key_indices[k]]) {
      continue;
    }
    keyed[key_indices[k]] = true;
    const std::size_t first = by_col ? static_cast<std::size_t>(key_indices[k]) * arr_ref.cols : key_indices[k];
    keys.push_back(dynamic_array::make_sort_key(arr_ref.cells + first, by_col ? 1U : arr_ref.cols, lanes,
                                                descending[descending.size() == 1U ? 0U : k]));
  }
  std::vector<std::uint32_t> perm;
  dynamic_array::sorted_lane_order(perm, lanes, keys);
  if (grid.is_ref()) {
    return grid_lanes(grid, perm, by_col, arena);
  }

  return dynamic_array::materialise_selected_lanes(arr_ref, perm, by_col, arena);
}

Value eval_sortby_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                       const EvalContext& ctx) {
  const std::uint32_t arity = call.as_call_arity();
  Value err = Value::error(ErrorCode::Value);
  ArrayArgForm form = ArrayArgForm::kScalar;
  const ArrayValue* array =
      dynamic_array::resolve_array_prelude(call, 2U, kMaxCallArguments, true, arena, registry, ctx, err, &form);
  if (array == nullptr) {
    return err;
  }
  // A one-cell error argument is the error itself, not an array to shape-check.
  if (const Value* lone = dynamic_array::lone_scalar_error(*array, form)) {
    return *lone;
  }

  // Axis inference + per-key collection. The first by_array picks the axis;
  // subsequent ones must agree on shape. We hold borrowed pointers to the
  // ArrayValue cells -- safe because each `eval_node_as_array` allocates
  // into the caller arena that outlives this call.
  bool axis_decided = false;
  bool by_col = false;
  std::uint32_t lanes = 0;
  std::vector<dynamic_array::SortKey> keys;
  keys.reserve((arity - 1U + 1U) / 2U);

  for (std::uint32_t i = 1; i < arity; i += 2U) {
    ArrayArgForm by_form = ArrayArgForm::kScalar;
    const Value by_v = eval_node_as_array(call.as_call_arg(i), arena, registry, ctx, &by_form);
    if (by_v.is_error()) {
      return by_v;
    }
    if (!by_v.is_array()) {
      return Value::error(ErrorCode::Value);
    }
    const ArrayValue* by = by_v.as_array();
    if (const Value* lone = dynamic_array::lone_scalar_error(*by, by_form)) {
      return *lone;
    }

    // Decide axis from the first key, then enforce match on the rest.
    if (!axis_decided) {
      if (by->cols == 1U && by->rows == array->rows) {
        by_col = false;
        lanes = array->rows;
      } else if (by->rows == 1U && by->cols == array->cols) {
        by_col = true;
        lanes = array->cols;
      } else {
        return Value::error(ErrorCode::Value);
      }
      axis_decided = true;
    } else {
      const bool matches = by_col ? (by->rows == 1U && by->cols == lanes) : (by->cols == 1U && by->rows == lanes);
      if (!matches) {
        return Value::error(ErrorCode::Value);
      }
    }

    // Optional per-key order (1 or -1). Default ascending when absent.
    bool descending = false;
    if (i + 1U < arity) {
      Value order_err = Value::error(ErrorCode::Value);
      if (!dynamic_array::resolve_sort_order_arg(call.as_call_arg(i + 1U), arena, registry, ctx, descending,
                                                 order_err)) {
        return order_err;
      }
    }
    // Each by_array is 1D and matches `lanes`, so its cells index by lane.
    keys.push_back(dynamic_array::make_sort_key(by->cells, 1U, lanes, descending));
  }

  // Stable multi-key sort: rows that tie on every key keep their input order.
  std::vector<std::uint32_t> perm;
  dynamic_array::sorted_lane_order(perm, lanes, keys);

  // Materialise output, preserving input shape (axis-only reorder).
  const ArrayValue& arr_ref = *array;
  return dynamic_array::materialise_selected_lanes(arr_ref, perm, by_col, arena);
}

}  // namespace eval
}  // namespace formulon
