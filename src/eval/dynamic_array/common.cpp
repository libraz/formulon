
#include "eval/dynamic_array/common.h"

#include <algorithm>
#include <cassert>
#include <cmath>
#include <cstddef>
#include <cstdint>
#include <string>
#include <string_view>
#include <unordered_map>
#include <vector>

#include "eval/array_context.h"
#include "eval/collation.h"
#include "eval/error_origin.h"
#include "eval/eval_profile_scope.h"
#include "eval/lazy_impls.h"
#include "eval/omitted_arg.h"
#include "eval/picture_compare.h"
#include "eval/range_args.h"
#include "eval/value_identity.h"
#include "parser/ast.h"
#include "sheet.h"
#include "utils/arena.h"
#include "utils/error.h"
#include "utils/index_sort.h"
#include "value.h"
#include "value_sort_order.h"

namespace formulon {
namespace eval {
namespace dynamic_array {

const ArrayValue* resolve_array_prelude(const parser::AstNode& call, std::uint32_t min_arity, std::uint32_t max_arity,
                                        bool reject_empty, Arena& arena, const FunctionRegistry& registry,
                                        const EvalContext& ctx, Value& error_out) {
  const std::uint32_t arity = call.as_call_arity();
  if (arity < min_arity || arity > max_arity) {
    error_out = Value::error(ErrorCode::Value);
    return nullptr;
  }
  const ArrayValue* array = nullptr;
  if (!resolve_array_value(call.as_call_arg(0), arena, registry, ctx, &array, &error_out)) {
    return nullptr;
  }
  if (reject_empty && (array->rows == 0U || array->cols == 0U)) {
    note_unknown_error_origin();
    error_out = Value::error(ErrorCode::Calc);
    return nullptr;
  }
  return array;
}

const Value* lone_scalar_error(const parser::AstNode& arg, const ArrayValue& array, Arena& arena,
                               const FunctionRegistry& registry, const EvalContext& ctx) {
  const Value* lone = lone_error_cell(array);
  if (lone == nullptr) {
    return nullptr;
  }
  // Only an argument that is itself a one-cell array keeps its error as an element; a larger one the prelude could
  // not materialise (a whole column it derives) failed as a whole.
  const Value v = eval_node_ref(arg, arena, registry, ctx);
  const bool element =
      v.is_array() ? v.as_array_rows() == 1U && v.as_array_cols() == 1U
                   : v.is_ref() && v.ref_form() == RefForm::kGrid && v.as_ref().rows == 1U && v.as_ref().cols == 1U;
  return element ? nullptr : lone;
}

bool resolve_pad_arg(const parser::AstNode* node, Arena& arena, const FunctionRegistry& registry,
                     const EvalContext& ctx, Value& pad, Value& error_out) {
  Value value = Value::error(ErrorCode::NA);
  if (node != nullptr) {
    const Value pad_v = eval_node(*node, arena, registry, ctx);
    // An error pad fills the generated cells like any other value.
    if (pad_v.is_array()) {
      const ArrayValue* pa = pad_v.as_array();
      if (pa->rows == 0U || pa->cols == 0U) {
        error_out = Value::error(ErrorCode::Value);
        return false;
      }
      value = pa->cells[0];
    } else {
      value = pad_v;
    }
  }
  // Generated pad cells get the direct-grid zero projection, while a pad that
  // came from a worksheet reference is promoted so its blank counts as an
  // occupied cell of the new array.
  pad = value.is_blank() ? Value::blank(BlankGridProjection::kValueArrayZero)
                         : value.promote_reference_blank_to_value_array();
  return true;
}

Value materialise_selected_lanes(const ArrayValue& src, const std::vector<std::uint32_t>& indices, bool by_col,
                                 Arena& arena) {
  const std::uint32_t out_rows = by_col ? src.rows : static_cast<std::uint32_t>(indices.size());
  const std::uint32_t out_cols = by_col ? static_cast<std::uint32_t>(indices.size()) : src.cols;
  Value* buffer = nullptr;
  ArrayValue* out = allocate_derived_array_value(out_rows, out_cols, arena, buffer);
  if (out == nullptr) {
    return Value::error(ErrorCode::Num);
  }
  // `lane` walks the gathered axis, `across` the other one.
  const std::uint32_t lanes = by_col ? out_cols : out_rows;
  const std::uint32_t across = by_col ? out_rows : out_cols;
  for (std::uint32_t i = 0; i < lanes; ++i) {
    for (std::uint32_t j = 0; j < across; ++j) {
      const std::uint32_t src_r = by_col ? j : indices[i];
      const std::uint32_t src_c = by_col ? indices[i] : j;
      const std::uint32_t dst_r = by_col ? j : i;
      const std::uint32_t dst_c = by_col ? i : j;
      buffer[static_cast<std::size_t>(dst_r) * out_cols + dst_c] =
          src.cells[static_cast<std::size_t>(src_r) * src.cols + src_c].promote_reference_blank_to_value_array();
    }
  }

  return Value::array(out);
}

Value materialise_slice(const ArrayValue& src, std::uint32_t row_lo, std::uint32_t row_hi, std::uint32_t col_lo,
                        std::uint32_t col_hi, Arena& arena) {
  const std::uint32_t out_rows = row_hi - row_lo;
  const std::uint32_t out_cols = col_hi - col_lo;
  Value* buffer = nullptr;
  ArrayValue* out = allocate_derived_array_value(out_rows, out_cols, arena, buffer);
  if (out == nullptr) {
    return Value::error(ErrorCode::Num);
  }
  for (std::uint32_t r = 0; r < out_rows; ++r) {
    for (std::uint32_t c = 0; c < out_cols; ++c) {
      buffer[static_cast<std::size_t>(r) * out_cols + c] =
          src.cells[static_cast<std::size_t>(row_lo + r) * src.cols + (col_lo + c)]
              .promote_reference_blank_to_value_array();
    }
  }
  return Value::array(out);
}

Value materialise_vector(std::vector<Value>&& cells, bool as_column, Arena& arena) {
  const auto n = static_cast<std::uint32_t>(cells.size());
  const std::uint32_t rows = as_column ? n : 1U;
  const std::uint32_t cols = as_column ? 1U : n;
  Value* buffer = nullptr;
  ArrayValue* out = allocate_derived_array_value(rows, cols, arena, buffer);
  if (out == nullptr) {
    return Value::error(ErrorCode::Num);
  }
  for (std::size_t i = 0; i < cells.size(); ++i) {
    buffer[i] = cells[i].promote_reference_blank_to_value_array();
  }
  return Value::array(out);
}

bool unique_lane_key(const ArrayValue& arr, std::uint32_t lane, bool by_col, std::string* out) {
  out->clear();
  const ExcelProfile profile = current_eval_profile();
  const std::uint32_t n = by_col ? arr.rows : arr.cols;
  for (std::uint32_t k = 0; k < n; ++k) {
    const std::size_t index =
        by_col ? static_cast<std::size_t>(k) * arr.cols + lane : static_cast<std::size_t>(lane) * arr.cols + k;
    if (!append_value_identity_key(arr.cells[index], profile, CollationStrength::kDynamic, out)) {
      return false;
    }
  }
  return true;
}

std::string sort_text_key(const Value& v) {
  if (!v.is_text()) {
    return std::string();
  }
  return collation_key(v.as_text(), current_eval_profile(), CollationStrength::kDynamic);
}

bool is_declared_vector(const parser::AstNode& node, const EvalContext& ctx, std::uint32_t rows, std::uint32_t cols) {
  (void)static_reference_shape(node, ctx, &rows, &cols);
  return rows == 1U || cols == 1U;
}

int cmp_value_keyed(const Value& a, const Value& b, const std::string* key_a, const std::string* key_b) {
  const int ra = excel_kind_rank(a.kind());
  const int rb = excel_kind_rank(b.kind());
  if (ra != rb) {
    return ra < rb ? -1 : 1;
  }
  switch (a.kind()) {
    case ValueKind::Number: {
      const double na = a.as_number();
      const double nb = b.as_number();
      if (na < nb) {
        return -1;
      }
      return na > nb ? 1 : 0;
    }
    case ValueKind::Text:
      if (key_a != nullptr && key_b != nullptr) {
        return collate_key_compare(*key_a, *key_b);
      }
      return collate(a.as_text(), b.as_text(), current_eval_profile(), CollationStrength::kDynamic);
    case ValueKind::Bool:
      if (a.as_boolean() == b.as_boolean()) {
        return 0;
      }
      return a.as_boolean() ? 1 : -1;
    case ValueKind::Error: {
      const auto ea = static_cast<int>(a.as_error());
      const auto eb = static_cast<int>(b.as_error());
      if (ea < eb) {
        return -1;
      }
      return ea > eb ? 1 : 0;
    }
    case ValueKind::Picture:
      return pictures_order(a.as_picture(), b.as_picture());
    default:
      // Blank, and kinds with no in-kind order.
      return 0;
  }
}

int sort_lane_compare_keyed(const Value& key_a, const std::string* text_key_a, const Value& key_b,
                            const std::string* text_key_b, bool descending) {
  const bool a_blank = key_a.is_blank();
  const bool b_blank = key_b.is_blank();
  if (a_blank != b_blank) {
    // Non-blank wins (sorts earlier) regardless of direction.
    return a_blank ? 1 : -1;
  }
  if (a_blank) {
    return 0;
  }
  return descending ? cmp_value_keyed(key_b, key_a, text_key_b, text_key_a)
                    : cmp_value_keyed(key_a, key_b, text_key_a, text_key_b);
}

SortKey make_sort_key(const Value* cells, std::size_t stride, std::uint32_t lanes, bool descending) {
  SortKey key{cells, stride, descending, {}};
  key.text_keys.reserve(lanes);
  for (std::uint32_t lane = 0; lane < lanes; ++lane) {
    key.text_keys.push_back(sort_text_key(cells[lane * stride]));
  }
  return key;
}

void sorted_lane_order(std::vector<std::uint32_t>& perm, std::uint32_t lanes, const std::vector<SortKey>& keys) {
  const auto lane_less = [&keys](std::uint32_t lhs, std::uint32_t rhs) {
    for (const SortKey& key : keys) {
      const int order = sort_lane_compare_keyed(key.cells[lhs * key.stride], &key.text_keys[lhs],
                                                key.cells[rhs * key.stride], &key.text_keys[rhs], key.descending);
      if (order != 0) {
        return order < 0;
      }
    }
    return false;
  };
  sorted_index_order(perm, lanes, make_index_less(lane_less));
}

std::uint32_t collation_classes(const Value* values, std::size_t count, ExcelProfile profile,
                                CollationStrength strength, std::uint32_t* out_ids) {
  if (count == 0) {
    return 0;
  }
  std::unordered_map<std::string, std::uint32_t> provisional;
  std::vector<std::uint32_t> value_class(count);
  std::vector<const Value*> reps;
  std::vector<std::string> text_keys;
  std::string typed;
  for (std::size_t i = 0; i < count; ++i) {
    typed.clear();
    const bool ok = append_value_identity_key(values[i], profile, strength, &typed);
    assert(ok);
    (void)ok;
    const auto inserted = provisional.try_emplace(typed, static_cast<std::uint32_t>(reps.size()));
    if (inserted.second) {
      reps.push_back(&values[i]);
      text_keys.push_back(values[i].is_text() ? typed.substr(kValueIdentityTextKeyOffset) : std::string());
    }
    value_class[i] = inserted.first->second;
  }

  const auto rep_less = [&](std::uint32_t a, std::uint32_t b) {
    return cmp_value_keyed(*reps[a], *reps[b], &text_keys[a], &text_keys[b]) < 0;
  };
  std::vector<std::uint32_t> order;
  sorted_index_order(order, static_cast<std::uint32_t>(reps.size()), make_index_less(rep_less));
  std::vector<std::uint32_t> final_id(reps.size());
  for (std::uint32_t rank = 0; rank < order.size(); ++rank) {
    final_id[order[rank]] = rank;
  }
  for (std::size_t i = 0; i < count; ++i) {
    out_ids[i] = final_id[value_class[i]];
  }
  return static_cast<std::uint32_t>(reps.size());
}

bool resolve_sort_order_arg(const parser::AstNode& node, Arena& arena, const FunctionRegistry& registry,
                            const EvalContext& ctx, bool& descending, Value& error_out) {
  if (is_omitted_arg(node)) {
    descending = false;
    return true;
  }
  double n = 0.0;
  if (!eval_number_arg(node, arena, registry, ctx, n, error_out)) {
    return false;
  }
  if (n == 1.0) {
    descending = false;
    return true;
  }
  if (n == -1.0) {
    descending = true;
    return true;
  }
  error_out = Value::error(ErrorCode::Value);
  return false;
}

bool resolve_take_drop_range(const Value* count_value, std::uint32_t axis_size, bool take, std::uint32_t& lo,
                             std::uint32_t& hi, Value& error_out) {
  if (count_value == nullptr) {
    lo = 0;
    hi = axis_size;
    return true;
  }
  double count = 0.0;
  if (!number_from_value(*count_value, count, error_out)) {
    return false;
  }
  count = std::trunc(count);
  if (take) {
    if (count == 0.0) {
      note_calc_sub_type(3U);
      error_out = Value::error(ErrorCode::Calc);
      return false;
    }
    if (count > 0.0) {
      const auto take_n = (count >= static_cast<double>(axis_size)) ? axis_size : static_cast<std::uint32_t>(count);
      lo = 0;
      hi = take_n;
      return true;
    }
    const double abs_count = -count;
    const auto take_n =
        (abs_count >= static_cast<double>(axis_size)) ? axis_size : static_cast<std::uint32_t>(abs_count);
    lo = axis_size - take_n;
    hi = axis_size;
    return true;
  }
  if (count >= 0.0) {
    if (count >= static_cast<double>(axis_size)) {
      note_calc_sub_type(3U);
      error_out = Value::error(ErrorCode::Calc);
      return false;
    }
    lo = static_cast<std::uint32_t>(count);
    hi = axis_size;
    return true;
  }
  const double abs_count = -count;
  if (abs_count >= static_cast<double>(axis_size)) {
    note_calc_sub_type(3U);
    error_out = Value::error(ErrorCode::Calc);
    return false;
  }
  lo = 0;
  hi = axis_size - static_cast<std::uint32_t>(abs_count);
  return true;
}

}  // namespace dynamic_array
}  // namespace eval
}  // namespace formulon
