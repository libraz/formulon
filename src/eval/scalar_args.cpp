#include "eval/scalar_args.h"

#include <algorithm>
#include <cmath>
#include <string>
#include <utility>

#include "eval/array_alloc.h"
#include "eval/coerce.h"
#include "eval/element_lift_scope.h"
#include "eval/error_origin.h"
#include "eval/lazy_impls.h"
#include "eval/omitted_arg.h"
#include "eval/reference/ref_value.h"
#include "eval/tree_walker/dispatch.h"
#include "eval/tree_walker_lazy_table.h"
#include "parser/ast.h"
#include "utils/arena.h"

namespace formulon {
namespace eval {

bool number_from_value(const Value& v, double& out, Value& error_out) {
  if (v.is_error()) {
    error_out = v;
    return false;
  }
  auto coerced = coerce_to_number(v);
  if (!coerced) {
    error_out = Value::error(coerced.error());
    return false;
  }
  out = coerced.value();
  return true;
}

bool bool_from_value(const Value& v, bool& out, Value& error_out) {
  if (v.is_error()) {
    error_out = v;
    return false;
  }
  auto coerced = coerce_to_bool(v);
  if (!coerced) {
    error_out = Value::error(coerced.error());
    return false;
  }
  out = coerced.value();
  return true;
}

bool text_from_value(const Value& v, std::string& out, Value& error_out) {
  if (v.is_error()) {
    error_out = v;
    return false;
  }
  auto coerced = coerce_to_text(v);
  if (!coerced) {
    error_out = Value::error(coerced.error());
    return false;
  }
  out = std::move(coerced.value());
  return true;
}

bool eval_number_arg(const parser::AstNode& node, Arena& arena, const FunctionRegistry& registry,
                     const EvalContext& ctx, double& out, Value& error_out) {
  return number_from_value(eval_node(node, arena, registry, ctx), out, error_out);
}

bool eval_bool_arg(const parser::AstNode& node, Arena& arena, const FunctionRegistry& registry, const EvalContext& ctx,
                   bool& out, Value& error_out) {
  return bool_from_value(eval_node(node, arena, registry, ctx), out, error_out);
}

bool eval_text_arg(const parser::AstNode& node, Arena& arena, const FunctionRegistry& registry, const EvalContext& ctx,
                   std::string& out, Value& error_out) {
  return text_from_value(eval_node(node, arena, registry, ctx), out, error_out);
}

bool eval_truncated_number_arg(const parser::AstNode& node, Arena& arena, const FunctionRegistry& registry,
                               const EvalContext& ctx, double& out, Value& error_out) {
  double n = 0.0;
  if (!eval_number_arg(node, arena, registry, ctx, n, error_out)) {
    return false;
  }
  out = std::trunc(n);
  return true;
}

Value refuse_booleans(const Value& v, Arena& arena) {
  if (!v.is_array()) {
    return atp_array_element(v);
  }
  const ArrayValue& array = *v.as_array();
  const Value* end = array.cells + static_cast<std::size_t>(array.rows) * array.cols;
  if (std::none_of(array.cells, end, [](const Value& cell) { return cell.is_boolean(); })) {
    return v;
  }
  return map_array_with(array, &atp_array_element, arena);
}

void eval_scalar_call_args(const parser::AstNode& call, std::uint32_t min_arity, std::uint32_t max_arity,
                           std::uint32_t logical_args, Arena& arena, const FunctionRegistry& registry,
                           const EvalContext& ctx, std::vector<Value>& out,
                           std::optional<ErrorOriginSnapshot>& first_error_origin) {
  const LazyEntry* entry = find_lazy_entry(strip_future_prefix(call.as_call_name()));
  const ParamSet atp_params = entry != nullptr ? entry->atp_params : ParamSet::kNone;
  const std::uint32_t evaluated =
      atp_params != ParamSet::kNone ? atp_evaluated_arity(call, min_arity, max_arity) : call.as_call_arity();
  out.clear();
  out.reserve(evaluated);
  first_error_origin.reset();
  for (std::uint32_t i = 0; i < evaluated; ++i) {
    Value v = eval_node(call.as_call_arg(i), arena, registry, ctx);
    if (!v.is_error() && param_in_set(atp_params, i)) {
      const bool logical = ((logical_args >> i) & 1U) != 0U;
      const Value atp = atp_arg_error(call.as_call_arg(i), v, atp_slot_required(i, min_arity), logical);
      if (atp.is_error()) {
        v = atp;
      } else if (!logical) {
        v = refuse_booleans(v, arena);
      }
    }
    if (v.is_error() && !first_error_origin.has_value()) {
      first_error_origin = snapshot_error_origin();
    }
    out.push_back(v);
  }
  if (first_error_origin.has_value()) {
    forget_error_origin();
  }
}

const Value* reported_error_arg(const Value* args, std::uint32_t arity, bool last_first) {
  const Value* found = nullptr;
  for (std::uint32_t i = 0; i < arity; ++i) {
    if (args[i].is_error()) {
      found = &args[i];
      if (!last_first) {
        break;
      }
    }
  }
  return found;
}

Value report_error_arg(const Value& result, const Value* args, std::uint32_t arity, bool last_first) {
  const Value* reported = reported_error_arg(args, arity, last_first);
  if (!result.is_error()) {
    return reported != nullptr ? *reported : result;
  }
  // An impl that noted no failure of its own returned the reported argument's error; the argument keeps its handle.
  const bool carried = reported != nullptr && reported->error_handle() != 0U &&
                       reported->as_error() == result.as_error() && error_origin() != ErrorOrigin::kMeasured;
  return carried ? *reported : result;
}

void restore_reported_origin(const Value& result, const Value* args, std::uint32_t arity, bool last_first,
                             const std::optional<ErrorOriginSnapshot>& reported_origin) {
  if (!reported_origin.has_value() || !result.is_error() || error_origin() != ErrorOrigin::kNone) {
    return;
  }
  const Value* reported = reported_error_arg(args, arity, last_first);
  if (reported != nullptr && reported->as_error() == result.as_error()) {
    restore_error_origin(*reported_origin);
  }
}

namespace {

// The rows x cols of a lifting argument, or false for one that does not lift.
bool lift_dims(const Value& arg, std::uint32_t* rows, std::uint32_t* cols) {
  if (arg.is_array()) {
    *rows = arg.as_array()->rows;
    *cols = arg.as_array()->cols;
    return true;
  }
  if (arg.is_ref() && arg.ref_form() == RefForm::kGrid) {
    const RefView view = arg.as_ref();
    *rows = view.rows;
    *cols = view.cols;
    return true;
  }
  return false;
}

// Element (r, c) of the lifting argument `arg` (rows x cols), a size-1 axis
// stretching; false when it has no such element.
bool lift_element(const Value& arg, std::uint32_t rows, std::uint32_t cols, std::uint32_t r, std::uint32_t c,
                  Arena& arena, Value* out) {
  const std::uint32_t rr = rows == 1U ? 0U : r;
  const std::uint32_t cc = cols == 1U ? 0U : c;
  if (rr >= rows || cc >= cols) {
    return false;
  }
  const std::size_t idx = static_cast<std::size_t>(rr) * cols + cc;
  if (arg.is_array()) {
    *out = lifted_cell_value(arg.as_array()->cells[idx]);
    return true;
  }
  *out = grid_element(arg.as_ref(), idx, arena);
  return true;
}

}  // namespace

bool lift_extent(const Value* args, std::uint32_t arity, const AreaEnds* ends, std::uint32_t* rows,
                 std::uint32_t* cols) {
  bool lifts = false;
  *rows = 1U;
  *cols = 1U;
  for (std::uint32_t i = 0; i < arity; ++i) {
    std::uint32_t r = 0;
    std::uint32_t c = 0;
    if ((ends == nullptr || !ends[i].active) && lift_dims(args[i], &r, &c)) {
      *rows = std::max(*rows, r);
      *cols = std::max(*cols, c);
      lifts = true;
    }
  }
  return lifts;
}

Value lifted_position_value(const Value& result) {
  return result.is_array() ? result.as_array()->cells[0] : result;
}

void lift_positions(const Value* args, std::uint32_t arity, const AreaEnds* ends, std::uint32_t rows,
                    std::uint32_t cols, Arena& arena, LiftedCellFn cell, const void* state, Value* out,
                    const std::uint8_t* errors_pass, const std::optional<Value>* pads) {
  note_element_lift();
  std::vector<Value> cell_args(arity, Value::blank());
  std::size_t k = 0;
  for (std::uint32_t r = 0; r < rows; ++r) {
    for (std::uint32_t c = 0; c < cols; ++c, ++k) {
      bool missing = false;
      for (std::uint32_t i = 0; i < arity && !missing; ++i) {
        std::uint32_t ar = 0;
        std::uint32_t ac = 0;
        if (ends != nullptr && ends[i].active) {
          cell_args[i] = k == 0U ? Value::error(ErrorCode::Value) : (k == 1U ? ends[i].first : ends[i].last);
        } else if (lift_dims(args[i], &ar, &ac)) {
          missing = !lift_element(args[i], ar, ac, r, c, arena, &cell_args[i]);
          if (missing && pads != nullptr && pads[i].has_value()) {
            cell_args[i] = *pads[i];
            missing = false;
          }
        } else {
          cell_args[i] = args[i];
        }
      }
      if (missing) {
        out[k] = Value::error(ErrorCode::NA);
        continue;
      }
      const Value* error = nullptr;
      for (std::uint32_t i = 0; i < arity && error == nullptr; ++i) {
        if (cell_args[i].is_error() && (errors_pass == nullptr || errors_pass[i] == 0U)) {
          error = &cell_args[i];
        }
      }
      out[k] = error != nullptr ? *error : lifted_position_value(cell(cell_args.data(), arity, state));
    }
  }
}

Value lift_over_array_args(const Value* args, std::uint32_t arity, Arena& arena, LiftedCellFn cell, const void* state,
                           const AreaEnds* ends, const std::optional<Value>* pads) {
  std::uint32_t rows = 1U;
  std::uint32_t cols = 1U;
  if (!lift_extent(args, arity, ends, &rows, &cols)) {
    const bool masked = ends != nullptr && std::any_of(ends, ends + arity, [](const AreaEnds& e) { return e.active; });
    return masked ? Value::error(ErrorCode::Value) : cell(args, arity, state);
  }
  return build_derived_array_value(rows, cols, arena, [&](Value* cells) {
    lift_positions(args, arity, ends, rows, cols, arena, cell, state, cells, nullptr, pads);
  });
}

}  // namespace eval
}  // namespace formulon
