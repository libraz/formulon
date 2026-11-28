// @size-budget: 6 KB
//
// Host function invocation: result validation and the VALUE-parameter
// broadcast. See `eval/host_call.h`.

#include "eval/host_call.h"

#include <algorithm>
#include <cassert>
#include <cmath>
#include <cstddef>
#include <cstdint>
#include <iterator>
#include <optional>
#include <string>
#include <vector>

#include "eval/array_alloc.h"
#include "eval/coerce.h"
#include "eval/host_functions.h"
#include "eval/recalc_reentry.h"
#include "eval/tree_walker/broadcast.h"
#include "picture_table.h"
#include "utils/a1_ref.h"
#include "utils/arena.h"
#include "utils/utf8_length.h"

namespace formulon {
namespace eval {
namespace {

thread_local const HostEvalScope* g_host_eval_scope = nullptr;

Error invalid_result(const char* message) {
  return make_error(FormulonErrorCode::kInvalidArgument, message, "context=host_call_result");
}

// Text bytes of the text elements, reserved up front so stored views never move.
std::size_t text_bytes(const Value* values, std::size_t count) {
  std::size_t bytes = 0;
  for (std::size_t i = 0; i < count; ++i) {
    bytes += values[i].is_text() ? values[i].as_text().size() : 0U;
  }
  return bytes;
}

// The arguments of one call being shaped, and what the calls reported.
struct Invocation {
  const HostFunctionSpec& spec;
  const std::vector<HostArg>& args;
  const std::optional<HostCaller>& caller;
  const PictureTable* pictures;
  Arena& arena;
  HostCallResult& out;
};

// Runs the callback once; a lifted call keeps the top-left of an array result.
Value invoke(const Invocation& in, bool lifted) {
  HostCall call(in.args.data(), static_cast<std::uint32_t>(in.args.size()), in.caller, in.pictures);
  HostCallOutcome outcome = HostCallOutcome::kFailed;
  {
    detail::HostCallbackScope scope;
    outcome = in.spec.callback(call, in.spec.user_data);
  }
  ++in.out.calls;
  if (outcome != HostCallOutcome::kOk || !call.has_result()) {
    if (in.out.failures++ == 0U) {
      in.out.first_failure_message = call.error_message();
    }
    return Value::error(ErrorCode::Value);
  }
  const std::vector<Value>& cells = call.result_cells();
  if (!call.result_is_array()) {
    return adopt_text_into(in.arena, cells.front());
  }
  if (cells.empty()) {
    return Value::error(ErrorCode::Calc);
  }
  if (lifted) {
    return adopt_text_into(in.arena, cells.front());
  }
  Value* buffer = nullptr;
  const ArrayValue* array =
      allocate_array_value(call.result_rows(), call.result_cols(), in.arena, buffer, kMaxHostResultElements);
  if (array == nullptr) {
    return Value::error(ErrorCode::Num);
  }
  for (std::size_t i = 0; i < cells.size(); ++i) {
    buffer[i] = adopt_text_into(in.arena, cells[i]);
  }
  return Value::array(array);
}

// The row-major values of an ARRAY / VALUE argument; a whole column / row is its populated head.
ArrayView shaped_view(const Shaped& shaped) {
  if (shaped.tail_array != nullptr) {
    const TailArray& t = *shaped.tail_array;
    return t.axis == TailAxis::kRows ? ArrayView{t.head, t.cols, t.cells} : ArrayView{t.rows, t.head, t.cells};
  }
  if (shaped.value.is_array()) {
    return {shaped.value.as_array_rows(), shaped.value.as_array_cols(), shaped.value.as_array_cells()};
  }
  return {1U, 1U, &shaped.value};
}

// A lifted VALUE argument. `extent` is the shape it contributes to the result
// (a whole column / row its populated head); `view` reads positions, where a
// whole column / row past its head reads its tail, as built-in lifting does.
struct LiftedArg {
  std::uint32_t index;
  ArrayView extent;
  ArrayView view;
};

// Each UTF-16 unit takes at least one byte and each UTF-8 sequence of at most
// four bytes yields at least one unit, so only the band between is walked.
bool within_text_cap(std::string_view text) {
  if (text.size() <= kExcelTextCapUnits) {
    return true;
  }
  const std::uint64_t units = text.size() > 4U * kExcelTextCapUnits ? (text.size() + 3U) / 4U : utf16_units_in(text);
  return units <= kExcelTextCapUnits;
}

}  // namespace

HostCall::HostCall(const HostArg* args, std::uint32_t arg_count, std::optional<HostCaller> caller,
                   const PictureTable* pictures) noexcept
    : args_(args), arg_count_(arg_count), caller_(caller), pictures_(pictures) {}

Expected<void, Error> HostCall::check_element(const Value& value) const {
  switch (value.kind()) {
    case ValueKind::Blank:
    case ValueKind::Bool:
      return Expected<void, Error>::Ok();
    case ValueKind::Number:
      if (!std::isfinite(value.as_number())) {
        return invalid_result("result number is not finite");
      }
      return Expected<void, Error>::Ok();
    case ValueKind::Text:
      if (!within_text_cap(value.as_text())) {
        return invalid_result("result text is longer than 32767 UTF-16 units");
      }
      return Expected<void, Error>::Ok();
    case ValueKind::Error:
      if (static_cast<std::size_t>(value.as_error()) >= std::size(kErrorTable)) {
        return invalid_result("result error code is unknown");
      }
      return Expected<void, Error>::Ok();
    case ValueKind::Picture:
      if (pictures_ == nullptr || pictures_->entry(value.as_picture().picture_id) == nullptr) {
        return invalid_result("result picture is not in the workbook");
      }
      return Expected<void, Error>::Ok();
    case ValueKind::Array:
    case ValueKind::Ref:
    case ValueKind::Lambda:
      break;
  }
  return invalid_result("result element is an array, a reference or a LAMBDA");
}

Value HostCall::store_element(const Value& value) {
  switch (value.kind()) {
    case ValueKind::Blank:
      return Value::blank();
    case ValueKind::Number:
      // A negative zero is stored as zero.
      return value.as_number() == 0.0 ? Value::number(0.0) : value;
    case ValueKind::Text: {
      const std::size_t offset = result_text_.size();
      result_text_.append(value.as_text());
      return Value::text(std::string_view(result_text_).substr(offset, value.as_text().size()));
    }
    case ValueKind::Picture: {
      const std::uint32_t id = value.as_picture().picture_id;
      return Value::picture(PicturePayload{id, pictures_->entry(id)->media_id}, value.picture_origin());
    }
    default:
      return value;
  }
}

Expected<void, Error> HostCall::check_result_shape(std::uint32_t rows, std::uint32_t cols) const {
  if (has_result_) {
    return make_error(FormulonErrorCode::kPreconditionFailed, "call already has a result", "context=host_call_result");
  }
  if (rows > a1::kMaxRows || cols > a1::kMaxCols) {
    return make_error(FormulonErrorCode::kInvalidArgument, "rows or columns exceed the grid",
                      "rows=" + std::to_string(rows) + " columns=" + std::to_string(cols));
  }
  if (static_cast<std::uint64_t>(rows) * cols > kMaxHostResultElements) {
    return make_error(FormulonErrorCode::kSecurityResourceLimit, "result array has more than 2^24 elements",
                      "context=host_call_result");
  }
  return Expected<void, Error>::Ok();
}

Expected<void, Error> HostCall::set_result_value(const Value& value) {
  if (auto shape = check_result_shape(1U, 1U); !shape) {
    return shape.error();
  }
  if (auto checked = check_element(value); !checked) {
    return checked.error();
  }
  result_text_.reserve(text_bytes(&value, 1U));
  result_cells_.assign(1U, store_element(value));
  result_rows_ = 1U;
  result_cols_ = 1U;
  result_is_array_ = false;
  has_result_ = true;
  return Expected<void, Error>::Ok();
}

Expected<void, Error> HostCall::set_result_array(std::uint32_t rows, std::uint32_t cols, const Value* values) {
  if (auto shape = check_result_shape(rows, cols); !shape) {
    return shape.error();
  }
  const std::size_t count = static_cast<std::size_t>(rows) * cols;
  for (std::size_t i = 0; i < count; ++i) {
    if (auto checked = check_element(values[i]); !checked) {
      return checked.error();
    }
  }
  result_text_.reserve(text_bytes(values, count));
  result_cells_.clear();
  result_cells_.reserve(count);
  for (std::size_t i = 0; i < count; ++i) {
    // A blank element is a computed empty element: it spills as 0 and COUNTA counts it.
    result_cells_.push_back(values[i].is_blank() ? Value::blank(BlankGridProjection::kValueArrayZero)
                                                 : store_element(values[i]));
  }
  result_rows_ = rows;
  result_cols_ = cols;
  result_is_array_ = true;
  has_result_ = true;
  return Expected<void, Error>::Ok();
}

HostEvalScope::HostEvalScope(bool substitution) noexcept : substitution_(substitution), prev_(g_host_eval_scope) {
  g_host_eval_scope = this;
}

HostEvalScope::~HostEvalScope() {
  g_host_eval_scope = prev_;
}

const HostEvalScope* HostEvalScope::current() noexcept {
  return g_host_eval_scope;
}

HostCallResult call_host_function(const HostFunctionSpec& spec, const HostInput* inputs, std::uint32_t input_count,
                                  const std::optional<HostCaller>& caller, const PictureTable* pictures, Arena& arena) {
  HostCallResult out;
  const auto declared = static_cast<std::uint32_t>(spec.params.size());
  std::vector<HostArg> args(std::max(input_count, declared));
  std::vector<LiftedArg> lifted;
  // What an ARRAY argument with an empty populated head is passed as.
  const Value blank_cell = Value::blank();
  for (std::uint32_t i = 0; i < input_count; ++i) {
    const HostInput& input = inputs[i];
    const HostParamKind kind = spec.param_kind(i);
    HostArg& arg = args[i];
    if (input.kind == HostInputKind::kOmitted) {
      continue;
    }
    assert(input.kind != HostInputKind::kMultiArea || kind != HostParamKind::kReference);
    assert(input.kind != HostInputKind::kReference || kind == HostParamKind::kReference);
    if (input.kind == HostInputKind::kMultiArea) {
      out.value = Value::error(ErrorCode::Value);
      return out;
    }
    if (input.kind == HostInputKind::kReference) {
      arg.kind = HostArgKind::kReference;
      arg.areas = input.areas;
      arg.area_count = input.area_count;
      continue;
    }
    const Value& scalar = input.value.value;
    const bool is_scalar = input.value.tail_array == nullptr && !scalar.is_array();
    if (kind == HostParamKind::kReference || (is_scalar && scalar.is_lambda())) {
      out.value = kind == HostParamKind::kReference && scalar.is_error() ? scalar : Value::error(ErrorCode::Value);
      return out;
    }
    const ArrayView view = shaped_view(input.value);
    if (kind == HostParamKind::kValue && !is_scalar) {
      Value unused = Value::blank();
      lifted.push_back(LiftedArg{i, view, as_array_view(input.value, &unused)});
      continue;
    }
    arg.kind = kind == HostParamKind::kValue ? HostArgKind::kValue : HostArgKind::kArray;
    const bool empty = view.rows == 0U || view.cols == 0U;
    arg.rows = empty ? 1U : view.rows;
    arg.cols = empty ? 1U : view.cols;
    arg.values = empty ? &blank_cell : view.cells;
  }
  const Invocation invocation{spec, args, caller, pictures, arena, out};
  if (lifted.empty()) {
    out.value = invoke(invocation, /*lifted=*/false);
    return out;
  }
  std::uint32_t rows = 1U;
  std::uint32_t cols = 1U;
  bool any_populated = false;
  for (const LiftedArg& l : lifted) {
    // An empty head adds only its cross axis; past the head it supplies its tail.
    const bool populated = l.extent.rows != 0U && l.extent.cols != 0U;
    any_populated = any_populated || populated;
    widen_shape(ArrayView{std::max(l.extent.rows, 1U), std::max(l.extent.cols, 1U), nullptr}, &rows, &cols);
  }
  if (!any_populated) {
    out.value = Value::error(ErrorCode::Calc);
    return out;
  }
  Value* buffer = nullptr;
  const ArrayValue* array = allocate_derived_array_value(rows, cols, arena, buffer);
  if (array == nullptr) {
    out.value = Value::error(ErrorCode::Num);
    return out;
  }
  for (std::uint32_t r = 0; r < rows; ++r) {
    for (std::uint32_t c = 0; c < cols; ++c) {
      Value& slot = buffer[static_cast<std::size_t>(r) * cols + c];
      bool complete = true;
      for (const LiftedArg& l : lifted) {
        const Value* cell = broadcast_cell(l.view, r, c);
        if (cell == nullptr) {
          complete = false;
          break;
        }
        args[l.index] = HostArg{HostArgKind::kValue, 1U, 1U, cell, nullptr, 0U};
      }
      slot = complete ? invoke(invocation, /*lifted=*/true) : Value::error(ErrorCode::NA);
    }
  }
  out.value = Value::array(array);
  return out;
}

}  // namespace eval
}  // namespace formulon
