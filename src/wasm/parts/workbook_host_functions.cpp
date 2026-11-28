// Synchronous host functions. The JS facade owns each bridge and the C
// registration holds only a WeakRef to the facade's holder.

#include <emscripten/em_js.h>

#include "wasm/parts/workbook.h"

#ifdef __EMSCRIPTEN_PTHREADS__
#include <pthread.h>
#endif

#include <cstddef>
#include <cstdint>
#include <deque>
#include <memory>
#include <string>
#include <utility>
#include <vector>

#include "eval/host_functions.h"
#include "wasm/parts/embind_common.h"

// FORMULON-ALLOW: JS catch must contain bridge and release errors before they
// can unwind through engine frames built without C++ exceptions.
// clang-format off
EM_JS(emscripten::EM_VAL, fm_wasm_host_scope_enter, (), {
  var key = Symbol.for('formulon.hostFunctionCallbackActive');
  var errors = Module[Symbol.for('formulon.argumentErrors')];
  var saved = [globalThis[key], errors && errors.pending, errors && errors.thrown];
  globalThis[key] = true;
  if (errors) {
    errors.pending = undefined;
    errors.thrown = undefined;
  }
  return Emval.toHandle(saved);
});

EM_JS(void, fm_wasm_host_scope_leave, (emscripten::EM_VAL saved_handle), {
  var saved = Emval.toValue(saved_handle);
  globalThis[Symbol.for('formulon.hostFunctionCallbackActive')] = saved[0];
  var errors = Module[Symbol.for('formulon.argumentErrors')];
  if (errors) {
    errors.pending = saved[1];
    errors.thrown = saved[2];
  }
});

EM_JS(emscripten::EM_VAL, fm_wasm_invoke_host_bridge,
      (emscripten::EM_VAL weak_handle, emscripten::EM_VAL args_handle), {
  try {
    var holder = Emval.toValue(weak_handle).deref();
    if (holder === undefined) return Emval.toHandle(undefined);
    var result = Reflect.apply(holder.bridge, undefined, Emval.toValue(args_handle));
    return Emval.toHandle([result, null]);
  } catch (e) {
    var message;
    try {
      message = typeof e === 'string' ? e : e == null ? undefined : e.message;
    } catch (ignored) {
      message = undefined;
    }
    return Emval.toHandle([undefined,
      typeof message === 'string' && message ? message : 'host function callback failed']);
  }
});

EM_JS(void, fm_wasm_release_host_holder, (emscripten::EM_VAL weak_handle), {
  try {
    var holder = Emval.toValue(weak_handle).deref();
    if (holder !== undefined) holder.release();
  } catch (ignored) {}
});
// clang-format on

EM_JS_DEPS(fm_wasm_host_bridge_deps, "$Emval");

namespace formulon {
namespace wasm {
namespace parts {
namespace {

using emscripten::val;

thread_local bool host_callback_active = false;

// The ordinary val readers report to the current pre-JS operation. Keep
// callback conversion failures local so they cannot abort the workbook call.
class HostCallbackScope {
 public:
  HostCallbackScope() : previous_(host_callback_active), saved_(val::take_ownership(fm_wasm_host_scope_enter())) {
    host_callback_active = true;
  }
  ~HostCallbackScope() {
    fm_wasm_host_scope_leave(saved_.as_handle());
    host_callback_active = previous_;
  }
  HostCallbackScope(const HostCallbackScope&) = delete;
  HostCallbackScope& operator=(const HostCallbackScope&) = delete;

 private:
  bool previous_;
  val saved_;
};

struct HostRegistration {
  HostRegistration(fm_workbook_t* book, val weak) : workbook(book), weak_holder(std::move(weak)) {}

  ~HostRegistration() {
    const HostCallbackScope scope;
    fm_wasm_release_host_holder(weak_holder.as_handle());
  }

  // The C handle survives moves of the embind wrapper.
  fm_workbook_t* workbook;
  val weak_holder;
#ifdef __EMSCRIPTEN_PTHREADS__
  pthread_t owner_thread = pthread_self();
#endif
};

void release_host_registration(void* data) {
  delete static_cast<HostRegistration*>(data);
}

fm_status_t fail_host_call(fm_host_call_t* call, const char* message,
                           fm_status_t status = FM_STATUS_BINDING_CALLBACK_EXCEPTION) {
  const char* fallback = "host function callback failed";
  if (fm_host_call_set_error_message(call, message != nullptr ? message : fallback) != FM_STATUS_OK) {
    (void)fm_host_call_set_error_message(call, fallback);
  }
  return status;
}

fm_status_t result_status(fm_host_call_t* call, fm_status_t status) {
  if (status == FM_STATUS_OK) {
    return status;
  }
  const char* message = fm_get_last_error_message();
  const std::string diagnostic = message != nullptr ? message : "";
  return fail_host_call(call, diagnostic.c_str(), status);
}

template <typename Read>
fm_status_t read_matrix(std::uint32_t rows, std::uint32_t columns, std::size_t count, Read read, val& out) {
  if (static_cast<std::uint64_t>(rows) * columns != count) {
    return FM_STATUS_INTERNAL_ERROR;
  }
  out = val::array();
  std::size_t index = 0;
  for (std::uint32_t r = 0; r < rows; ++r) {
    val row = val::array();
    for (std::uint32_t c = 0; c < columns; ++c, ++index) {
      fm_value_t value{};
      if (const fm_status_t status = read(index, &value); status != FM_STATUS_OK) {
        return status;
      }
      row.set(c, value_to_val(value));
    }
    out.set(r, row);
  }
  return FM_STATUS_OK;
}

fm_status_t read_reference(fm_host_call_t* call, std::size_t arg_index, val& out) {
  std::size_t count = 0;
  if (const fm_status_t status = fm_host_call_get_arg_area_count(call, arg_index, &count); status != FM_STATUS_OK) {
    return status;
  }
  val areas = val::array();
  for (std::size_t i = 0; i < count; ++i) {
    auto area = FM_STRUCT_INIT(fm_host_area_info_t);
    if (const fm_status_t status = fm_host_call_get_arg_area_at(call, arg_index, i, &area); status != FM_STATUS_OK) {
      return status;
    }
    std::size_t value_count = 0;
    if (const fm_status_t status = fm_host_call_get_arg_area_value_count(call, arg_index, i, &value_count);
        status != FM_STATUS_OK) {
      return status;
    }
    val values = val::undefined();
    const fm_status_t status = read_matrix(
        area.rows, area.columns, value_count,
        [call, arg_index, i](std::size_t j, fm_value_t* value) {
          return fm_host_call_get_arg_area_value_at(call, arg_index, i, j, value);
        },
        values);
    if (status != FM_STATUS_OK) {
      return status;
    }
    val range = val::object();
    range.set("sheet", area.range.sheet_index);
    range.set("rect", cell_rect_to_val(area.range.rect));
    val item = val::object();
    item.set("range", range);
    js_set_cstr(item, "sheetName", area.sheet_name);
    item.set("values", values);
    areas.set(static_cast<std::uint32_t>(i), item);
  }
  out = val::object();
  out.set("areas", areas);
  return FM_STATUS_OK;
}

fm_status_t read_argument(fm_host_call_t* call, std::size_t index, val& out) {
  std::int32_t kind = 0;
  if (const fm_status_t status = fm_host_call_get_arg_kind(call, index, &kind); status != FM_STATUS_OK) {
    return status;
  }
  switch (kind) {
    case FM_HOST_ARG_KIND_OMITTED:
      return FM_STATUS_OK;
    case FM_HOST_ARG_KIND_VALUE: {
      fm_value_t value{};
      const fm_status_t status = fm_host_call_get_arg_value_at(call, index, 0U, &value);
      if (status == FM_STATUS_OK) {
        out = value_to_val(value);
      }
      return status;
    }
    case FM_HOST_ARG_KIND_ARRAY: {
      std::uint32_t rows = 0;
      std::uint32_t columns = 0;
      std::size_t count = 0;
      if (const fm_status_t status = fm_host_call_get_arg_dimensions(call, index, &rows, &columns);
          status != FM_STATUS_OK) {
        return status;
      }
      if (const fm_status_t status = fm_host_call_get_arg_value_count(call, index, &count); status != FM_STATUS_OK) {
        return status;
      }
      return read_matrix(
          rows, columns, count,
          [call, index](std::size_t i, fm_value_t* value) {
            return fm_host_call_get_arg_value_at(call, index, i, value);
          },
          out);
    }
    case FM_HOST_ARG_KIND_REFERENCE:
      return read_reference(call, index, out);
    default:
      return FM_STATUS_INTERNAL_ERROR;
  }
}

fm_status_t read_call(fm_host_call_t* call, const HostRegistration& registration, val& out) {
  auto info = FM_STRUCT_INIT(fm_host_caller_info_t);
  std::int32_t present = 0;
  if (const fm_status_t status = fm_host_call_get_caller(call, &present, &info); status != FM_STATUS_OK) {
    return status;
  }
  std::int32_t date1904 = 0;
  // This C getter reads the flag directly without entering calculation.
  if (const fm_status_t status = fm_workbook_get_date1904(registration.workbook, &date1904); status != FM_STATUS_OK) {
    return status;
  }
  val caller = val::null();
  if (present != 0) {
    val cell = val::object();
    cell.set("row", info.cell.row);
    cell.set("col", info.cell.col);
    caller = val::object();
    caller.set("sheetIndex", info.sheet_index);
    caller.set("cell", cell);
  }
  val context = val::object();
  context.set("caller", caller);
  context.set("date1904", date1904 != 0);
  out.set(0U, context);
  std::size_t count = 0;
  if (const fm_status_t status = fm_host_call_get_arg_count(call, &count); status != FM_STATUS_OK) {
    return status;
  }
  for (std::size_t i = 0; i < count; ++i) {
    val arg = val::undefined();
    if (const fm_status_t status = read_argument(call, i, arg); status != FM_STATUS_OK) {
      return status;
    }
    out.set(static_cast<std::uint32_t>(i + 1U), arg);
  }
  return FM_STATUS_OK;
}

// @limit: engine
constexpr std::uint64_t kMaxHostResultElements = 1ULL << 24U;

fm_status_t write_result(fm_host_call_t* call, const val& result) {
  JsNarrowNumericReader reader("host function callback");
  const bool is_array = reader.is_array(result, "result");
  if (!reader.ok()) {
    return fail_host_call(call, reader.message().c_str());
  }
  if (!is_array) {
    fm_value_t value{};
    std::string text;
    if (!val_to_value(result, &value, text)) {
      return fail_host_call(call, "host function callback returned an invalid value");
    }
    return result_status(call, fm_host_call_set_result_value(call, &value));
  }

  const std::uint32_t rows = reader.length(result, "result");
  std::uint32_t columns = 0;
  if (rows != 0U) {
    const val first = reader.array_element(result, 0U, "result row");
    if (!reader.require_array(first, "result row")) {
      return fail_host_call(call, reader.message().c_str());
    }
    columns = reader.length(first, "result row");
  }
  if (!reader.ok()) {
    return fail_host_call(call, reader.message().c_str());
  }
  if (rows > kWholeSheetRect.last_row + 1U || columns > kWholeSheetRect.last_col + 1U) {
    return fail_host_call(call, "host function callback array exceeds the grid", FM_STATUS_INVALID_ARGUMENT);
  }
  const std::uint64_t count = static_cast<std::uint64_t>(rows) * columns;
  if (count > kMaxHostResultElements) {
    return fail_host_call(call, "host function callback array is too large", FM_STATUS_SECURITY_RESOURCE_LIMIT);
  }

  std::vector<fm_value_t> values(static_cast<std::size_t>(count));
  std::deque<std::string> texts;
  std::size_t index = 0;
  for (std::uint32_t r = 0; r < rows; ++r) {
    const val row = reader.array_element(result, r, "result row");
    if (!reader.require_array(row, "result row") || reader.length(row, "result row") != columns || !reader.ok()) {
      return fail_host_call(call, "host function callback array must be rectangular");
    }
    for (std::uint32_t c = 0; c < columns; ++c, ++index) {
      const val cell = reader.array_element(row, c, "result cell");
      std::string text;
      if (!reader.ok() || !val_to_value(cell, &values[index], text)) {
        return fail_host_call(call, "host function callback array contains an invalid value");
      }
      if (values[index].kind == FM_VALUE_KIND_TEXT) {
        texts.push_back(std::move(text));
        values[index].u.text = texts.back().c_str();
      }
    }
  }
  return result_status(call,
                       fm_host_call_set_result_array(call, rows, columns, values.empty() ? nullptr : values.data()));
}

fm_status_t invoke_host_function(fm_host_call_t* call, void* data) {
  const auto& registration = *static_cast<const HostRegistration*>(data);
#ifdef __EMSCRIPTEN_PTHREADS__
  // The scheduler keeps thread-affine cells on the caller. Check ownership
  // before accessing the JS handle even if a future path misses that rule.
  if (pthread_equal(registration.owner_thread, pthread_self()) == 0) {
    return fail_host_call(call, "host function callback cannot run off its owning thread");
  }
#endif
  const HostCallbackScope scope;
  val args = val::array();
  if (const fm_status_t status = read_call(call, registration, args); status != FM_STATUS_OK) {
    return result_status(call, status);
  }
  const val outcome =
      val::take_ownership(fm_wasm_invoke_host_bridge(registration.weak_holder.as_handle(), args.as_handle()));
  if (outcome.isUndefined()) {
    // An unreachable facade has no callback to invoke.
    return fail_host_call(call, "host function callback is no longer available");
  }
  const val error = outcome[1U];
  if (!error.isNull()) {
    return fail_host_call(call, error.as<std::string>().c_str());
  }
  return write_result(call, outcome[0U]);
}

val host_function_to_val(const fm_host_function_info_t& info) {
  val out = val::object();
  js_set_cstr(out, "name", info.name);
  js_set_cstr_or_null(out, "description", info.description);
  val params = val::array();
  for (std::uint32_t i = 0; i < info.params_count; ++i) {
    const fm_host_param_t& param = info.params[i];
    val item = val::object();
    js_set_cstr(item, "name", param.name);
    js_set_cstr_or_null(item, "description", param.description);
    item.set("kind", param.kind);
    item.set("optional", param.optional != 0);
    params.set(i, item);
  }
  out.set("params", params);
  out.set("repeatingCount", info.repeating_count);
  out.set("minArity", info.min_arity);
  out.set("maxArity", info.max_arity);
  out.set("recalcAlways", info.recalc_always != 0);
  return out;
}

struct ParamStrings {
  std::string name;
  std::string description;
};

}  // namespace

bool host_function_callback_active() {
  return host_callback_active;
}

val JsWorkbook::addHostFunction(val input, val weak_holder) {
  auto registration = std::make_unique<HostRegistration>(handle_, std::move(weak_holder));
  if (handle_ == nullptr) {
    record_invalid_handle();
    return val::undefined();
  }
  JsNarrowNumericReader reader("Workbook.addHostFunction");
  if (!reader.require_object(input, "input")) {
    return val::undefined();
  }
  auto spec = FM_STRUCT_INIT(fm_host_function_spec_t);
  const std::string name = reader.required_string(input, "name", "input.name");
  std::string description;
  spec.name = name.c_str();
  spec.description = reader.optional_string(input, "description", description, "input.description");
  spec.repeating_count = reader.u32(input, "repeatingCount", 0U, "input.repeatingCount");
  spec.recalc_always =
      reader.boolean(input, "recalcAlways", false, "input.recalcAlways") ? FM_TRISTATE_TRUE : FM_TRISTATE_FALSE;
  const val params = reader.value(input, "params", "input.params");
  if (!reader.require_array(params, "input.params")) {
    return val::undefined();
  }
  spec.params_count = reader.length(params, "input.params");
  if (!reader.ok()) {
    return val::undefined();
  }
  // Bounds the allocations below; C repeats the check on the record.
  if (spec.params_count > formulon::eval::kMaxHostFunctionParams) {
    record_binding_failure(FM_STATUS_INVALID_ARGUMENT, "Workbook.addHostFunction input.params has too many entries");
    return val::undefined();
  }
  std::vector<ParamStrings> strings(spec.params_count);
  std::vector<fm_host_param_t> descriptors(spec.params_count);
  for (std::uint32_t i = 0; i < spec.params_count; ++i) {
    const val param = reader.array_element(params, i, "input.params");
    if (!reader.require_object(param, "parameter descriptor")) {
      return val::undefined();
    }
    ParamStrings& storage = strings[i];
    storage.name = reader.required_string(param, "name", "parameter name");
    auto& descriptor = descriptors[i];
    descriptor.name = storage.name.c_str();
    descriptor.description = reader.optional_string(param, "description", storage.description, "parameter description");
    const val kind = reader.value(param, "kind", "parameter kind");
    if (!js_value_present(kind)) {
      reader.fail_required("parameter kind");
    }
    descriptor.kind = reader.i32_value(kind, FM_HOST_PARAM_KIND_VALUE, "parameter kind");
    const val optional = reader.value(param, "optional", "parameter optional");
    if (!js_value_present(optional)) {
      reader.fail_required("parameter optional");
    }
    descriptor.optional = reader.boolean_value(optional, false, "parameter optional") ? 1 : 0;
    if (!reader.ok()) {
      return val::undefined();
    }
  }
  spec.params = descriptors.empty() ? nullptr : descriptors.data();
  spec.thread_safe = FM_TRISTATE_FALSE;
  spec.callback = invoke_host_function;
  spec.user_data = registration.get();
  spec.free_user_data = release_host_registration;
  const char* registered_name = nullptr;
  if (!succeeded(fm_workbook_add_host_function(handle_, &spec, &registered_name))) {
    return val::undefined();
  }
  // Failed adds use the same destructor locally. On success the C table
  // takes ownership and calls free_user_data when the registration ends.
  (void)registration.release();
  return val(string_from_cstr(registered_name));
}

void JsWorkbook::removeHostFunction(val name) {
  if (handle_ == nullptr) {
    record_invalid_handle();
    return;
  }
  if (!name.isString()) {
    record_type_error("Workbook.removeHostFunction name must be a string");
    return;
  }
  JsNarrowNumericReader reader("Workbook.removeHostFunction");
  const std::string text = reader.string_value(name, "name");
  if (reader.ok()) {
    succeeded(fm_workbook_remove_host_function(handle_, text.c_str()));
  }
}

void JsWorkbook::clearHostFunctions() {
  succeeded(handle_ != nullptr ? fm_workbook_clear_host_functions(handle_) : kBindingInvalidHandle);
}

val JsWorkbook::getHostFunction(val name) const {
  if (handle_ == nullptr) {
    record_invalid_handle();
    return val::undefined();
  }
  if (!name.isString()) {
    record_type_error("Workbook.getHostFunction name must be a string");
    return val::undefined();
  }
  JsNarrowNumericReader reader("Workbook.getHostFunction");
  const std::string text = reader.string_value(name, "name");
  if (!reader.ok()) {
    return val::undefined();
  }
  auto info = FM_STRUCT_INIT(fm_host_function_info_t);
  std::int32_t present = 0;
  if (!succeeded(fm_workbook_get_host_function(handle_, text.c_str(), &present, &info))) {
    return val::undefined();
  }
  return present != 0 ? host_function_to_val(info) : val::null();
}

val JsWorkbook::listHostFunctions() const {
  if (handle_ == nullptr) {
    record_invalid_handle();
    return val::undefined();
  }
  std::size_t count = 0;
  if (!succeeded(fm_workbook_get_host_function_count(handle_, &count))) {
    return val::undefined();
  }
  val out = val::array();
  for (std::size_t i = 0; i < count; ++i) {
    auto info = FM_STRUCT_INIT(fm_host_function_info_t);
    if (!succeeded(fm_workbook_get_host_function_at(handle_, i, &info))) {
      return val::undefined();
    }
    out.set(static_cast<std::uint32_t>(i), host_function_to_val(info));
  }
  return out;
}

}  // namespace parts
}  // namespace wasm
}  // namespace formulon
