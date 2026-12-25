// Host-function registrations keep only a WeakRef to the facade's holder.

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

#include "c_api/binding_message.h"
#include "eval/host_functions.h"
#include "wasm/parts/embind_common.h"

// FORMULON-ALLOW: JS catches contain bridge, cancel and release errors before
// they can unwind through engine frames built without C++ exceptions. The
// createToken closure throws JS FormulonError values synchronously to its
// caller; no exception crosses a C++ frame.
// clang-format off
EM_JS(emscripten::EM_VAL, fm_wasm_host_scope_enter, (int32_t releasing), {
  var key = Symbol.for('formulon.hostFunctionCallbackActive');
  var errors = Module[Symbol.for('formulon.argumentErrors')];
  var saved = [globalThis[key], errors && errors.pending, errors && errors.thrown];
  globalThis[key] = releasing ? 'release' : true;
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

// FORMULON-ALLOW: JS carrier accessors can throw and must not unwind through C++.
EM_JS(int32_t, fm_wasm_check_host_holder, (emscripten::EM_VAL weak_handle, int32_t cancel_kind), {
  try {
    var weak = Emval.toValue(weak_handle);
    if (weak === null || weak === undefined || typeof weak.deref !== 'function') return 1;
    var holder = weak.deref();
    if (holder === undefined || holder === null || typeof holder.invoke !== 'function') return 1;
    var cancel = holder.cancel;
    if ((cancel !== null && typeof cancel !== 'function') ||
        (cancel_kind === 0 && cancel !== null) ||
        (cancel_kind === 1 && typeof cancel !== 'function')) return 2;
    if (typeof holder.release !== 'function') return 3;
    return 0;
  } catch (e) {
    var errors = Module[Symbol.for('formulon.argumentErrors')];
    if (errors && errors.depth && errors.pending === undefined) {
      errors.pending = { kind: 2, message: "", thrown: { value: e } };
    }
    return 1;
  }
});

EM_JS(emscripten::EM_VAL, fm_wasm_invoke_host_bridge,
      (emscripten::EM_VAL weak_handle, emscripten::EM_VAL args_handle, uintptr_t token_context_address,
       uintptr_t token_status_address, uintptr_t create_token_entry,
       uintptr_t token_message_entry, uintptr_t token_context_entry), {
  var active = false;
  try {
    var holder = Emval.toValue(weak_handle).deref();
    if (holder === undefined) return Emval.toHandle(undefined);
    var args = Emval.toValue(args_handle);
    var call = args[0];
    call.createToken = function() {
      if (!active) {
        var LateError = Module.FormulonError;
        if (typeof LateError !== 'function') throw new TypeError('FormulonError was not provided to the module factory');
        throw new LateError(9, 'host call token is no longer valid', '');
      }
      var token = getWasmTableEntry(create_token_entry)(token_context_address);
      var status = HEAP32[token_status_address >> 2];
      if (status !== 0) {
        var message = UTF8ToString(getWasmTableEntry(token_message_entry)(token_context_address));
        var context = UTF8ToString(getWasmTableEntry(token_context_entry)(token_context_address));
        var FormulonError = Module.FormulonError;
        if (typeof FormulonError !== 'function') throw new TypeError('FormulonError was not provided to the module factory');
        throw new FormulonError(status, message, context);
      }
      return token;
    };
    var invoke = holder.invoke;
    active = true;
    var result = Reflect.apply(invoke, undefined, args);
    active = false;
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
  } finally {
    active = false;
  }
});

EM_JS(void, fm_wasm_cancel_host_holder, (emscripten::EM_VAL weak_handle, double token), {
  try {
    var holder = Emval.toValue(weak_handle).deref();
    if (holder !== undefined && typeof holder.cancel === 'function') {
      Reflect.apply(holder.cancel, undefined, [token]);
    }
  } catch (ignored) {}
});

EM_JS(void, fm_wasm_release_host_holder, (emscripten::EM_VAL weak_handle), {
  try {
    var holder = Emval.toValue(weak_handle).deref();
    if (holder !== undefined) holder.release();
  } catch (ignored) {}
});
// clang-format on

EM_JS_DEPS(fm_wasm_host_bridge_deps, "$Emval,$getWasmTableEntry,$UTF8ToString");

namespace formulon {
namespace wasm {
namespace parts {
namespace {

using emscripten::val;

thread_local bool host_callback_active = false;
thread_local bool suppress_host_cancels = false;

// The ordinary val readers report to the current pre-JS operation. Keep
// callback conversion failures local so they cannot abort the workbook call.
class HostCallbackScope {
 public:
  explicit HostCallbackScope(bool releasing = false)
      : previous_(host_callback_active), saved_(val::take_ownership(fm_wasm_host_scope_enter(releasing ? 1 : 0))) {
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
    const HostCallbackScope scope(true);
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

struct HostTokenContext {
  fm_host_call_t* call = nullptr;
  std::uint64_t token = 0U;
  fm_status_t status = FM_STATUS_OK;
  bool created = false;
  std::string message;
  std::string context;
};

double host_create_token_thunk(std::uintptr_t address) {
  auto& context = *reinterpret_cast<HostTokenContext*>(address);
  context.status = fm_host_call_create_token(context.call, &context.token);
  if (context.status == FM_STATUS_OK) {
    context.created = true;
    return static_cast<double>(context.token);
  }
  const char* message = fm_get_last_error_message();
  const char* error_context = fm_get_last_error_context();
  context.message = message != nullptr ? message : "host call token creation failed";
  context.context = error_context != nullptr ? error_context : "";
  return 0.0;
}

std::uintptr_t host_token_message_thunk(std::uintptr_t address) {
  const auto& context = *reinterpret_cast<const HostTokenContext*>(address);
  return reinterpret_cast<std::uintptr_t>(context.message.c_str());
}

std::uintptr_t host_token_context_thunk(std::uintptr_t address) {
  const auto& context = *reinterpret_cast<const HostTokenContext*>(address);
  return reinterpret_cast<std::uintptr_t>(context.context.c_str());
}

struct CapturedStatus {
  fm_status_t status = FM_STATUS_OK;
  std::string message;
  std::string context;
};

fm_status_t fail_host_call(fm_host_call_t* call, const char* message,
                           fm_status_t status = FM_STATUS_BINDING_CALLBACK_EXCEPTION) {
  const char* fallback = "host function callback failed";
  if (fm_host_call_set_error_message(call, message != nullptr ? message : fallback) != FM_STATUS_OK) {
    (void)fm_host_call_set_error_message(call, fallback);
  }
  return status;
}

fm_status_t result_status(fm_host_call_t* call, fm_status_t status, CapturedStatus* captured = nullptr) {
  if (status == FM_STATUS_OK) {
    return status;
  }
  const char* message = fm_get_last_error_message();
  const std::string diagnostic = message != nullptr ? message : "";
  if (captured != nullptr) {
    const char* context = fm_get_last_error_context();
    captured->status = status;
    captured->message = diagnostic;
    captured->context = context != nullptr ? context : "";
  }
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
    val item = val::object();
    item.set("range", sheet_rect_to_val(area.range.sheet_index, area.range.rect));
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

struct HostResultStorage {
  bool is_array = false;
  fm_value_t scalar{};
  std::string text;
  std::uint32_t rows = 0U;
  std::uint32_t columns = 0U;
  std::vector<fm_value_t> values;
  std::deque<std::string> texts;

  const fm_value_t* array_data() const { return values.empty() ? nullptr : values.data(); }
};

// Reads `result` in the order binding_message.h states for host results, checking the whole shape before
// allocating for it. `diagnostic` receives the complete message. When `reader.ok()` is false the reader has
// already recorded its own failure (a throwing getter) and the caller records nothing.
fm_status_t read_host_result(const val& result, JsNarrowNumericReader& reader, const char* call, const char* field,
                             HostResultStorage& storage, std::string& diagnostic) {
  const auto refuse = [&](const char* constraint, fm_status_t status) {
    if (!reader.ok()) {
      diagnostic = reader.message();
      return FM_STATUS_BINDING_CALLBACK_EXCEPTION;
    }
    diagnostic = binding::argument_message(call, field, constraint);
    return status;
  };
  const auto type_error = [&](const char* constraint) {
    return refuse(constraint, FM_STATUS_BINDING_CALLBACK_EXCEPTION);
  };
  const std::string row_field = std::string(field) + " row";
  // Row `r` when it is an array of `storage.columns` elements; `sets_width` takes the width from it instead.
  const auto read_row = [&](std::uint32_t r, bool sets_width, val* row) -> const char* {
    *row = reader.nullable_element(result, r, row_field.c_str());
    if (!reader.ok() || !reader.is_array(*row, row_field.c_str())) {
      return binding::kHostResultNotRectangular;
    }
    const std::uint32_t length = reader.length(*row, row_field.c_str());
    if (sets_width) {
      storage.columns = length;
    }
    return reader.ok() && length == storage.columns ? nullptr : binding::kHostResultNotRectangular;
  };

  storage.is_array = reader.is_array(result, field);
  if (!reader.ok()) {
    return type_error(binding::kHostResultNotValue);
  }
  if (!storage.is_array) {
    return val_to_value(result, &storage.scalar, storage.text) ? FM_STATUS_OK
                                                               : type_error(binding::kHostResultNotValue);
  }

  storage.rows = reader.length(result, field);
  if (!reader.ok()) {
    return type_error(binding::kHostResultNotRectangular);
  }
  val row = val::undefined();
  for (std::uint32_t r = 0U; r < storage.rows; ++r) {
    if (const char* constraint = read_row(r, r == 0U, &row); constraint != nullptr) {
      return type_error(constraint);
    }
  }
  if (storage.rows > kWholeSheetRect.last_row + 1U || storage.columns > kWholeSheetRect.last_col + 1U) {
    return refuse(binding::kHostResultExceedsGrid, FM_STATUS_INVALID_ARGUMENT);
  }
  const std::uint64_t count = static_cast<std::uint64_t>(storage.rows) * storage.columns;
  if (count > formulon::eval::kMaxHostResultElements) {
    return refuse(binding::kHostResultExceedsLimit, FM_STATUS_SECURITY_RESOURCE_LIMIT);
  }

  storage.values.resize(static_cast<std::size_t>(count));
  std::size_t index = 0U;
  const std::string cell_field = std::string(field) + " cell";
  for (std::uint32_t r = 0U; r < storage.rows; ++r) {
    // A getter may have reshaped the rows since the shape pass.
    if (const char* constraint = read_row(r, false, &row); constraint != nullptr) {
      return type_error(constraint);
    }
    for (std::uint32_t c = 0U; c < storage.columns; ++c, ++index) {
      const val cell = reader.nullable_element(row, c, cell_field.c_str());
      std::string text;
      if (!reader.ok() || !val_to_value(cell, &storage.values[index], text)) {
        return type_error(binding::kHostResultInvalidElement);
      }
      if (storage.values[index].kind == FM_VALUE_KIND_TEXT) {
        storage.texts.push_back(std::move(text));
        storage.values[index].u.text = storage.texts.back().c_str();
      }
    }
  }
  return FM_STATUS_OK;
}

fm_status_t write_result(fm_host_call_t* call, const val& result, CapturedStatus* captured) {
  JsNarrowNumericReader reader(binding::kHostCallbackResultCall);
  HostResultStorage storage;
  std::string diagnostic;
  const fm_status_t status = read_host_result(result, reader, binding::kHostCallbackResultCall,
                                              binding::kHostCallbackResultPath, storage, diagnostic);
  if (status != FM_STATUS_OK) {
    return fail_host_call(call, diagnostic.c_str(), status);
  }
  const fm_status_t setter_status =
      storage.is_array ? fm_host_call_set_result_array(call, storage.rows, storage.columns, storage.array_data())
                       : fm_host_call_set_result_value(call, &storage.scalar);
  return result_status(call, setter_status, captured);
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
  CapturedStatus setter_failure;
  fm_status_t callback_status = FM_STATUS_OK;
  {
    const HostCallbackScope scope;
    val args = val::array();
    if (const fm_status_t status = read_call(call, registration, args); status != FM_STATUS_OK) {
      return result_status(call, status);
    }
    HostTokenContext token_context;
    token_context.call = call;
    const auto create_token_entry = reinterpret_cast<std::uintptr_t>(&host_create_token_thunk);
    const auto token_message_entry = reinterpret_cast<std::uintptr_t>(&host_token_message_thunk);
    const auto token_context_entry = reinterpret_cast<std::uintptr_t>(&host_token_context_thunk);
    const val outcome = val::take_ownership(fm_wasm_invoke_host_bridge(
        registration.weak_holder.as_handle(), args.as_handle(), reinterpret_cast<std::uintptr_t>(&token_context),
        reinterpret_cast<std::uintptr_t>(&token_context.status), create_token_entry, token_message_entry,
        token_context_entry));
    if (outcome.isUndefined()) {
      callback_status = fail_host_call(call, "host function callback is no longer available");
    } else {
      const val error = outcome[1U];
      if (!error.isNull()) {
        callback_status = fail_host_call(call, error.as<std::string>().c_str());
      } else if (token_context.created && outcome[0U].isUndefined()) {
        callback_status = FM_STATUS_OK;
      } else {
        callback_status = write_result(call, outcome[0U], token_context.created ? &setter_failure : nullptr);
      }
    }
  }
  if (setter_failure.status != FM_STATUS_OK) {
    record_binding_failure(setter_failure.status, setter_failure.message.c_str(), setter_failure.context.c_str());
  }
  return callback_status;
}

void cancel_host_function(std::uint64_t token, void* data) {
  const auto& registration = *static_cast<const HostRegistration*>(data);
#ifdef __EMSCRIPTEN_PTHREADS__
  // Same rule as invoke_host_function: never touch the JS handle off its owning thread. There is no call to fail.
  if (pthread_equal(registration.owner_thread, pthread_self()) == 0) {
    return;
  }
#endif
  if (suppress_host_cancels) {
    return;
  }
  const HostCallbackScope scope;
  fm_wasm_cancel_host_holder(registration.weak_holder.as_handle(), static_cast<double>(token));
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
  out.set("mode", info.mode);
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

void destroy_workbook_without_host_cancels(fm_workbook_t* workbook) {
  const bool previous = suppress_host_cancels;
  suppress_host_cancels = true;
  fm_workbook_destroy(workbook);
  suppress_host_cancels = previous;
}

val JsWorkbook::addHostFunction(val input, val weak_holder) {
  auto registration = std::make_unique<HostRegistration>(handle_, std::move(weak_holder));
  if (!live()) {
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
  spec.recalc_always = js_tristate_of(reader.boolean(input, "recalcAlways", false, "input.recalcAlways"));
  const val mode = reader.value(input, "mode", "input.mode");
  if (!js_value_present(mode)) {
    reader.fail_required("input.mode");
  }
  spec.mode = reader.i32_value(mode, FM_HOST_FUNCTION_MODE_SYNC, "input.mode");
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
    const std::string param_path = binding::element_path("input.params", i);
    const val param = reader.present_element(params, i, param_path.c_str());
    if (!reader.require_object(param, param_path.c_str())) {
      return val::undefined();
    }
    ParamStrings& storage = strings[i];
    storage.name = reader.required_string(param, "name", binding::field_path(param_path, "name").c_str());
    auto& descriptor = descriptors[i];
    descriptor.name = storage.name.c_str();
    const std::string description_path = binding::field_path(param_path, "description");
    descriptor.description =
        reader.optional_string(param, "description", storage.description, description_path.c_str());
    const std::string kind_path = binding::field_path(param_path, "kind");
    const val kind = reader.value(param, "kind", kind_path.c_str());
    if (!js_value_present(kind)) {
      reader.fail_required(kind_path.c_str());
    }
    descriptor.kind = reader.i32_value(kind, FM_HOST_PARAM_KIND_VALUE, kind_path.c_str());
    const std::string optional_path = binding::field_path(param_path, "optional");
    const val optional = reader.value(param, "optional", optional_path.c_str());
    if (!js_value_present(optional)) {
      reader.fail_required(optional_path.c_str());
    }
    descriptor.optional = reader.boolean_value(optional, false, optional_path.c_str()) ? 1 : 0;
    if (!reader.ok()) {
      return val::undefined();
    }
  }
  spec.params = descriptors.empty() ? nullptr : descriptors.data();
  const bool sync = spec.mode == FM_HOST_FUNCTION_MODE_SYNC;
  const bool async = spec.mode == FM_HOST_FUNCTION_MODE_ASYNC || spec.mode == FM_HOST_FUNCTION_MODE_STREAM;
  const int32_t cancel_kind = sync ? 0 : async ? 1 : -1;
  const int32_t carrier = fm_wasm_check_host_holder(registration->weak_holder.as_handle(), cancel_kind);
  if (carrier != 0) {
    const char* field = carrier == 2 ? "cancel" : carrier == 3 ? "release" : "invoke";
    const std::string path = binding::field_path(binding::param_name("Workbook.addHostFunction", 1U), field);
    const char* constraint =
        carrier == 2 ? "must be null for SYNC or a function for ASYNC / STREAM" : "must be a function";
    record_type_error(binding::argument_message("Workbook.addHostFunction", path, constraint).c_str());
    return val::undefined();
  }
  spec.thread_safe = FM_TRISTATE_FALSE;
  spec.callback = invoke_host_function;
  spec.on_cancel = sync ? nullptr : cancel_host_function;
  spec.user_data = registration.get();
  spec.free_user_data = release_host_registration;
  const char* registered_name = nullptr;
  const fm_status_t rc = fm_workbook_add_host_function(handle_, &spec, &registered_name);
  if (!succeeded(rc)) {
    if (registered_name != nullptr) {
      (void)registration.release();
    }
    return val::undefined();
  }
  // The C registry releases the record after it accepts the registration.
  (void)registration.release();
  return val(string_from_cstr(registered_name));
}

void JsWorkbook::removeHostFunction(val name) {
  if (!live()) {
    return;
  }
  JsNarrowNumericReader reader("Workbook.removeHostFunction");
  if (!js_value_present(name)) {
    reader.fail_required("name");
    return;
  }
  if (!name.isString()) {
    reader.fail_type("name", "a string");
    return;
  }
  const std::string text = reader.string_value(name, "name");
  if (reader.ok()) {
    succeeded(fm_workbook_remove_host_function(handle_, text.c_str()));
  }
}

void JsWorkbook::clearHostFunctions() {
  succeeded(handle_ != nullptr ? fm_workbook_clear_host_functions(handle_) : kBindingInvalidHandle);
}

val JsWorkbook::getHostFunction(val name) const {
  if (!live()) {
    return val::undefined();
  }
  JsNarrowNumericReader reader("Workbook.getHostFunction");
  if (!js_value_present(name)) {
    reader.fail_required("name");
    return val::undefined();
  }
  if (!name.isString()) {
    reader.fail_type("name", "a string");
    return val::undefined();
  }
  const std::string text = reader.string_value(name, "name");
  if (!reader.ok()) {
    return val::undefined();
  }
  auto info = FM_STRUCT_INIT(fm_host_function_info_t);
  std::int32_t present = 0;
  const fm_status_t rc = fm_workbook_get_host_function(handle_, text.c_str(), &present, &info);
  return optional_or_null(rc, present, [&] { return host_function_to_val(info); });
}

val JsWorkbook::listHostFunctions() const {
  if (!live()) {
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

void JsWorkbook::postHostResult(double token, val value, val isFinal) {
  if (!live()) {
    return;
  }
  constexpr const char* operation = "Workbook.postHostResult";
  JsNarrowNumericReader reader(operation);
  const std::string final_field(binding::param_name(operation, 2U));
  if (!isFinal.isTrue() && !isFinal.isFalse()) {
    reader.fail_type(final_field.c_str(), "a boolean");
    return;
  }
  const int32_t is_final = isFinal.isTrue() ? 1 : 0;
  const auto token_id = static_cast<std::uint64_t>(token);
  const std::string value_field(binding::param_name(operation, 1U));
  if (value.isNull()) {
    if (is_final == 0) {
      const std::string message =
          binding::argument_message(operation, value_field, "must be a value when " + final_field + " is false");
      record_type_error(message.c_str());
      return;
    }
    (void)succeeded(fm_workbook_post_host_result_value(handle_, token_id, nullptr, is_final));
    return;
  }
  HostResultStorage storage;
  std::string diagnostic;
  const fm_status_t status = read_host_result(value, reader, operation, value_field.c_str(), storage, diagnostic);
  if (status != FM_STATUS_OK) {
    // A reader failure is already recorded.
    if (!reader.ok()) {
      return;
    }
    if (status == FM_STATUS_BINDING_CALLBACK_EXCEPTION) {
      record_type_error(diagnostic.c_str());
    } else {
      record_binding_failure(status, diagnostic.c_str());
    }
    return;
  }
  const fm_status_t post_status =
      storage.is_array ? fm_workbook_post_host_result_array(handle_, token_id, storage.rows, storage.columns,
                                                            storage.array_data(), is_final)
                       : fm_workbook_post_host_result_value(handle_, token_id, &storage.scalar, is_final);
  (void)succeeded(post_status);
}

void JsWorkbook::postHostFailure(double token, val message) {
  if (!live()) {
    return;
  }
  const auto token_id = static_cast<std::uint64_t>(token);
  if (message.isNull()) {
    (void)succeeded(fm_workbook_post_host_failure(handle_, token_id, nullptr));
    return;
  }
  constexpr const char* operation = "Workbook.postHostFailure";
  JsNarrowNumericReader reader(operation);
  const std::string field(binding::param_name(operation, 1U));
  if (!message.isString()) {
    reader.fail_type(field.c_str(), "a string or null");
    return;
  }
  const std::string storage = reader.string_value(message, field.c_str());
  if (reader.ok()) {
    (void)succeeded(fm_workbook_post_host_failure(handle_, token_id, storage.c_str()));
  }
}

bool JsWorkbook::hasPendingHostCalls() const {
  if (!live()) {
    return false;
  }
  std::int32_t pending = 0;
  if (!succeeded(fm_workbook_has_pending_host_calls(handle_, &pending))) {
    return false;
  }
  return pending != 0;
}

}  // namespace parts
}  // namespace wasm
}  // namespace formulon
