// Synchronous host-function registration and its Node callback trampoline.
// The wrapper owns callbacks through a symbol-keyed own property, so a callback that
// closes over its workbook remains a collectable JavaScript cycle.

#include "eval/host_functions.h"

#include <cstddef>
#include <cstdint>
#include <deque>
#include <limits>
#include <memory>
#include <new>
#include <string>
#include <vector>

#include "node_addon/parts/workbook_class.h"

namespace formulon_node {
namespace {

constexpr std::uint32_t kSheetRowCount = kWholeSheetRect.last_row + 1U;
constexpr std::uint32_t kSheetColumnCount = kWholeSheetRect.last_col + 1U;
// @limit: engine
constexpr std::size_t kMaxHostResultElements = 1U << 24U;

/// C user data has a non-owning route to Workbook. Its address is its
/// registration id in the wrapper's callback table.
struct HostFunctionRecord {
  Workbook* workbook;
  std::uintptr_t id;
};

struct HostCallTokenState {
  fm_host_call_t* call = nullptr;
  bool created = false;
};

std::string HostFunctionRecordKey(const HostFunctionRecord& record) {
  return std::to_string(record.id);
}

/// Reads or creates the wrapper's own callback table.
bool GetHostFunctionMap(Workbook* workbook, Napi::Env env, bool create, Napi::Object* out) {
  const Napi::Object wrapper = workbook->Value();
  const Napi::Symbol key = Workbook::HostFunctionsKey(env);
  const bool has_map = wrapper.HasOwnProperty(key);
  if (env.IsExceptionPending()) {
    return false;
  }
  if (has_map) {
    const Napi::Value value = wrapper.Get(key);
    if (env.IsExceptionPending()) {
      return false;
    }
    if (!value.IsObject() || value.IsNull()) {
      return false;
    }
    *out = value.As<Napi::Object>();
    return true;
  }
  if (!create) {
    return false;
  }
  const Napi::Object map = Napi::Object::New(env);
  if (env.IsExceptionPending()) {
    return false;
  }
  (void)wrapper.Set(key, map);
  if (env.IsExceptionPending()) {
    return false;
  }
  *out = map;
  return true;
}

bool ReadNullableString(CheckedSpecReader& reader, const Napi::Object& owner, const char* key, std::string* out,
                        bool* present) {
  *present = false;
  const Napi::Value value = reader.Get(owner, key);
  if (!reader.ok()) {
    return false;
  }
  if (value.IsNull() || value.IsUndefined()) {
    return true;
  }
  if (!value.IsString()) {
    reader.FailType(key, "a string or null");
    return false;
  }
  if (!reader.String(value, key, out)) {
    return false;
  }
  *present = reader.ok();
  return reader.ok();
}

struct ParsedHostParam {
  std::string name;
  std::string description;
  std::int32_t kind = FM_HOST_PARAM_KIND_VALUE;
  bool has_description = false;
  bool optional = false;
};

/// Reads the normalized record passed by the shared facade. The C-facing
/// vectors are assembled after their owning strings reach final storage.
bool ReadHostFunctionSpec(Napi::Env env, const Napi::Value& input, std::string* name, std::string* description,
                          bool* has_description, std::vector<ParsedHostParam>* parsed_params,
                          std::uint32_t* repeating_count, bool* recalc_always, std::int32_t* mode) {
  if (!input.IsObject() || input.IsNull()) {
    ThrowArgumentTypeError(env, std::string(formulon::binding::param_name(CurrentCallLabel(), 0U)),
                           "must be an object");
    return false;
  }
  const Napi::Object object = input.As<Napi::Object>();
  CheckedSpecReader reader(env);
  *name = reader.RequiredString(object, "name");
  if (!reader.ok() || !ReadNullableString(reader, object, "description", description, has_description)) {
    return false;
  }

  Napi::Array params = Napi::Array::New(env, 0U);
  const Napi::Value params_value = reader.Get(object, "params");
  if (!reader.ok()) {
    return false;
  }
  if (params_value.IsUndefined() || params_value.IsNull()) {
    reader.FailRequired("params");
    return false;
  }
  if (!reader.Array(params_value, "params", &params)) {
    return false;
  }
  if (env.IsExceptionPending()) {
    return false;
  }

  // Bounds the reservation below; C repeats the check on the record.
  if (params.Length() > formulon::eval::kMaxHostFunctionParams) {
    const std::string call = CurrentCallLabel();
    ThrowBindingStatus(env, FM_STATUS_INVALID_ARGUMENT,
                       formulon::binding::argument_message(call, formulon::binding::record_path(call, "params"),
                                                           "has too many entries"));
    return false;
  }
  parsed_params->clear();
  parsed_params->reserve(params.Length());
  for (std::uint32_t index = 0; index < params.Length(); ++index) {
    Napi::Value value;
    if (!reader.ArrayElement(params, index, &value)) {
      if (reader.ok()) {
        reader.FailType("array element", "an object");
      }
      return false;
    }
    if (!value.IsObject() || value.IsNull()) {
      reader.FailType("array element", "an object");
      return false;
    }
    const Napi::Object param = value.As<Napi::Object>();
    ParsedHostParam parsed;
    parsed.name = reader.RequiredString(param, "name");
    if (!reader.ok() || !ReadNullableString(reader, param, "description", &parsed.description,
                                             &parsed.has_description)) {
      return false;
    }
    bool kind_present = false;
    parsed.kind = reader.I32(param, "kind", FM_HOST_PARAM_KIND_VALUE, &kind_present);
    if (!reader.ok()) {
      return false;
    }
    if (!kind_present) {
      reader.FailRequired("kind");
      return false;
    }
    bool optional_present = false;
    parsed.optional = reader.Bool(param, "optional", false, &optional_present);
    if (!reader.ok()) {
      return false;
    }
    if (!optional_present) {
      reader.FailRequired("optional");
      return false;
    }
    parsed_params->push_back(std::move(parsed));
  }

  *repeating_count = reader.U32(object, "repeatingCount", 0U);
  if (!reader.ok()) {
    return false;
  }
  const Napi::Value recalc_value = reader.Get(object, "recalcAlways");
  if (!reader.ok()) {
    return false;
  }
  if (recalc_value.IsUndefined() || recalc_value.IsNull()) {
    *recalc_always = false;
  } else if (recalc_value.IsBoolean()) {
    *recalc_always = recalc_value.As<Napi::Boolean>().Value();
  } else {
    reader.FailType("recalcAlways", "a boolean or null");
    return false;
  }
  bool mode_present = false;
  *mode = reader.I32(object, "mode", FM_HOST_FUNCTION_MODE_SYNC, &mode_present);
  if (!reader.ok()) {
    return false;
  }
  if (!mode_present) {
    reader.FailRequired("mode");
    return false;
  }
  return reader.ok();
}

bool ReadHostFunctionCarrier(Napi::Env env, const Napi::Value& input, std::int32_t mode, Napi::Object* out) {
  const std::string callback(formulon::binding::param_name(CurrentCallLabel(), 1U));
  if (!input.IsObject() || input.IsNull()) {
    ThrowArgumentTypeError(env, callback, "must be an object with invoke and cancel routes");
    return false;
  }
  const Napi::Object carrier = input.As<Napi::Object>();
  const Napi::Value invoke = carrier.Get("invoke");
  if (env.IsExceptionPending()) {
    return false;
  }
  if (!invoke.IsFunction()) {
    ThrowArgumentTypeError(env, formulon::binding::field_path(callback, "invoke"), "must be a function");
    return false;
  }
  const Napi::Value cancel = carrier.Get("cancel");
  if (env.IsExceptionPending()) {
    return false;
  }
  if (cancel.IsUndefined() || (!cancel.IsNull() && !cancel.IsFunction()) ||
      (mode == FM_HOST_FUNCTION_MODE_SYNC && !cancel.IsNull()) ||
      ((mode == FM_HOST_FUNCTION_MODE_ASYNC || mode == FM_HOST_FUNCTION_MODE_STREAM) && !cancel.IsFunction())) {
    ThrowArgumentTypeError(env, formulon::binding::field_path(callback, "cancel"),
                           "must be null for SYNC or a function for ASYNC / STREAM");
    return false;
  }
  *out = carrier;
  return true;
}

Napi::Object HostFunctionInfoToJs(Napi::Env env, const fm_host_function_info_t& record) {
  Napi::Object out = Napi::Object::New(env);
  out.Set("name", JsString(env, record.name));
  out.Set("description", record.description == nullptr ? env.Null() : JsString(env, record.description));
  Napi::Array params = Napi::Array::New(env, record.params_count);
  for (std::uint32_t index = 0; index < record.params_count; ++index) {
    const fm_host_param_t& param = record.params[index];
    Napi::Object item = Napi::Object::New(env);
    item.Set("name", JsString(env, param.name));
    item.Set("description", param.description == nullptr ? env.Null() : JsString(env, param.description));
    item.Set("kind", Napi::Number::New(env, param.kind));
    item.Set("optional", Napi::Boolean::New(env, param.optional != 0));
    params.Set(index, item);
  }
  out.Set("params", params);
  out.Set("repeatingCount", Napi::Number::New(env, record.repeating_count));
  out.Set("minArity", Napi::Number::New(env, record.min_arity));
  out.Set("maxArity", Napi::Number::New(env, record.max_arity));
  out.Set("recalcAlways", Napi::Boolean::New(env, record.recalc_always != 0));
  out.Set("mode", Napi::Number::New(env, record.mode));
  return out;
}

/// Records a failed bridge operation without leaving a JS exception for the
/// evaluator to observe.
fm_status_t FailHostCall(fm_host_call_t* call, const std::string& message,
                         fm_status_t fallback = FM_STATUS_INVALID_ARGUMENT) {
  const std::string diagnostic = message.empty() ? "host function callback failed" : message;
  const fm_status_t diagnostic_status = fm_host_call_set_error_message(call, diagnostic.c_str());
  if (diagnostic_status != FM_STATUS_OK) {
    (void)fm_host_call_set_error_message(call, "host function callback failed");
  }
  return fallback;
}

fm_status_t SetResultStatus(fm_host_call_t* call, fm_status_t rc, std::string* diagnostic_out,
                            std::string* context_out) {
  if (rc == FM_STATUS_OK) {
    return rc;
  }
  const char* last_error = fm_get_last_error_message();
  const std::string diagnostic = last_error == nullptr ? std::string() : std::string(last_error);
  if (diagnostic_out != nullptr) {
    *diagnostic_out = diagnostic;
  }
  if (context_out != nullptr) {
    const char* context = fm_get_last_error_context();
    *context_out = context == nullptr ? "" : context;
  }
  return FailHostCall(call, diagnostic, rc);
}

void ClearPendingException(Napi::Env env) {
  if (!env.IsExceptionPending()) {
    return;
  }
  napi_value ignored = nullptr;
  (void)napi_get_and_clear_last_exception(env, &ignored);
}

class HostCleanupExceptionScope {
 public:
  explicit HostCleanupExceptionScope(Napi::Env env) : env_(env) {
    if (env_.IsExceptionPending()) {
      (void)napi_get_and_clear_last_exception(env_, &previous_);
    }
  }
  ~HostCleanupExceptionScope() {
    ClearPendingException(env_);
    if (previous_ != nullptr) {
      (void)napi_throw(env_, previous_);
    }
  }

 private:
  Napi::Env env_;
  napi_value previous_ = nullptr;
};

std::string PendingExceptionMessage(Napi::Env env) {
  if (!env.IsExceptionPending()) {
    return "host function callback failed";
  }
  napi_value raw_exception = nullptr;
  if (napi_get_and_clear_last_exception(env, &raw_exception) != napi_ok || raw_exception == nullptr) {
    ClearPendingException(env);
    return "host function callback failed";
  }
  const Napi::Value exception(env, raw_exception);
  if (exception.IsString()) {
    CheckedSpecReader reader(env);
    std::string message;
    if (reader.String(exception, "message", &message) && reader.ok() && !message.empty()) {
      return message;
    }
    if (env.IsExceptionPending()) {
      ClearPendingException(env);
    }
    return "host function callback failed";
  }
  if (!exception.IsObject() || exception.IsNull()) {
    return "host function callback failed";
  }
  const Napi::Value message_value = exception.As<Napi::Object>().Get("message");
  if (env.IsExceptionPending()) {
    // A user-defined diagnostic getter may fail too; clear it and use a
    // stable fallback diagnostic.
    ClearPendingException(env);
    return "host function callback failed";
  }
  if (!message_value.IsString()) {
    return "host function callback failed";
  }
  CheckedSpecReader reader(env);
  std::string message;
  if (!reader.String(message_value, "message", &message) || !reader.ok()) {
    if (env.IsExceptionPending()) {
      ClearPendingException(env);
    }
    return "host function callback failed";
  }
  return message.empty() ? "host function callback failed" : message;
}

struct HostCallbackScope {
  explicit HostCallbackScope(bool& flag) : flag_(flag), previous_(flag) { flag_ = true; }
  ~HostCallbackScope() { flag_ = previous_; }
  HostCallbackScope(const HostCallbackScope&) = delete;
  HostCallbackScope& operator=(const HostCallbackScope&) = delete;

 private:
  bool& flag_;
  bool previous_;
};

Napi::Value CreateHostCallToken(Napi::Env env, HostCallTokenState& state) {
  if (state.call == nullptr) {
    return ThrowBindingStatus(env, FM_STATUS_PRECONDITION_FAILED, "host call token is no longer valid");
  }
  std::uint64_t token = 0;
  const fm_status_t rc = fm_host_call_create_token(state.call, &token);
  if (rc != FM_STATUS_OK) {
    return ThrowStatus(env, rc);
  }
  state.created = true;
  return Napi::Number::New(env, static_cast<double>(token));
}

template <typename ReadValue>
fm_status_t TaggedValuesToJs(Napi::Env env, std::uint32_t rows, std::uint32_t columns, std::size_t value_count,
                             ReadValue read_value, Napi::Array* out) {
  const std::uint64_t total = static_cast<std::uint64_t>(rows) * columns;
  if (total != value_count) {
    return FM_STATUS_INTERNAL_ERROR;
  }
  Napi::Array values = Napi::Array::New(env, rows);
  if (env.IsExceptionPending()) {
    return FM_STATUS_OUT_OF_MEMORY;
  }
  std::size_t index = 0;
  for (std::uint32_t row_index = 0; row_index < rows; ++row_index) {
    Napi::Array row = Napi::Array::New(env, columns);
    if (env.IsExceptionPending()) {
      return FM_STATUS_OUT_OF_MEMORY;
    }
    for (std::uint32_t column_index = 0; column_index < columns; ++column_index, ++index) {
      fm_value_t value{};
      const fm_status_t rc = read_value(index, &value);
      if (rc != FM_STATUS_OK) {
        return rc;
      }
      row.Set(column_index, ValueToJs(env, value));
      if (env.IsExceptionPending()) {
        return FM_STATUS_OUT_OF_MEMORY;
      }
    }
    values.Set(row_index, row);
    if (env.IsExceptionPending()) {
      return FM_STATUS_OUT_OF_MEMORY;
    }
  }
  *out = values;
  return FM_STATUS_OK;
}

fm_status_t HostArgToJs(Napi::Env env, fm_host_call_t* call, std::size_t arg_index, Napi::Value* out) {
  std::int32_t kind = -1;
  fm_status_t rc = fm_host_call_get_arg_kind(call, arg_index, &kind);
  if (rc != FM_STATUS_OK) {
    return rc;
  }
  switch (kind) {
    case FM_HOST_ARG_KIND_OMITTED:
      *out = env.Undefined();
      return FM_STATUS_OK;
    case FM_HOST_ARG_KIND_VALUE: {
      fm_value_t value{};
      rc = fm_host_call_get_arg_value_at(call, arg_index, 0U, &value);
      if (rc == FM_STATUS_OK) {
        *out = ValueToJs(env, value);
      }
      return env.IsExceptionPending() ? FM_STATUS_OUT_OF_MEMORY : rc;
    }
    case FM_HOST_ARG_KIND_ARRAY: {
      std::uint32_t rows = 0;
      std::uint32_t columns = 0;
      std::size_t count = 0;
      rc = fm_host_call_get_arg_dimensions(call, arg_index, &rows, &columns);
      if (rc == FM_STATUS_OK) {
        rc = fm_host_call_get_arg_value_count(call, arg_index, &count);
      }
      if (rc != FM_STATUS_OK) {
        return rc;
      }
      Napi::Array cells;
      rc = TaggedValuesToJs(env, rows, columns, count,
                            [call, arg_index](std::size_t index, fm_value_t* value) {
                              return fm_host_call_get_arg_value_at(call, arg_index, index, value);
                            },
                            &cells);
      if (rc == FM_STATUS_OK) {
        *out = cells;
      }
      return rc;
    }
    case FM_HOST_ARG_KIND_REFERENCE: {
      std::size_t area_count = 0;
      rc = fm_host_call_get_arg_area_count(call, arg_index, &area_count);
      if (rc != FM_STATUS_OK) {
        return rc;
      }
      if (area_count > std::numeric_limits<std::uint32_t>::max()) {
        return FM_STATUS_SECURITY_RESOURCE_LIMIT;
      }
      Napi::Array areas = Napi::Array::New(env, static_cast<std::uint32_t>(area_count));
      if (env.IsExceptionPending()) {
        return FM_STATUS_OUT_OF_MEMORY;
      }
      for (std::size_t area_index = 0; area_index < area_count; ++area_index) {
        fm_host_area_info_t area = FM_STRUCT_INIT(fm_host_area_info_t);
        rc = fm_host_call_get_arg_area_at(call, arg_index, area_index, &area);
        if (rc != FM_STATUS_OK) {
          return rc;
        }
        std::size_t value_count = 0;
        rc = fm_host_call_get_arg_area_value_count(call, arg_index, area_index, &value_count);
        if (rc != FM_STATUS_OK) {
          return rc;
        }
        const std::uint64_t expected_count = static_cast<std::uint64_t>(area.rows) * area.columns;
        if (expected_count != value_count) {
          return FM_STATUS_INTERNAL_ERROR;
        }
        Napi::Array values;
        rc = TaggedValuesToJs(env, area.rows, area.columns, value_count,
                              [call, arg_index, area_index](std::size_t index, fm_value_t* value) {
                                return fm_host_call_get_arg_area_value_at(call, arg_index, area_index, index, value);
                              },
                              &values);
        if (rc != FM_STATUS_OK) {
          return rc;
        }
        const fm_cell_rect_t& rect = area.range.rect;
        Napi::Object range = Napi::Object::New(env);
        range.Set("sheet", Napi::Number::New(env, area.range.sheet_index));
        range.Set("rect", RangeToJs(env, rect));
        Napi::Object js_area = Napi::Object::New(env);
        js_area.Set("range", range);
        js_area.Set("sheetName", JsString(env, area.sheet_name));
        js_area.Set("values", values);
        areas.Set(static_cast<std::uint32_t>(area_index), js_area);
        if (env.IsExceptionPending()) {
          return FM_STATUS_OUT_OF_MEMORY;
        }
      }
      Napi::Object reference = Napi::Object::New(env);
      reference.Set("areas", areas);
      if (env.IsExceptionPending()) {
        return FM_STATUS_OUT_OF_MEMORY;
      }
      *out = reference;
      return FM_STATUS_OK;
    }
    default:
      return FM_STATUS_INVALID_ARGUMENT;
  }
}

struct HostResultStorage {
  bool is_array = false;
  fm_value_t value{};
  std::string text;
  std::uint32_t rows = 0;
  std::uint32_t columns = 0;
  std::vector<fm_value_t> values;
  std::deque<std::string> texts;
};

// Reads `result` in the order binding_message.h states for host results, checking the whole shape before
// allocating for it. `diagnostic` receives the complete message `<call> <path> <constraint>`; a getter that
// threw leaves its exception pending instead.
fm_status_t ReadHostResult(Napi::Env env, Napi::Value result, const std::string& call, const std::string& path,
                           HostResultStorage* storage, std::string* diagnostic) {
  const auto refuse = [&](const char* constraint, fm_status_t status) {
    if (!env.IsExceptionPending()) {
      *diagnostic = formulon::binding::argument_message(call, path, constraint);
    }
    return env.IsExceptionPending() ? FM_STATUS_BINDING_CALLBACK_EXCEPTION : status;
  };
  const auto type_error = [&](const char* constraint) {
    return refuse(constraint, FM_STATUS_BINDING_CALLBACK_EXCEPTION);
  };
  // Row `r` when it is an array of `storage->columns` elements; `sets_width` takes the width from it instead.
  const auto read_row = [&](const Napi::Array& matrix, std::uint32_t r, bool sets_width,
                            Napi::Array* row) -> const char* {
    const Napi::Value row_value = matrix.Get(r);
    if (env.IsExceptionPending() || !row_value.IsArray()) {
      return formulon::binding::kHostResultNotRectangular;
    }
    *row = row_value.As<Napi::Array>();
    const std::uint32_t length = row->Length();
    if (sets_width) {
      storage->columns = length;
    }
    return length == storage->columns ? nullptr : formulon::binding::kHostResultNotRectangular;
  };

  if (!result.IsArray()) {
    if (!JsToValue(env, result, &storage->value, &storage->text)) {
      return type_error(formulon::binding::kHostResultNotValue);
    }
    return FM_STATUS_OK;
  }

  storage->is_array = true;
  const Napi::Array matrix = result.As<Napi::Array>();
  storage->rows = matrix.Length();
  Napi::Array row;
  for (std::uint32_t row_index = 0; row_index < storage->rows; ++row_index) {
    if (const char* constraint = read_row(matrix, row_index, row_index == 0U, &row); constraint != nullptr) {
      return type_error(constraint);
    }
  }
  if (storage->rows > kSheetRowCount || storage->columns > kSheetColumnCount) {
    return refuse(formulon::binding::kHostResultExceedsGrid, FM_STATUS_INVALID_ARGUMENT);
  }
  const std::uint64_t count = static_cast<std::uint64_t>(storage->rows) * storage->columns;
  if (count > kMaxHostResultElements) {
    return refuse(formulon::binding::kHostResultExceedsLimit, FM_STATUS_SECURITY_RESOURCE_LIMIT);
  }

  storage->values.resize(static_cast<std::size_t>(count));
  for (std::uint32_t row_index = 0; row_index < storage->rows; ++row_index) {
    // A getter may have reshaped the rows since the shape pass.
    if (const char* constraint = read_row(matrix, row_index, false, &row); constraint != nullptr) {
      return type_error(constraint);
    }
    for (std::uint32_t column_index = 0; column_index < storage->columns; ++column_index) {
      const Napi::Value element = row.Get(column_index);
      if (env.IsExceptionPending()) {
        return FM_STATUS_BINDING_CALLBACK_EXCEPTION;
      }
      std::string text;
      const std::size_t index = static_cast<std::size_t>(row_index) * storage->columns + column_index;
      if (!JsToValue(env, element, &storage->values[index], &text)) {
        return type_error(formulon::binding::kHostResultInvalidElement);
      }
      if (storage->values[index].kind == FM_VALUE_KIND_TEXT) {
        storage->texts.emplace_back(std::move(text));
        storage->values[index].u.text = storage->texts.back().c_str();
      }
    }
  }
  return FM_STATUS_OK;
}

fm_status_t SetHostCallbackResult(Napi::Env env, fm_host_call_t* call, Napi::Value result,
                                  std::string* setter_diagnostic, std::string* setter_context, bool* setter_attempted) {
  HostResultStorage storage;
  std::string diagnostic;
  fm_status_t rc = ReadHostResult(env, result, formulon::binding::kHostCallbackResultCall,
                                  formulon::binding::kHostCallbackResultPath, &storage, &diagnostic);
  if (rc != FM_STATUS_OK) {
    if (env.IsExceptionPending()) {
      return rc;
    }
    return FailHostCall(call, diagnostic, rc);
  }
  if (storage.is_array) {
    *setter_attempted = true;
    rc = fm_host_call_set_result_array(call, storage.rows, storage.columns,
                                       storage.values.empty() ? nullptr : storage.values.data());
  } else {
    *setter_attempted = true;
    rc = fm_host_call_set_result_value(call, &storage.value);
  }
  return SetResultStatus(call, rc, setter_diagnostic, setter_context);
}

bool ReadStringArgument(const Napi::CallbackInfo& info, std::size_t index, const char* key, std::string* out) {
  CheckedSpecReader reader(info.Env());
  if (index >= info.Length() || !info[index].IsString()) {
    reader.FailType(key, "a string");
    return false;
  }
  return reader.String(info[index], key, out) && reader.ok();
}

}  // namespace

Napi::Value Workbook::AddHostFunction(const Napi::CallbackInfo& info) {
  Napi::Env env = info.Env();
  if (handle_ == nullptr) {
    return ThrowInvalidHandle(env);
  }

  std::string name;
  std::string description;
  bool has_description = false;
  std::vector<ParsedHostParam> parsed_params;
  std::uint32_t repeating_count = 0;
  bool recalc_always = false;
  std::int32_t mode = FM_HOST_FUNCTION_MODE_SYNC;
  if (!ReadHostFunctionSpec(env, info[0], &name, &description, &has_description, &parsed_params, &repeating_count,
                            &recalc_always, &mode)) {
    return env.Undefined();
  }
  if (info.Length() < 2U) {
    ThrowArgumentTypeError(env, std::string(formulon::binding::param_name(CurrentCallLabel(), 1U)), "is required");
    return env.Undefined();
  }
  Napi::Object carrier;
  if (!ReadHostFunctionCarrier(env, info[1], mode, &carrier)) {
    return env.Undefined();
  }

  std::vector<fm_host_param_t> params;
  params.reserve(parsed_params.size());
  for (const ParsedHostParam& param : parsed_params) {
    params.push_back(fm_host_param_t{param.name.c_str(), param.has_description ? param.description.c_str() : nullptr,
                                    param.kind, param.optional ? 1 : 0});
  }

  std::unique_ptr<HostFunctionRecord> record(new (std::nothrow) HostFunctionRecord{this, 0U});
  if (!record) {
    return ThrowBindingStatus(env, FM_STATUS_OUT_OF_MEMORY, "could not allocate host function registration data");
  }
  record->id = reinterpret_cast<std::uintptr_t>(record.get());
  Napi::Object callback_map;
  if (!GetHostFunctionMap(this, env, true, &callback_map)) {
    return env.Undefined();
  }
  const std::string record_key = HostFunctionRecordKey(*record);
  if (!callback_map.DefineProperty(Napi::PropertyDescriptor::Value(
          record_key, carrier, static_cast<napi_property_attributes>(napi_writable | napi_configurable)))) {
    return env.Undefined();
  }
  if (env.IsExceptionPending()) {
    return env.Undefined();
  }

  fm_host_function_spec_t spec = FM_STRUCT_INIT(fm_host_function_spec_t);
  spec.name = name.c_str();
  spec.description = has_description ? description.c_str() : nullptr;
  spec.params = params.empty() ? nullptr : params.data();
  spec.params_count = static_cast<std::uint32_t>(params.size());
  spec.repeating_count = repeating_count;
  spec.recalc_always = recalc_always ? FM_TRISTATE_TRUE : FM_TRISTATE_FALSE;
  spec.thread_safe = FM_TRISTATE_FALSE;
  spec.mode = mode;
  spec.callback = &Workbook::HostFunctionTrampoline;
  spec.user_data = record.get();
  spec.free_user_data = &Workbook::FreeHostFunction;
  spec.on_cancel = mode == FM_HOST_FUNCTION_MODE_SYNC ? nullptr : &Workbook::HostFunctionCancelTrampoline;

  const char* registered_name = nullptr;
  const fm_status_t rc = fm_workbook_add_host_function(handle_, &spec, &registered_name);
  if (rc != FM_STATUS_OK) {
    const bool was_pending = env.IsExceptionPending();
    callback_map.Delete(record_key);
    if (!was_pending) {
      ClearPendingException(env);
    }
    return ThrowStatus(env, rc);
  }
  // The C registry owns record from this point and releases it once.
  (void)record.release();
  return JsString(env, registered_name);
}

Napi::Value Workbook::RemoveHostFunction(const Napi::CallbackInfo& info) {
  Napi::Env env = info.Env();
  if (handle_ == nullptr) {
    return ThrowInvalidHandle(env);
  }
  std::string name;
  if (!ReadStringArgument(info, 0U, "name", &name)) {
    return env.Undefined();
  }
  return ValueOrThrow(env, fm_workbook_remove_host_function(handle_, name.c_str()), env.Undefined());
}

Napi::Value Workbook::ClearHostFunctions(const Napi::CallbackInfo& info) {
  Napi::Env env = info.Env();
  if (handle_ == nullptr) {
    return ThrowInvalidHandle(env);
  }
  return ValueOrThrow(env, fm_workbook_clear_host_functions(handle_), env.Undefined());
}

Napi::Value Workbook::GetHostFunction(const Napi::CallbackInfo& info) {
  Napi::Env env = info.Env();
  if (handle_ == nullptr) {
    return ThrowInvalidHandle(env);
  }
  std::string name;
  if (!ReadStringArgument(info, 0U, "name", &name)) {
    return env.Undefined();
  }
  fm_host_function_info_t record = FM_STRUCT_INIT(fm_host_function_info_t);
  std::int32_t present = 0;
  const fm_status_t rc = fm_workbook_get_host_function(handle_, name.c_str(), &present, &record);
  if (rc != FM_STATUS_OK) {
    return ThrowStatus(env, rc);
  }
  return present != 0 ? Napi::Value(HostFunctionInfoToJs(env, record)) : env.Null();
}

Napi::Value Workbook::ListHostFunctions(const Napi::CallbackInfo& info) {
  Napi::Env env = info.Env();
  if (handle_ == nullptr) {
    return ThrowInvalidHandle(env);
  }
  Napi::Array out = Napi::Array::New(env);
  const auto count = [handle = handle_](std::size_t* result) {
    const fm_status_t rc = fm_workbook_get_host_function_count(handle, result);
    return rc == FM_STATUS_OK && *result > std::numeric_limits<std::uint32_t>::max()
               ? static_cast<fm_status_t>(FM_STATUS_SECURITY_RESOURCE_LIMIT)
               : rc;
  };
  const auto at = [handle = handle_](std::size_t index, fm_host_function_info_t* record) {
    return fm_workbook_get_host_function_at(handle, index, record);
  };
  const fm_status_t rc = CollectList<fm_host_function_info_t>(
      out, count, at, [env](const fm_host_function_info_t& record) { return HostFunctionInfoToJs(env, record); });
  return ValueOrThrow(env, rc, out);
}

Napi::Value Workbook::PostHostResult(const Napi::CallbackInfo& info) {
  Napi::Env env = info.Env();
  if (handle_ == nullptr) {
    return ThrowInvalidHandle(env);
  }
  const std::uint64_t token = static_cast<std::uint64_t>(NumberValue(info[0], 0.0));
  const bool is_final = ArgBool(info, 2U);
  if (env.IsExceptionPending()) {
    return env.Undefined();
  }
  fm_status_t rc = FM_STATUS_OK;
  if (info[1].IsNull()) {
    if (!is_final) {
      const std::string final_field(formulon::binding::param_name(CurrentCallLabel(), 2U));
      ThrowPositionalTypeError(env, 1U, "must be a value when " + final_field + " is false");
      return env.Undefined();
    }
    rc = fm_workbook_post_host_result_value(handle_, token, nullptr, 1);
  } else {
    HostResultStorage storage;
    std::string diagnostic;
    const std::string call = CurrentCallLabel();
    rc =
        ReadHostResult(env, info[1], call, std::string(formulon::binding::param_name(call, 1U)), &storage, &diagnostic);
    if (rc != FM_STATUS_OK) {
      if (env.IsExceptionPending()) {
        return env.Undefined();
      }
      if (rc == FM_STATUS_BINDING_CALLBACK_EXCEPTION) {
        Napi::TypeError::New(env, diagnostic).ThrowAsJavaScriptException();
        return env.Undefined();
      }
      return ThrowBindingStatus(env, rc, diagnostic);
    }
    if (storage.is_array) {
      rc = fm_workbook_post_host_result_array(handle_, token, storage.rows, storage.columns,
                                              storage.values.empty() ? nullptr : storage.values.data(),
                                              is_final ? 1 : 0);
    } else {
      rc = fm_workbook_post_host_result_value(handle_, token, &storage.value, is_final ? 1 : 0);
    }
  }
  return ValueOrThrow(env, rc, env.Undefined());
}

Napi::Value Workbook::PostHostFailure(const Napi::CallbackInfo& info) {
  Napi::Env env = info.Env();
  if (handle_ == nullptr) {
    return ThrowInvalidHandle(env);
  }
  const std::uint64_t token = static_cast<std::uint64_t>(NumberValue(info[0], 0.0));
  const Napi::Value message_value = info[1];
  if (message_value.IsUndefined() || (!message_value.IsNull() && !message_value.IsString())) {
    ThrowPositionalTypeError(env, 1U, "must be a string or null");
    return env.Undefined();
  }
  std::string message;
  const char* message_arg = nullptr;
  if (message_value.IsString()) {
    CheckedSpecReader reader(env);
    const std::string field(formulon::binding::param_name(CurrentCallLabel(), 1U));
    if (!reader.String(message_value, field.c_str(), &message) || !reader.ok()) {
      return env.Undefined();
    }
    message_arg = message.c_str();
  }
  return ValueOrThrow(env, fm_workbook_post_host_failure(handle_, token, message_arg), env.Undefined());
}

Napi::Value Workbook::HasPendingHostCalls(const Napi::CallbackInfo& info) {
  Napi::Env env = info.Env();
  if (handle_ == nullptr) {
    return ThrowInvalidHandle(env);
  }
  std::int32_t pending = 0;
  const fm_status_t rc = fm_workbook_has_pending_host_calls(handle_, &pending);
  return ValueOrThrow(env, rc, Napi::Boolean::New(env, pending != 0));
}

Napi::Value Workbook::ThrowDeferredHostCallbackStatus(Napi::Env env, const DeferredHostCallbackStatus& status) {
  if (env.IsExceptionPending()) {
    return env.Undefined();
  }
  const Napi::FunctionReference& error_class = GetAddonData(env).error_class;
  if (error_class.IsEmpty()) {
    return ThrowBindingStatus(env, status.status, status.message);
  }
  const Napi::Object error = error_class.New({
      Napi::Number::New(env, static_cast<double>(status.status)),
      JsString(env, status.message.c_str()),
      JsString(env, status.context.c_str()),
      env.Undefined(),
  });
  if (!env.IsExceptionPending()) {
    (void)napi_throw(env, error);
  }
  return env.Undefined();
}

fm_status_t Workbook::HostFunctionTrampoline(fm_host_call_t* call, void* user_data) {
  auto* record = static_cast<HostFunctionRecord*>(user_data);
  if (record == nullptr || record->workbook == nullptr) {
    return FM_STATUS_BINDING_INVALID_HANDLE;
  }
  Workbook* workbook = record->workbook;
  Napi::Env env = workbook->Env();
  if (env.IsExceptionPending()) {
    return FM_STATUS_BINDING_CALLBACK_EXCEPTION;
  }
  Napi::HandleScope handle_scope(env);
  HostCallbackScope callback_scope(in_host_function_callback_);

  Napi::Object callback_map;
  if (!GetHostFunctionMap(workbook, env, false, &callback_map)) {
    if (env.IsExceptionPending()) {
      return FailHostCall(call, PendingExceptionMessage(env), FM_STATUS_BINDING_CALLBACK_EXCEPTION);
    }
    return FailHostCall(call, "host function callback is no longer available", FM_STATUS_BINDING_CALLBACK_EXCEPTION);
  }
  const std::string record_key = HostFunctionRecordKey(*record);
  const bool has_callback = callback_map.HasOwnProperty(record_key);
  if (env.IsExceptionPending()) {
    return FailHostCall(call, PendingExceptionMessage(env), FM_STATUS_BINDING_CALLBACK_EXCEPTION);
  }
  if (!has_callback) {
    return FailHostCall(call, "host function callback is no longer available", FM_STATUS_BINDING_CALLBACK_EXCEPTION);
  }
  const Napi::Value callback_value = callback_map.Get(record_key);
  if (env.IsExceptionPending()) {
    return FailHostCall(call, PendingExceptionMessage(env), FM_STATUS_BINDING_CALLBACK_EXCEPTION);
  }
  if (!callback_value.IsObject() || callback_value.IsNull()) {
    return FailHostCall(call, "host function callback is no longer available", FM_STATUS_BINDING_CALLBACK_EXCEPTION);
  }
  const Napi::Value invoke_value = callback_value.As<Napi::Object>().Get("invoke");
  if (env.IsExceptionPending()) {
    return FailHostCall(call, PendingExceptionMessage(env), FM_STATUS_BINDING_CALLBACK_EXCEPTION);
  }
  if (!invoke_value.IsFunction()) {
    return FailHostCall(call, "host function callback is no longer available", FM_STATUS_BINDING_CALLBACK_EXCEPTION);
  }

  std::int32_t caller_present = 0;
  fm_host_caller_info_t caller_info = FM_STRUCT_INIT(fm_host_caller_info_t);
  fm_status_t rc = fm_host_call_get_caller(call, &caller_present, &caller_info);
  if (rc != FM_STATUS_OK) {
    return rc;
  }
  std::int32_t date1904 = 0;
  rc = fm_workbook_get_date1904(workbook->handle_, &date1904);
  if (rc != FM_STATUS_OK) {
    return rc;
  }
  Napi::Object call_object = Napi::Object::New(env);
  call_object.Set("date1904", Napi::Boolean::New(env, date1904 != 0));
  if (caller_present != 0) {
    Napi::Object caller = Napi::Object::New(env);
    caller.Set("sheetIndex", Napi::Number::New(env, caller_info.sheet_index));
    Napi::Object cell = Napi::Object::New(env);
    cell.Set("row", Napi::Number::New(env, caller_info.cell.row));
    cell.Set("col", Napi::Number::New(env, caller_info.cell.col));
    caller.Set("cell", cell);
    call_object.Set("caller", caller);
  } else {
    call_object.Set("caller", env.Null());
  }
  const auto token_state = std::make_shared<HostCallTokenState>();
  const Napi::Function create_token = Napi::Function::New(
      env, [token_state](const Napi::CallbackInfo& info) { return CreateHostCallToken(info.Env(), *token_state); },
      "createToken");
  if (env.IsExceptionPending()) {
    return FailHostCall(call, PendingExceptionMessage(env), FM_STATUS_BINDING_CALLBACK_EXCEPTION);
  }
  call_object.Set("createToken", create_token);
  if (env.IsExceptionPending()) {
    return FailHostCall(call, PendingExceptionMessage(env), FM_STATUS_BINDING_CALLBACK_EXCEPTION);
  }

  std::size_t arg_count = 0;
  rc = fm_host_call_get_arg_count(call, &arg_count);
  if (rc != FM_STATUS_OK) {
    return rc;
  }
  if (arg_count > std::numeric_limits<std::uint32_t>::max()) {
    return FailHostCall(call, "too many host function arguments", FM_STATUS_SECURITY_RESOURCE_LIMIT);
  }
  std::vector<Napi::Value> argv;
  argv.reserve(arg_count + 1U);
  argv.emplace_back(call_object);
  for (std::size_t index = 0; index < arg_count; ++index) {
    Napi::Value value;
    rc = HostArgToJs(env, call, index, &value);
    if (rc != FM_STATUS_OK) {
      if (env.IsExceptionPending()) {
        return FailHostCall(call, PendingExceptionMessage(env), FM_STATUS_BINDING_CALLBACK_EXCEPTION);
      }
      return rc;
    }
    argv.emplace_back(value);
  }

  token_state->call = call;
  const Napi::Value result = invoke_value.As<Napi::Function>().Call(env.Undefined(), argv);
  token_state->call = nullptr;
  if (env.IsExceptionPending()) {
    return FailHostCall(call, PendingExceptionMessage(env), FM_STATUS_BINDING_CALLBACK_EXCEPTION);
  }
  if (token_state->created && result.IsUndefined()) {
    return FM_STATUS_OK;
  }
  std::string setter_diagnostic;
  std::string setter_context;
  bool setter_attempted = false;
  rc = SetHostCallbackResult(env, call, result, &setter_diagnostic, &setter_context, &setter_attempted);
  if (token_state->created && setter_attempted && rc != FM_STATUS_OK && active_host_callback_status_ != nullptr &&
      active_host_callback_status_->status == FM_STATUS_OK) {
    active_host_callback_status_->status = rc;
    active_host_callback_status_->message = std::move(setter_diagnostic);
    active_host_callback_status_->context = std::move(setter_context);
  }
  if (env.IsExceptionPending()) {
    return FailHostCall(call, PendingExceptionMessage(env), FM_STATUS_BINDING_CALLBACK_EXCEPTION);
  }
  return rc;
}

void Workbook::HostFunctionCancelTrampoline(std::uint64_t token, void* user_data) {
  auto* const record = static_cast<HostFunctionRecord*>(user_data);
  if (record == nullptr || record->workbook == nullptr || record->workbook->finalizing_host_callbacks_) {
    return;
  }
  Workbook* const workbook = record->workbook;
  Napi::Env env = workbook->Env();
  const HostCleanupExceptionScope exception_scope(env);
  Napi::HandleScope handle_scope(env);
  HostCallbackScope callback_scope(in_host_function_callback_);

  Napi::Object callback_map;
  if (!GetHostFunctionMap(workbook, env, false, &callback_map)) {
    return;
  }
  const std::string record_key = HostFunctionRecordKey(*record);
  const Napi::Value carrier_value = callback_map.Get(record_key);
  if (env.IsExceptionPending() || !carrier_value.IsObject() || carrier_value.IsNull()) {
    return;
  }
  const Napi::Value cancel_value = carrier_value.As<Napi::Object>().Get("cancel");
  if (env.IsExceptionPending() || !cancel_value.IsFunction()) {
    return;
  }
  std::vector<Napi::Value> args;
  args.emplace_back(Napi::Number::New(env, static_cast<double>(token)));
  (void)cancel_value.As<Napi::Function>().Call(env.Undefined(), args);
}

void Workbook::FreeHostFunction(void* user_data) {
  std::unique_ptr<HostFunctionRecord> record(static_cast<HostFunctionRecord*>(user_data));
  if (!record || record->workbook == nullptr || record->workbook->finalizing_host_callbacks_) {
    return;
  }
  Workbook* workbook = record->workbook;
  Napi::Env env = workbook->Env();
  const HostCleanupExceptionScope exception_scope(env);
  Napi::HandleScope handle_scope(env);
  Napi::Object callback_map;
  if (GetHostFunctionMap(workbook, env, false, &callback_map)) {
    callback_map.Delete(HostFunctionRecordKey(*record));
  }
}

}  // namespace formulon_node
