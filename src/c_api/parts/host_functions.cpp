// Synchronous host-function registration and callback accessors.

#include "eval/host_functions.h"

#include <cstddef>
#include <cstdint>
#include <memory>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "c_api/formulon_c.h"
#include "c_api/parts/common.h"
#include "c_api/parts/struct_v1_sizes.h"
#include "eval/host_call.h"
#include "utils/error.h"
#include "value.h"
#include "workbook.h"

using formulon::c_api::parts::check_enum_domain;
using formulon::c_api::parts::check_flag;
using formulon::c_api::parts::check_index;
using formulon::c_api::parts::check_record_size;
using formulon::c_api::parts::check_utf8;
using formulon::c_api::parts::clear_last_error;
using formulon::c_api::parts::finish_status;
using formulon::c_api::parts::invalid_argument;
using formulon::c_api::parts::null_argument;
using formulon::c_api::parts::null_field;
using formulon::c_api::parts::reset_record;
using formulon::c_api::parts::set_binding_error;
using formulon::c_api::parts::set_last_error;
using formulon::c_api::parts::TextStore;
using formulon::c_api::parts::value_from_fm;
using formulon::c_api::parts::value_to_fm;

namespace {

using formulon::eval::HostArgKind;
using formulon::eval::HostParamKind;

static_assert(FM_HOST_PARAM_KIND_VALUE == static_cast<int>(HostParamKind::kValue));
static_assert(FM_HOST_PARAM_KIND_ARRAY == static_cast<int>(HostParamKind::kArray));
static_assert(FM_HOST_PARAM_KIND_REFERENCE == static_cast<int>(HostParamKind::kReference));
static_assert(FM_HOST_ARG_KIND_VALUE == static_cast<int>(HostArgKind::kValue));
static_assert(FM_HOST_ARG_KIND_ARRAY == static_cast<int>(HostArgKind::kArray));
static_assert(FM_HOST_ARG_KIND_REFERENCE == static_cast<int>(HostArgKind::kReference));
static_assert(FM_HOST_ARG_KIND_OMITTED == static_cast<int>(HostArgKind::kOmitted));

struct Registration {
  fm_host_function_cb callback = nullptr;
  void* user_data = nullptr;
  fm_host_user_data_free_cb free_user_data = nullptr;
  std::vector<fm_host_param_t> params;
};

struct CallFrame {
  const formulon::eval::HostCall* call;
  // Built on the first text read, so a callback that reads no text allocates nothing.
  std::optional<TextStore> text;
  CallFrame* previous;
};

thread_local CallFrame* g_call_frame = nullptr;

class ScopedCallFrame {
 public:
  explicit ScopedCallFrame(const formulon::eval::HostCall& call) : frame_{&call, {}, g_call_frame} {
    g_call_frame = &frame_;
  }

  ~ScopedCallFrame() { g_call_frame = frame_.previous; }

  ScopedCallFrame(const ScopedCallFrame&) = delete;
  ScopedCallFrame& operator=(const ScopedCallFrame&) = delete;

 private:
  CallFrame frame_;
};

fm_status_t active_call(const fm_host_call_t* handle, const formulon::eval::HostCall** out) {
  if (handle == nullptr) {
    return null_argument("call");
  }
  const auto* call = reinterpret_cast<const formulon::eval::HostCall*>(handle);
  if (g_call_frame == nullptr || g_call_frame->call != call) {
    return set_binding_error(formulon::FormulonErrorCode::kBindingInvalidHandle, "host call handle is not active");
  }
  *out = call;
  return 0;
}

// The active frame's text store, which keeps returned text valid until the callback returns.
TextStore& frame_text() {
  if (!g_call_frame->text.has_value()) {
    g_call_frame->text.emplace();
  }
  return *g_call_frame->text;
}

// Argument `arg_index` of `call`, refused unless its reference-ness is `reference`.
fm_status_t arg_of_kind(const formulon::eval::HostCall& call, std::size_t arg_index, bool reference,
                        const formulon::eval::HostArg** out) {
  if (auto rc = check_index(arg_index, call.arg_count(), "arg_index"); rc != 0) {
    return rc;
  }
  const formulon::eval::HostArg& arg = call.arg(static_cast<std::uint32_t>(arg_index));
  const bool is_reference = arg.kind == formulon::eval::HostArgKind::kReference;
  if (is_reference && !reference) {
    return invalid_argument("arg_index names a reference argument", "arg_index=" + std::to_string(arg_index));
  }
  if (!is_reference && reference) {
    return invalid_argument("arg_index names an argument that is not a reference",
                            "arg_index=" + std::to_string(arg_index));
  }
  *out = &arg;
  return 0;
}

fm_status_t active_call_mutable(fm_host_call_t* handle, formulon::eval::HostCall** out) {
  const formulon::eval::HostCall* call = nullptr;
  if (auto rc = active_call(handle, &call); rc != 0) {
    return rc;
  }
  *out = const_cast<formulon::eval::HostCall*>(call);
  return 0;
}

void release_registration(void* opaque) {
  std::unique_ptr<Registration> registration(static_cast<Registration*>(opaque));
  if (registration->free_user_data != nullptr) {
    registration->free_user_data(registration->user_data);
    clear_last_error();
  }
}

formulon::eval::HostCallOutcome invoke_host_callback(formulon::eval::HostCall& call, void* opaque) {
  auto* registration = static_cast<Registration*>(opaque);
  ScopedCallFrame frame(call);
  fm_host_call_t* handle = reinterpret_cast<fm_host_call_t*>(&call);
  const fm_status_t status = registration->callback(handle, registration->user_data);
  // Diagnostics from accessors are for the callback. The outer workbook
  // operation reports its own status.
  clear_last_error();
  return status == FM_STATUS_OK ? formulon::eval::HostCallOutcome::kOk : formulon::eval::HostCallOutcome::kFailed;
}

void fill_function_info(const formulon::eval::HostFunctionEntry& entry, const Registration& registration,
                        fm_host_function_info_t* out) {
  const formulon::eval::HostFunctionSpec& spec = entry.spec;
  out->name = spec.name.c_str();
  out->description = spec.description.has_value() ? spec.description->c_str() : nullptr;
  out->params = registration.params.empty() ? nullptr : registration.params.data();
  out->params_count = spec.param_count();
  out->repeating_count = spec.repeating_count;
  out->min_arity = spec.min_arity();
  out->max_arity = spec.max_arity();
  out->recalc_always = spec.recalc_always ? 1 : 0;
  out->thread_safe = spec.thread_safe ? 1 : 0;
}

fm_status_t convert_value(const fm_value_t& in, formulon::Value* out) {
  if (in.kind == FM_VALUE_KIND_PICTURE) {
    *out = formulon::Value::picture(formulon::PicturePayload{in.u.picture_id, 0U}, 0U);
    return 0;
  }
  return value_from_fm(in, out);
}

}  // namespace

extern "C" fm_status_t fm_workbook_add_host_function(fm_workbook_t* wb, const fm_host_function_spec_t* spec,
                                                     const char** out_name) {
  clear_last_error();
  if (wb == nullptr) {
    return null_argument("wb");
  }
  if (spec == nullptr || out_name == nullptr) {
    return null_argument();
  }
  *out_name = nullptr;
  if (auto rc = check_record_size(*spec); rc != 0) {
    return rc;
  }
  if (spec->callback == nullptr) {
    return null_field("callback");
  }
  if (spec->name == nullptr) {
    return null_field("name");
  }
  if (spec->params_count != 0U && spec->params == nullptr) {
    return null_field("params");
  }
  if (spec->params_count > formulon::eval::kMaxHostFunctionParams) {
    return invalid_argument("params_count is more than 255", "params_count=" + std::to_string(spec->params_count));
  }
  for (std::uint32_t i = 0; i < spec->params_count; ++i) {
    if (spec->params[i].name == nullptr) {
      return null_field("params[" + std::to_string(i) + "].name");
    }
  }
  if (auto rc = check_utf8(spec->name, "field=name"); rc != 0) {
    return rc;
  }
  if (spec->description != nullptr) {
    if (auto rc = check_utf8(spec->description, "field=description"); rc != 0) {
      return rc;
    }
  }
  formulon::eval::HostFunctionSpec engine_spec;
  engine_spec.name = spec->name;
  if (spec->description != nullptr) {
    engine_spec.description = spec->description;
  }
  engine_spec.params.reserve(spec->params_count);
  auto registration = std::make_unique<Registration>();
  registration->callback = spec->callback;
  registration->user_data = spec->user_data;
  registration->free_user_data = spec->free_user_data;
  registration->params.resize(spec->params_count);

  for (std::uint32_t i = 0; i < spec->params_count; ++i) {
    const fm_host_param_t& param = spec->params[i];
    const std::string field = "params[" + std::to_string(i) + "]";
    if (auto rc = check_utf8(param.name, "field", field + ".name"); rc != 0) {
      return rc;
    }
    if (param.description != nullptr) {
      if (auto rc = check_utf8(param.description, "field", field + ".description"); rc != 0) {
        return rc;
      }
    }
    if (auto rc = check_flag(param.optional, (field + ".optional").c_str()); rc != 0) {
      return rc;
    }
    formulon::eval::HostParamSpec engine_param;
    engine_param.name = param.name;
    if (param.description != nullptr) {
      engine_param.description = param.description;
    }
    engine_param.kind = static_cast<formulon::eval::HostParamKind>(param.kind);
    engine_param.optional = param.optional != 0;
    engine_spec.params.push_back(std::move(engine_param));
  }

  if (auto rc = check_enum_domain(spec->recalc_always, FM_TRISTATE_DEFAULT, FM_TRISTATE_TRUE, "recalc_always");
      rc != 0) {
    return rc;
  }
  if (auto rc = check_enum_domain(spec->thread_safe, FM_TRISTATE_DEFAULT, FM_TRISTATE_TRUE, "thread_safe"); rc != 0) {
    return rc;
  }
  engine_spec.repeating_count = spec->repeating_count;
  engine_spec.recalc_always = spec->recalc_always == FM_TRISTATE_TRUE;
  engine_spec.thread_safe = spec->thread_safe == FM_TRISTATE_TRUE;
  engine_spec.callback = &invoke_host_callback;
  engine_spec.user_data = registration.get();
  engine_spec.free_user_data = &release_registration;

  formulon::Workbook& book = wb->workbook();
  auto added = book.add_host_function(std::move(engine_spec));
  if (!added) {
    return set_last_error(added.error());
  }
  // The registered entry owns the strings returned by the metadata getters.
  const formulon::eval::HostFunctionEntry* entry = book.find_host_function(added.value());
  for (std::size_t i = 0; i < entry->spec.params.size(); ++i) {
    const formulon::eval::HostParamSpec& param = entry->spec.params[i];
    registration->params[i] =
        fm_host_param_t{param.name.c_str(), param.description.has_value() ? param.description->c_str() : nullptr,
                        static_cast<std::int32_t>(param.kind), param.optional ? 1 : 0};
  }
  registration.release();
  *out_name = added.value().data();
  return 0;
}

extern "C" fm_status_t fm_workbook_remove_host_function(fm_workbook_t* wb, const char* name) {
  clear_last_error();
  if (wb == nullptr) {
    return null_argument("wb");
  }
  if (name == nullptr) {
    return null_argument("name");
  }
  if (auto rc = check_utf8({name}); rc != 0) {
    return rc;
  }
  if (name[0] == '\0') {
    return invalid_argument("name must not be empty", "field=name");
  }
  return finish_status(wb->workbook().remove_host_function(name));
}

extern "C" fm_status_t fm_workbook_clear_host_functions(fm_workbook_t* wb) {
  clear_last_error();
  if (wb == nullptr) {
    return null_argument("wb");
  }
  return finish_status(wb->workbook().clear_host_functions());
}

extern "C" fm_status_t fm_workbook_get_host_function_count(const fm_workbook_t* wb, size_t* out_count) {
  clear_last_error();
  if (wb == nullptr) {
    return null_argument("wb");
  }
  if (out_count == nullptr) {
    return null_argument("out_count");
  }
  *out_count = wb->workbook().host_function_count();
  return 0;
}

extern "C" fm_status_t fm_workbook_get_host_function_at(const fm_workbook_t* wb, size_t index,
                                                        fm_host_function_info_t* out) {
  clear_last_error();
  if (wb == nullptr) {
    return null_argument("wb");
  }
  if (out == nullptr) {
    return null_argument("out");
  }
  if (auto rc = check_record_size(*out); rc != 0) {
    return rc;
  }
  const formulon::Workbook& book = wb->workbook();
  const formulon::eval::HostFunctionEntry* entry = book.host_function_at(index);
  if (entry == nullptr) {
    return check_index(index, book.host_function_count(), "index");
  }
  reset_record(out);
  auto* registration = static_cast<Registration*>(entry->spec.user_data);
  fill_function_info(*entry, *registration, out);
  return 0;
}

extern "C" fm_status_t fm_workbook_get_host_function(const fm_workbook_t* wb, const char* name, int32_t* out_present,
                                                     fm_host_function_info_t* out) {
  clear_last_error();
  if (wb == nullptr) {
    return null_argument("wb");
  }
  if (name == nullptr || out_present == nullptr || out == nullptr) {
    return null_argument();
  }
  if (auto rc = check_record_size(*out); rc != 0) {
    return rc;
  }
  if (auto rc = check_utf8({name}); rc != 0) {
    return rc;
  }
  if (name[0] == '\0') {
    return invalid_argument("name must not be empty", "field=name");
  }
  *out_present = 0;
  reset_record(out);
  const formulon::eval::HostFunctionEntry* entry = wb->workbook().find_host_function(name);
  if (entry == nullptr) {
    return 0;
  }
  *out_present = 1;
  auto* registration = static_cast<Registration*>(entry->spec.user_data);
  fill_function_info(*entry, *registration, out);
  return 0;
}

extern "C" fm_status_t fm_host_call_get_arg_count(const fm_host_call_t* call, size_t* out_count) {
  clear_last_error();
  const formulon::eval::HostCall* active = nullptr;
  if (auto rc = active_call(call, &active); rc != 0) {
    return rc;
  }
  if (out_count == nullptr) {
    return null_argument("out_count");
  }
  *out_count = active->arg_count();
  return 0;
}

extern "C" fm_status_t fm_host_call_get_arg_kind(const fm_host_call_t* call, size_t arg_index, int32_t* out_kind) {
  clear_last_error();
  const formulon::eval::HostCall* active = nullptr;
  if (auto rc = active_call(call, &active); rc != 0) {
    return rc;
  }
  if (out_kind == nullptr) {
    return null_argument("out_kind");
  }
  if (auto rc = check_index(arg_index, active->arg_count(), "arg_index"); rc != 0) {
    return rc;
  }
  *out_kind = static_cast<std::int32_t>(active->arg(static_cast<std::uint32_t>(arg_index)).kind);
  return 0;
}

extern "C" fm_status_t fm_host_call_get_arg_dimensions(const fm_host_call_t* call, size_t arg_index, uint32_t* out_rows,
                                                       uint32_t* out_columns) {
  clear_last_error();
  const formulon::eval::HostCall* active = nullptr;
  if (auto rc = active_call(call, &active); rc != 0) {
    return rc;
  }
  if (out_rows == nullptr || out_columns == nullptr) {
    return null_argument();
  }
  const formulon::eval::HostArg* arg = nullptr;
  if (auto rc = arg_of_kind(*active, arg_index, false, &arg); rc != 0) {
    return rc;
  }
  *out_rows = arg->rows;
  *out_columns = arg->cols;
  return 0;
}

extern "C" fm_status_t fm_host_call_get_arg_value_count(const fm_host_call_t* call, size_t arg_index,
                                                        size_t* out_count) {
  clear_last_error();
  const formulon::eval::HostCall* active = nullptr;
  if (auto rc = active_call(call, &active); rc != 0) {
    return rc;
  }
  if (out_count == nullptr) {
    return null_argument("out_count");
  }
  const formulon::eval::HostArg* arg = nullptr;
  if (auto rc = arg_of_kind(*active, arg_index, false, &arg); rc != 0) {
    return rc;
  }
  *out_count = static_cast<std::size_t>(arg->rows) * arg->cols;
  return 0;
}

extern "C" fm_status_t fm_host_call_get_arg_value_at(const fm_host_call_t* call, size_t arg_index, size_t value_index,
                                                     fm_value_t* out) {
  clear_last_error();
  const formulon::eval::HostCall* active = nullptr;
  if (auto rc = active_call(call, &active); rc != 0) {
    return rc;
  }
  if (out == nullptr) {
    return null_argument("out");
  }
  const formulon::eval::HostArg* arg = nullptr;
  if (auto rc = arg_of_kind(*active, arg_index, false, &arg); rc != 0) {
    return rc;
  }
  const std::size_t count = static_cast<std::size_t>(arg->rows) * arg->cols;
  if (auto rc = check_index(value_index, count, "value_index"); rc != 0) {
    return rc;
  }
  value_to_fm(arg->values[value_index], frame_text(), out);
  return 0;
}

extern "C" fm_status_t fm_host_call_get_arg_area_count(const fm_host_call_t* call, size_t arg_index,
                                                       size_t* out_count) {
  clear_last_error();
  const formulon::eval::HostCall* active = nullptr;
  if (auto rc = active_call(call, &active); rc != 0) {
    return rc;
  }
  if (out_count == nullptr) {
    return null_argument("out_count");
  }
  const formulon::eval::HostArg* arg = nullptr;
  if (auto rc = arg_of_kind(*active, arg_index, true, &arg); rc != 0) {
    return rc;
  }
  *out_count = arg->area_count;
  return 0;
}

extern "C" fm_status_t fm_host_call_get_arg_area_at(const fm_host_call_t* call, size_t arg_index, size_t area_index,
                                                    fm_host_area_info_t* out) {
  clear_last_error();
  const formulon::eval::HostCall* active = nullptr;
  if (auto rc = active_call(call, &active); rc != 0) {
    return rc;
  }
  if (out == nullptr) {
    return null_argument("out");
  }
  if (auto rc = check_record_size(*out); rc != 0) {
    return rc;
  }
  const formulon::eval::HostArg* arg = nullptr;
  if (auto rc = arg_of_kind(*active, arg_index, true, &arg); rc != 0) {
    return rc;
  }
  if (auto rc = check_index(area_index, arg->area_count, "area_index"); rc != 0) {
    return rc;
  }
  const formulon::eval::HostArea& area = arg->areas[area_index];
  reset_record(out);
  out->range =
      fm_sheet_rect_t{area.sheet_index, fm_cell_rect_t{area.row_first, area.col_first, area.row_last, area.col_last}};
  out->sheet_name = formulon::c_api::parts::store_cstr(frame_text(), area.sheet_name);
  out->rows = area.value_rows;
  out->columns = area.value_cols;
  return 0;
}

extern "C" fm_status_t fm_host_call_get_arg_area_value_count(const fm_host_call_t* call, size_t arg_index,
                                                             size_t area_index, size_t* out_count) {
  clear_last_error();
  const formulon::eval::HostCall* active = nullptr;
  if (auto rc = active_call(call, &active); rc != 0) {
    return rc;
  }
  if (out_count == nullptr) {
    return null_argument("out_count");
  }
  const formulon::eval::HostArg* arg = nullptr;
  if (auto rc = arg_of_kind(*active, arg_index, true, &arg); rc != 0) {
    return rc;
  }
  if (auto rc = check_index(area_index, arg->area_count, "area_index"); rc != 0) {
    return rc;
  }
  const formulon::eval::HostArea& area = arg->areas[area_index];
  *out_count = static_cast<std::size_t>(area.value_rows) * area.value_cols;
  return 0;
}

extern "C" fm_status_t fm_host_call_get_arg_area_value_at(const fm_host_call_t* call, size_t arg_index,
                                                          size_t area_index, size_t value_index, fm_value_t* out) {
  clear_last_error();
  const formulon::eval::HostCall* active = nullptr;
  if (auto rc = active_call(call, &active); rc != 0) {
    return rc;
  }
  if (out == nullptr) {
    return null_argument("out");
  }
  const formulon::eval::HostArg* arg = nullptr;
  if (auto rc = arg_of_kind(*active, arg_index, true, &arg); rc != 0) {
    return rc;
  }
  if (auto rc = check_index(area_index, arg->area_count, "area_index"); rc != 0) {
    return rc;
  }
  const formulon::eval::HostArea& area = arg->areas[area_index];
  const std::size_t count = static_cast<std::size_t>(area.value_rows) * area.value_cols;
  if (auto rc = check_index(value_index, count, "value_index"); rc != 0) {
    return rc;
  }
  value_to_fm(area.values[value_index], frame_text(), out);
  return 0;
}

extern "C" fm_status_t fm_host_call_get_caller(const fm_host_call_t* call, int32_t* out_present,
                                               fm_host_caller_info_t* out) {
  clear_last_error();
  const formulon::eval::HostCall* active = nullptr;
  if (auto rc = active_call(call, &active); rc != 0) {
    return rc;
  }
  if (out_present == nullptr || out == nullptr) {
    return null_argument();
  }
  if (auto rc = check_record_size(*out); rc != 0) {
    return rc;
  }
  *out_present = 0;
  reset_record(out);
  if (!active->caller().has_value()) {
    return 0;
  }
  const formulon::eval::HostCaller& caller = *active->caller();
  *out_present = 1;
  out->sheet_index = caller.sheet_index;
  out->cell = fm_cell_address_t{caller.row, caller.col};
  return 0;
}

extern "C" fm_status_t fm_host_call_set_result_value(fm_host_call_t* call, const fm_value_t* value) {
  clear_last_error();
  formulon::eval::HostCall* active = nullptr;
  if (auto rc = active_call_mutable(call, &active); rc != 0) {
    return rc;
  }
  if (value == nullptr) {
    return null_argument("value");
  }
  if (auto shape = active->check_result_shape(1U, 1U); !shape) {
    return set_last_error(shape.error());
  }
  formulon::Value converted = formulon::Value::blank();
  if (auto rc = convert_value(*value, &converted); rc != 0) {
    return rc;
  }
  return finish_status(active->set_result_value(converted));
}

extern "C" fm_status_t fm_host_call_set_result_array(fm_host_call_t* call, uint32_t rows, uint32_t columns,
                                                     const fm_value_t* values) {
  clear_last_error();
  formulon::eval::HostCall* active = nullptr;
  if (auto rc = active_call_mutable(call, &active); rc != 0) {
    return rc;
  }
  const std::uint64_t count = static_cast<std::uint64_t>(rows) * columns;
  if (values == nullptr && count != 0U) {
    return null_argument("values");
  }
  // Bounds `count` before the copy.
  if (auto shape = active->check_result_shape(rows, columns); !shape) {
    return set_last_error(shape.error());
  }
  std::vector<formulon::Value> converted;
  converted.reserve(static_cast<std::size_t>(count));
  for (std::size_t i = 0; i < static_cast<std::size_t>(count); ++i) {
    formulon::Value value = formulon::Value::blank();
    if (auto rc = convert_value(values[i], &value); rc != 0) {
      return rc;
    }
    converted.push_back(value);
  }
  return finish_status(active->set_result_array(rows, columns, converted.empty() ? nullptr : converted.data()));
}

extern "C" fm_status_t fm_host_call_set_error_message(fm_host_call_t* call, const char* message) {
  clear_last_error();
  formulon::eval::HostCall* active = nullptr;
  if (auto rc = active_call_mutable(call, &active); rc != 0) {
    return rc;
  }
  if (message == nullptr) {
    return null_argument("message");
  }
  if (auto rc = check_utf8({message}); rc != 0) {
    return rc;
  }
  if (message[0] == '\0') {
    return invalid_argument("message must not be empty", "field=message");
  }
  active->set_error_message(message);
  return 0;
}
