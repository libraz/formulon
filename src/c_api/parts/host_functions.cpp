// Host-function registration, callback accessors and result delivery.

#include "eval/host_functions.h"

#include <cstddef>
#include <cstdint>
#include <cstdlib>
#include <memory>
#include <new>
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
#include "utils/status_macros.h"
#include "value.h"
#include "workbook.h"

using formulon::c_api::parts::begin_counted_edit;
using formulon::c_api::parts::begin_record;
using formulon::c_api::parts::check_flag;
using formulon::c_api::parts::check_index;
using formulon::c_api::parts::check_record_size;
using formulon::c_api::parts::check_tristate;
using formulon::c_api::parts::check_utf8;
using formulon::c_api::parts::check_wb_pointers;
using formulon::c_api::parts::clear_last_error;
using formulon::c_api::parts::element_path;
using formulon::c_api::parts::empty_field;
using formulon::c_api::parts::finish_counted_edit;
using formulon::c_api::parts::finish_status;
using formulon::c_api::parts::invalid_argument;
using formulon::c_api::parts::member_path;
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
using formulon::eval::HostFunctionMode;
using formulon::eval::HostParamKind;

static_assert(FM_HOST_PARAM_KIND_VALUE == static_cast<int>(HostParamKind::kValue));
static_assert(FM_HOST_PARAM_KIND_ARRAY == static_cast<int>(HostParamKind::kArray));
static_assert(FM_HOST_PARAM_KIND_REFERENCE == static_cast<int>(HostParamKind::kReference));
static_assert(FM_HOST_ARG_KIND_VALUE == static_cast<int>(HostArgKind::kValue));
static_assert(FM_HOST_ARG_KIND_ARRAY == static_cast<int>(HostArgKind::kArray));
static_assert(FM_HOST_ARG_KIND_REFERENCE == static_cast<int>(HostArgKind::kReference));
static_assert(FM_HOST_ARG_KIND_OMITTED == static_cast<int>(HostArgKind::kOmitted));
static_assert(FM_HOST_FUNCTION_MODE_SYNC == static_cast<int>(HostFunctionMode::kSync));
static_assert(FM_HOST_FUNCTION_MODE_ASYNC == static_cast<int>(HostFunctionMode::kAsync));
static_assert(FM_HOST_FUNCTION_MODE_STREAM == static_cast<int>(HostFunctionMode::kStream));

struct Registration {
  fm_host_function_cb callback = nullptr;
  void* user_data = nullptr;
  fm_host_user_data_free_cb free_user_data = nullptr;
  fm_host_cancel_cb on_cancel = nullptr;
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

// Area `area_index` of reference argument `arg_index` of `call`.
fm_status_t area_of(const formulon::eval::HostCall& call, std::size_t arg_index, std::size_t area_index,
                    const formulon::eval::HostArea** out) {
  const formulon::eval::HostArg* arg = nullptr;
  if (auto rc = arg_of_kind(call, arg_index, true, &arg); rc != 0) {
    return rc;
  }
  if (auto rc = check_index(area_index, arg->area_count, "area_index"); rc != 0) {
    return rc;
  }
  *out = &arg->areas[area_index];
  return 0;
}

std::size_t value_count(std::uint32_t rows, std::uint32_t cols) {
  return static_cast<std::size_t>(rows) * cols;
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

void invoke_cancel_callback(std::uint64_t token, void* opaque) {
  const auto* registration = static_cast<const Registration*>(opaque);
  registration->on_cancel(token, registration->user_data);
  clear_last_error();
}

void fill_function_info(const formulon::eval::HostFunctionEntry& entry, fm_host_function_info_t* out) {
  const formulon::eval::HostFunctionSpec& spec = entry.spec;
  const auto& registration = *static_cast<const Registration*>(spec.user_data);
  out->name = spec.name.c_str();
  out->description = spec.description.has_value() ? spec.description->c_str() : nullptr;
  out->params = registration.params.empty() ? nullptr : registration.params.data();
  out->params_count = spec.param_count();
  out->repeating_count = spec.repeating_count;
  out->min_arity = spec.min_arity();
  out->max_arity = spec.max_arity();
  out->recalc_always = spec.recalc_always ? 1 : 0;
  out->thread_safe = spec.thread_safe ? 1 : 0;
  out->mode = static_cast<std::int32_t>(spec.mode);
}

// `text` as a non-empty UTF-8 string named `path`.
fm_status_t check_nonempty_text(const char* text, const char* path) {
  if (auto rc = check_utf8({text}); rc != 0) {
    return rc;
  }
  if (text[0] == '\0') {
    return empty_field(path);
  }
  return 0;
}

fm_status_t convert_value(const fm_value_t& in, formulon::Value* out, const char* param,
                          std::optional<std::size_t> index) {
  if (in.kind == FM_VALUE_KIND_PICTURE) {
    *out = formulon::Value::picture(formulon::PicturePayload{in.u.picture_id, 0U}, 0U);
    return 0;
  }
  return value_from_fm(in, out, param, index);
}

fm_status_t convert_result_element(const fm_value_t& in, formulon::Value* out, const char* param,
                                   std::optional<std::size_t> index) {
  if (auto rc = convert_value(in, out, param, index); rc != 0) {
    return rc;
  }
  return finish_status(formulon::eval::check_host_result_element(*out));
}

using ResultScratch = std::unique_ptr<formulon::Value, decltype(&std::free)>;

// Converts a shape-checked array, checking element i before converting element
// i+1 so the first failing element wins. Value is trivially destructible, so
// partially constructed scratch needs only free.
fm_status_t convert_result_elements(const fm_value_t* values, std::uint64_t count, ResultScratch* out) {
  const auto size = static_cast<std::size_t>(count);
  if (size != 0U) {
    out->reset(static_cast<formulon::Value*>(std::malloc(size * sizeof(formulon::Value))));
    if (!*out) {
      return set_binding_error(formulon::FormulonErrorCode::kSecurityResourceLimit,
                               "host result array conversion allocation failed");
    }
  }
  for (std::size_t i = 0; i < size; ++i) {
    formulon::Value converted = formulon::Value::blank();
    if (auto rc = convert_result_element(values[i], &converted, "values", i); rc != 0) {
      return rc;
    }
    ::new (static_cast<void*>(out->get() + i)) formulon::Value(converted);
  }
  return FM_STATUS_OK;
}

fm_status_t finish_post(const formulon::Expected<void, formulon::Error>& result) {
  // The listener may have called another API on this thread.
  if (result) {
    clear_last_error();
  }
  return finish_status(result);
}

fm_status_t apply_add_host_function(formulon::Workbook& book, formulon::eval::HostFunctionSpec engine_spec,
                                    std::unique_ptr<Registration>& registration, const char** out_name) {
  ASSIGN_OR_RETURN_WITH(auto added, book.add_host_function(std::move(engine_spec)), set_last_error);
  // The registered entry owns the strings returned by the metadata getters.
  const formulon::eval::HostFunctionEntry* entry = book.find_host_function(added);
  for (std::size_t i = 0; i < entry->spec.params.size(); ++i) {
    const formulon::eval::HostParamSpec& param = entry->spec.params[i];
    registration->params[i] =
        fm_host_param_t{param.name.c_str(), param.description.has_value() ? param.description->c_str() : nullptr,
                        static_cast<std::int32_t>(param.kind), param.optional ? 1 : 0};
  }
  registration.release();
  *out_name = added.data();
  return 0;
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
    return null_field("spec.callback");
  }
  if (spec->name == nullptr) {
    return null_field("spec.name");
  }
  if (spec->params_count != 0U && spec->params == nullptr) {
    return null_field("spec.params");
  }
  if (spec->params_count > formulon::eval::kMaxHostFunctionParams) {
    return invalid_argument("spec.params_count is more than 255", "params_count=" + std::to_string(spec->params_count));
  }
  for (std::uint32_t i = 0; i < spec->params_count; ++i) {
    if (spec->params[i].name == nullptr) {
      return null_field(member_path(element_path("spec.params", i), "name"));
    }
  }
  if (auto rc = check_utf8(spec->name, "field=spec.name"); rc != 0) {
    return rc;
  }
  if (spec->description != nullptr) {
    if (auto rc = check_utf8(spec->description, "field=spec.description"); rc != 0) {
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
  registration->on_cancel = spec->on_cancel;
  registration->params.resize(spec->params_count);

  for (std::uint32_t i = 0; i < spec->params_count; ++i) {
    const fm_host_param_t& param = spec->params[i];
    const std::string field = element_path("spec.params", i);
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
    // The engine checks this domain (`Workbook::check_add_host_function`) before any edit.
    engine_param.kind = static_cast<formulon::eval::HostParamKind>(param.kind);
    engine_param.optional = param.optional != 0;
    engine_spec.params.push_back(std::move(engine_param));
  }

  if (auto rc = check_tristate(spec->recalc_always, "spec.recalc_always"); rc != 0) {
    return rc;
  }
  if (auto rc = check_tristate(spec->thread_safe, "spec.thread_safe"); rc != 0) {
    return rc;
  }
  engine_spec.repeating_count = spec->repeating_count;
  engine_spec.recalc_always = spec->recalc_always == FM_TRISTATE_TRUE;
  engine_spec.thread_safe = spec->thread_safe == FM_TRISTATE_TRUE;
  // The engine checks this domain (`Workbook::check_add_host_function`) before any edit.
  engine_spec.mode = static_cast<HostFunctionMode>(spec->mode);
  engine_spec.on_cancel = registration->on_cancel == nullptr ? nullptr : &invoke_cancel_callback;
  engine_spec.callback = &invoke_host_callback;
  engine_spec.user_data = registration.get();
  engine_spec.free_user_data = &release_registration;

  formulon::Workbook& book = wb->workbook();
  RETURN_IF_ERROR_WITH(book.check_add_host_function(engine_spec), set_last_error);
  if (fm_status_t gate = begin_counted_edit(wb, formulon::EditSettle::kWhenCounting); gate != 0) {
    return gate;
  }
  const fm_status_t applied = apply_add_host_function(book, std::move(engine_spec), registration, out_name);
  return finish_counted_edit(wb, applied, {1U, true});
}

extern "C" fm_status_t fm_workbook_remove_host_function(fm_workbook_t* wb, const char* name) {
  clear_last_error();
  if (wb == nullptr) {
    return null_argument("wb");
  }
  if (name == nullptr) {
    return null_argument("name");
  }
  if (auto rc = check_nonempty_text(name, "name"); rc != 0) {
    return rc;
  }
  formulon::Workbook& book = wb->workbook();
  RETURN_IF_ERROR_WITH(book.check_remove_host_function(name), set_last_error);
  if (fm_status_t gate = begin_counted_edit(wb, formulon::EditSettle::kWhenCounting); gate != 0) {
    return gate;
  }
  const fm_status_t applied = finish_status(book.remove_host_function(name));
  return finish_counted_edit(wb, applied, formulon::EditPasses{1U, true});
}

extern "C" fm_status_t fm_workbook_clear_host_functions(fm_workbook_t* wb) {
  clear_last_error();
  if (wb == nullptr) {
    return null_argument("wb");
  }
  formulon::Workbook& book = wb->workbook();
  RETURN_IF_ERROR_WITH(book.check_clear_host_functions(), set_last_error);
  const auto settle =
      book.host_function_count() == 0U ? formulon::EditSettle::kNever : formulon::EditSettle::kWhenCounting;
  if (fm_status_t gate = begin_counted_edit(wb, settle); gate != 0) {
    return gate;
  }
  const fm_status_t applied = finish_status(book.clear_host_functions());
  return finish_counted_edit(wb, applied, formulon::EditPasses{1U, true});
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
  fill_function_info(*entry, out);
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
  if (auto rc = check_nonempty_text(name, "name"); rc != 0) {
    return rc;
  }
  *out_present = 0;
  reset_record(out);
  const formulon::eval::HostFunctionEntry* entry = wb->workbook().find_host_function(name);
  if (entry == nullptr) {
    return 0;
  }
  *out_present = 1;
  fill_function_info(*entry, out);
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
  *out_count = value_count(arg->rows, arg->cols);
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
  const std::size_t count = value_count(arg->rows, arg->cols);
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
  const formulon::eval::HostArea* area_ptr = nullptr;
  if (auto rc = area_of(*active, arg_index, area_index, &area_ptr); rc != 0) {
    return rc;
  }
  const formulon::eval::HostArea& area = *area_ptr;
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
  const formulon::eval::HostArea* area_ptr = nullptr;
  if (auto rc = area_of(*active, arg_index, area_index, &area_ptr); rc != 0) {
    return rc;
  }
  const formulon::eval::HostArea& area = *area_ptr;
  *out_count = value_count(area.value_rows, area.value_cols);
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
  const formulon::eval::HostArea* area_ptr = nullptr;
  if (auto rc = area_of(*active, arg_index, area_index, &area_ptr); rc != 0) {
    return rc;
  }
  const formulon::eval::HostArea& area = *area_ptr;
  const std::size_t count = value_count(area.value_rows, area.value_cols);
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
  if (auto rc = begin_record(out); rc != 0) {
    return rc;
  }
  *out_present = 0;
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
  RETURN_IF_ERROR_WITH(active->check_result_shape(1U, 1U), set_last_error);
  formulon::Value converted = formulon::Value::blank();
  if (auto rc = convert_value(*value, &converted, "value", std::nullopt); rc != 0) {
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
  RETURN_IF_ERROR_WITH(active->check_result_shape(rows, columns), set_last_error);
  ResultScratch converted(nullptr, &std::free);
  if (auto rc = convert_result_elements(values, count, &converted); rc != 0) {
    return rc;
  }
  return finish_status(active->set_result_array(rows, columns, converted.get()));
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
  if (auto rc = check_nonempty_text(message, "message"); rc != 0) {
    return rc;
  }
  active->set_error_message(message);
  return 0;
}

extern "C" fm_status_t fm_host_call_create_token(fm_host_call_t* call, uint64_t* out_token) {
  clear_last_error();
  formulon::eval::HostCall* active = nullptr;
  if (auto rc = active_call_mutable(call, &active); rc != 0) {
    return rc;
  }
  if (out_token == nullptr) {
    return null_argument("out_token");
  }
  ASSIGN_OR_RETURN_WITH(auto token, active->create_token(), set_last_error);
  *out_token = token;
  return FM_STATUS_OK;
}

extern "C" fm_status_t fm_workbook_post_host_result_value(fm_workbook_t* wb, uint64_t token, const fm_value_t* value,
                                                          int32_t is_final) {
  clear_last_error();
  if (wb == nullptr) {
    return null_argument("wb");
  }
  if (value == nullptr && is_final != 1) {
    return null_argument("value");
  }
  if (auto rc = check_flag(is_final, "is_final"); rc != 0) {
    return rc;
  }
  formulon::Value converted = formulon::Value::blank();
  if (value != nullptr) {
    if (auto rc = convert_result_element(*value, &converted, "value", std::nullopt); rc != 0) {
      return rc;
    }
  }
  return finish_post(wb->workbook_before_refresh_on_load().post_host_result_value(
      token, value == nullptr ? nullptr : &converted, is_final != 0));
}

extern "C" fm_status_t fm_workbook_post_host_result_array(fm_workbook_t* wb, uint64_t token, uint32_t rows,
                                                          uint32_t columns, const fm_value_t* values,
                                                          int32_t is_final) {
  clear_last_error();
  if (wb == nullptr) {
    return null_argument("wb");
  }
  const std::uint64_t count = static_cast<std::uint64_t>(rows) * columns;
  if (values == nullptr && count != 0U) {
    return null_argument("values");
  }
  if (auto rc = check_flag(is_final, "is_final"); rc != 0) {
    return rc;
  }
  RETURN_IF_ERROR_WITH(formulon::eval::check_host_result_shape(rows, columns), set_last_error);
  // The shape check bounds the allocation, including on wasm32.
  ResultScratch scratch(nullptr, &std::free);
  if (auto rc = convert_result_elements(values, count, &scratch); rc != 0) {
    return rc;
  }
  return finish_post(
      wb->workbook_before_refresh_on_load().post_host_result_array(token, rows, columns, scratch.get(), is_final != 0));
}

extern "C" fm_status_t fm_workbook_post_host_failure(fm_workbook_t* wb, uint64_t token, const char* message) {
  clear_last_error();
  if (wb == nullptr) {
    return null_argument("wb");
  }
  const std::optional<std::string_view> text =
      message == nullptr ? std::nullopt : std::optional<std::string_view>(message);
  return finish_post(wb->workbook_before_refresh_on_load().post_host_failure(token, text));
}

extern "C" fm_status_t fm_workbook_set_host_result_listener(fm_workbook_t* wb, fm_host_result_listener_cb listener,
                                                            void* user_data) {
  clear_last_error();
  if (wb == nullptr) {
    return null_argument("wb");
  }
  wb->workbook_before_refresh_on_load().set_host_result_listener(listener, user_data);
  return FM_STATUS_OK;
}

extern "C" fm_status_t fm_workbook_has_pending_host_calls(const fm_workbook_t* wb, int32_t* out_has_pending) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {out_has_pending}); rc != 0) {
    return rc;
  }
  *out_has_pending = wb->workbook_before_refresh_on_load().has_pending_host_calls() ? 1 : 0;
  return FM_STATUS_OK;
}
