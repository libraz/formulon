#pragma once

#include <cstdint>
#include <string>

#include "c_api/formulon_c.h"
#include "formulon_c_host_function_case_support.h"

// Registers a host function for a C ABI test; the default callback returns 1.
namespace formulon::test_support::host_function_case_support {

extern "C" inline fm_status_t ReturnOne(fm_host_call_t* call, void*) {
  const fm_value_t result = Number(1.0);
  return fm_host_call_set_result_value(call, &result);
}

inline fm_status_t AddFunction(fm_workbook_t* wb, const std::string& name, fm_host_function_cb callback = &ReturnOne,
                               void* user_data = nullptr, const fm_host_param_t* params = nullptr,
                               uint32_t params_count = 0, uint32_t repeating_count = 0,
                               int32_t recalc_always = FM_TRISTATE_FALSE, const char* description = nullptr,
                               int32_t thread_safe = FM_TRISTATE_FALSE, const char** out_name = nullptr) {
  const char* ignored_name = nullptr;
  if (out_name == nullptr)
    out_name = &ignored_name;
  fm_host_function_spec_t spec = FM_STRUCT_INIT(fm_host_function_spec_t);
  spec.name = name.c_str();
  spec.description = description;
  spec.params = params;
  spec.params_count = params_count;
  spec.repeating_count = repeating_count;
  spec.recalc_always = recalc_always;
  spec.thread_safe = thread_safe;
  spec.callback = callback;
  spec.user_data = user_data;
  return fm_workbook_add_host_function(wb, &spec, out_name);
}

}  // namespace formulon::test_support::host_function_case_support
