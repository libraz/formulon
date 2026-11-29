// C ABI integration tests for synchronous host functions. The shared table is
// the cross-binding contract; named tests cover behavior visible only in C.

#include <algorithm>
#include <cctype>
#include <cmath>
#include <cstddef>
#include <cstdint>
#include <cstring>
#include <deque>
#include <limits>
#include <memory>
#include <string>
#include <utility>
#include <vector>

#include "c_api/formulon_c.h"
#include "formulon_c_out_index.h"
#include "formulon_c_setters.h"
#include "gtest/gtest.h"
#include "support/json_cases.h"
#include "value.h"

namespace {

using formulon::test_support::Json;

struct WorkbookGuard {
  fm_workbook_t* handle = nullptr;
  ~WorkbookGuard() { fm_workbook_destroy(handle); }
  WorkbookGuard() = default;
  WorkbookGuard(const WorkbookGuard&) = delete;
  WorkbookGuard& operator=(const WorkbookGuard&) = delete;
};

struct ValueArrayGuard {
  fm_value_array_t* handle = nullptr;
  ~ValueArrayGuard() { fm_value_array_destroy(handle); }
  ValueArrayGuard() = default;
  ValueArrayGuard(const ValueArrayGuard&) = delete;
  ValueArrayGuard& operator=(const ValueArrayGuard&) = delete;
};

bool LoadCases(Json* out) {
  return formulon::test_support::LoadRepoJson(__FILE__, "tests/c_api/", "tools/api/host_function_cases.json", out);
}

bool OnlyHasC(const Json& row) {
  const Json* only = row.Find("only");
  if (only == nullptr)
    return true;
  for (const Json& surface : only->items) {
    if (surface.kind == Json::Kind::kString && surface.text == "c")
      return true;
  }
  return false;
}

bool HasCStatus(const Json& row) {
  const Json* status = row.Find("c_status");
  return status != nullptr && status->kind == Json::Kind::kString;
}

std::int32_t ErrorOrdinal(const std::string& name) {
  if (name == "Null")
    return static_cast<std::int32_t>(formulon::ErrorCode::Null);
  if (name == "Div0")
    return static_cast<std::int32_t>(formulon::ErrorCode::Div0);
  if (name == "Value")
    return static_cast<std::int32_t>(formulon::ErrorCode::Value);
  if (name == "Ref")
    return static_cast<std::int32_t>(formulon::ErrorCode::Ref);
  if (name == "Name")
    return static_cast<std::int32_t>(formulon::ErrorCode::Name);
  if (name == "Num")
    return static_cast<std::int32_t>(formulon::ErrorCode::Num);
  if (name == "NA")
    return static_cast<std::int32_t>(formulon::ErrorCode::NA);
  if (name == "GettingData")
    return static_cast<std::int32_t>(formulon::ErrorCode::GettingData);
  if (name == "Spill")
    return static_cast<std::int32_t>(formulon::ErrorCode::Spill);
  if (name == "Calc")
    return static_cast<std::int32_t>(formulon::ErrorCode::Calc);
  if (name == "Field")
    return static_cast<std::int32_t>(formulon::ErrorCode::Field);
  if (name == "Blocked")
    return static_cast<std::int32_t>(formulon::ErrorCode::Blocked);
  if (name == "Connect")
    return static_cast<std::int32_t>(formulon::ErrorCode::Connect);
  if (name == "External")
    return static_cast<std::int32_t>(formulon::ErrorCode::External);
  if (name == "Busy")
    return static_cast<std::int32_t>(formulon::ErrorCode::Busy);
  if (name == "Python")
    return static_cast<std::int32_t>(formulon::ErrorCode::Python);
  return static_cast<std::int32_t>(formulon::ErrorCode::Unknown);
}

std::string Bytes(const Json& bytes) {
  std::string value;
  value.reserve(bytes.items.size());
  for (const Json& byte : bytes.items)
    value.push_back(static_cast<char>(static_cast<unsigned char>(byte.number)));
  return value;
}

fm_value_t Number(double number) {
  fm_value_t value{};
  value.kind = FM_VALUE_KIND_NUMBER;
  value.u.number = number;
  return value;
}

fm_value_t ValueFromJson(const Json& json, std::vector<std::string>* backing) {
  fm_value_t value{};
  if (json.kind == Json::Kind::kNull) {
    value.kind = FM_VALUE_KIND_BLANK;
  } else if (json.kind == Json::Kind::kNumber) {
    value.kind = FM_VALUE_KIND_NUMBER;
    value.u.number = json.number;
  } else if (json.kind == Json::Kind::kBool) {
    value.kind = FM_VALUE_KIND_BOOL;
    value.u.boolean = json.boolean ? 1 : 0;
  } else if (json.kind == Json::Kind::kString) {
    backing->push_back(json.text);
    value.kind = FM_VALUE_KIND_TEXT;
    value.u.text = backing->back().c_str();
  } else if (json.kind == Json::Kind::kObject && json.Find("error") != nullptr) {
    value.kind = FM_VALUE_KIND_ERROR;
    value.u.error_code = ErrorOrdinal(json.At("error").text);
  } else if (json.kind == Json::Kind::kObject && json.Find("utf8") != nullptr) {
    backing->push_back(Bytes(json.At("utf8")));
    value.kind = FM_VALUE_KIND_TEXT;
    value.u.text = backing->back().c_str();
  } else {
    ADD_FAILURE() << "unrecognised value shape in the case table";
    value.kind = FM_VALUE_KIND_BLANK;
  }
  return value;
}

void RecordFailure(std::vector<std::string>* failures, const std::string& message) {
  failures->push_back(message);
}

void CompareValue(const fm_value_t& actual, const Json& expected, std::vector<std::string>* failures,
                  const std::string& path) {
  bool equal = false;
  if (expected.kind == Json::Kind::kNull) {
    equal = actual.kind == FM_VALUE_KIND_BLANK;
  } else if (expected.kind == Json::Kind::kNumber) {
    equal = actual.kind == FM_VALUE_KIND_NUMBER && actual.u.number == expected.number;
    if (equal && expected.number == 0.0)
      equal = std::signbit(actual.u.number) == std::signbit(expected.number);
  } else if (expected.kind == Json::Kind::kBool) {
    equal = actual.kind == FM_VALUE_KIND_BOOL && (actual.u.boolean != 0) == expected.boolean;
  } else if (expected.kind == Json::Kind::kString) {
    equal = actual.kind == FM_VALUE_KIND_TEXT && actual.u.text != nullptr && expected.text == actual.u.text;
  } else if (expected.kind == Json::Kind::kObject && expected.Find("error") != nullptr) {
    equal = actual.kind == FM_VALUE_KIND_ERROR && actual.u.error_code == ErrorOrdinal(expected.At("error").text);
  }
  if (!equal)
    RecordFailure(failures, path + " differs from its expected value");
}

bool IsOmitted(const Json& expected) {
  const Json* omitted = expected.Find("omitted");
  return omitted != nullptr && omitted->kind == Json::Kind::kBool && omitted->boolean;
}

bool IsReference(const Json& expected) {
  return expected.Find("areas") != nullptr;
}
std::size_t MatrixRows(const Json& matrix) {
  return matrix.items.size();
}
std::size_t MatrixColumns(const Json& matrix) {
  return matrix.items.empty() ? 0U : matrix.items.front().items.size();
}

void CheckArrayArgument(fm_host_call_t* call, std::size_t arg_index, const Json& expected,
                        std::vector<std::string>* failures) {
  const std::size_t rows = MatrixRows(expected);
  const std::size_t cols = MatrixColumns(expected);
  std::uint32_t got_rows = 999U;
  std::uint32_t got_cols = 999U;
  if (fm_host_call_get_arg_dimensions(call, arg_index, &got_rows, &got_cols) != FM_STATUS_OK || got_rows != rows ||
      got_cols != cols) {
    RecordFailure(failures, "array dimensions differ");
  }
  std::size_t count = 999U;
  if (fm_host_call_get_arg_value_count(call, arg_index, &count) != FM_STATUS_OK || count != rows * cols) {
    RecordFailure(failures, "array value count differs");
  }
  for (std::size_t i = 0; i < rows * cols; ++i) {
    fm_value_t got{};
    if (fm_host_call_get_arg_value_at(call, arg_index, i, &got) != FM_STATUS_OK) {
      RecordFailure(failures, "array value accessor failed");
      continue;
    }
    CompareValue(got, expected.items[i / cols].items[i % cols], failures, "array argument element");
  }
}

void CheckReferenceArgument(fm_host_call_t* call, std::size_t arg_index, const Json& expected,
                            std::vector<std::string>* failures) {
  std::size_t area_count = 999U;
  if (fm_host_call_get_arg_area_count(call, arg_index, &area_count) != FM_STATUS_OK ||
      area_count != expected.At("areas").items.size()) {
    RecordFailure(failures, "reference area count differs");
    return;
  }
  for (std::size_t area_index = 0; area_index < area_count; ++area_index) {
    const Json& expected_area = expected.At("areas").items[area_index];
    fm_host_area_info_t area = FM_STRUCT_INIT(fm_host_area_info_t);
    if (fm_host_call_get_arg_area_at(call, arg_index, area_index, &area) != FM_STATUS_OK) {
      RecordFailure(failures, "area accessor failed");
      continue;
    }
    const Json& range = expected_area.At("range");
    const Json& rect = range.At("rect");
    if (area.range.sheet_index != static_cast<std::uint32_t>(range.At("sheet").number) ||
        area.range.rect.first_row != static_cast<std::uint32_t>(rect.At("first_row").number) ||
        area.range.rect.first_col != static_cast<std::uint32_t>(rect.At("first_col").number) ||
        area.range.rect.last_row != static_cast<std::uint32_t>(rect.At("last_row").number) ||
        area.range.rect.last_col != static_cast<std::uint32_t>(rect.At("last_col").number) ||
        area.sheet_name == nullptr || area.sheet_name != expected_area.At("sheet_name").text) {
      RecordFailure(failures, "area metadata differs");
    }
    const Json& values = expected_area.At("values");
    const std::size_t rows = MatrixRows(values);
    const std::size_t cols = MatrixColumns(values);
    std::size_t count = 999U;
    if (fm_host_call_get_arg_area_value_count(call, arg_index, area_index, &count) != FM_STATUS_OK ||
        count != rows * cols) {
      RecordFailure(failures, "area value count differs");
      continue;
    }
    for (std::size_t i = 0; i < rows * cols; ++i) {
      fm_value_t got{};
      if (fm_host_call_get_arg_area_value_at(call, arg_index, area_index, i, &got) != FM_STATUS_OK) {
        RecordFailure(failures, "area value accessor failed");
        continue;
      }
      CompareValue(got, values.items[i / cols].items[i % cols], failures, "reference area value");
    }
  }
}

struct CallState {
  const Json* expected_calls = nullptr;
  const Json* expected_callers = nullptr;
  const Json* result = nullptr;
  std::size_t calls = 0;
  bool tracking = true;
  std::vector<std::string> failures;
  std::vector<fm_status_t> setter_statuses;
};

fm_status_t SetCallbackResult(fm_host_call_t* call, const Json& result, CallState* state) {
  const Json* unset = result.Find("unset");
  if (unset != nullptr && unset->kind == Json::Kind::kBool && unset->boolean) {
    return FM_STATUS_OK;
  }
  if (const Json* shape = result.Find("array_shape")) {
    const std::uint32_t rows = static_cast<std::uint32_t>(shape->At("rows").number);
    const std::uint32_t cols = static_cast<std::uint32_t>(shape->At("cols").number);
    const fm_value_t sentinel = Number(0.0);
    const fm_value_t* values = rows != 0U && cols != 0U ? &sentinel : nullptr;
    const fm_status_t status = fm_host_call_set_result_array(call, rows, cols, values);
    state->setter_statuses.push_back(status);
    return status;
  }
  if (result.kind == Json::Kind::kArray) {
    const std::size_t rows = result.items.size();
    const std::size_t cols = rows == 0 ? 0U : result.items.front().items.size();
    std::vector<std::string> backing;
    std::vector<fm_value_t> values;
    backing.reserve(rows * cols);
    values.reserve(rows * cols);
    for (std::size_t row = 0; row < rows; ++row) {
      for (std::size_t col = 0; col < cols; ++col)
        values.push_back(ValueFromJson(result.items[row].items[col], &backing));
    }
    const fm_status_t status =
        fm_host_call_set_result_array(call, static_cast<std::uint32_t>(rows), static_cast<std::uint32_t>(cols),
                                      values.empty() ? nullptr : values.data());
    state->setter_statuses.push_back(status);
    return status;
  }
  if (const Json* repeat = result.Find("text_repeat")) {
    std::string text;
    const std::string fragment = repeat->items[0].text;
    const std::size_t count = static_cast<std::size_t>(repeat->items[1].number);
    text.reserve(fragment.size() * count);
    for (std::size_t i = 0; i < count; ++i)
      text += fragment;
    fm_value_t value{};
    value.kind = FM_VALUE_KIND_TEXT;
    value.u.text = text.c_str();
    const fm_status_t status = fm_host_call_set_result_value(call, &value);
    state->setter_statuses.push_back(status);
    return status;
  }
  std::vector<std::string> backing;
  const fm_value_t value = ValueFromJson(result, &backing);
  const fm_status_t status = fm_host_call_set_result_value(call, &value);
  state->setter_statuses.push_back(status);
  return status;
}

extern "C" fm_status_t ObserveHostCall(fm_host_call_t* call, void* user_data) {
  auto* state = static_cast<CallState*>(user_data);
  const std::size_t invocation = state->calls++;
  if (state->tracking) {
    if (invocation >= state->expected_calls->items.size() || invocation >= state->expected_callers->items.size()) {
      RecordFailure(&state->failures, "callback ran more times than expected");
      return FM_STATUS_INTERNAL_ERROR;
    }
    const Json& expected_args = state->expected_calls->items[invocation];
    std::size_t count = 999U;
    if (fm_host_call_get_arg_count(call, &count) != FM_STATUS_OK || count != expected_args.items.size()) {
      RecordFailure(&state->failures, "callback argument count differs");
    }
    const Json& caller = state->expected_callers->items[invocation];
    int32_t present = -1;
    fm_host_caller_info_t info = FM_STRUCT_INIT(fm_host_caller_info_t);
    if (fm_host_call_get_caller(call, &present, &info) != FM_STATUS_OK) {
      RecordFailure(&state->failures, "caller accessor failed");
    } else if (caller.kind == Json::Kind::kNull) {
      if (present != 0)
        RecordFailure(&state->failures, "caller should be absent");
    } else if (present != 1 || info.sheet_index != static_cast<std::uint32_t>(caller.At("sheet_index").number) ||
               info.cell.row != static_cast<std::uint32_t>(caller.At("cell").At("row").number) ||
               info.cell.col != static_cast<std::uint32_t>(caller.At("cell").At("col").number)) {
      RecordFailure(&state->failures, "caller coordinates differ");
    }
    for (std::size_t arg_index = 0; arg_index < expected_args.items.size(); ++arg_index) {
      const Json& expected = expected_args.items[arg_index];
      int32_t actual_kind = -1;
      const fm_status_t kind_status = fm_host_call_get_arg_kind(call, arg_index, &actual_kind);
      const std::int32_t wanted_kind = IsReference(expected)                 ? FM_HOST_ARG_KIND_REFERENCE
                                       : IsOmitted(expected)                 ? FM_HOST_ARG_KIND_OMITTED
                                       : expected.kind == Json::Kind::kArray ? FM_HOST_ARG_KIND_ARRAY
                                                                             : FM_HOST_ARG_KIND_VALUE;
      if (kind_status != FM_STATUS_OK || actual_kind != wanted_kind) {
        RecordFailure(&state->failures, "argument kind differs");
        continue;
      }
      if (IsReference(expected)) {
        std::uint32_t rows = 0;
        std::uint32_t cols = 0;
        if (fm_host_call_get_arg_dimensions(call, arg_index, &rows, &cols) != FM_STATUS_INVALID_ARGUMENT ||
            fm_host_call_get_arg_value_count(call, arg_index, &count) != FM_STATUS_INVALID_ARGUMENT) {
          RecordFailure(&state->failures, "reference accepted scalar access");
        }
        CheckReferenceArgument(call, arg_index, expected, &state->failures);
      } else if (IsOmitted(expected)) {
        std::uint32_t rows = 99U;
        std::uint32_t cols = 99U;
        if (fm_host_call_get_arg_dimensions(call, arg_index, &rows, &cols) != FM_STATUS_OK || rows != 0 || cols != 0 ||
            fm_host_call_get_arg_value_count(call, arg_index, &count) != FM_STATUS_OK || count != 0) {
          RecordFailure(&state->failures, "omitted argument shape differs");
        }
      } else if (expected.kind == Json::Kind::kArray) {
        CheckArrayArgument(call, arg_index, expected, &state->failures);
      } else {
        std::uint32_t rows = 0;
        std::uint32_t cols = 0;
        fm_value_t value{};
        if (fm_host_call_get_arg_dimensions(call, arg_index, &rows, &cols) != FM_STATUS_OK || rows != 1 || cols != 1 ||
            fm_host_call_get_arg_value_count(call, arg_index, &count) != FM_STATUS_OK || count != 1 ||
            fm_host_call_get_arg_value_at(call, arg_index, 0, &value) != FM_STATUS_OK) {
          RecordFailure(&state->failures, "scalar argument access failed");
        } else {
          CompareValue(value, expected, &state->failures, "scalar argument");
        }
      }
    }
  }
  return SetCallbackResult(call, *state->result, state);
}

extern "C" fm_status_t ReturnOne(fm_host_call_t* call, void*) {
  const fm_value_t result = Number(1.0);
  return fm_host_call_set_result_value(call, &result);
}

struct ReentryState {
  fm_workbook_t* workbook = nullptr;
  std::string operation;
  std::string name;
  std::vector<fm_status_t> statuses;
  bool armed = true;
};

extern "C" fm_status_t ProbeReentry(fm_host_call_t* call, void* user_data) {
  auto* state = static_cast<ReentryState*>(user_data);
  if (!state->armed) {
    // The data-table setup pass runs before the reentry probe is armed.
    return ReturnOne(call, nullptr);
  }

  fm_status_t status = FM_STATUS_INTERNAL_ERROR;
  if (state->operation == "add") {
    fm_host_function_spec_t spec = FM_STRUCT_INIT(fm_host_function_spec_t);
    spec.name = "NESTED";
    spec.callback = &ReturnOne;
    const char* ignored = nullptr;
    status = fm_workbook_add_host_function(state->workbook, &spec, &ignored);
  } else if (state->operation == "remove") {
    status = fm_workbook_remove_host_function(state->workbook, state->name.c_str());
  } else if (state->operation == "clear") {
    status = fm_workbook_clear_host_functions(state->workbook);
  } else if (state->operation == "recalc") {
    status = fm_workbook_recalc(state->workbook);
  } else if (state->operation == "recalc_full") {
    status = fm_workbook_recalc_full(state->workbook);
  } else if (state->operation == "recalc_parallel") {
    status = fm_workbook_recalc_parallel(state->workbook, 1U, nullptr);
  } else if (state->operation == "recalc_full_parallel") {
    status = fm_workbook_recalc_full_parallel(state->workbook, 1U, nullptr);
  } else if (state->operation == "recalc_data_tables") {
    status = fm_workbook_recalc_data_tables(state->workbook);
  } else if (state->operation == "ensure_auto" || state->operation == "ensure_manual") {
    fm_value_t ignored{};
    status = fm_sheet_get_value(state->workbook, 0, 4, 4, &ignored);
  }
  state->statuses.push_back(status);
  return ReturnOne(call, nullptr);
}

fm_status_t AddFunction(fm_workbook_t* wb, const std::string& name, fm_host_function_cb callback = &ReturnOne,
                        void* user_data = nullptr, const fm_host_param_t* params = nullptr, uint32_t params_count = 0,
                        uint32_t repeating_count = 0, int32_t recalc_always = FM_TRISTATE_FALSE,
                        const char* description = nullptr, int32_t thread_safe = FM_TRISTATE_FALSE,
                        const char** out_name = nullptr) {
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

extern "C" void NoopCancel(uint64_t, void*) {}

std::int32_t TriStateFromJson(const Json* value) {
  if (value == nullptr)
    return FM_TRISTATE_DEFAULT;
  if (value->kind == Json::Kind::kBool)
    return value->boolean ? FM_TRISTATE_TRUE : FM_TRISTATE_FALSE;
  return static_cast<std::int32_t>(value->number);
}

std::pair<std::uint32_t, std::uint32_t> CellAddress(const std::string& address) {
  std::size_t split = 0;
  std::uint32_t col = 0;
  while (split < address.size() && std::isalpha(static_cast<unsigned char>(address[split]))) {
    col = col * 26U + static_cast<std::uint32_t>(std::toupper(static_cast<unsigned char>(address[split])) - 'A' + 1);
    ++split;
  }
  const std::uint32_t row = static_cast<std::uint32_t>(std::stoul(address.substr(split)) - 1U);
  return {row, col - 1U};
}

fm_status_t SetCellFromJson(fm_workbook_t* wb, std::size_t sheet, const std::string& address, const Json& json) {
  const auto [row, col] = CellAddress(address);
  if (json.kind == Json::Kind::kNull)
    return fm_sheet_set_blank(wb, sheet, row, col);
  std::vector<std::string> backing;
  const fm_value_t value = ValueFromJson(json, &backing);
  return fm_sheet_set_value(wb, sheet, row, col, &value);
}

void CompareCellValue(fm_workbook_t* wb, std::size_t sheet, std::uint32_t row, std::uint32_t col, const Json& expected,
                      std::vector<std::string>* failures, const std::string& path) {
  fm_value_t actual{};
  if (fm_sheet_get_value(wb, sheet, row, col, &actual) != FM_STATUS_OK) {
    RecordFailure(failures, path + " cell read failed");
    return;
  }
  CompareValue(actual, expected, failures, path);
}

void CompareArrayHandle(const fm_value_array_t* array, const Json& expected, std::vector<std::string>* failures) {
  std::uint32_t rows = 0;
  std::uint32_t cols = 0;
  if (fm_value_array_get_dimensions(array, &rows, &cols) != FM_STATUS_OK) {
    RecordFailure(failures, "ad-hoc result dimensions unavailable");
    return;
  }
  if (expected.kind == Json::Kind::kArray) {
    const std::size_t expected_rows = expected.items.size();
    const std::size_t expected_cols = MatrixColumns(expected);
    if (rows != expected_rows || cols != expected_cols)
      RecordFailure(failures, "ad-hoc result shape differs");
    const std::size_t n = std::min<std::size_t>(static_cast<std::size_t>(rows) * cols, expected_rows * expected_cols);
    for (std::size_t i = 0; i < n; ++i) {
      fm_value_t actual{};
      if (fm_value_array_get_value_at(array, i, &actual) != FM_STATUS_OK) {
        RecordFailure(failures, "ad-hoc result value unavailable");
        continue;
      }
      CompareValue(actual, expected.items[i / expected_cols].items[i % expected_cols], failures, "ad-hoc result");
    }
  } else {
    if (rows != 1U || cols != 1U)
      RecordFailure(failures, "scalar ad-hoc result is not 1 by 1");
    fm_value_t actual{};
    if (fm_value_array_get_value_at(array, 0, &actual) != FM_STATUS_OK) {
      RecordFailure(failures, "scalar ad-hoc result unavailable");
    } else {
      CompareValue(actual, expected, failures, "ad-hoc scalar result");
    }
  }
}

void CompareCellSpill(fm_workbook_t* wb, const Json& expected, std::vector<std::string>* failures) {
  const std::size_t rows = expected.items.size();
  const std::size_t cols = MatrixColumns(expected);
  if (rows > 1U || cols > 1U) {
    int32_t present = 0;
    fm_spill_info_t spill = FM_STRUCT_INIT(fm_spill_info_t);
    if (fm_sheet_get_spill(wb, 0, 4, 3, &present, &spill) != FM_STATUS_OK || present != 1 || spill.blocked != 0 ||
        spill.rect.first_row != 4U || spill.rect.first_col != 3U ||
        spill.rect.last_row != 3U + static_cast<std::uint32_t>(rows) ||
        spill.rect.last_col != 2U + static_cast<std::uint32_t>(cols)) {
      RecordFailure(failures, "cell spill range differs");
    }
  }
  for (std::size_t row = 0; row < rows; ++row) {
    for (std::size_t col = 0; col < cols; ++col) {
      CompareCellValue(wb, 0, 4U + static_cast<std::uint32_t>(row), 3U + static_cast<std::uint32_t>(col),
                       expected.items[row].items[col], failures, "cell spill");
    }
  }
}

fm_status_t RegisterForCallRow(fm_workbook_t* wb, const Json& row, CallState* state) {
  const Json& params_json = row.At("params");
  std::vector<std::string> names;
  std::vector<std::string> descriptions;
  std::vector<fm_host_param_t> params;
  names.reserve(params_json.items.size());
  descriptions.reserve(params_json.items.size());
  params.reserve(params_json.items.size());
  for (std::size_t i = 0; i < params_json.items.size(); ++i) {
    const Json& item = params_json.items[i];
    names.push_back("arg" + std::to_string(i));
    const Json* name = item.Find("name");
    if (name != nullptr && name->kind == Json::Kind::kString)
      names.back() = name->text;
    const Json* description = item.Find("description");
    descriptions.push_back(description != nullptr && description->kind == Json::Kind::kString ? description->text : "");
    fm_host_param_t param{};
    param.name = name != nullptr && name->kind == Json::Kind::kNull ? nullptr : names.back().c_str();
    param.description = description != nullptr && description->kind == Json::Kind::kNull ? nullptr
                        : description != nullptr                                         ? descriptions.back().c_str()
                                                                                         : nullptr;
    param.kind = item.Find("kind") != nullptr ? static_cast<int32_t>(item.At("kind").number) : FM_HOST_PARAM_KIND_VALUE;
    param.optional = item.Find("optional") != nullptr && item.At("optional").boolean ? 1 : 0;
    params.push_back(param);
  }
  state->expected_calls = &row.At("args_expected");
  state->expected_callers = &row.At("caller");
  state->result = &row.At("result");
  fm_host_function_spec_t spec = FM_STRUCT_INIT(fm_host_function_spec_t);
  spec.name = "HOSTTEST";
  spec.description = "Host function test";
  spec.params = params.empty() ? nullptr : params.data();
  spec.params_count = static_cast<uint32_t>(params.size());
  spec.repeating_count = static_cast<uint32_t>(row.At("repeating_count").number);
  spec.recalc_always = row.At("recalc_always").boolean ? FM_TRISTATE_TRUE : FM_TRISTATE_FALSE;
  spec.callback = &ObserveHostCall;
  spec.user_data = state;
  const char* registered_name = nullptr;
  const fm_status_t status = fm_workbook_add_host_function(wb, &spec, &registered_name);
  if (status == FM_STATUS_OK && (registered_name == nullptr || std::strcmp(registered_name, "HOSTTEST") != 0)) {
    RecordFailure(&state->failures, "successful add returned a different function spelling");
  }
  return status;
}

// UTF-16 code units of well-formed UTF-8 `text`: one per sequence, two for a four-byte one.
std::uint64_t Utf16Units(const std::string& text) {
  std::uint64_t units = 0;
  for (const char c : text) {
    const auto byte = static_cast<unsigned char>(c);
    if ((byte & 0xC0U) != 0x80U)
      units += byte >= 0xF0U ? 2U : 1U;
  }
  return units;
}

fm_status_t ExpectedSetterStatus(const Json& result) {
  const Json* unset = result.Find("unset");
  if (unset != nullptr && unset->kind == Json::Kind::kBool && unset->boolean)
    return FM_STATUS_OK;
  if (const Json* shape = result.Find("array_shape")) {
    const std::uint32_t rows = static_cast<std::uint32_t>(shape->At("rows").number);
    const std::uint32_t cols = static_cast<std::uint32_t>(shape->At("cols").number);
    if (rows > 1048576U || cols > 16384U)
      return FM_STATUS_INVALID_ARGUMENT;
    if (static_cast<std::uint64_t>(rows) * cols > (1ULL << 24U))
      return FM_STATUS_SECURITY_RESOURCE_LIMIT;
  }
  if (const Json* text = result.Find("text_repeat")) {
    const std::uint64_t units = Utf16Units(text->items[0].text) * static_cast<std::uint64_t>(text->items[1].number);
    if (units > 32767U)
      return FM_STATUS_INVALID_ARGUMENT;
  }
  if (result.Find("utf8") != nullptr)
    return FM_STATUS_BINDING_UTF8ENCODING_ERROR;
  return FM_STATUS_OK;
}

void PopulateCells(fm_workbook_t* wb, const Json& cells) {
  for (std::size_t i = 0; i < cells.keys.size(); ++i) {
    ASSERT_EQ(SetCellFromJson(wb, 0, cells.keys[i], cells.items[i]), FM_STATUS_OK) << cells.keys[i];
  }
}

void EvaluateCallRow(const Json& row, CallState* state, std::vector<std::string>* failures, bool* completed) {
  *completed = false;
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  ASSERT_EQ(fm_workbook_add_sheet(wb.handle, "Sheet2", append_position(wb.handle), ignored_index()), FM_STATUS_OK);
  PopulateCells(wb.handle, row.At("sheet"));
  ASSERT_EQ(RegisterForCallRow(wb.handle, row, state), FM_STATUS_OK) << fm_get_last_error_message();

  const std::string context = row.At("context").text;
  const std::string formula = row.At("formula").text;
  if (context == "data_table") {
    ASSERT_EQ(fm_workbook_set_calc_mode(wb.handle, FM_CALC_MODE_AUTO_NO_TABLE), FM_STATUS_OK);
    const std::string inner = formula.front() == '=' ? formula.substr(1) : formula;
    const std::string table_formula = "=IF(ISBLANK($Z$1)," + inner + "," + inner + ")";
    ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 4, 3, table_formula.c_str()), FM_STATUS_OK);
    ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 5, 2, 1.0), FM_STATUS_OK);
    fm_data_table_t table = FM_STRUCT_INIT(fm_data_table_t);
    table.rect = fm_cell_rect_t{5U, 3U, 5U, 3U};
    table.has_column_input = 1;
    table.column_input_row = 0;
    table.column_input_col = 25;
    ASSERT_EQ(fm_sheet_add_data_table(wb.handle, 0, &table, nullptr), FM_STATUS_OK) << fm_get_last_error_message();
    state->tracking = false;
    ASSERT_EQ(fm_workbook_recalc(wb.handle), FM_STATUS_OK) << fm_get_last_error_message();
    state->calls = 0;
    state->setter_statuses.clear();
    state->tracking = true;
    ASSERT_EQ(fm_workbook_recalc_data_tables(wb.handle), FM_STATUS_OK) << fm_get_last_error_message();
    CompareCellValue(wb.handle, 0, 5, 3, row.At("expected"), failures, "data-table result");
  } else if (context == "cell") {
    ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 4, 3, formula.c_str()), FM_STATUS_OK);
    ASSERT_EQ(fm_workbook_recalc(wb.handle), FM_STATUS_OK) << fm_get_last_error_message();
    if (row.At("expected").kind == Json::Kind::kArray) {
      if (MatrixRows(row.At("expected")) == 1U && MatrixColumns(row.At("expected")) == 1U) {
        CompareCellValue(wb.handle, 0, 4, 3, row.At("expected").items[0].items[0], failures, "one-cell array result");
      } else {
        CompareCellSpill(wb.handle, row.At("expected"), failures);
      }
    } else {
      CompareCellValue(wb.handle, 0, 4, 3, row.At("expected"), failures, "cell result");
    }
  } else if (context == "adhoc") {
    ValueArrayGuard result;
    ASSERT_EQ(fm_sheet_evaluate_formula_array(wb.handle, 0, 4, 3, formula.c_str(), &result.handle), FM_STATUS_OK)
        << fm_get_last_error_message();
    CompareArrayHandle(result.handle, row.At("expected"), failures);
  } else if (context == "cf") {
    fm_value_t result{};
    ASSERT_EQ(fm_sheet_evaluate_cf_formula(wb.handle, 0, 4, 3, 4, 3, formula.c_str(), &result), FM_STATUS_OK)
        << fm_get_last_error_message();
    CompareValue(result, row.At("expected"), failures, "CF result");
  } else if (context == "dv") {
    const fm_cell_rect_t range{4U, 3U, 4U, 3U};
    fm_data_validation_t validation = FM_STRUCT_INIT(fm_data_validation_t);
    validation.ranges = &range;
    validation.range_count = 1;
    validation.type = FM_VALIDATION_TYPE_CUSTOM;
    validation.allow_blank = FM_TRISTATE_FALSE;
    validation.formula1 = formula.c_str();
    ASSERT_EQ(fm_sheet_add_validation(wb.handle, 0, &validation, ignored_id()), FM_STATUS_OK)
        << fm_get_last_error_message();
    fm_value_t proposed = Number(1.0);
    fm_validation_outcome_info_t outcome = FM_STRUCT_INIT(fm_validation_outcome_info_t);
    ASSERT_EQ(fm_sheet_validate_value(wb.handle, 0, 4, 3, &proposed, &outcome), FM_STATUS_OK)
        << fm_get_last_error_message();
    const Json& expected = row.At("expected");
    if (outcome.has_rule != 1)
      RecordFailure(failures, "DV rule was not applied");
    if (outcome.valid != (expected.boolean ? 1 : 0))
      RecordFailure(failures, "DV validity differs");
  } else {
    FAIL() << "unknown calls-table context " << context;
  }

  EXPECT_EQ(state->calls, static_cast<std::size_t>(row.At("calls_expected").number)) << row.At("id").text;
  const Json* unset = row.At("result").Find("unset");
  const bool leaves_unset = unset != nullptr && unset->kind == Json::Kind::kBool && unset->boolean;
  if (leaves_unset || state->calls == 0U) {
    EXPECT_TRUE(state->setter_statuses.empty()) << row.At("id").text;
  } else {
    ASSERT_EQ(state->setter_statuses.size(), state->calls) << row.At("id").text;
    for (const fm_status_t status : state->setter_statuses) {
      EXPECT_EQ(status, ExpectedSetterStatus(row.At("result"))) << row.At("id").text;
    }
  }
  EXPECT_EQ(state->failures.size(), 0U) << row.At("id").text << ": "
                                        << (state->failures.empty() ? "" : state->failures.front());
  *completed = true;
}

TEST(HostFunction, EveryCallsCaseAdmittedForC) {
  Json table;
  ASSERT_TRUE(LoadCases(&table));
  std::size_t admitted = 0;
  std::size_t ran = 0;
  for (const Json& row : table.At("calls").items) {
    if (!OnlyHasC(row))
      continue;
    ++admitted;
    SCOPED_TRACE(row.At("id").text);
    CallState state;
    std::vector<std::string> failures;
    bool completed = false;
    EvaluateCallRow(row, &state, &failures, &completed);
    for (const std::string& failure : failures)
      ADD_FAILURE() << row.At("id").text << ": " << failure;
    if (completed)
      ++ran;
  }
  EXPECT_EQ(ran, admitted);
  EXPECT_GT(admitted, 0U);
}

// A deque keeps the strings of earlier calls in place, so their pointers stay valid. A setup registration
// passes `setup` and always adds; only a row's own spec selects another operation.
fm_status_t RegisterFromSpec(fm_workbook_t* wb, const Json& input, bool setup, std::string* returned_name,
                             int32_t* returned_mode, std::deque<std::string>* backing) {
  fm_host_function_spec_t spec = FM_STRUCT_INIT(fm_host_function_spec_t);
  const Json* name = input.Find("name");
  if (name != nullptr) {
    if (name->kind == Json::Kind::kNull) {
      spec.name = nullptr;
    } else if (name->kind == Json::Kind::kObject && name->Find("utf8") != nullptr) {
      backing->push_back(Bytes(name->At("utf8")));
      spec.name = backing->back().c_str();
    } else {
      backing->push_back(name->text);
      spec.name = backing->back().c_str();
    }
  } else {
    spec.name = "HOSTTEST";
  }
  const Json* description = input.Find("description");
  if (description != nullptr) {
    if (description->kind == Json::Kind::kNull) {
      spec.description = nullptr;
    } else {
      backing->push_back(description->text);
      spec.description = backing->back().c_str();
    }
  }

  const Json* params_json = input.Find("params");
  std::vector<std::string> param_names;
  std::vector<std::string> param_descriptions;
  std::vector<fm_host_param_t> params;
  const std::size_t declared_params = params_json != nullptr ? params_json->items.size()
                                      : input.Find("params_count") != nullptr
                                          ? static_cast<std::size_t>(input.At("params_count").number)
                                          : 0U;
  param_names.reserve(declared_params);
  param_descriptions.reserve(declared_params);
  params.reserve(declared_params);
  if (params_json != nullptr) {
    for (std::size_t i = 0; i < params_json->items.size(); ++i) {
      const Json& item = params_json->items[i];
      const Json* pname = item.Find("name");
      param_names.push_back(pname != nullptr && pname->kind == Json::Kind::kString ? pname->text
                                                                                   : "arg" + std::to_string(i));
      param_descriptions.push_back(item.Find("description") != nullptr ? item.At("description").text : "");
      fm_host_param_t param{};
      param.name = pname != nullptr && pname->kind == Json::Kind::kNull ? nullptr : param_names.back().c_str();
      param.description = item.Find("description") == nullptr                ? nullptr
                          : item.At("description").kind == Json::Kind::kNull ? nullptr
                                                                             : param_descriptions.back().c_str();
      param.kind =
          item.Find("kind") != nullptr ? static_cast<int32_t>(item.At("kind").number) : FM_HOST_PARAM_KIND_VALUE;
      param.optional = item.Find("optional") != nullptr && item.At("optional").boolean ? 1 : 0;
      params.push_back(param);
    }
  }
  if (params_json == nullptr && input.Find("params_count") != nullptr) {
    const std::size_t count = static_cast<std::size_t>(input.At("params_count").number);
    params.reserve(count);
    param_names.reserve(count);
    for (std::size_t i = 0; i < count; ++i)
      param_names.push_back("arg" + std::to_string(i));
    for (std::size_t i = 0; i < count; ++i) {
      fm_host_param_t param{};
      param.name = param_names[i].c_str();
      param.kind = FM_HOST_PARAM_KIND_VALUE;
      params.push_back(param);
    }
  }
  spec.params = params.empty() ? nullptr : params.data();
  spec.params_count = static_cast<uint32_t>(params.size());
  if (input.Find("repeating_count") != nullptr && input.At("repeating_count").kind == Json::Kind::kNumber) {
    spec.repeating_count = static_cast<uint32_t>(input.At("repeating_count").number);
  }
  spec.recalc_always = TriStateFromJson(input.Find("recalc_always"));
  if (const Json* mode = input.Find("mode"); mode != nullptr && mode->kind == Json::Kind::kNumber)
    spec.mode = static_cast<int32_t>(mode->number);
  spec.on_cancel = input.Find("on_cancel") != nullptr && input.At("on_cancel").kind == Json::Kind::kBool &&
                           input.At("on_cancel").boolean
                       ? &NoopCancel
                       : nullptr;
  if (input.Find("struct_size") != nullptr)
    spec.struct_size = static_cast<uint32_t>(input.At("struct_size").number);
  const Json* callback = input.Find("callback");
  spec.callback = callback != nullptr && callback->kind == Json::Kind::kNull ? nullptr : &ReturnOne;

  const Json* operation_value = setup ? nullptr : input.Find("operation");
  const std::string operation = operation_value != nullptr ? operation_value->text : "add";
  const Json* name_arg = input.Find("name");
  if (operation == "add") {
    const char* registered = nullptr;
    const fm_status_t status = fm_workbook_add_host_function(wb, &spec, &registered);
    if (registered != nullptr)
      *returned_name = registered;
    return status;
  }
  if (operation == "remove")
    return fm_workbook_remove_host_function(wb, name_arg != nullptr ? name_arg->text.c_str() : "HOSTTEST");
  if (operation == "clear")
    return fm_workbook_clear_host_functions(wb);
  if (operation == "get") {
    const char* lookup = name_arg != nullptr ? name_arg->text.c_str() : "HOSTTEST";
    int32_t present = -1;
    fm_host_function_info_t info = FM_STRUCT_INIT(fm_host_function_info_t);
    const fm_status_t status = fm_workbook_get_host_function(wb, lookup, &present, &info);
    if (status == FM_STATUS_OK && present == 0) {
      *returned_name = "<absent>";
    } else if (status == FM_STATUS_OK && present == 1) {
      *returned_name = info.name != nullptr ? info.name : "<null-name>";
      *returned_mode = info.mode;
    } else if (status == FM_STATUS_OK) {
      *returned_name = "<invalid-present>";
    }
    return status;
  }
  if (operation == "get_at") {
    fm_host_function_info_t info = FM_STRUCT_INIT(fm_host_function_info_t);
    const std::size_t index = input.Find("index") != nullptr ? static_cast<std::size_t>(input.At("index").number) : 0U;
    const fm_status_t status = fm_workbook_get_host_function_at(wb, index, &info);
    if (status == FM_STATUS_OK) {
      *returned_name = info.name != nullptr ? info.name : "<null-name>";
      *returned_mode = info.mode;
    }
    return status;
  }
  return FM_STATUS_INVALID_ARGUMENT;
}

void RunRegistrationRow(const Json& row, bool* completed) {
  *completed = false;
  const Json& spec_json = row.At("spec");
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  std::deque<std::string> backing;
  const Json* before = spec_json.Find("before");
  if (before != nullptr && before->Find("register") != nullptr) {
    const Json& registration = before->At("register");
    if (registration.kind == Json::Kind::kString) {
      ASSERT_EQ(AddFunction(wb.handle, registration.text), FM_STATUS_OK);
    } else {
      ASSERT_EQ(registration.kind, Json::Kind::kObject);
      std::string ignored_name;
      int32_t ignored_mode = -1;
      ASSERT_EQ(RegisterFromSpec(wb.handle, registration, true, &ignored_name, &ignored_mode, &backing), FM_STATUS_OK);
    }
  }
  if (before != nullptr && before->Find("defined_name") != nullptr) {
    ASSERT_EQ(SetDefinedName(wb.handle, before->At("defined_name").text.c_str(), "1"), FM_STATUS_OK);
  }

  const bool during = spec_json.Find("during_callback") != nullptr && spec_json.At("during_callback").boolean;
  std::string returned_name;
  int32_t returned_mode = -1;
  fm_status_t status = FM_STATUS_OK;
  ReentryState reentry;
  reentry.workbook = wb.handle;
  if (during) {
    reentry.operation = spec_json.Find("operation") != nullptr ? spec_json.At("operation").text : "add";
    reentry.name = spec_json.Find("name") != nullptr ? spec_json.At("name").text : "HOSTTEST";
    if (before == nullptr || before->Find("register") == nullptr) {
      ASSERT_EQ(AddFunction(wb.handle, "HOSTTEST"), FM_STATUS_OK);
    }
    ASSERT_EQ(AddFunction(wb.handle, "TRIGGER", &ProbeReentry, &reentry), FM_STATUS_OK);
    ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 4, 3, "=TRIGGER()"), FM_STATUS_OK);
    status = fm_workbook_recalc(wb.handle);
    ASSERT_EQ(status, FM_STATUS_OK) << fm_get_last_error_message();
    ASSERT_EQ(reentry.statuses.size(), 1U);
    status = reentry.statuses.front();
  } else {
    status = RegisterFromSpec(wb.handle, spec_json, false, &returned_name, &returned_mode, &backing);
  }
  EXPECT_STREQ(fm_get_status_name(status), row.At("c_status").text.c_str());

  const Json* expected_name = spec_json.Find("expected_name");
  if (status == FM_STATUS_OK && expected_name != nullptr) {
    if (expected_name->kind == Json::Kind::kNull) {
      EXPECT_EQ(returned_name, "<absent>");
    } else {
      EXPECT_EQ(returned_name, expected_name->text);
    }
  }
  const Json* expected_mode = spec_json.Find("expected_mode");
  if (status == FM_STATUS_OK && expected_mode != nullptr) {
    // The mode is read only from a record the get found.
    EXPECT_NE(returned_mode, -1) << row.At("id").text;
    EXPECT_EQ(returned_mode, static_cast<int32_t>(expected_mode->number)) << row.At("id").text;
  }
  const Json* operation = spec_json.Find("operation");
  if (status == FM_STATUS_OK && (operation == nullptr || operation->text == "add")) {
    const Json* requested = spec_json.Find("name");
    const std::string spelling = requested == nullptr ? "HOSTTEST" : requested->text;
    EXPECT_EQ(returned_name, spelling);
  }
  *completed = true;
}

TEST(HostFunction, EveryRegistrationCaseAdmittedForC) {
  Json table;
  ASSERT_TRUE(LoadCases(&table));
  std::size_t admitted = 0;
  std::size_t ran = 0;
  for (const Json& row : table.At("registrations").items) {
    if (!OnlyHasC(row.At("spec")) || !HasCStatus(row))
      continue;
    ++admitted;
    SCOPED_TRACE(row.At("id").text);
    bool completed = false;
    RunRegistrationRow(row, &completed);
    if (completed)
      ++ran;
  }
  EXPECT_EQ(ran, admitted);
  EXPECT_GT(admitted, 0U);
}

void RunReentryCase(const std::string& context, const std::string& operation) {
  ReentryState state;
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  state.workbook = wb.handle;
  state.operation = operation;
  state.name = "REENTRY_TARGET";
  if (operation == "remove" || operation == "clear") {
    ASSERT_EQ(AddFunction(wb.handle, state.name), FM_STATUS_OK);
  }
  ASSERT_EQ(AddFunction(wb.handle, "REENTRY_TRIGGER", &ProbeReentry, &state), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 4, 4, "=1+1"), FM_STATUS_OK);

  if (operation == "ensure_manual") {
    ASSERT_EQ(fm_workbook_set_calc_mode(wb.handle, FM_CALC_MODE_MANUAL), FM_STATUS_OK);
  } else if (context == "data_table") {
    ASSERT_EQ(fm_workbook_set_calc_mode(wb.handle, FM_CALC_MODE_AUTO_NO_TABLE), FM_STATUS_OK);
  }

  if (context == "data_table") {
    ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 4, 3, "=IF(ISBLANK($Z$1),REENTRY_TRIGGER(),REENTRY_TRIGGER())"),
              FM_STATUS_OK);
    ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 5, 2, 1.0), FM_STATUS_OK);
    fm_data_table_t table = FM_STRUCT_INIT(fm_data_table_t);
    table.rect = fm_cell_rect_t{5U, 3U, 5U, 3U};
    table.has_column_input = 1;
    table.column_input_row = 0;
    table.column_input_col = 25;
    ASSERT_EQ(fm_sheet_add_data_table(wb.handle, 0, &table, nullptr), FM_STATUS_OK) << fm_get_last_error_message();

    // Compute the stored formula before the table pass. The contract under
    // test is the callback during substitution or restoration itself.
    state.armed = false;
    ASSERT_EQ(fm_workbook_recalc(wb.handle), FM_STATUS_OK) << fm_get_last_error_message();
    state.armed = true;
    state.statuses.clear();
    ASSERT_EQ(fm_workbook_recalc_data_tables(wb.handle), FM_STATUS_OK) << fm_get_last_error_message();
    fm_value_t result{};
    ASSERT_EQ(fm_sheet_get_value(wb.handle, 0, 5, 3, &result), FM_STATUS_OK);
    ASSERT_EQ(result.kind, FM_VALUE_KIND_NUMBER);
    EXPECT_DOUBLE_EQ(result.u.number, 1.0);
  } else if (context == "cell") {
    ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 4, 3, "=REENTRY_TRIGGER()"), FM_STATUS_OK);
    ASSERT_EQ(fm_workbook_recalc(wb.handle), FM_STATUS_OK) << fm_get_last_error_message();
    fm_value_t result{};
    ASSERT_EQ(fm_sheet_get_value(wb.handle, 0, 4, 3, &result), FM_STATUS_OK);
    ASSERT_EQ(result.kind, FM_VALUE_KIND_NUMBER);
    EXPECT_DOUBLE_EQ(result.u.number, 1.0);
  } else if (context == "adhoc") {
    ValueArrayGuard result;
    ASSERT_EQ(fm_sheet_evaluate_formula_array(wb.handle, 0, 4, 3, "=REENTRY_TRIGGER()", &result.handle), FM_STATUS_OK)
        << fm_get_last_error_message();
    std::uint32_t rows = 0;
    std::uint32_t columns = 0;
    ASSERT_EQ(fm_value_array_get_dimensions(result.handle, &rows, &columns), FM_STATUS_OK);
    ASSERT_EQ(rows, 1U);
    ASSERT_EQ(columns, 1U);
    fm_value_t value{};
    ASSERT_EQ(fm_value_array_get_value_at(result.handle, 0, &value), FM_STATUS_OK);
    ASSERT_EQ(value.kind, FM_VALUE_KIND_NUMBER);
    EXPECT_DOUBLE_EQ(value.u.number, 1.0);
  } else if (context == "cf") {
    fm_value_t result{};
    ASSERT_EQ(fm_sheet_evaluate_cf_formula(wb.handle, 0, 4, 3, 4, 3, "=REENTRY_TRIGGER()", &result), FM_STATUS_OK)
        << fm_get_last_error_message();
    ASSERT_EQ(result.kind, FM_VALUE_KIND_BOOL);
    EXPECT_EQ(result.u.boolean, 1);
  } else {
    FAIL() << "unknown re-entry context " << context;
  }

  ASSERT_FALSE(state.statuses.empty());
  const fm_status_t expected = operation == "ensure_manual" ? FM_STATUS_OK : FM_STATUS_GRAPH_RECALC_REENTRANT;
  for (const fm_status_t status : state.statuses) {
    EXPECT_EQ(status, expected);
  }
}

TEST(HostFunction, ReentryRefusesRecalculationAndRegistrationAcrossContexts) {
  const std::vector<std::string> contexts = {"cell", "adhoc", "cf", "data_table"};
  const std::vector<std::string> operations = {"recalc",
                                               "recalc_full",
                                               "recalc_parallel",
                                               "recalc_full_parallel",
                                               "recalc_data_tables",
                                               "ensure_auto",
                                               "ensure_manual",
                                               "add",
                                               "remove",
                                               "clear"};
  for (const std::string& context : contexts) {
    for (const std::string& operation : operations) {
      SCOPED_TRACE(context + " / " + operation);
      RunReentryCase(context, operation);
    }
  }
}

enum class SetterProbe {
  kNullArrayValues,
  kNullText,
  kUnknownError,
  kArrayScalar,
  kReferenceScalar,
  kLambdaScalar,
  kUnknownPicture,
  kNonFiniteNumber,
  kSetTwice,
  kEmptyMessage,
  kInvalidUtf8Result,
  kInvalidUtf8ArrayElement,
  kInvalidUtf8Message,
  kOverlongTextBeforeInvalidUtf8,
};

struct SetterProbeState {
  SetterProbe probe;
  fm_status_t status = FM_STATUS_OK;
  fm_status_t second_status = FM_STATUS_OK;
};

extern "C" fm_status_t ProbeSetter(fm_host_call_t* call, void* user_data) {
  auto* state = static_cast<SetterProbeState*>(user_data);
  fm_value_t value{};
  switch (state->probe) {
    case SetterProbe::kNullArrayValues:
      state->status = fm_host_call_set_result_array(call, 1, 1, nullptr);
      break;
    case SetterProbe::kNullText:
      value.kind = FM_VALUE_KIND_TEXT;
      value.u.text = nullptr;
      state->status = fm_host_call_set_result_value(call, &value);
      break;
    case SetterProbe::kUnknownError:
      value.kind = FM_VALUE_KIND_ERROR;
      value.u.error_code = 32767;
      state->status = fm_host_call_set_result_value(call, &value);
      break;
    case SetterProbe::kArrayScalar:
      value.kind = FM_VALUE_KIND_ARRAY;
      state->status = fm_host_call_set_result_value(call, &value);
      break;
    case SetterProbe::kReferenceScalar:
      value.kind = FM_VALUE_KIND_REF;
      state->status = fm_host_call_set_result_value(call, &value);
      break;
    case SetterProbe::kLambdaScalar:
      value.kind = FM_VALUE_KIND_LAMBDA;
      state->status = fm_host_call_set_result_value(call, &value);
      break;
    case SetterProbe::kUnknownPicture:
      value.kind = FM_VALUE_KIND_PICTURE;
      value.u.picture_id = std::numeric_limits<std::uint32_t>::max();
      state->status = fm_host_call_set_result_value(call, &value);
      break;
    case SetterProbe::kNonFiniteNumber:
      value.kind = FM_VALUE_KIND_NUMBER;
      value.u.number = std::numeric_limits<double>::infinity();
      state->status = fm_host_call_set_result_value(call, &value);
      break;
    case SetterProbe::kSetTwice:
      value = Number(2.0);
      state->status = fm_host_call_set_result_value(call, &value);
      value = Number(3.0);
      state->second_status = fm_host_call_set_result_value(call, &value);
      break;
    case SetterProbe::kEmptyMessage:
      state->status = fm_host_call_set_error_message(call, "");
      break;
    case SetterProbe::kInvalidUtf8Result: {
      const char invalid[] = {static_cast<char>(0xED), static_cast<char>(0xA0), static_cast<char>(0x80), '\0'};
      value.kind = FM_VALUE_KIND_TEXT;
      value.u.text = invalid;
      state->status = fm_host_call_set_result_value(call, &value);
      break;
    }
    case SetterProbe::kInvalidUtf8ArrayElement: {
      const char invalid[] = {static_cast<char>(0xED), static_cast<char>(0xA0), static_cast<char>(0x80), '\0'};
      value.kind = FM_VALUE_KIND_TEXT;
      value.u.text = invalid;
      state->status = fm_host_call_set_result_array(call, 1, 1, &value);
      break;
    }
    case SetterProbe::kInvalidUtf8Message: {
      const char invalid[] = {static_cast<char>(0xED), static_cast<char>(0xA0), static_cast<char>(0x80), '\0'};
      state->status = fm_host_call_set_error_message(call, invalid);
      break;
    }
    case SetterProbe::kOverlongTextBeforeInvalidUtf8: {
      const std::string overlong(32768, 'x');
      const char invalid[] = {static_cast<char>(0xFF), '\0'};
      fm_value_t values[2] = {};
      values[0].kind = FM_VALUE_KIND_TEXT;
      values[0].u.text = overlong.c_str();
      values[1].kind = FM_VALUE_KIND_TEXT;
      values[1].u.text = invalid;
      state->status = fm_host_call_set_result_array(call, 1, 2, values);
      break;
    }
  }
  return FM_STATUS_OK;
}

void ExpectValueError(fm_workbook_t* wb, std::uint32_t row = 4U) {
  fm_value_t value{};
  ASSERT_EQ(fm_sheet_get_value(wb, 0, row, 3, &value), FM_STATUS_OK);
  ASSERT_EQ(value.kind, FM_VALUE_KIND_ERROR);
  EXPECT_EQ(value.u.error_code, static_cast<std::int32_t>(formulon::ErrorCode::Value));
}

void RunFailedSetterCase(SetterProbe probe, fm_status_t expected_status) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  SetterProbeState state{probe};
  ASSERT_EQ(AddFunction(wb.handle, "HOSTTEST", &ProbeSetter, &state), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 4, 3, "=HOSTTEST()"), FM_STATUS_OK);
  ASSERT_EQ(fm_workbook_recalc(wb.handle), FM_STATUS_OK) << fm_get_last_error_message();
  EXPECT_EQ(state.status, expected_status);
  ExpectValueError(wb.handle);
}

extern "C" fm_status_t ReturnWithoutResult(fm_host_call_t*, void*) {
  return FM_STATUS_OK;
}

TEST(HostFunction, CallbackLeavingResultUnsetProducesValueError) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  ASSERT_EQ(AddFunction(wb.handle, "HOSTTEST", &ReturnWithoutResult), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 4, 3, "=HOSTTEST()"), FM_STATUS_OK);
  ASSERT_EQ(fm_workbook_recalc(wb.handle), FM_STATUS_OK);
  ExpectValueError(wb.handle);
}

TEST(HostFunction, SetterRejectsInvalidValues) {
  const std::vector<std::pair<SetterProbe, fm_status_t>> cases = {
      {SetterProbe::kNullArrayValues, FM_STATUS_BINDING_NULL_POINTER},
      {SetterProbe::kNullText, FM_STATUS_INVALID_ARGUMENT},
      {SetterProbe::kUnknownError, FM_STATUS_INVALID_ARGUMENT},
      {SetterProbe::kArrayScalar, FM_STATUS_INVALID_ARGUMENT},
      {SetterProbe::kReferenceScalar, FM_STATUS_INVALID_ARGUMENT},
      {SetterProbe::kLambdaScalar, FM_STATUS_INVALID_ARGUMENT},
      {SetterProbe::kUnknownPicture, FM_STATUS_INVALID_ARGUMENT},
      {SetterProbe::kNonFiniteNumber, FM_STATUS_INVALID_ARGUMENT},
      {SetterProbe::kEmptyMessage, FM_STATUS_INVALID_ARGUMENT},
      // The first failing element wins, as for the array post.
      {SetterProbe::kOverlongTextBeforeInvalidUtf8, FM_STATUS_INVALID_ARGUMENT},
  };
  for (const auto& [probe, expected_status] : cases) {
    SCOPED_TRACE(static_cast<int>(probe));
    WorkbookGuard wb;
    ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
    SetterProbeState state{probe};
    ASSERT_EQ(AddFunction(wb.handle, "HOSTTEST", &ProbeSetter, &state), FM_STATUS_OK);
    ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 4, 3, "=HOSTTEST()"), FM_STATUS_OK);
    ASSERT_EQ(fm_workbook_recalc(wb.handle), FM_STATUS_OK) << fm_get_last_error_message();
    EXPECT_EQ(state.status, expected_status);
    ExpectValueError(wb.handle);
  }

  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  SetterProbeState twice{SetterProbe::kSetTwice};
  ASSERT_EQ(AddFunction(wb.handle, "HOSTTEST", &ProbeSetter, &twice), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 4, 3, "=HOSTTEST()"), FM_STATUS_OK);
  ASSERT_EQ(fm_workbook_recalc(wb.handle), FM_STATUS_OK);
  EXPECT_EQ(twice.status, FM_STATUS_OK);
  EXPECT_EQ(twice.second_status, FM_STATUS_PRECONDITION_FAILED);
  fm_value_t value{};
  ASSERT_EQ(fm_sheet_get_value(wb.handle, 0, 4, 3, &value), FM_STATUS_OK);
  ASSERT_EQ(value.kind, FM_VALUE_KIND_NUMBER);
  EXPECT_DOUBLE_EQ(value.u.number, 2.0);
}

TEST(HostFunction, ResultTextRejectsMalformedUtf8) {
  RunFailedSetterCase(SetterProbe::kInvalidUtf8Result, FM_STATUS_BINDING_UTF8ENCODING_ERROR);
}

TEST(HostFunction, ArrayElementRejectsMalformedUtf8) {
  RunFailedSetterCase(SetterProbe::kInvalidUtf8ArrayElement, FM_STATUS_BINDING_UTF8ENCODING_ERROR);
}

TEST(HostFunction, ErrorMessageRejectsMalformedUtf8) {
  RunFailedSetterCase(SetterProbe::kInvalidUtf8Message, FM_STATUS_BINDING_UTF8ENCODING_ERROR);
}

TEST(HostFunction, RegistrationRejectsMalformedUtf8Name) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  const char invalid[] = {static_cast<char>(0xED), static_cast<char>(0xA0), static_cast<char>(0x80), '\0'};
  fm_host_function_spec_t spec = FM_STRUCT_INIT(fm_host_function_spec_t);
  spec.name = invalid;
  spec.callback = &ReturnOne;
  const char* returned_name = nullptr;
  EXPECT_EQ(fm_workbook_add_host_function(wb.handle, &spec, &returned_name), FM_STATUS_BINDING_UTF8ENCODING_ERROR);
  EXPECT_EQ(returned_name, nullptr);
}

struct FailureLogState {
  const char* message;
  std::size_t calls = 0;
  fm_status_t result_status = FM_STATUS_OK;
  fm_status_t message_status = FM_STATUS_OK;
};

extern "C" fm_status_t FailAfterSettingResult(fm_host_call_t* call, void* user_data) {
  auto* state = static_cast<FailureLogState*>(user_data);
  ++state->calls;
  const fm_value_t result = Number(99.0);
  state->result_status = fm_host_call_set_result_value(call, &result);
  state->message_status = fm_host_call_set_error_message(call, state->message);
  // This status has the same ordinal as #N/A, which must not reach the cell.
  return FM_STATUS_NOT_FOUND;
}

struct LogConfigurationGuard {
  ~LogConfigurationGuard() {
    fm_set_log_min_level(FM_LOG_LEVEL_OFF);
    fm_set_log_sink(nullptr, nullptr);
  }
};

extern "C" void CollectHostLog(const char* record, size_t length, void* user_data) {
  static_cast<std::vector<std::string>*>(user_data)->emplace_back(record, length);
}

void CheckFailureRecords(const std::vector<std::string>& records, const char* name, const char* address,
                         const char* message) {
  std::size_t detail_count = 0;
  std::size_t summary_count = 0;
  for (const std::string& record : records) {
    if (record.find(name) == std::string::npos) {
      continue;
    }
    const Json entry = formulon::test_support::JsonReader(record).Parse();
    const std::string& event = entry.At("event").text;
    if (event == "eval.host_function.failed") {
      ++detail_count;
      EXPECT_NE(record.find(address), std::string::npos) << record;
      EXPECT_NE(record.find(message), std::string::npos) << record;
    } else if (event == "eval.host_function.more_failures") {
      ++summary_count;
      EXPECT_EQ(entry.At("count").kind, Json::Kind::kNumber) << record;
      EXPECT_DOUBLE_EQ(entry.At("count").number, 2.0) << record;
    }
  }
  EXPECT_EQ(detail_count, 1U) << name;
  EXPECT_EQ(summary_count, 1U) << name;
}

TEST(HostFunction, FailedCallbackLogsFirstMessageAndAggregatesPerRecalc) {
  std::vector<std::string> records;
  LogConfigurationGuard log_guard;
  ASSERT_EQ(fm_set_log_sink(&CollectHostLog, &records), FM_STATUS_OK);
  ASSERT_EQ(fm_set_log_min_level(FM_LOG_LEVEL_DEBUG), FM_STATUS_OK);

  FailureLogState first{"host callback diagnostic alpha"};
  FailureLogState second{"host callback diagnostic beta"};
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 0, 0, 1.0), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 1, 0, 2.0), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 2, 0, 3.0), FM_STATUS_OK);
  const fm_host_param_t param{"value", nullptr, FM_HOST_PARAM_KIND_VALUE, 0};
  ASSERT_EQ(AddFunction(wb.handle, "HOST_LOG_ALPHA", &FailAfterSettingResult, &first, &param, 1U), FM_STATUS_OK);
  ASSERT_EQ(AddFunction(wb.handle, "HOST_LOG_BETA", &FailAfterSettingResult, &second, &param, 1U), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 4, 3, "=HOST_LOG_ALPHA(A1:A3)"), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 8, 3, "=HOST_LOG_BETA(A1:A3)"), FM_STATUS_OK);

  for (std::size_t pass = 1U; pass <= 2U; ++pass) {
    SCOPED_TRACE(pass);
    records.clear();
    ASSERT_EQ(fm_workbook_recalc_full(wb.handle), FM_STATUS_OK) << fm_get_last_error_message();
    for (const FailureLogState* state : {&first, &second}) {
      EXPECT_EQ(state->calls, 3U * pass);
      EXPECT_EQ(state->result_status, FM_STATUS_OK);
      EXPECT_EQ(state->message_status, FM_STATUS_OK);
    }
    ExpectValueError(wb.handle, 4U);
    ExpectValueError(wb.handle, 8U);
    CheckFailureRecords(records, "HOST_LOG_ALPHA", "D5", first.message);
    CheckFailureRecords(records, "HOST_LOG_BETA", "D9", second.message);
  }
}

struct AccessorStatusState {
  std::vector<std::pair<fm_status_t, fm_status_t>> observed;
};

void ExpectAccessorStatus(AccessorStatusState* state, fm_status_t actual, fm_status_t expected) {
  state->observed.emplace_back(actual, expected);
}

extern "C" fm_status_t ProbeAccessorStatuses(fm_host_call_t* call, void* user_data) {
  auto* state = static_cast<AccessorStatusState*>(user_data);
  std::size_t count = 0;
  ExpectAccessorStatus(state, fm_host_call_get_arg_count(call, &count), FM_STATUS_OK);
  int32_t kind = 0;
  std::uint32_t rows = 0;
  std::uint32_t cols = 0;
  std::size_t value_count = 0;
  fm_value_t value{};
  fm_host_area_info_t area = FM_STRUCT_INIT(fm_host_area_info_t);

  // Every accessor taking an argument index checks it before inspecting kind.
  ExpectAccessorStatus(state, fm_host_call_get_arg_kind(call, 2, &kind), FM_STATUS_INDEX_OUT_OF_RANGE);
  ExpectAccessorStatus(state, fm_host_call_get_arg_dimensions(call, 2, &rows, &cols), FM_STATUS_INDEX_OUT_OF_RANGE);
  ExpectAccessorStatus(state, fm_host_call_get_arg_value_count(call, 2, &value_count), FM_STATUS_INDEX_OUT_OF_RANGE);
  ExpectAccessorStatus(state, fm_host_call_get_arg_value_at(call, 2, 0, &value), FM_STATUS_INDEX_OUT_OF_RANGE);
  ExpectAccessorStatus(state, fm_host_call_get_arg_value_at(call, 0, 1, &value), FM_STATUS_INDEX_OUT_OF_RANGE);
  ExpectAccessorStatus(state, fm_host_call_get_arg_area_count(call, 2, &value_count), FM_STATUS_INDEX_OUT_OF_RANGE);
  ExpectAccessorStatus(state, fm_host_call_get_arg_area_at(call, 2, 0, &area), FM_STATUS_INDEX_OUT_OF_RANGE);
  ExpectAccessorStatus(state, fm_host_call_get_arg_area_value_count(call, 2, 0, &value_count),
                       FM_STATUS_INDEX_OUT_OF_RANGE);
  ExpectAccessorStatus(state, fm_host_call_get_arg_area_value_at(call, 2, 0, 0, &value), FM_STATUS_INDEX_OUT_OF_RANGE);

  // A VALUE supports scalar reads and rejects every area read.
  ExpectAccessorStatus(state, fm_host_call_get_arg_dimensions(call, 0, &rows, &cols), FM_STATUS_OK);
  ExpectAccessorStatus(state, fm_host_call_get_arg_value_count(call, 0, &value_count), FM_STATUS_OK);
  ExpectAccessorStatus(state, fm_host_call_get_arg_value_at(call, 0, 0, &value), FM_STATUS_OK);
  ExpectAccessorStatus(state, fm_host_call_get_arg_area_count(call, 0, &value_count), FM_STATUS_INVALID_ARGUMENT);
  ExpectAccessorStatus(state, fm_host_call_get_arg_area_at(call, 0, 0, &area), FM_STATUS_INVALID_ARGUMENT);
  ExpectAccessorStatus(state, fm_host_call_get_arg_area_value_count(call, 0, 0, &value_count),
                       FM_STATUS_INVALID_ARGUMENT);
  ExpectAccessorStatus(state, fm_host_call_get_arg_area_value_at(call, 0, 0, 0, &value), FM_STATUS_INVALID_ARGUMENT);

  // A REFERENCE supports areas and rejects scalar accessors.
  ExpectAccessorStatus(state, fm_host_call_get_arg_dimensions(call, 1, &rows, &cols), FM_STATUS_INVALID_ARGUMENT);
  ExpectAccessorStatus(state, fm_host_call_get_arg_value_count(call, 1, &value_count), FM_STATUS_INVALID_ARGUMENT);
  ExpectAccessorStatus(state, fm_host_call_get_arg_value_at(call, 1, 0, &value), FM_STATUS_INVALID_ARGUMENT);
  ExpectAccessorStatus(state, fm_host_call_get_arg_area_count(call, 1, &value_count), FM_STATUS_OK);
  ExpectAccessorStatus(state, fm_host_call_get_arg_area_at(call, 1, 1, &area), FM_STATUS_INDEX_OUT_OF_RANGE);
  ExpectAccessorStatus(state, fm_host_call_get_arg_area_value_count(call, 1, 1, &value_count),
                       FM_STATUS_INDEX_OUT_OF_RANGE);
  ExpectAccessorStatus(state, fm_host_call_get_arg_area_value_at(call, 1, 1, 0, &value), FM_STATUS_INDEX_OUT_OF_RANGE);
  ExpectAccessorStatus(state, fm_host_call_get_arg_area_value_at(call, 1, 0, 1, &value), FM_STATUS_INDEX_OUT_OF_RANGE);

  const fm_value_t result = Number(1.0);
  return fm_host_call_set_result_value(call, &result);
}

TEST(HostFunction, AccessorsReportEveryIndexAndKindMismatch) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 0, 0, 9.0), FM_STATUS_OK);
  fm_host_param_t params[2]{};
  params[0].name = "value";
  params[0].kind = FM_HOST_PARAM_KIND_VALUE;
  params[1].name = "reference";
  params[1].kind = FM_HOST_PARAM_KIND_REFERENCE;
  AccessorStatusState state;
  ASSERT_EQ(AddFunction(wb.handle, "HOSTTEST", &ProbeAccessorStatuses, &state, params, 2), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 4, 3, "=HOSTTEST(1,A1)"), FM_STATUS_OK);
  ASSERT_EQ(fm_workbook_recalc(wb.handle), FM_STATUS_OK) << fm_get_last_error_message();
  ASSERT_EQ(state.observed.size(), 25U);
  for (const auto& [actual, expected] : state.observed)
    EXPECT_EQ(actual, expected);
}

TEST(HostFunction, RegistryReadsBackEveryMetadataField) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  fm_host_param_t params[2]{};
  params[0].name = "first";
  params[0].description = "required value";
  params[0].kind = FM_HOST_PARAM_KIND_VALUE;
  params[0].optional = 0;
  params[1].name = "rest";
  params[1].kind = FM_HOST_PARAM_KIND_ARRAY;
  params[1].optional = 1;
  const char* registered_name = nullptr;
  ASSERT_EQ(AddFunction(wb.handle, "MixedHost", &ReturnOne, nullptr, params, 2, 1, FM_TRISTATE_TRUE,
                        "metadata description", FM_TRISTATE_TRUE, &registered_name),
            FM_STATUS_OK);
  ASSERT_NE(registered_name, nullptr);
  EXPECT_STREQ(registered_name, "MixedHost");

  std::size_t count = 0;
  ASSERT_EQ(fm_workbook_get_host_function_count(wb.handle, &count), FM_STATUS_OK);
  ASSERT_EQ(count, 1U);
  fm_host_function_info_t by_index = FM_STRUCT_INIT(fm_host_function_info_t);
  ASSERT_EQ(fm_workbook_get_host_function_at(wb.handle, 0, &by_index), FM_STATUS_OK);
  fm_host_function_info_t by_name = FM_STRUCT_INIT(fm_host_function_info_t);
  int32_t present = -1;
  ASSERT_EQ(fm_workbook_get_host_function(wb.handle, "mixedhost", &present, &by_name), FM_STATUS_OK);
  ASSERT_EQ(present, 1);
  for (const fm_host_function_info_t* info : {&by_index, &by_name}) {
    ASSERT_NE(info->name, nullptr);
    EXPECT_STREQ(info->name, "MixedHost");
    ASSERT_NE(info->description, nullptr);
    EXPECT_STREQ(info->description, "metadata description");
    ASSERT_EQ(info->params_count, 2U);
    EXPECT_EQ(info->repeating_count, 1U);
    EXPECT_EQ(info->min_arity, 1U);
    EXPECT_EQ(info->max_arity, 255U);
    EXPECT_EQ(info->recalc_always, 1);
    EXPECT_EQ(info->thread_safe, 1);
    ASSERT_NE(info->params, nullptr);
    EXPECT_STREQ(info->params[0].name, "first");
    EXPECT_STREQ(info->params[0].description, "required value");
    EXPECT_EQ(info->params[0].kind, FM_HOST_PARAM_KIND_VALUE);
    EXPECT_EQ(info->params[0].optional, 0);
    EXPECT_STREQ(info->params[1].name, "rest");
    EXPECT_EQ(info->params[1].description, nullptr);
    EXPECT_EQ(info->params[1].kind, FM_HOST_PARAM_KIND_ARRAY);
    EXPECT_EQ(info->params[1].optional, 1);
  }
  present = -1;
  fm_host_function_info_t missing = FM_STRUCT_INIT(fm_host_function_info_t);
  ASSERT_EQ(fm_workbook_get_host_function(wb.handle, "absent", &present, &missing), FM_STATUS_OK);
  EXPECT_EQ(present, 0);
}

extern "C" void CountFree(void* user_data) {
  ++*static_cast<int*>(user_data);
}

TEST(HostFunction, UserDataReleaseRunsOnceForRemoveClearAndDestroy) {
  {
    int released = 0;
    WorkbookGuard wb;
    ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
    fm_host_function_spec_t spec = FM_STRUCT_INIT(fm_host_function_spec_t);
    spec.name = "REMOVE_ME";
    spec.callback = &ReturnOne;
    spec.user_data = &released;
    spec.free_user_data = &CountFree;
    ASSERT_EQ(fm_workbook_add_host_function(wb.handle, &spec, ignored_id()), FM_STATUS_OK);
    ASSERT_EQ(fm_workbook_remove_host_function(wb.handle, "remove_me"), FM_STATUS_OK);
    EXPECT_EQ(released, 1);
    EXPECT_EQ(fm_workbook_remove_host_function(wb.handle, "remove_me"), FM_STATUS_NOT_FOUND);
    fm_workbook_destroy(std::exchange(wb.handle, nullptr));
    EXPECT_EQ(released, 1);
  }
  {
    int first_release = 0;
    int second_release = 0;
    WorkbookGuard wb;
    ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
    fm_host_function_spec_t first = FM_STRUCT_INIT(fm_host_function_spec_t);
    first.name = "HOST_FIRST";
    first.callback = &ReturnOne;
    first.user_data = &first_release;
    first.free_user_data = &CountFree;
    fm_host_function_spec_t second = FM_STRUCT_INIT(fm_host_function_spec_t);
    second.name = "HOST_SECOND";
    second.callback = &ReturnOne;
    second.user_data = &second_release;
    second.free_user_data = &CountFree;
    ASSERT_EQ(fm_workbook_add_host_function(wb.handle, &first, ignored_id()), FM_STATUS_OK);
    ASSERT_EQ(fm_workbook_add_host_function(wb.handle, &second, ignored_id()), FM_STATUS_OK);
    ASSERT_EQ(fm_workbook_clear_host_functions(wb.handle), FM_STATUS_OK);
    EXPECT_EQ(first_release, 1);
    EXPECT_EQ(second_release, 1);
    ASSERT_EQ(fm_workbook_clear_host_functions(wb.handle), FM_STATUS_OK);
    fm_workbook_destroy(std::exchange(wb.handle, nullptr));
    EXPECT_EQ(first_release, 1);
    EXPECT_EQ(second_release, 1);
  }
  {
    int released = 0;
    auto wb = std::make_unique<WorkbookGuard>();
    ASSERT_EQ(fm_workbook_create_default(&wb->handle), FM_STATUS_OK);
    fm_host_function_spec_t spec = FM_STRUCT_INIT(fm_host_function_spec_t);
    spec.name = "DESTROY_ME";
    spec.callback = &ReturnOne;
    spec.user_data = &released;
    spec.free_user_data = &CountFree;
    ASSERT_EQ(fm_workbook_add_host_function(wb->handle, &spec, ignored_id()), FM_STATUS_OK);
    wb.reset();
    EXPECT_EQ(released, 1);
  }
}

TEST(HostFunction, FailedAddLeavesUserDataWithCaller) {
  int released = 0;
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  ASSERT_EQ(AddFunction(wb.handle, "ALREADY_HERE"), FM_STATUS_OK);
  fm_host_function_spec_t spec = FM_STRUCT_INIT(fm_host_function_spec_t);
  spec.name = "ALREADY_HERE";
  spec.callback = &ReturnOne;
  spec.user_data = &released;
  spec.free_user_data = &CountFree;
  EXPECT_EQ(fm_workbook_add_host_function(wb.handle, &spec, ignored_id()), FM_STATUS_ALREADY_EXISTS);
  EXPECT_EQ(released, 0);
  fm_workbook_destroy(std::exchange(wb.handle, nullptr));
  EXPECT_EQ(released, 0);
}

TEST(HostFunction, AdapterRefusalAfterParameterConversionLeavesUserDataWithCaller) {
  const char invalid[] = {static_cast<char>(0xED), static_cast<char>(0xA0), static_cast<char>(0x80), '\0'};
  struct Variant {
    const char* second_name;
    int32_t second_optional;
    fm_status_t expected;
  };
  for (const Variant& variant :
       {Variant{"second", 2, FM_STATUS_INVALID_ARGUMENT}, Variant{invalid, 1, FM_STATUS_BINDING_UTF8ENCODING_ERROR}}) {
    SCOPED_TRACE(static_cast<int>(variant.expected));
    int released = 0;
    WorkbookGuard wb;
    ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
    fm_host_param_t params[2]{};
    params[0].name = "first";
    params[1].name = variant.second_name;
    params[1].optional = variant.second_optional;
    fm_host_function_spec_t spec = FM_STRUCT_INIT(fm_host_function_spec_t);
    spec.name = "HOSTTEST";
    spec.params = params;
    spec.params_count = 2;
    spec.callback = &ReturnOne;
    spec.user_data = &released;
    spec.free_user_data = &CountFree;
    EXPECT_EQ(fm_workbook_add_host_function(wb.handle, &spec, ignored_id()), variant.expected);
    EXPECT_EQ(released, 0);
    fm_workbook_destroy(std::exchange(wb.handle, nullptr));
    EXPECT_EQ(released, 0);
  }
}

int g_null_user_data_releases = 0;

extern "C" void CountNullUserDataFree(void* user_data) {
  if (user_data == nullptr)
    ++g_null_user_data_releases;
}

TEST(HostFunction, ReleaseCallbackRunsOnceForNullUserData) {
  g_null_user_data_releases = 0;
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  fm_host_function_spec_t spec = FM_STRUCT_INIT(fm_host_function_spec_t);
  spec.name = "HOSTTEST";
  spec.callback = &ReturnOne;
  spec.free_user_data = &CountNullUserDataFree;
  ASSERT_EQ(fm_workbook_add_host_function(wb.handle, &spec, ignored_id()), FM_STATUS_OK);
  ASSERT_EQ(fm_workbook_remove_host_function(wb.handle, "HOSTTEST"), FM_STATUS_OK);
  EXPECT_EQ(g_null_user_data_releases, 1);
  fm_workbook_destroy(std::exchange(wb.handle, nullptr));
  EXPECT_EQ(g_null_user_data_releases, 1);
}

TEST(HostFunction, RegistrationRejectsMalformedUtf8InEveryText) {
  const char invalid[] = {static_cast<char>(0xED), static_cast<char>(0xA0), static_cast<char>(0x80), '\0'};
  struct Variant {
    const char* description;
    const char* second_name;
    const char* second_description;
    const char* context;
  };
  for (const Variant& variant : {Variant{invalid, "second", nullptr, "field=description"},
                                 Variant{nullptr, invalid, nullptr, "field=params[1].name"},
                                 Variant{nullptr, "second", invalid, "field=params[1].description"}}) {
    SCOPED_TRACE(variant.context);
    WorkbookGuard wb;
    ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
    fm_host_param_t params[2]{};
    params[0].name = "first";
    params[1].name = variant.second_name;
    params[1].description = variant.second_description;
    const char* returned_name = nullptr;
    EXPECT_EQ(AddFunction(wb.handle, "HOSTTEST", &ReturnOne, nullptr, params, 2, 0, FM_TRISTATE_FALSE,
                          variant.description, FM_TRISTATE_FALSE, &returned_name),
              FM_STATUS_BINDING_UTF8ENCODING_ERROR);
    EXPECT_STREQ(fm_get_last_error_context(), variant.context);
    EXPECT_EQ(returned_name, nullptr);
  }
}

TEST(HostFunction, NullParameterNameIsReportedBeforeMalformedText) {
  const char invalid[] = {static_cast<char>(0xED), static_cast<char>(0xA0), static_cast<char>(0x80), '\0'};
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  fm_host_param_t params[2]{};
  params[0].name = "first";
  params[1].name = nullptr;
  fm_host_function_spec_t spec = FM_STRUCT_INIT(fm_host_function_spec_t);
  spec.name = invalid;
  spec.description = invalid;
  spec.params = params;
  spec.params_count = 2;
  spec.callback = &ReturnOne;
  const char* returned_name = nullptr;
  EXPECT_EQ(fm_workbook_add_host_function(wb.handle, &spec, &returned_name), FM_STATUS_INVALID_ARGUMENT);
  EXPECT_STREQ(fm_get_last_error_message(), "params[1].name must not be NULL");
  EXPECT_EQ(returned_name, nullptr);
}

TEST(HostFunction, RegistryLookupRefusesEmptyAndMalformedNames) {
  const char invalid[] = {static_cast<char>(0xED), static_cast<char>(0xA0), static_cast<char>(0x80), '\0'};
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  ASSERT_EQ(AddFunction(wb.handle, "HOSTTEST"), FM_STATUS_OK);
  int32_t present = -1;
  fm_host_function_info_t info = FM_STRUCT_INIT(fm_host_function_info_t);
  EXPECT_EQ(fm_workbook_get_host_function(wb.handle, "", &present, &info), FM_STATUS_INVALID_ARGUMENT);
  EXPECT_EQ(fm_workbook_get_host_function(wb.handle, invalid, &present, &info), FM_STATUS_BINDING_UTF8ENCODING_ERROR);
  EXPECT_EQ(fm_workbook_remove_host_function(wb.handle, ""), FM_STATUS_INVALID_ARGUMENT);
  EXPECT_EQ(fm_workbook_remove_host_function(wb.handle, invalid), FM_STATUS_BINDING_UTF8ENCODING_ERROR);
  std::size_t count = 0;
  ASSERT_EQ(fm_workbook_get_host_function_count(wb.handle, &count), FM_STATUS_OK);
  EXPECT_EQ(count, 1U);
}

TEST(HostFunction, RegistryReadsCheckOutPointersAndRecordSize) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  ASSERT_EQ(AddFunction(wb.handle, "HOSTTEST"), FM_STATUS_OK);
  int32_t present = -1;
  EXPECT_EQ(fm_workbook_get_host_function_at(wb.handle, 0, nullptr), FM_STATUS_BINDING_NULL_POINTER);
  EXPECT_EQ(fm_workbook_get_host_function(wb.handle, "HOSTTEST", &present, nullptr), FM_STATUS_BINDING_NULL_POINTER);
  EXPECT_EQ(fm_workbook_get_host_function(wb.handle, "HOSTTEST", nullptr, nullptr), FM_STATUS_BINDING_NULL_POINTER);
  fm_host_function_info_t short_info = FM_STRUCT_INIT(fm_host_function_info_t);
  short_info.struct_size = 1;
  EXPECT_EQ(fm_workbook_get_host_function_at(wb.handle, 0, &short_info), FM_STATUS_INVALID_ARGUMENT);
  EXPECT_EQ(fm_workbook_get_host_function(wb.handle, "HOSTTEST", &present, &short_info), FM_STATUS_INVALID_ARGUMENT);
}

struct HandleProbeState {
  fm_host_call_t* saved = nullptr;
  std::vector<std::pair<fm_status_t, fm_status_t>> observed;
};

extern "C" fm_status_t ProbeHandleAndOutRecords(fm_host_call_t* call, void* user_data) {
  auto* state = static_cast<HandleProbeState*>(user_data);
  state->saved = call;
  std::size_t count = 0;
  int32_t present = -1;
  fm_host_area_info_t short_area = FM_STRUCT_INIT(fm_host_area_info_t);
  short_area.struct_size = 1;
  fm_host_caller_info_t short_caller = FM_STRUCT_INIT(fm_host_caller_info_t);
  short_caller.struct_size = 1;
  int fabricated_storage = 0;
  auto* fabricated = reinterpret_cast<fm_host_call_t*>(&fabricated_storage);

  state->observed.emplace_back(fm_host_call_get_arg_count(nullptr, &count), FM_STATUS_BINDING_NULL_POINTER);
  state->observed.emplace_back(fm_host_call_get_arg_count(fabricated, &count), FM_STATUS_BINDING_INVALID_HANDLE);
  state->observed.emplace_back(fm_host_call_get_arg_area_at(call, 0, 0, nullptr), FM_STATUS_BINDING_NULL_POINTER);
  state->observed.emplace_back(fm_host_call_get_arg_area_at(call, 0, 0, &short_area), FM_STATUS_INVALID_ARGUMENT);
  state->observed.emplace_back(fm_host_call_get_caller(call, &present, nullptr), FM_STATUS_BINDING_NULL_POINTER);
  state->observed.emplace_back(fm_host_call_get_caller(call, nullptr, &short_caller), FM_STATUS_BINDING_NULL_POINTER);
  state->observed.emplace_back(fm_host_call_get_caller(call, &present, &short_caller), FM_STATUS_INVALID_ARGUMENT);
  return ReturnOne(call, nullptr);
}

TEST(HostFunction, CallAccessorsRefuseInactiveHandlesAndBadOutRecords) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  const fm_host_param_t param{"reference", nullptr, FM_HOST_PARAM_KIND_REFERENCE, 0};
  HandleProbeState state;
  ASSERT_EQ(AddFunction(wb.handle, "HOSTTEST", &ProbeHandleAndOutRecords, &state, &param, 1U), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 4, 3, "=HOSTTEST(A1)"), FM_STATUS_OK);
  ASSERT_EQ(fm_workbook_recalc(wb.handle), FM_STATUS_OK) << fm_get_last_error_message();
  ASSERT_EQ(state.observed.size(), 7U);
  for (const auto& [actual, expected] : state.observed)
    EXPECT_EQ(actual, expected);

  // The handle saved from the finished callback is no longer active.
  ASSERT_NE(state.saved, nullptr);
  std::size_t count = 0;
  EXPECT_EQ(fm_host_call_get_arg_count(state.saved, &count), FM_STATUS_BINDING_INVALID_HANDLE);
  const fm_value_t value = Number(1.0);
  EXPECT_EQ(fm_host_call_set_result_value(state.saved, &value), FM_STATUS_BINDING_INVALID_HANDLE);
  EXPECT_EQ(fm_host_call_set_error_message(state.saved, "late"), FM_STATUS_BINDING_INVALID_HANDLE);
}

struct AreaShape {
  std::uint32_t rows = 0;
  std::uint32_t columns = 0;
  std::size_t value_count = 0;
};

extern "C" fm_status_t RecordAreaShapes(fm_host_call_t* call, void* user_data) {
  auto* shapes = static_cast<std::vector<AreaShape>*>(user_data);
  shapes->clear();
  size_t area_count = 0;
  if (fm_host_call_get_arg_area_count(call, 0, &area_count) != FM_STATUS_OK)
    return FM_STATUS_INVALID_ARGUMENT;
  for (size_t i = 0; i < area_count; ++i) {
    fm_host_area_info_t area = FM_STRUCT_INIT(fm_host_area_info_t);
    AreaShape shape;
    if (fm_host_call_get_arg_area_at(call, 0, i, &area) != FM_STATUS_OK ||
        fm_host_call_get_arg_area_value_count(call, 0, i, &shape.value_count) != FM_STATUS_OK)
      return FM_STATUS_INVALID_ARGUMENT;
    shape.rows = area.rows;
    shape.columns = area.columns;
    shapes->push_back(shape);
  }
  return ReturnOne(call, nullptr);
}

TEST(HostFunction, AreaReportsItsValueDimensions) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  for (std::uint32_t row = 0; row < 3U; ++row)
    ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, row, 0, 1.0 + row), FM_STATUS_OK);
  std::vector<AreaShape> shapes;
  const fm_host_param_t param{"reference", nullptr, FM_HOST_PARAM_KIND_REFERENCE, 0};
  ASSERT_EQ(AddFunction(wb.handle, "AREASHAPE", &RecordAreaShapes, &shapes, &param, 1), FM_STATUS_OK);

  const auto shapes_of = [&](const char* formula) {
    shapes.clear();
    EXPECT_EQ(fm_sheet_set_formula(wb.handle, 0, 9, 9, formula), FM_STATUS_OK);
    EXPECT_EQ(fm_workbook_recalc(wb.handle), FM_STATUS_OK) << fm_get_last_error_message();
    return shapes;
  };
  const auto expect_shape = [](const AreaShape& shape, std::uint32_t rows, std::uint32_t columns) {
    EXPECT_EQ(shape.rows, rows);
    EXPECT_EQ(shape.columns, columns);
    EXPECT_EQ(shape.value_count, static_cast<std::size_t>(rows) * columns);
  };

  const std::vector<AreaShape> column = shapes_of("=AREASHAPE(A:A)");
  ASSERT_EQ(column.size(), 1U);
  expect_shape(column[0], 3U, 1U);

  const std::vector<AreaShape> rect = shapes_of("=AREASHAPE(F1:H2)");
  ASSERT_EQ(rect.size(), 1U);
  expect_shape(rect[0], 2U, 3U);

  const std::vector<AreaShape> both = shapes_of("=AREASHAPE((A:A,F1:H2))");
  ASSERT_EQ(both.size(), 2U);
  expect_shape(both[0], 3U, 1U);
  expect_shape(both[1], 2U, 3U);
}

}  // namespace
