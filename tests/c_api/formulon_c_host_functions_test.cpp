// C ABI runners over the shared host-function case tables (the cross-binding contract), plus the
// reentry test, which shares the file-local reentry callback machinery. Other C-only tests: the contract file.

#include <algorithm>
#include <cctype>
#include <cmath>
#include <cstddef>
#include <cstdint>
#include <cstring>
#include <deque>
#include <string>
#include <utility>
#include <vector>

#include "c_api/formulon_c.h"
#include "formulon_c_host_function_case_support.h"
#include "formulon_c_host_function_registration.h"
#include "formulon_c_out_index.h"
#include "formulon_c_setters.h"
#include "formulon_c_test_helpers.h"
#include "gtest/gtest.h"
#include "support/json_cases.h"
#include "value.h"

namespace {

using formulon::test_support::Json;
using formulon::test_support::host_function_case_support::AddFunction;
using formulon::test_support::host_function_case_support::ErrorOrdinal;
using formulon::test_support::host_function_case_support::HasC;
using formulon::test_support::host_function_case_support::LoadCases;
using formulon::test_support::host_function_case_support::Number;
using formulon::test_support::host_function_case_support::ReturnOne;
using formulon::test_support::host_function_case_support::ValueFromJson;

struct ValueArrayGuard {
  fm_value_array_t* handle = nullptr;
  ~ValueArrayGuard() { fm_value_array_destroy(handle); }
  ValueArrayGuard() = default;
  ValueArrayGuard(const ValueArrayGuard&) = delete;
  ValueArrayGuard& operator=(const ValueArrayGuard&) = delete;
};

bool HasCStatus(const Json& row) {
  const Json* status = row.Find("c_status");
  return status != nullptr && status->kind == Json::Kind::kString;
}

std::string Bytes(const Json& bytes) {
  std::string value;
  value.reserve(bytes.items.size());
  for (const Json& byte : bytes.items)
    value.push_back(static_cast<char>(static_cast<unsigned char>(byte.number)));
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
      for (std::size_t col = 0; col < cols; ++col) {
        backing.emplace_back();
        values.push_back(
            ValueFromJson(result.items[row].items[col], &backing.back(), ErrorOrdinal, __FILE__, __LINE__));
      }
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
  std::string backing;
  const fm_value_t value = ValueFromJson(result, &backing, ErrorOrdinal, __FILE__, __LINE__);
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
  std::string backing;
  const fm_value_t value = ValueFromJson(json, &backing, ErrorOrdinal, __FILE__, __LINE__);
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
  ASSERT_NO_FATAL_FAILURE(PopulateCells(wb.handle, row.At("sheet")));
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
    if (!HasC(row))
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
    ASSERT_EQ(registration.kind, Json::Kind::kObject);
    std::string ignored_name;
    int32_t ignored_mode = -1;
    ASSERT_EQ(RegisterFromSpec(wb.handle, registration, true, &ignored_name, &ignored_mode, &backing), FM_STATUS_OK);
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
    if (!HasC(row.At("spec")) || !HasCStatus(row))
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

}  // namespace
