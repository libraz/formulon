#include <chrono>
#include <condition_variable>
#include <cstddef>
#include <cstdint>
#include <mutex>
#include <string>
#include <thread>
#include <utility>
#include <vector>

#include "c_api/formulon_c.h"
#include "gtest/gtest.h"
#include "support/json_cases.h"
#include "value.h"

namespace {

using formulon::test_support::Json;

struct WorkbookGuard {
  fm_workbook_t* handle = nullptr;
  WorkbookGuard() = default;
  WorkbookGuard(const WorkbookGuard&) = delete;
  WorkbookGuard& operator=(const WorkbookGuard&) = delete;
  ~WorkbookGuard() { fm_workbook_destroy(handle); }
};

bool LoadCases(Json* out) {
  return formulon::test_support::LoadRepoJson(__FILE__, "tests/c_api/", "tools/api/host_function_cases.json", out);
}

std::int32_t ErrorOrdinal(const std::string& name) {
  if (name == "Busy")
    return static_cast<std::int32_t>(formulon::ErrorCode::Busy);
  if (name == "Name")
    return static_cast<std::int32_t>(formulon::ErrorCode::Name);
  if (name == "Value")
    return static_cast<std::int32_t>(formulon::ErrorCode::Value);
  if (name == "NA")
    return static_cast<std::int32_t>(formulon::ErrorCode::NA);
  if (name == "Ref")
    return static_cast<std::int32_t>(formulon::ErrorCode::Ref);
  if (name == "Num")
    return static_cast<std::int32_t>(formulon::ErrorCode::Num);
  if (name == "Div0")
    return static_cast<std::int32_t>(formulon::ErrorCode::Div0);
  if (name == "Null")
    return static_cast<std::int32_t>(formulon::ErrorCode::Null);
  if (name == "Calc")
    return static_cast<std::int32_t>(formulon::ErrorCode::Calc);
  if (name == "Spill")
    return static_cast<std::int32_t>(formulon::ErrorCode::Spill);
  if (name == "GettingData")
    return static_cast<std::int32_t>(formulon::ErrorCode::GettingData);
  if (name == "Field")
    return static_cast<std::int32_t>(formulon::ErrorCode::Field);
  if (name == "Blocked")
    return static_cast<std::int32_t>(formulon::ErrorCode::Blocked);
  if (name == "Connect")
    return static_cast<std::int32_t>(formulon::ErrorCode::Connect);
  if (name == "External")
    return static_cast<std::int32_t>(formulon::ErrorCode::External);
  if (name == "Python")
    return static_cast<std::int32_t>(formulon::ErrorCode::Python);
  EXPECT_EQ(name, "Unknown");
  return static_cast<std::int32_t>(formulon::ErrorCode::Unknown);
}

fm_value_t Number(double number) {
  fm_value_t value{};
  value.kind = FM_VALUE_KIND_NUMBER;
  value.u.number = number;
  return value;
}

fm_value_t ValueFromJson(const Json& json, std::string* backing) {
  fm_value_t value{};
  if (json.kind == Json::Kind::kNull) {
    value.kind = FM_VALUE_KIND_BLANK;
  } else if (json.kind == Json::Kind::kBool) {
    value.kind = FM_VALUE_KIND_BOOL;
    value.u.boolean = json.boolean ? 1 : 0;
  } else if (json.kind == Json::Kind::kNumber) {
    value = Number(json.number);
  } else if (json.kind == Json::Kind::kString) {
    *backing = json.text;
    value.kind = FM_VALUE_KIND_TEXT;
    value.u.text = backing->c_str();
  } else if (json.kind == Json::Kind::kObject && json.Find("error") != nullptr) {
    value.kind = FM_VALUE_KIND_ERROR;
    value.u.error_code = ErrorOrdinal(json.At("error").text);
  }
  return value;
}

void ExpectValue(const fm_value_t& actual, const Json& expected) {
  if (expected.kind == Json::Kind::kNull) {
    EXPECT_EQ(actual.kind, FM_VALUE_KIND_BLANK);
  } else if (expected.kind == Json::Kind::kBool) {
    ASSERT_EQ(actual.kind, FM_VALUE_KIND_BOOL);
    EXPECT_EQ(actual.u.boolean != 0, expected.boolean);
  } else if (expected.kind == Json::Kind::kNumber) {
    ASSERT_EQ(actual.kind, FM_VALUE_KIND_NUMBER);
    EXPECT_EQ(actual.u.number, expected.number);
  } else if (expected.kind == Json::Kind::kString) {
    ASSERT_EQ(actual.kind, FM_VALUE_KIND_TEXT);
    ASSERT_NE(actual.u.text, nullptr);
    EXPECT_EQ(actual.u.text, expected.text);
  } else if (expected.kind == Json::Kind::kObject && expected.Find("error") != nullptr) {
    ASSERT_EQ(actual.kind, FM_VALUE_KIND_ERROR);
    EXPECT_EQ(actual.u.error_code, ErrorOrdinal(expected.At("error").text));
  } else {
    ADD_FAILURE() << "unsupported expected C value";
  }
}

std::pair<std::uint32_t, std::uint32_t> CellAddress(const std::string& address) {
  std::size_t split = 0;
  std::uint32_t col = 0;
  while (split < address.size() && address[split] >= 'A' && address[split] <= 'Z') {
    col = col * 26U + static_cast<std::uint32_t>(address[split] - 'A' + 1);
    ++split;
  }
  return {static_cast<std::uint32_t>(std::stoul(address.substr(split)) - 1U), col - 1U};
}

fm_status_t SetCellValue(fm_workbook_t* wb, const std::string& address, const Json& value) {
  const auto [row, col] = CellAddress(address);
  if (value.kind == Json::Kind::kNull)
    return fm_sheet_set_blank(wb, 0, row, col);
  std::string backing;
  const fm_value_t native = ValueFromJson(value, &backing);
  return fm_sheet_set_value(wb, 0, row, col, &native);
}

fm_status_t ReadCell(fm_workbook_t* wb, const std::string& address, fm_value_t* out) {
  const auto [row, col] = CellAddress(address);
  return fm_sheet_get_value(wb, 0, row, col, out);
}

void ExpectCell(fm_workbook_t* wb, const std::string& address, const Json& expected) {
  fm_value_t actual{};
  ASSERT_EQ(ReadCell(wb, address, &actual), FM_STATUS_OK) << fm_get_last_error_message();
  if (expected.kind != Json::Kind::kArray) {
    ExpectValue(actual, expected);
    return;
  }
  ASSERT_FALSE(expected.items.empty());
  const auto rows = static_cast<std::uint32_t>(expected.items.size());
  const auto columns = static_cast<std::uint32_t>(expected.items.front().items.size());
  ASSERT_GT(columns, 0U);
  const auto [row, col] = CellAddress(address);
  if (rows > 1U || columns > 1U) {
    int32_t present = 0;
    fm_spill_info_t info = FM_STRUCT_INIT(fm_spill_info_t);
    ASSERT_EQ(fm_sheet_get_spill(wb, 0, row, col, &present, &info), FM_STATUS_OK);
    ASSERT_EQ(present, 1);
    EXPECT_EQ(info.blocked, 0);
    EXPECT_EQ(info.rect.first_row, row);
    EXPECT_EQ(info.rect.first_col, col);
    EXPECT_EQ(info.rect.last_row, row + rows - 1U);
    EXPECT_EQ(info.rect.last_col, col + columns - 1U);
  }
  for (std::uint32_t r = 0; r < rows; ++r) {
    for (std::uint32_t c = 0; c < columns; ++c) {
      ASSERT_EQ(fm_sheet_get_value(wb, 0, row + r, col + c, &actual), FM_STATUS_OK);
      ExpectValue(actual, expected.items[r].items[c]);
    }
  }
}

struct AsyncState {
  fm_workbook_t* workbook = nullptr;
  std::int32_t mode = FM_HOST_FUNCTION_MODE_ASYNC;
  std::size_t invocations = 0;
  std::size_t cancellations = 0;
  std::vector<std::uint64_t> tokens;
  const Json* inline_post = nullptr;
  std::string name = "HOSTTEST";
};

void OnCancel(std::uint64_t, void* user_data) {
  auto* state = static_cast<AsyncState*>(user_data);
  ++state->cancellations;
}

void IgnoreCancel(std::uint64_t, void*) {}

fm_status_t PostJsonValue(fm_workbook_t* wb, std::uint64_t token, const Json& value, bool final) {
  std::string backing;
  const fm_value_t native = ValueFromJson(value, &backing);
  return fm_workbook_post_host_result_value(wb, token, &native, final ? 1 : 0);
}

fm_status_t PostJsonArray(fm_workbook_t* wb, std::uint64_t token, const Json& array, bool final) {
  const std::uint32_t rows = static_cast<std::uint32_t>(array.items.size());
  const std::uint32_t cols = rows == 0 ? 0U : static_cast<std::uint32_t>(array.items.front().items.size());
  std::vector<std::string> strings(rows * cols);
  std::vector<fm_value_t> values;
  values.reserve(rows * cols);
  for (std::uint32_t row = 0; row < rows; ++row) {
    for (std::uint32_t col = 0; col < cols; ++col) {
      values.push_back(ValueFromJson(array.items[row].items[col], &strings[row * cols + col]));
    }
  }
  return fm_workbook_post_host_result_array(wb, token, rows, cols, values.empty() ? nullptr : values.data(),
                                            final ? 1 : 0);
}

fm_status_t AsyncCallback(fm_host_call_t* call, void* user_data) {
  auto* state = static_cast<AsyncState*>(user_data);
  ++state->invocations;

  std::uint64_t token = 0;
  const fm_status_t created = fm_host_call_create_token(call, &token);
  if (created != FM_STATUS_OK)
    return created;
  state->tokens.push_back(token);

  if (state->inline_post != nullptr) {
    const Json& post = *state->inline_post;
    const Json& value = post.At("post");
    const bool final = post.At("final").boolean;
    return value.kind == Json::Kind::kArray ? PostJsonArray(state->workbook, token, value, final)
                                            : PostJsonValue(state->workbook, token, value, final);
  }
  return FM_STATUS_OK;
}

fm_status_t RegisterAsync(fm_workbook_t* wb, AsyncState* state, const Json* spec_json = nullptr,
                          const Json* callback = nullptr) {
  fm_host_function_spec_t spec = FM_STRUCT_INIT(fm_host_function_spec_t);
  spec.name = state->name.c_str();
  spec.mode = state->mode;
  spec.callback = &AsyncCallback;
  spec.user_data = state;
  spec.on_cancel = state->mode == FM_HOST_FUNCTION_MODE_SYNC ? nullptr : &OnCancel;
  std::vector<std::string> param_names;
  std::vector<fm_host_param_t> params;
  if (spec_json != nullptr) {
    state->mode = static_cast<std::int32_t>(spec_json->At("mode").number);
    spec.mode = state->mode;
    if (const Json* param_specs = spec_json->Find("params")) {
      param_names.reserve(param_specs->items.size());
      params.reserve(param_specs->items.size());
      for (std::size_t i = 0; i < param_specs->items.size(); ++i) {
        param_names.push_back("arg" + std::to_string(i));
        fm_host_param_t param{};
        param.name = param_names.back().c_str();
        param.kind = static_cast<std::int32_t>(param_specs->items[i].At("kind").number);
        param.optional = param_specs->items[i].At("optional").boolean ? 1 : 0;
        params.push_back(param);
      }
      spec.params = params.empty() ? nullptr : params.data();
      spec.params_count = static_cast<std::uint32_t>(params.size());
    }
    if (const Json* on_cancel = spec_json->Find("on_cancel")) {
      spec.on_cancel = on_cancel->boolean ? &OnCancel : nullptr;
    }
  }
  state->inline_post = callback != nullptr ? callback->Find("inline") : nullptr;
  state->workbook = wb;
  const char* registered_name = nullptr;
  return fm_workbook_add_host_function(wb, &spec, &registered_name);
}

bool HasC(const Json& row) {
  const Json* only = row.Find("only");
  if (only == nullptr)
    return true;
  for (const Json& surface : only->items) {
    if (surface.kind == Json::Kind::kString && surface.text == "c")
      return true;
  }
  return false;
}

void PopulateFixture(fm_workbook_t* wb, const Json& fixture) {
  const std::string calc_mode = fixture.At("calc_mode").text;
  ASSERT_EQ(fm_workbook_set_calc_mode(wb, calc_mode == "manual" ? FM_CALC_MODE_MANUAL : FM_CALC_MODE_AUTO),
            FM_STATUS_OK);
  const Json& sheet = fixture.At("sheet");
  for (std::size_t i = 0; i < sheet.keys.size(); ++i) {
    ASSERT_EQ(SetCellValue(wb, sheet.keys[i], sheet.items[i]), FM_STATUS_OK) << sheet.keys[i];
  }
  const Json& formulas = fixture.At("formulas");
  for (std::size_t i = 0; i < formulas.keys.size(); ++i) {
    const auto [row, col] = CellAddress(formulas.keys[i]);
    ASSERT_EQ(fm_sheet_set_formula(wb, 0, row, col, formulas.items[i].text.c_str()), FM_STATUS_OK)
        << formulas.keys[i] << ": " << fm_get_last_error_message();
  }
}

void CheckExpectation(fm_workbook_t* wb, const AsyncState& state, const Json& expected) {
  if (const Json* value = expected.Find("invocations")) {
    EXPECT_EQ(state.invocations, static_cast<std::size_t>(value->number));
  }
  if (const Json* value = expected.Find("cancels")) {
    EXPECT_EQ(state.cancellations, static_cast<std::size_t>(value->number));
  }
  if (const Json* value = expected.Find("pending")) {
    int32_t pending = -1;
    ASSERT_EQ(fm_workbook_has_pending_host_calls(wb, &pending), FM_STATUS_OK);
    EXPECT_EQ(pending != 0, value->boolean);
  }
}

void ApplyPost(fm_workbook_t* wb, const AsyncState& state, const Json& args, bool end) {
  const std::size_t ordinal = static_cast<std::size_t>(args.At("token").number);
  ASSERT_GT(ordinal, 0U);
  ASSERT_LE(ordinal, state.tokens.size());
  fm_status_t status = FM_STATUS_INTERNAL_ERROR;
  const auto post = [&] {
    if (end)
      return fm_workbook_post_host_result_value(wb, state.tokens[ordinal - 1U], nullptr, 1);
    if (const Json* value = args.Find("value")) {
      return PostJsonValue(wb, state.tokens[ordinal - 1U], *value, args.At("final").boolean);
    }
    return PostJsonArray(wb, state.tokens[ordinal - 1U], args.At("array"), args.At("final").boolean);
  };
  if (const Json* thread = args.Find("thread"); thread != nullptr && thread->text == "other") {
    std::thread other([&] { status = post(); });
    other.join();
  } else {
    status = post();
  }
  EXPECT_STREQ(fm_get_status_name(status), args.At("status").text.c_str());
}

void ApplyStep(WorkbookGuard* guard, AsyncState* state, const Json& step) {
  fm_workbook_t* wb = guard->handle;
  ASSERT_EQ(step.keys.size(), 1U);
  const std::string& verb = step.keys.front();
  const Json& args = step.items.front();
  if (verb == "set_formula") {
    const auto [row, col] = CellAddress(args.At("cell").text);
    EXPECT_EQ(fm_sheet_set_formula(wb, 0, row, col, args.At("formula").text.c_str()), FM_STATUS_OK);
  } else if (verb == "set_value") {
    EXPECT_EQ(SetCellValue(wb, args.At("cell").text, args.At("value")), FM_STATUS_OK);
  } else if (verb == "clear") {
    const auto [row, col] = CellAddress(args.At("cell").text);
    EXPECT_EQ(fm_sheet_set_blank(wb, 0, row, col), FM_STATUS_OK);
  } else if (verb == "insert_rows") {
    const std::uint32_t first = static_cast<std::uint32_t>(args.At("at").number);
    const std::uint32_t count = static_cast<std::uint32_t>(args.At("count").number);
    EXPECT_EQ(fm_sheet_insert_rows(wb, static_cast<std::size_t>(args.At("sheet").number), first, first + count - 1U),
              FM_STATUS_OK);
  } else if (verb == "recalc") {
    EXPECT_EQ(fm_workbook_recalc(wb), FM_STATUS_OK) << fm_get_last_error_message();
  } else if (verb == "recalc_full") {
    EXPECT_EQ(fm_workbook_recalc_full(wb), FM_STATUS_OK) << fm_get_last_error_message();
  } else if (verb == "read") {
    ExpectCell(wb, args.At("cell").text, args.At("expect"));
  } else if (verb == "cf") {
    EXPECT_EQ(args.At("cell").text, "D5");
    fm_value_t result{};
    ASSERT_EQ(fm_sheet_evaluate_cf_formula(wb, 0, 4, 3, 4, 3, "=HOSTTEST(1)", &result), FM_STATUS_OK)
        << fm_get_last_error_message();
    ASSERT_EQ(result.kind, FM_VALUE_KIND_BOOL);
    EXPECT_EQ(result.u.boolean != 0, args.At("expect").boolean);
  } else if (verb == "post") {
    ApplyPost(wb, *state, args, false);
  } else if (verb == "end") {
    ApplyPost(wb, *state, args, true);
  } else if (verb == "remove") {
    EXPECT_EQ(fm_workbook_remove_host_function(wb, state->name.c_str()), FM_STATUS_OK);
  } else if (verb == "expect") {
    CheckExpectation(wb, *state, args);
  } else if (verb == "destroy") {
    fm_workbook_destroy(wb);
    guard->handle = nullptr;
    state->workbook = nullptr;
  } else {
    FAIL() << "unknown async step " << verb;
  }
}

TEST(HostFunctionAsync, PostStatusPrecedence) {
  AsyncState state;
  const fm_value_t valid = Number(7.0);
  fm_value_t invalid{};
  invalid.kind = FM_VALUE_KIND_TEXT;
  invalid.u.text = "\xFF";
  EXPECT_EQ(fm_workbook_post_host_result_value(nullptr, 1, &valid, 5), FM_STATUS_BINDING_NULL_POINTER);
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  ASSERT_EQ(RegisterAsync(wb.handle, &state), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 0, 0, "=HOSTTEST()"), FM_STATUS_OK);
  ASSERT_EQ(fm_workbook_recalc(wb.handle), FM_STATUS_OK);
  ASSERT_EQ(state.tokens.size(), 1U);

  const std::uint64_t token = state.tokens.front();
  constexpr std::uint64_t missing = 0;
  const struct {
    const char* name;
    std::uint64_t token;
    const fm_value_t* value;
    int32_t is_final;
    fm_status_t expected;
  } scalar_cases[] = {
      {"flag_5_null_value", missing, nullptr, 5, FM_STATUS_BINDING_NULL_POINTER},
      {"flag_5_valid_value", missing, &valid, 5, FM_STATUS_INVALID_ARGUMENT},
      {"flag_1_invalid_text", missing, &invalid, 1, FM_STATUS_BINDING_UTF8ENCODING_ERROR},
      {"flag_1_unknown_token", missing, &valid, 1, FM_STATUS_NOT_FOUND},
      {"flag_0_null_value", missing, nullptr, 0, FM_STATUS_BINDING_NULL_POINTER},
      {"flag_0_unknown_token", missing, &valid, 0, FM_STATUS_NOT_FOUND},
      {"flag_1_unknown_end", missing, nullptr, 1, FM_STATUS_NOT_FOUND},
      {"flag_0_async_partial", token, &valid, 0, FM_STATUS_PRECONDITION_FAILED},
      {"flag_1_async_end", token, nullptr, 1, FM_STATUS_PRECONDITION_FAILED},
  };
  for (const auto& row : scalar_cases) {
    SCOPED_TRACE(row.name);
    EXPECT_EQ(fm_workbook_post_host_result_value(wb.handle, row.token, row.value, row.is_final), row.expected);
  }

  const std::string overlong_text(32768, 'x');
  fm_value_t overlong{};
  overlong.kind = FM_VALUE_KIND_TEXT;
  overlong.u.text = overlong_text.c_str();
  const fm_value_t overlong_first[] = {overlong, invalid};
  const fm_value_t invalid_utf8_first[] = {invalid, overlong};
  const fm_value_t valid_then_invalid[] = {valid, invalid};
  const struct {
    const char* name;
    std::uint32_t rows;
    std::uint32_t columns;
    const fm_value_t* values;
    int32_t is_final;
    fm_status_t expected;
  } array_cases[] = {
      {"flag_5_null_values", 2000000U, 1U, nullptr, 5, FM_STATUS_BINDING_NULL_POINTER},
      {"flag_1_above_grid", 1048577U, 1U, &valid, 1, FM_STATUS_INVALID_ARGUMENT},
      {"flag_1_above_element_cap", 1048576U, 17U, &valid, 1, FM_STATUS_SECURITY_RESOURCE_LIMIT},
      {"flag_5_above_element_cap", 1048576U, 17U, &valid, 5, FM_STATUS_INVALID_ARGUMENT},
      {"flag_1_overlong_text_first", 1U, 2U, overlong_first, 1, FM_STATUS_INVALID_ARGUMENT},
      {"flag_1_invalid_utf8_first", 1U, 2U, invalid_utf8_first, 1, FM_STATUS_BINDING_UTF8ENCODING_ERROR},
      {"flag_1_invalid_second", 1U, 2U, valid_then_invalid, 1, FM_STATUS_BINDING_UTF8ENCODING_ERROR},
  };
  for (const auto& row : array_cases) {
    SCOPED_TRACE(row.name);
    EXPECT_EQ(fm_workbook_post_host_result_array(wb.handle, missing, row.rows, row.columns, row.values, row.is_final),
              row.expected);
  }
  const Json grid = formulon::test_support::JsonReader("[[7,8]]").Parse();
  ASSERT_EQ(PostJsonArray(wb.handle, token, grid, true), FM_STATUS_OK);
  ASSERT_EQ(fm_workbook_recalc(wb.handle), FM_STATUS_OK);
  ExpectCell(wb.handle, "A1", grid);
}

struct CreateTokenProbe {
  std::vector<fm_status_t> statuses;
  std::vector<std::uint64_t> outputs;
};

fm_status_t CreateTokenProbeCallback(fm_host_call_t* call, void* user_data) {
  auto* probe = static_cast<CreateTokenProbe*>(user_data);
  std::uint64_t output = 0x1122334455667788ULL;
  probe->statuses.push_back(fm_host_call_create_token(nullptr, &output));
  probe->outputs.push_back(output);
  probe->statuses.push_back(fm_host_call_create_token(call, nullptr));
  output = 0x8877665544332211ULL;
  probe->statuses.push_back(fm_host_call_create_token(call, &output));
  probe->outputs.push_back(output);
  output = 0xAABBCCDDEEFF0011ULL;
  probe->statuses.push_back(fm_host_call_create_token(call, &output));
  probe->outputs.push_back(output);
  return FM_STATUS_OK;
}

fm_status_t CreateTokenAfterResultCallback(fm_host_call_t* call, void* user_data) {
  auto* statuses = static_cast<std::vector<fm_status_t>*>(user_data);
  const fm_value_t result = Number(1.0);
  statuses->push_back(fm_host_call_set_result_value(call, &result));
  std::uint64_t token = 99;
  statuses->push_back(fm_host_call_create_token(call, &token));
  EXPECT_EQ(token, 99U);
  return FM_STATUS_OK;
}

TEST(HostFunctionAsync, CreateTokenStatusPrecedence) {
  CreateTokenProbe async;
  CreateTokenProbe sync;
  std::vector<fm_status_t> after_result;
  std::uint64_t output = 91;
  EXPECT_EQ(fm_host_call_create_token(nullptr, &output), FM_STATUS_BINDING_NULL_POINTER);
  EXPECT_EQ(output, 91U);
  auto* stale = reinterpret_cast<fm_host_call_t*>(static_cast<std::uintptr_t>(1));
  EXPECT_EQ(fm_host_call_create_token(stale, nullptr), FM_STATUS_BINDING_INVALID_HANDLE);

  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  fm_host_function_spec_t spec = FM_STRUCT_INIT(fm_host_function_spec_t);
  spec.name = "ASYNC";
  spec.mode = FM_HOST_FUNCTION_MODE_ASYNC;
  spec.callback = &CreateTokenProbeCallback;
  spec.user_data = &async;
  spec.on_cancel = &IgnoreCancel;
  const char* ignored = nullptr;
  ASSERT_EQ(fm_workbook_add_host_function(wb.handle, &spec, &ignored), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 0, 0, "=ASYNC()"), FM_STATUS_OK);
  ASSERT_EQ(fm_workbook_recalc(wb.handle), FM_STATUS_OK);
  ASSERT_EQ(async.statuses.size(), 4U);
  EXPECT_EQ(async.statuses[0], FM_STATUS_BINDING_NULL_POINTER);
  EXPECT_EQ(async.outputs[0], 0x1122334455667788ULL);
  EXPECT_EQ(async.statuses[1], FM_STATUS_BINDING_NULL_POINTER);
  EXPECT_EQ(async.statuses[2], FM_STATUS_OK);
  EXPECT_GT(async.outputs[1], 0U);
  EXPECT_EQ(async.statuses[3], FM_STATUS_PRECONDITION_FAILED);
  EXPECT_EQ(async.outputs[2], 0xAABBCCDDEEFF0011ULL);

  spec.name = "RESULT_FIRST";
  spec.callback = &CreateTokenAfterResultCallback;
  spec.user_data = &after_result;
  ASSERT_EQ(fm_workbook_add_host_function(wb.handle, &spec, &ignored), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 1, 0, "=RESULT_FIRST()"), FM_STATUS_OK);
  ASSERT_EQ(fm_workbook_recalc(wb.handle), FM_STATUS_OK);
  ASSERT_EQ(after_result.size(), 2U);
  EXPECT_EQ(after_result[0], FM_STATUS_OK);
  EXPECT_EQ(after_result[1], FM_STATUS_PRECONDITION_FAILED);

  spec.name = "SYNC";
  spec.mode = FM_HOST_FUNCTION_MODE_SYNC;
  spec.callback = &CreateTokenProbeCallback;
  spec.user_data = &sync;
  spec.on_cancel = nullptr;
  ASSERT_EQ(fm_workbook_add_host_function(wb.handle, &spec, &ignored), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 2, 0, "=SYNC()"), FM_STATUS_OK);
  ASSERT_EQ(fm_workbook_recalc(wb.handle), FM_STATUS_OK);
  ASSERT_EQ(sync.statuses.size(), 4U);
  EXPECT_EQ(sync.statuses[0], FM_STATUS_BINDING_NULL_POINTER);
  EXPECT_EQ(sync.outputs[0], 0x1122334455667788ULL);
  EXPECT_EQ(sync.statuses[1], FM_STATUS_BINDING_NULL_POINTER);
  EXPECT_EQ(sync.statuses[2], FM_STATUS_PRECONDITION_FAILED);
  EXPECT_EQ(sync.statuses[3], FM_STATUS_PRECONDITION_FAILED);
  EXPECT_EQ(sync.outputs[1], 0x8877665544332211ULL);
  EXPECT_EQ(sync.outputs[2], 0xAABBCCDDEEFF0011ULL);
}

void RunStreamScenario(bool recalc_between, bool has_partial) {
  AsyncState state;
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  state.mode = FM_HOST_FUNCTION_MODE_STREAM;
  ASSERT_EQ(RegisterAsync(wb.handle, &state), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 0, 0, "=HOSTTEST()"), FM_STATUS_OK);
  ASSERT_EQ(fm_workbook_recalc(wb.handle), FM_STATUS_OK);
  ASSERT_EQ(state.tokens.size(), 1U);
  if (has_partial) {
    const fm_value_t partial = Number(42.0);
    ASSERT_EQ(fm_workbook_post_host_result_value(wb.handle, state.tokens[0], &partial, 0), FM_STATUS_OK);
    if (recalc_between) {
      ASSERT_EQ(fm_workbook_recalc(wb.handle), FM_STATUS_OK);
    }
  }
  ASSERT_EQ(fm_workbook_post_host_result_value(wb.handle, state.tokens[0], nullptr, 1), FM_STATUS_OK);
  int32_t pending = -1;
  ASSERT_EQ(fm_workbook_has_pending_host_calls(wb.handle, &pending), FM_STATUS_OK);
  EXPECT_EQ(pending, 0);
  ASSERT_EQ(fm_workbook_recalc(wb.handle), FM_STATUS_OK);
  fm_value_t actual{};
  ASSERT_EQ(ReadCell(wb.handle, "A1", &actual), FM_STATUS_OK);
  if (has_partial) {
    ASSERT_EQ(actual.kind, FM_VALUE_KIND_NUMBER);
    EXPECT_EQ(actual.u.number, 42.0);
  } else {
    ASSERT_EQ(actual.kind, FM_VALUE_KIND_ERROR);
    EXPECT_EQ(actual.u.error_code, static_cast<std::int32_t>(formulon::ErrorCode::Busy));
  }
}

TEST(HostFunctionAsync, StreamValuelessEnd) {
  RunStreamScenario(true, true);
  RunStreamScenario(false, true);
  RunStreamScenario(false, false);
}

void SaveAndCheck(fm_workbook_t* wb, std::int32_t format, const std::string& cell, const Json& expected) {
  std::uint8_t* bytes = nullptr;
  std::size_t length = 0;
  ASSERT_EQ(fm_workbook_save(wb, format, &bytes, &length), FM_STATUS_OK) << fm_get_last_error_message();
  WorkbookGuard loaded;
  ASSERT_EQ(fm_workbook_load(bytes, length, nullptr, &loaded.handle), FM_STATUS_OK) << fm_get_last_error_message();
  fm_buffer_destroy(bytes);
  ASSERT_EQ(fm_workbook_set_calc_mode(loaded.handle, FM_CALC_MODE_MANUAL), FM_STATUS_OK);
  ExpectCell(loaded.handle, cell, expected);
}

TEST(HostFunctionAsync, AutoSaveDrainsQueuedPost) {
  AsyncState state;
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  ASSERT_EQ(RegisterAsync(wb.handle, &state), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 4, 3, "=HOSTTEST()"), FM_STATUS_OK);
  ASSERT_EQ(fm_workbook_recalc(wb.handle), FM_STATUS_OK);
  ASSERT_EQ(state.tokens.size(), 1U);
  const fm_value_t result = Number(42.0);
  ASSERT_EQ(fm_workbook_post_host_result_value(wb.handle, state.tokens[0], &result, 1), FM_STATUS_OK);
  const Json expected = formulon::test_support::JsonReader("42").Parse();
  SaveAndCheck(wb.handle, FM_WORKBOOK_FORMAT_XLSX, "D5", expected);
}

TEST(HostFunctionAsync, ManualCalcOnSaveDrainsQueuedPost) {
  AsyncState state;
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  ASSERT_EQ(fm_workbook_set_calc_mode(wb.handle, FM_CALC_MODE_MANUAL), FM_STATUS_OK);
  ASSERT_EQ(fm_workbook_set_calc_on_save(wb.handle, 1), FM_STATUS_OK);
  ASSERT_EQ(RegisterAsync(wb.handle, &state), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 4, 3, "=HOSTTEST()"), FM_STATUS_OK);
  ASSERT_EQ(fm_workbook_recalc(wb.handle), FM_STATUS_OK);
  ASSERT_EQ(state.tokens.size(), 1U);
  int32_t dirty = -1;
  ASSERT_EQ(fm_workbook_has_dirty_cells(wb.handle, &dirty), FM_STATUS_OK);
  EXPECT_EQ(dirty, 0);
  const fm_value_t result = Number(73.0);
  ASSERT_EQ(fm_workbook_post_host_result_value(wb.handle, state.tokens[0], &result, 1), FM_STATUS_OK);
  ASSERT_EQ(fm_workbook_has_dirty_cells(wb.handle, &dirty), FM_STATUS_OK);
  EXPECT_EQ(dirty, 1);
  const Json expected = formulon::test_support::JsonReader("73").Parse();
  SaveAndCheck(wb.handle, FM_WORKBOOK_FORMAT_XLSX, "D5", expected);
}

struct ListenerState {
  fm_workbook_t* workbook = nullptr;
  std::size_t first_calls = 0;
  std::size_t replacement_calls = 0;
};

void ReplacementListener(std::uint64_t, void* user_data) {
  ++static_cast<ListenerState*>(user_data)->replacement_calls;
}

void SelfReplacingListener(std::uint64_t, void* user_data) {
  auto* state = static_cast<ListenerState*>(user_data);
  ++state->first_calls;
  EXPECT_EQ(fm_workbook_set_host_result_listener(state->workbook, &ReplacementListener, state), FM_STATUS_OK);
}

TEST(HostFunctionAsync, ListenerSelfSwapDoesNotWait) {
  AsyncState async;
  ListenerState listener;
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  async.mode = FM_HOST_FUNCTION_MODE_STREAM;
  ASSERT_EQ(RegisterAsync(wb.handle, &async), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 0, 0, "=HOSTTEST()"), FM_STATUS_OK);
  ASSERT_EQ(fm_workbook_recalc(wb.handle), FM_STATUS_OK);
  ASSERT_EQ(async.tokens.size(), 1U);
  listener.workbook = wb.handle;
  ASSERT_EQ(fm_workbook_set_host_result_listener(wb.handle, &SelfReplacingListener, &listener), FM_STATUS_OK);
  fm_value_t value = Number(1.0);
  EXPECT_EQ(fm_workbook_post_host_result_value(wb.handle, async.tokens[0], &value, 0), FM_STATUS_OK);
  EXPECT_EQ(listener.first_calls, 1U);
  value = Number(2.0);
  EXPECT_EQ(fm_workbook_post_host_result_value(wb.handle, async.tokens[0], &value, 0), FM_STATUS_OK);
  EXPECT_EQ(listener.replacement_calls, 1U);
}

TEST(HostFunctionAsync, FullSizeSpecWithNonSyncModeAndNoCancelRejected) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  fm_host_function_spec_t spec = FM_STRUCT_INIT(fm_host_function_spec_t);
  spec.name = "MISSING_CANCEL";
  spec.mode = FM_HOST_FUNCTION_MODE_ASYNC;
  spec.callback = &AsyncCallback;
  const char* registered_name = nullptr;
  EXPECT_EQ(fm_workbook_add_host_function(wb.handle, &spec, &registered_name), FM_STATUS_INVALID_ARGUMENT);
  EXPECT_EQ(registered_name, nullptr);
}

TEST(HostFunctionAsync, HasPendingTracksFirstValue) {
  AsyncState state;
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  ASSERT_EQ(RegisterAsync(wb.handle, &state), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 0, 0, "=HOSTTEST()"), FM_STATUS_OK);
  ASSERT_EQ(fm_workbook_recalc(wb.handle), FM_STATUS_OK);
  ASSERT_EQ(state.tokens.size(), 1U);
  int32_t pending = 0;
  ASSERT_EQ(fm_workbook_has_pending_host_calls(wb.handle, &pending), FM_STATUS_OK);
  EXPECT_EQ(pending, 1);
  fm_value_t value = Number(12.0);
  ASSERT_EQ(fm_workbook_post_host_result_value(wb.handle, state.tokens[0], &value, 1), FM_STATUS_OK);
  ASSERT_EQ(fm_workbook_has_pending_host_calls(wb.handle, &pending), FM_STATUS_OK);
  EXPECT_EQ(pending, 0);
  ASSERT_EQ(fm_workbook_recalc(wb.handle), FM_STATUS_OK);
  ExpectCell(wb.handle, "A1", formulon::test_support::JsonReader("12").Parse());
}

TEST(HostFunctionAsync, PostFailureStatuses) {
  AsyncState state;
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  ASSERT_EQ(RegisterAsync(wb.handle, &state), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 0, 0, "=HOSTTEST()"), FM_STATUS_OK);
  ASSERT_EQ(fm_workbook_recalc(wb.handle), FM_STATUS_OK);
  ASSERT_EQ(state.tokens.size(), 1U);
  const char malformed[] = {static_cast<char>(0xFF), '\0'};
  EXPECT_EQ(fm_workbook_post_host_failure(wb.handle, state.tokens[0], malformed), FM_STATUS_BINDING_UTF8ENCODING_ERROR);
  EXPECT_EQ(fm_workbook_post_host_failure(wb.handle, state.tokens[0], ""), FM_STATUS_INVALID_ARGUMENT);
  EXPECT_EQ(fm_workbook_post_host_failure(wb.handle, state.tokens[0], "failed"), FM_STATUS_OK);
  EXPECT_EQ(fm_workbook_post_host_failure(wb.handle, state.tokens[0], "again"), FM_STATUS_NOT_FOUND);
  ASSERT_EQ(fm_workbook_recalc(wb.handle), FM_STATUS_OK);
  const Json expected = formulon::test_support::JsonReader("{\"error\":\"Value\"}").Parse();
  ExpectCell(wb.handle, "A1", expected);
}

std::size_t FatalFailureCount() {
  const ::testing::TestResult* result = ::testing::UnitTest::GetInstance()->current_test_info()->result();
  std::size_t count = 0;
  for (int i = 0; i < result->total_part_count(); ++i) {
    if (result->GetTestPartResult(i).fatally_failed())
      ++count;
  }
  return count;
}

void RunAsyncRow(const Json& row, bool* completed) {
  *completed = false;
  const std::size_t fatal_before = FatalFailureCount();
  AsyncState state;
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  state.mode = static_cast<std::int32_t>(row.At("spec").At("mode").number);
  const Json* callback = row.Find("callback");
  ASSERT_EQ(RegisterAsync(wb.handle, &state, &row.At("spec"), callback), FM_STATUS_OK) << fm_get_last_error_message();
  PopulateFixture(wb.handle, row.At("fixture"));
  for (const Json& step : row.At("steps").items)
    ApplyStep(&wb, &state, step);
  EXPECT_EQ(state.invocations, static_cast<std::size_t>(row.At("invocations").number));
  EXPECT_EQ(state.cancellations, static_cast<std::size_t>(row.At("cancels").number));
  EXPECT_EQ(state.workbook, nullptr);
  // A step's ASSERT returns from the step only.
  *completed = FatalFailureCount() == fatal_before;
}

TEST(HostFunctionAsync, AsyncCaseTable) {
  Json table;
  ASSERT_TRUE(LoadCases(&table));
  std::size_t admitted = 0;
  std::size_t ran = 0;
  for (const Json& row : table.At("async").items) {
    if (!HasC(row))
      continue;
    ++admitted;
    SCOPED_TRACE(row.At("id").text);
    bool completed = false;
    RunAsyncRow(row, &completed);
    if (completed)
      ++ran;
  }
  EXPECT_GT(admitted, 0U);
  EXPECT_EQ(ran, admitted);
}

struct DestroyCallbackState {
  fm_workbook_t* workbook = nullptr;
  fm_status_t status = FM_STATUS_OK;
};

fm_status_t CreateTokenForDestroy(fm_host_call_t* call, void* user_data) {
  auto* state = static_cast<DestroyCallbackState*>(user_data);
  std::uint64_t token = 0;
  state->status = fm_host_call_create_token(call, &token);
  return state->status;
}

void FailPostOnCancel(std::uint64_t token, void* user_data) {
  auto* state = static_cast<DestroyCallbackState*>(user_data);
  const fm_value_t value = Number(1.0);
  state->status = fm_workbook_post_host_result_value(state->workbook, token, &value, 5);
}

TEST(HostFunctionAsync, DestroyPreservesLastError) {
  DestroyCallbackState state;
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  state.workbook = wb.handle;
  fm_host_function_spec_t spec = FM_STRUCT_INIT(fm_host_function_spec_t);
  spec.name = "DESTROY_PENDING";
  spec.mode = FM_HOST_FUNCTION_MODE_ASYNC;
  spec.callback = &CreateTokenForDestroy;
  spec.user_data = &state;
  spec.on_cancel = &FailPostOnCancel;
  const char* ignored = nullptr;
  ASSERT_EQ(fm_workbook_add_host_function(wb.handle, &spec, &ignored), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 0, 0, "=DESTROY_PENDING()"), FM_STATUS_OK);
  ASSERT_EQ(fm_workbook_recalc(wb.handle), FM_STATUS_OK);

  EXPECT_NE(fm_sheet_set_formula(wb.handle, 0, 1, 0, "=1+"), FM_STATUS_OK);
  const std::string message = fm_get_last_error_message();
  const std::string context = fm_get_last_error_context();
  int32_t parse_present = 0;
  fm_parse_error_info_t parse = FM_STRUCT_INIT(fm_parse_error_info_t);
  ASSERT_EQ(fm_get_last_parse_error(&parse_present, &parse), FM_STATUS_OK);
  ASSERT_EQ(parse_present, 1);

  fm_workbook_destroy(wb.handle);
  wb.handle = nullptr;
  EXPECT_EQ(state.status, FM_STATUS_INVALID_ARGUMENT);
  EXPECT_STREQ(fm_get_last_error_message(), message.c_str());
  EXPECT_STREQ(fm_get_last_error_context(), context.c_str());
  int32_t after_present = 0;
  fm_parse_error_info_t after = FM_STRUCT_INIT(fm_parse_error_info_t);
  ASSERT_EQ(fm_get_last_parse_error(&after_present, &after), FM_STATUS_OK);
  EXPECT_EQ(after_present, parse_present);
  EXPECT_EQ(after.code, parse.code);
  EXPECT_EQ(after.start, parse.start);
  EXPECT_EQ(after.end, parse.end);
  EXPECT_EQ(after.line, parse.line);
  EXPECT_EQ(after.column, parse.column);
  EXPECT_EQ(after.start_cp, parse.start_cp);
  EXPECT_EQ(after.end_cp, parse.end_cp);
  EXPECT_EQ(after.column_cp, parse.column_cp);
}

struct ChainedState {
  AsyncState host_a;
  AsyncState host_b;
  bool host_b_final_posted = false;
};

fm_status_t ChainedA(fm_host_call_t* call, void* user_data) {
  return AsyncCallback(call, &static_cast<ChainedState*>(user_data)->host_a);
}

fm_status_t ChainedB(fm_host_call_t* call, void* user_data) {
  auto* state = static_cast<ChainedState*>(user_data);
  std::size_t count = 0;
  if (fm_host_call_get_arg_count(call, &count) == FM_STATUS_OK && count > 0U) {
    fm_value_t arg{};
    if (fm_host_call_get_arg_value_at(call, 0, 0, &arg) != FM_STATUS_OK)
      return FM_STATUS_INVALID_ARGUMENT;
    if (arg.kind == FM_VALUE_KIND_ERROR && arg.u.error_code == static_cast<std::int32_t>(formulon::ErrorCode::Busy)) {
      return fm_host_call_set_result_value(call, &arg);
    }
    if (arg.kind != FM_VALUE_KIND_NUMBER)
      return FM_STATUS_INVALID_ARGUMENT;
  }
  return AsyncCallback(call, &state->host_b);
}

fm_status_t AddChainedFunction(fm_workbook_t* wb, const char* name, fm_host_function_cb callback, ChainedState* state,
                               bool takes_argument) {
  fm_host_param_t param{};
  param.name = "value";
  param.kind = FM_HOST_PARAM_KIND_VALUE;
  param.optional = 0;
  fm_host_function_spec_t spec = FM_STRUCT_INIT(fm_host_function_spec_t);
  spec.name = name;
  spec.mode = FM_HOST_FUNCTION_MODE_ASYNC;
  spec.callback = callback;
  spec.user_data = state;
  spec.params = takes_argument ? &param : nullptr;
  spec.params_count = takes_argument ? 1U : 0U;
  spec.on_cancel = &IgnoreCancel;
  const char* ignored = nullptr;
  return fm_workbook_add_host_function(wb, &spec, &ignored);
}

TEST(HostFunctionAsync, SaveLoopCoversChainedCall) {
  ChainedState state;
  AsyncState stream;
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  state.host_a.workbook = wb.handle;
  state.host_a.name = "HOSTA";
  state.host_b.workbook = wb.handle;
  state.host_b.name = "HOSTB";
  ASSERT_EQ(AddChainedFunction(wb.handle, "HOSTA", &ChainedA, &state, false), FM_STATUS_OK);
  ASSERT_EQ(AddChainedFunction(wb.handle, "HOSTB", &ChainedB, &state, true), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 4, 3, "=HOSTB(HOSTA())"), FM_STATUS_OK);
  ASSERT_EQ(fm_workbook_recalc(wb.handle), FM_STATUS_OK);
  EXPECT_EQ(state.host_a.tokens.size(), 1U);
  EXPECT_TRUE(state.host_b.tokens.empty());

  std::size_t next_a = 0;
  std::size_t next_b = 0;
  std::size_t recalc_passes = 1;
  bool pending = false;
  for (std::size_t pass = 0; pass < 6U; ++pass) {
    int32_t has_pending = 0;
    ASSERT_EQ(fm_workbook_has_pending_host_calls(wb.handle, &has_pending), FM_STATUS_OK);
    pending = has_pending != 0;
    if (!pending)
      break;
    while (next_a < state.host_a.tokens.size()) {
      const std::uint64_t token = state.host_a.tokens[next_a++];
      const fm_value_t result = Number(21.0);
      const fm_status_t status = fm_workbook_post_host_result_value(wb.handle, token, &result, 1);
      EXPECT_EQ(status, FM_STATUS_OK);
    }
    while (next_b < state.host_b.tokens.size()) {
      const std::uint64_t token = state.host_b.tokens[next_b++];
      const fm_value_t result = Number(42.0);
      const fm_status_t status = fm_workbook_post_host_result_value(wb.handle, token, &result, 1);
      EXPECT_EQ(status, FM_STATUS_OK);
      if (status == FM_STATUS_OK)
        state.host_b_final_posted = true;
    }
    ASSERT_EQ(fm_workbook_recalc(wb.handle), FM_STATUS_OK) << fm_get_last_error_message();
    ++recalc_passes;
  }
  EXPECT_FALSE(pending);
  EXPECT_GE(recalc_passes, 3U);
  EXPECT_FALSE(state.host_a.tokens.empty());
  EXPECT_FALSE(state.host_b.tokens.empty());
  EXPECT_TRUE(state.host_b_final_posted);
  const Json expected = formulon::test_support::JsonReader("42").Parse();
  SaveAndCheck(wb.handle, FM_WORKBOOK_FORMAT_XLSX, "D5", expected);

  WorkbookGuard stream_wb;
  ASSERT_EQ(fm_workbook_create_default(&stream_wb.handle), FM_STATUS_OK);
  stream.mode = FM_HOST_FUNCTION_MODE_STREAM;
  stream.name = "HOSTSTREAM";
  ASSERT_EQ(RegisterAsync(stream_wb.handle, &stream), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_formula(stream_wb.handle, 0, 4, 3, "=HOSTSTREAM()"), FM_STATUS_OK);
  ASSERT_EQ(fm_workbook_recalc(stream_wb.handle), FM_STATUS_OK);
  ASSERT_EQ(stream.tokens.size(), 1U);
  const fm_value_t first = Number(10.0);
  const fm_value_t last = Number(20.0);
  ASSERT_EQ(fm_workbook_post_host_result_value(stream_wb.handle, stream.tokens[0], &first, 0), FM_STATUS_OK);
  ASSERT_EQ(fm_workbook_post_host_result_value(stream_wb.handle, stream.tokens[0], &last, 0), FM_STATUS_OK);
  ASSERT_EQ(fm_workbook_recalc(stream_wb.handle), FM_STATUS_OK);
  const Json latest = formulon::test_support::JsonReader("20").Parse();
  SaveAndCheck(stream_wb.handle, FM_WORKBOOK_FORMAT_XLSX, "D5", latest);
}

struct BlockingListenerState {
  std::mutex mutex;
  std::condition_variable changed;
  bool entered = false;
  bool release = false;
};

void BlockingListener(std::uint64_t, void* user_data) {
  auto* state = static_cast<BlockingListenerState*>(user_data);
  std::unique_lock<std::mutex> lock(state->mutex);
  state->entered = true;
  state->changed.notify_all();
  state->changed.wait(lock, [&] { return state->release; });
}

TEST(HostFunctionAsync, SaveIncludesAcceptedPostDuringListener) {
  AsyncState async;
  BlockingListenerState listener;
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  ASSERT_EQ(RegisterAsync(wb.handle, &async), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 4, 3, "=HOSTTEST()"), FM_STATUS_OK);
  ASSERT_EQ(fm_workbook_recalc(wb.handle), FM_STATUS_OK);
  ASSERT_EQ(async.tokens.size(), 1U);
  ASSERT_EQ(fm_workbook_set_host_result_listener(wb.handle, &BlockingListener, &listener), FM_STATUS_OK);

  fm_status_t post_status = FM_STATUS_INTERNAL_ERROR;
  const fm_value_t posted = Number(88.0);
  std::thread poster([&] { post_status = fm_workbook_post_host_result_value(wb.handle, async.tokens[0], &posted, 1); });
  bool listener_entered = false;
  {
    std::unique_lock<std::mutex> lock(listener.mutex);
    listener_entered = listener.changed.wait_for(lock, std::chrono::seconds(5), [&] { return listener.entered; });
    if (!listener_entered)
      listener.release = true;
  }
  if (!listener_entered) {
    listener.changed.notify_all();
    poster.join();
    FAIL() << "result listener did not run for an accepted post";
  }

  std::uint8_t* bytes = nullptr;
  std::size_t length = 0;
  fm_status_t save_status = FM_STATUS_INTERNAL_ERROR;
  std::string save_error;
  std::mutex save_mutex;
  std::condition_variable save_changed;
  bool save_done = false;
  std::thread saver([&] {
    save_status = fm_workbook_save(wb.handle, FM_WORKBOOK_FORMAT_XLSX, &bytes, &length);
    if (save_status != FM_STATUS_OK)
      save_error = fm_get_last_error_message();
    {
      std::lock_guard<std::mutex> lock(save_mutex);
      save_done = true;
    }
    save_changed.notify_all();
  });
  bool save_finished_before_release = false;
  {
    std::unique_lock<std::mutex> lock(save_mutex);
    save_finished_before_release = save_changed.wait_for(lock, std::chrono::seconds(20), [&] { return save_done; });
  }
  {
    std::lock_guard<std::mutex> lock(listener.mutex);
    listener.release = true;
  }
  listener.changed.notify_all();
  save_changed.notify_all();
  saver.join();
  poster.join();

  EXPECT_TRUE(save_finished_before_release);
  ASSERT_EQ(post_status, FM_STATUS_OK);
  ASSERT_EQ(save_status, FM_STATUS_OK) << save_error;
  WorkbookGuard loaded;
  ASSERT_EQ(fm_workbook_load(bytes, length, nullptr, &loaded.handle), FM_STATUS_OK);
  fm_buffer_destroy(bytes);
  ASSERT_EQ(fm_workbook_set_calc_mode(loaded.handle, FM_CALC_MODE_MANUAL), FM_STATUS_OK);
  const Json expected = formulon::test_support::JsonReader("88").Parse();
  ExpectCell(loaded.handle, "D5", expected);
}

}  // namespace
