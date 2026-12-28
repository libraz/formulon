// C ABI tests for host-function behavior the shared case table cannot express: result setters,
// failure logging, argument accessors, registry reads and user-data lifetime.

#include <cstddef>
#include <cstdint>
#include <limits>
#include <memory>
#include <string>
#include <utility>
#include <vector>

#include "c_api/formulon_c.h"
#include "formulon_c_host_function_case_support.h"
#include "formulon_c_host_function_registration.h"
#include "formulon_c_out_index.h"
#include "formulon_c_test_helpers.h"
#include "gtest/gtest.h"
#include "support/json_cases.h"
#include "value.h"

namespace {

using formulon::test_support::Json;
using formulon::test_support::host_function_case_support::AddFunction;
using formulon::test_support::host_function_case_support::Number;
using formulon::test_support::host_function_case_support::ReturnOne;

constexpr char kLoneSurrogateUtf8[] = {static_cast<char>(0xED), static_cast<char>(0xA0), static_cast<char>(0x80), '\0'};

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
      const char* invalid = kLoneSurrogateUtf8;
      value.kind = FM_VALUE_KIND_TEXT;
      value.u.text = invalid;
      state->status = fm_host_call_set_result_value(call, &value);
      break;
    }
    case SetterProbe::kInvalidUtf8ArrayElement: {
      const char* invalid = kLoneSurrogateUtf8;
      value.kind = FM_VALUE_KIND_TEXT;
      value.u.text = invalid;
      state->status = fm_host_call_set_result_array(call, 1, 1, &value);
      break;
    }
    case SetterProbe::kInvalidUtf8Message: {
      const char* invalid = kLoneSurrogateUtf8;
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

void RunFailedSetterCase(SetterProbe probe, fm_status_t expected_status, int caller_line,
                         bool* setup_completed = nullptr) {
  const ::testing::ScopedTrace trace(__FILE__, caller_line, "failed setter case");
  if (setup_completed != nullptr) {
    *setup_completed = false;
  }
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  SetterProbeState state{probe};
  ASSERT_EQ(AddFunction(wb.handle, "HOSTTEST", &ProbeSetter, &state), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 4, 3, "=HOSTTEST()"), FM_STATUS_OK);
  ASSERT_EQ(fm_workbook_recalc(wb.handle), FM_STATUS_OK) << fm_get_last_error_message();
  if (setup_completed != nullptr) {
    *setup_completed = true;
  }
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
      {SetterProbe::kNullText, FM_STATUS_BINDING_NULL_POINTER},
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
    bool setup_completed = false;
    RunFailedSetterCase(probe, expected_status, __LINE__, &setup_completed);
    if (!setup_completed) {
      return;
    }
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
  EXPECT_EQ(value.u.number, 2.0);
}

TEST(HostFunction, ResultTextRejectsMalformedUtf8) {
  RunFailedSetterCase(SetterProbe::kInvalidUtf8Result, FM_STATUS_BINDING_UTF8ENCODING_ERROR, __LINE__);
}

TEST(HostFunction, ArrayElementRejectsMalformedUtf8) {
  RunFailedSetterCase(SetterProbe::kInvalidUtf8ArrayElement, FM_STATUS_BINDING_UTF8ENCODING_ERROR, __LINE__);
}

TEST(HostFunction, ErrorMessageRejectsMalformedUtf8) {
  RunFailedSetterCase(SetterProbe::kInvalidUtf8Message, FM_STATUS_BINDING_UTF8ENCODING_ERROR, __LINE__);
}

TEST(HostFunction, RegistrationRejectsMalformedUtf8Name) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  const char* invalid = kLoneSurrogateUtf8;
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
      EXPECT_EQ(entry.At("count").number, 2.0) << record;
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
  for (const auto& [actual, expected] : state.observed) {
    EXPECT_EQ(actual, expected);
  }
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
  const char* invalid = kLoneSurrogateUtf8;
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
  const char* invalid = kLoneSurrogateUtf8;
  struct Variant {
    const char* description;
    const char* second_name;
    const char* second_description;
    const char* context;
  };
  for (const Variant& variant : {Variant{invalid, "second", nullptr, "field=spec.description"},
                                 Variant{nullptr, invalid, nullptr, "field=spec.params[1].name"},
                                 Variant{nullptr, "second", invalid, "field=spec.params[1].description"}}) {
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
  const char* invalid = kLoneSurrogateUtf8;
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
  EXPECT_EQ(fm_workbook_add_host_function(wb.handle, &spec, &returned_name), FM_STATUS_BINDING_NULL_POINTER);
  EXPECT_STREQ(fm_get_last_error_message(), "spec.params[1].name must not be NULL");
  EXPECT_EQ(returned_name, nullptr);
}

TEST(HostFunction, RegistryLookupRefusesEmptyAndMalformedNames) {
  const char* invalid = kLoneSurrogateUtf8;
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
  for (const auto& [actual, expected] : state.observed) {
    EXPECT_EQ(actual, expected);
  }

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
  for (std::uint32_t row = 0; row < 3U; ++row) {
    ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, row, 0, 1.0 + row), FM_STATUS_OK);
  }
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
