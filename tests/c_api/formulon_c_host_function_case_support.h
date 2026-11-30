#pragma once

#include <cstdint>
#include <string>

#include "c_api/formulon_c.h"
#include "gtest/gtest.h"
#include "support/json_cases.h"
#include "value.h"

namespace formulon::test_support::host_function_case_support {

using formulon::test_support::Json;
using ErrorOrdinalFn = std::int32_t (*)(const std::string&);

inline bool LoadCases(Json* out) {
  return formulon::test_support::LoadRepoJson(__FILE__, "tests/c_api/", "tools/api/host_function_cases.json", out);
}

inline bool HasC(const Json& row) {
  const Json* only = row.Find("only");
  if (only == nullptr)
    return true;
  for (const Json& surface : only->items) {
    if (surface.kind == Json::Kind::kString && surface.text == "c")
      return true;
  }
  return false;
}

inline std::int32_t ErrorOrdinal(const std::string& name) {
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

inline fm_value_t Number(double number) {
  fm_value_t value{};
  value.kind = FM_VALUE_KIND_NUMBER;
  value.u.number = number;
  return value;
}

inline fm_value_t ValueFromJson(const Json& json, std::string* backing, ErrorOrdinalFn error_ordinal, const char* file,
                                int line) {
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
    *backing = json.text;
    value.kind = FM_VALUE_KIND_TEXT;
    value.u.text = backing->c_str();
  } else if (json.kind == Json::Kind::kObject && json.Find("error") != nullptr) {
    value.kind = FM_VALUE_KIND_ERROR;
    value.u.error_code = error_ordinal(json.At("error").text);
  } else if (json.kind == Json::Kind::kObject && json.Find("utf8") != nullptr) {
    const Json& bytes = json.At("utf8");
    backing->reserve(bytes.items.size());
    for (const Json& byte : bytes.items)
      backing->push_back(static_cast<char>(static_cast<unsigned char>(byte.number)));
    value.kind = FM_VALUE_KIND_TEXT;
    value.u.text = backing->c_str();
  } else {
    ADD_FAILURE_AT(file, line) << "unrecognised value shape in the case table";
    value.kind = FM_VALUE_KIND_BLANK;
  }
  return value;
}

}  // namespace formulon::test_support::host_function_case_support
