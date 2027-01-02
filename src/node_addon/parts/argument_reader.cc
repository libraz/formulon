// Reading of the arguments of a call: the call label, `CheckedSpecReader`, the positional arguments and the patch
// fields. See `addon_common.h` for the contract.

#include <cmath>
#include <cstring>
#include <limits>

#include "node_addon/parts/addon_common.h"

namespace formulon_node {

std::string ToUtf8KeepingLoneSurrogates(const Napi::String& text) {
  const std::u16string units = text.Utf16Value();
  std::string out;
  out.reserve(units.size());
  for (size_t i = 0; i < units.size(); ++i) {
    uint32_t cp = units[i];
    if (cp >= 0xD800 && cp <= 0xDBFF && i + 1 < units.size() && units[i + 1] >= 0xDC00 && units[i + 1] <= 0xDFFF) {
      cp = 0x10000 + ((cp - 0xD800) << 10) + (units[i + 1] - 0xDC00);
      ++i;
    }
    if (cp < 0x80) {
      out.push_back(static_cast<char>(cp));
    } else if (cp < 0x800) {
      out.push_back(static_cast<char>(0xC0 | (cp >> 6)));
      out.push_back(static_cast<char>(0x80 | (cp & 0x3F)));
    } else if (cp < 0x10000) {
      out.push_back(static_cast<char>(0xE0 | (cp >> 12)));
      out.push_back(static_cast<char>(0x80 | ((cp >> 6) & 0x3F)));
      out.push_back(static_cast<char>(0x80 | (cp & 0x3F)));
    } else {
      out.push_back(static_cast<char>(0xF0 | (cp >> 18)));
      out.push_back(static_cast<char>(0x80 | ((cp >> 12) & 0x3F)));
      out.push_back(static_cast<char>(0x80 | ((cp >> 6) & 0x3F)));
      out.push_back(static_cast<char>(0x80 | (cp & 0x3F)));
    }
  }
  return out;
}

namespace {
thread_local ScopedReaderLabel::Describe g_label_describe = nullptr;
thread_local ScopedReaderLabel::Name g_label_name = nullptr;
thread_local const void* g_label_data = nullptr;
}  // namespace

ScopedReaderLabel::ScopedReaderLabel(Describe describe, Name name, const void* data) noexcept
    : previous_describe_(g_label_describe), previous_name_(g_label_name), previous_data_(g_label_data) {
  g_label_describe = describe;
  g_label_name = name;
  g_label_data = data;
}

ScopedReaderLabel::~ScopedReaderLabel() {
  g_label_describe = previous_describe_;
  g_label_name = previous_name_;
  g_label_data = previous_data_;
}

std::string CurrentCallLabel() {
  return g_label_describe != nullptr ? g_label_describe(g_label_data) : std::string();
}

std::string CurrentArgumentName(std::size_t raw_index) {
  return g_label_name != nullptr ? g_label_name(g_label_data, raw_index) : std::string();
}

namespace {
// `parent.segment`, or `parent[i]` when the segment is an element index.
std::string JoinPath(const std::string& parent, const std::string& segment) {
  if (parent.empty() || segment.empty()) {
    return parent.empty() ? segment : parent;
  }
  return segment.front() == '[' ? parent + segment : formulon::binding::field_path(parent, segment);
}

// The refusal text for `path`: `<path> <constraint>` outside a call, else the call-labelled message.
std::string LabelledMessage(const std::string& call, const std::string& path, const std::string& constraint) {
  return call.empty() ? (path.empty() ? constraint : path + " " + constraint)
                      : formulon::binding::argument_message(call, path, constraint);
}

bool EndsWithElementMark(const char* key) {
  const std::size_t length = std::strlen(key);
  return length >= 2 && std::strcmp(key + length - 2, "[]") == 0;
}
}  // namespace

// FORMULON-ALLOW: N-API uses JavaScript exceptions for argument validation.
void CheckedSpecReader::ObservePending() {
  if (!failed_ && env_.IsExceptionPending()) {
    failed_ = true;
  }
}

void CheckedSpecReader::Enter(const Napi::Value& owner) {
  prefix_.clear();
  element_ = false;
  for (const auto& entry : paths_) {
    if (entry.first.StrictEquals(owner)) {
      prefix_ = entry.second;
      return;
    }
  }
}

std::string CheckedSpecReader::PathOf(const char* key) const {
  return element_ || EndsWithElementMark(key) ? prefix_ : JoinPath(prefix_, key);
}

void CheckedSpecReader::Register(const Napi::Value& value, const char* key) {
  paths_.emplace_back(value, PathOf(key));
}

template <typename ErrorType>
void CheckedSpecReader::ReportFailure(const char* key, const std::string& constraint) {
  if (failed_ || env_.IsExceptionPending()) {
    failed_ = true;
    return;
  }
  const std::string call = CurrentCallLabel();
  const std::string path = formulon::binding::record_path(call, PathOf(key));
  ErrorType::New(env_, LabelledMessage(call, path, constraint)).ThrowAsJavaScriptException();
  failed_ = true;
}

void CheckedSpecReader::FailType(const char* key, const char* expected) {
  ReportFailure<Napi::TypeError>(key, std::string("must be ") + expected);
}

void CheckedSpecReader::FailNull(const char* key) {
  ReportFailure<Napi::TypeError>(key, "must not be null");
}

void CheckedSpecReader::FailRequired(const char* key) {
  ReportFailure<Napi::TypeError>(key, "is required");
}

void CheckedSpecReader::FailInvalid(const Napi::Object& owner, const char* key, const char* constraint,
                                    const std::string& context) {
  if (failed_ || env_.IsExceptionPending()) {
    failed_ = true;
    return;
  }
  Enter(owner);
  const std::string call = CurrentCallLabel();
  const std::string path = formulon::binding::record_path(call, PathOf(key));
  ThrowBindingStatus(env_, FM_STATUS_INVALID_ARGUMENT, LabelledMessage(call, path, constraint), context);
  failed_ = true;
}

void CheckedSpecReader::ReportNegative(const char* key) {
  if (failed_ || env_.IsExceptionPending()) {
    failed_ = true;
    return;
  }
  const std::string call = CurrentCallLabel();
  const std::string path = formulon::binding::record_path(call, PathOf(key));
  ThrowBindingStatus(env_, FM_STATUS_INVALID_ARGUMENT,
                     call.empty() ? path + " must not be negative"
                                  : formulon::binding::argument_message(call, path, "must not be negative"));
  failed_ = true;
}

void CheckedSpecReader::ReportNegativePosition(const char* key, double number) {
  if (failed_ || env_.IsExceptionPending()) {
    failed_ = true;
    return;
  }
  const std::string call = CurrentCallLabel();
  const std::string path = formulon::binding::record_path(call, PathOf(key));
  const long long shown = number > -9.0e18 ? static_cast<long long>(number) : -9000000000000000000LL;
  ThrowBindingStatus(env_, FM_STATUS_INDEX_OUT_OF_RANGE,
                     LabelledMessage(call, path, std::to_string(shown) + " is out of range"),
                     path + "=" + std::to_string(shown));
  failed_ = true;
}

void ThrowArgumentTypeError(Napi::Env env, const std::string& path, const std::string& constraint) {
  if (env.IsExceptionPending()) {
    return;
  }
  const std::string call = CurrentCallLabel();
  const std::string where = path.empty() ? std::string(formulon::binding::record_param(call)) : path;
  Napi::TypeError::New(env, LabelledMessage(call, where, constraint)).ThrowAsJavaScriptException();
}

void ThrowIntegerRefusal(Napi::Env env, const std::string& call, const std::string& path, double number,
                         double min_value) {
  if (env.IsExceptionPending()) {
    return;
  }
  const auto message = [&](const char* constraint) { return LabelledMessage(call, path, constraint); };
  if (!std::isfinite(number) || std::trunc(number) != number) {
    Napi::RangeError::New(env, message("must be an integer")).ThrowAsJavaScriptException();
  } else if (number < 0.0 && min_value >= 0.0) {
    ThrowBindingStatus(env, FM_STATUS_INVALID_ARGUMENT, message("must not be negative"));
  } else {
    Napi::RangeError::New(env, message("is too large")).ThrowAsJavaScriptException();
  }
}

void ThrowPositionalTypeError(Napi::Env env, std::size_t raw_index, const std::string& constraint) {
  if (env.IsExceptionPending()) {
    return;
  }
  Napi::TypeError::New(
      env, formulon::binding::argument_message(CurrentCallLabel(), CurrentArgumentName(raw_index), constraint))
      .ThrowAsJavaScriptException();
}

void ThrowPositionalIntegerRefusal(Napi::Env env, std::size_t raw_index, double number, double min_value) {
  ThrowIntegerRefusal(env, CurrentCallLabel(), CurrentArgumentName(raw_index), number, min_value);
}

void CheckedSpecReader::FailInteger(const char* key, double number, double min_value) {
  if (!std::isfinite(number) || std::trunc(number) != number) {
    ReportFailure<Napi::RangeError>(key, "must be an integer");
  } else if (number < 0.0 && min_value >= 0.0) {
    ReportNegative(key);
  } else {
    ReportFailure<Napi::RangeError>(key, "is too large");
  }
}

const char* CheckedSpecReader::KeepString(std::string text) {
  kept_strings_.push_back(std::move(text));
  return kept_strings_.back().c_str();
}

const char* CheckedSpecReader::OptionalCString(const Napi::Object& owner, const char* key) {
  std::string text;
  return String(owner, key, &text) ? KeepString(std::move(text)) : nullptr;
}

const fm_color_transform_t* CheckedSpecReader::KeepTransforms(std::vector<fm_color_transform_t> items) {
  kept_transforms_.push_back(std::move(items));
  return kept_transforms_.back().empty() ? nullptr : kept_transforms_.back().data();
}

bool CheckedSpecReader::ReadOptional(const Napi::Object& owner, const char* key, Napi::Value* out, bool* present) {
  if (present != nullptr) {
    *present = false;
  }
  if (!ok()) {
    return false;
  }
  Enter(owner);
  const bool has_property = owner.Has(key);
  ObservePending();
  if (!ok() || !has_property) {
    return false;
  }
  *out = owner.Get(key);
  ObservePending();
  if (!ok() || out->IsUndefined() || out->IsNull()) {
    return false;
  }
  if (present != nullptr) {
    *present = true;
  }
  return true;
}

bool CheckedSpecReader::Value(const Napi::Value& value, const char* key, Napi::Value* out) {
  if (!ok() || IsNullish(value)) {
    return false;
  }
  *out = value;
  ObservePending();
  if (!ok()) {
    return false;
  }
  (void)key;
  return true;
}

bool CheckedSpecReader::ArrayElement(const Napi::Array& owner, uint32_t index, Napi::Value* out) {
  if (!ok()) {
    return false;
  }
  *out = owner.Get(index);
  ObservePending();
  if (!ok()) {
    return false;
  }
  Enter(owner);
  prefix_ = JoinPath(prefix_, "[" + std::to_string(index) + "]");
  element_ = true;
  if (!Value(*out, "array element", out)) {
    if (ok()) {
      FailNull("array element");
    }
    return false;
  }
  return true;
}

bool CheckedSpecReader::ReadNumber(const Napi::Object& owner, const char* key, double* out, bool* present) {
  Napi::Value value;
  if (!ReadOptional(owner, key, &value, present)) {
    return ok();
  }
  return ReadNumber(value, key, out);
}

bool CheckedSpecReader::ReadNumber(const Napi::Value& value, const char* key, double* out) {
  Napi::Value present;
  if (!Value(value, key, &present)) {
    return ok();
  }
  if (!present.IsNumber()) {
    FailType(key, "a number");
    return false;
  }
  *out = present.As<Napi::Number>().DoubleValue();
  ObservePending();
  return ok();
}

bool CheckedSpecReader::ReadInteger(const Napi::Object& owner, const char* key, double* out, double min_value,
                                    double max_value, bool* present) {
  Napi::Value value;
  if (!ReadOptional(owner, key, &value, present)) {
    return ok();
  }
  return ReadInteger(value, key, out, min_value, max_value);
}

bool CheckedSpecReader::ReadInteger(const Napi::Value& value, const char* key, double* out, double min_value,
                                    double max_value) {
  if (!ReadNumber(value, key, out)) {
    return false;
  }
  if (!std::isfinite(*out) || std::trunc(*out) != *out || *out < min_value || *out > max_value) {
    FailInteger(key, *out, min_value);
    return false;
  }
  return true;
}

bool CheckedSpecReader::String(const Napi::Object& owner, const char* key, std::string* out) {
  Napi::Value value;
  if (!ReadOptional(owner, key, &value)) {
    out->clear();
    return false;
  }
  return String(value, key, out);
}

bool CheckedSpecReader::String(const Napi::Value& value, const char* key, std::string* out) {
  Napi::Value present;
  if (!Value(value, key, &present)) {
    out->clear();
    return false;
  }
  // Same acceptance as the WASM surface: a string, never a coerced value or a byte buffer.
  if (present.IsString()) {
    *out = ToUtf8KeepingLoneSurrogates(present.As<Napi::String>());
  } else {
    out->clear();
    FailType(key, "a string");
    return false;
  }
  ObservePending();
  return ok();
}

bool CheckedSpecReader::Object(const Napi::Object& owner, const char* key, Napi::Object* out) {
  Napi::Value value;
  if (!ReadOptional(owner, key, &value)) {
    return false;
  }
  return Object(value, key, out);
}

bool CheckedSpecReader::Object(const Napi::Value& value, const char* key, Napi::Object* out) {
  Napi::Value present;
  if (!Value(value, key, &present)) {
    return false;
  }
  if (!IsRecord(present)) {
    FailType(key, "an object");
    return false;
  }
  *out = present.As<Napi::Object>();
  ObservePending();
  Register(*out, key);
  return ok();
}

bool CheckedSpecReader::Array(const Napi::Object& owner, const char* key, Napi::Array* out) {
  Napi::Value value;
  if (!ReadOptional(owner, key, &value)) {
    return false;
  }
  return Array(value, key, out);
}

bool CheckedSpecReader::Array(const Napi::Value& value, const char* key, Napi::Array* out) {
  Napi::Value present;
  if (!Value(value, key, &present)) {
    return false;
  }
  if (!present.IsArray()) {
    FailType(key, "an array");
    return false;
  }
  *out = present.As<Napi::Array>();
  ObservePending();
  Register(*out, key);
  return ok();
}

bool CheckedSpecReader::Bool(const Napi::Object& owner, const char* key, bool dflt, bool* present) {
  Napi::Value value;
  if (!ReadOptional(owner, key, &value, present)) {
    return dflt;
  }
  return Bool(value, key, dflt);
}

bool CheckedSpecReader::Bool(const Napi::Value& value, const char* key, bool dflt) {
  Napi::Value present;
  if (!Value(value, key, &present)) {
    return dflt;
  }
  if (!present.IsBoolean()) {
    FailType(key, "a boolean");
    return dflt;
  }
  const bool result = present.As<Napi::Boolean>().Value();
  ObservePending();
  return result;
}

int32_t CheckedSpecReader::Tristate(const Napi::Object& owner, const char* key) {
  Napi::Value value;
  if (!ReadOptional(owner, key, &value)) {
    return FM_TRISTATE_DEFAULT;
  }
  return Tristate(value, key);
}

int32_t CheckedSpecReader::Tristate(const Napi::Value& value, const char* key) {
  if (IsNullish(value)) {
    return FM_TRISTATE_DEFAULT;
  }
  return TristateOf(Bool(value, key, false));
}

double CheckedSpecReader::Double(const Napi::Object& owner, const char* key, double dflt, bool* present) {
  double value = dflt;
  if (!ReadNumber(owner, key, &value, present)) {
    return dflt;
  }
  return value;
}

double CheckedSpecReader::Double(const Napi::Value& value, const char* key, double dflt) {
  double result = dflt;
  if (!ReadNumber(value, key, &result)) {
    return dflt;
  }
  return result;
}

template <typename T>
T CheckedSpecReader::ReadIntegral(const Napi::Object& owner, const char* key, T dflt, bool* present) {
  double value = static_cast<double>(dflt);
  if (!ReadInteger(owner, key, &value, static_cast<double>(std::numeric_limits<T>::min()),
                   static_cast<double>(std::numeric_limits<T>::max()), present)) {
    return dflt;
  }
  return static_cast<T>(value);
}

template <typename T>
T CheckedSpecReader::ReadIntegral(const Napi::Value& value, const char* key, T dflt) {
  double result = static_cast<double>(dflt);
  if (!ReadInteger(value, key, &result, static_cast<double>(std::numeric_limits<T>::min()),
                   static_cast<double>(std::numeric_limits<T>::max()))) {
    return dflt;
  }
  return static_cast<T>(result);
}

uint8_t CheckedSpecReader::U8(const Napi::Object& owner, const char* key, uint8_t dflt, bool* present) {
  return ReadIntegral<uint8_t>(owner, key, dflt, present);
}

uint16_t CheckedSpecReader::U16(const Napi::Object& owner, const char* key, uint16_t dflt, bool* present) {
  return ReadIntegral<uint16_t>(owner, key, dflt, present);
}

uint32_t CheckedSpecReader::U32(const Napi::Object& owner, const char* key, uint32_t dflt, bool* present) {
  return ReadIntegral<uint32_t>(owner, key, dflt, present);
}

uint32_t CheckedSpecReader::U32(const Napi::Value& value, const char* key, uint32_t dflt) {
  return ReadIntegral<uint32_t>(value, key, dflt);
}

uint32_t CheckedSpecReader::Position(const Napi::Object& owner, const char* key, uint32_t dflt, bool* present) {
  Napi::Value value;
  return ReadOptional(owner, key, &value, present) ? Position(value, key, dflt) : dflt;
}

uint32_t CheckedSpecReader::Position(const Napi::Value& value, const char* key, uint32_t dflt) {
  if (ok() && value.IsNumber()) {
    const double number = value.As<Napi::Number>().DoubleValue();
    if (std::isfinite(number) && std::trunc(number) == number && number < 0.0) {
      ReportNegativePosition(key, number);
      return dflt;
    }
  }
  return U32(value, key, dflt);
}

int32_t CheckedSpecReader::I32(const Napi::Object& owner, const char* key, int32_t dflt, bool* present) {
  return ReadIntegral<int32_t>(owner, key, dflt, present);
}

int32_t CheckedSpecReader::I32(const Napi::Value& value, const char* key, int32_t dflt) {
  return ReadIntegral<int32_t>(value, key, dflt);
}

bool CheckedSpecReader::RequiredObject(const Napi::Object& owner, const char* key, Napi::Object* out) {
  if (Object(owner, key, out)) {
    return true;
  }
  if (ok()) {
    FailRequired(key);
  }
  return false;
}

bool CheckedSpecReader::RequiredArray(const Napi::Object& owner, const char* key, Napi::Array* out) {
  if (Array(owner, key, out)) {
    return true;
  }
  if (ok()) {
    FailRequired(key);
  }
  return false;
}

bool CheckedSpecReader::RequiredArray(const Napi::Value& value, const char* key, Napi::Array* out) {
  if (Array(value, key, out)) {
    return true;
  }
  if (ok()) {
    FailRequired(key);
  }
  return false;
}

std::string CheckedSpecReader::RequiredString(const Napi::Object& owner, const char* key) {
  const Napi::Value value = Get(owner, key);
  if (!ok()) {
    return std::string();
  }
  if (IsNullish(value)) {
    FailRequired(key);
    return std::string();
  }
  if (!value.IsString()) {
    FailType(key, "a string");
    return std::string();
  }
  std::string out;
  (void)String(value, key, &out);
  return out;
}

Napi::Value CheckedSpecReader::Get(const Napi::Object& owner, const char* key) {
  if (!ok()) {
    return env_.Undefined();
  }
  Enter(owner);
  const Napi::Value value = owner.Get(key);
  ObservePending();
  return ok() ? value : env_.Undefined();
}

template <typename T, typename Read>
T CheckedSpecReader::ReadRequired(const Napi::Object& owner, const char* key, Read read) {
  Napi::Value value;
  if (!ReadOptional(owner, key, &value)) {
    if (ok()) {
      ReportFailure<Napi::TypeError>(key, "is required");
    }
    return T{};
  }
  return read(value, key, T{});
}

uint32_t CheckedSpecReader::RequiredU32(const Napi::Object& owner, const char* key) {
  return ReadRequired<uint32_t>(
      owner, key, [this](const Napi::Value& v, const char* k, uint32_t d) { return ReadIntegral<uint32_t>(v, k, d); });
}

uint32_t CheckedSpecReader::RequiredPosition(const Napi::Object& owner, const char* key) {
  return ReadRequired<uint32_t>(owner, key,
                                [this](const Napi::Value& v, const char* k, uint32_t d) { return Position(v, k, d); });
}

int32_t CheckedSpecReader::RequiredI32(const Napi::Object& owner, const char* key) {
  return ReadRequired<int32_t>(
      owner, key, [this](const Napi::Value& v, const char* k, int32_t d) { return ReadIntegral<int32_t>(v, k, d); });
}

uint16_t CheckedSpecReader::RequiredU16(const Napi::Object& owner, const char* key) {
  return ReadRequired<uint16_t>(
      owner, key, [this](const Napi::Value& v, const char* k, uint16_t d) { return ReadIntegral<uint16_t>(v, k, d); });
}

int64_t CheckedSpecReader::RequiredI64(const Napi::Object& owner, const char* key) {
  return ReadRequired<int64_t>(owner, key,
                               [this](const Napi::Value& v, const char* k, int64_t d) { return I64(v, k, d); });
}

double CheckedSpecReader::RequiredDouble(const Napi::Object& owner, const char* key) {
  return ReadRequired<double>(owner, key,
                              [this](const Napi::Value& v, const char* k, double d) { return Double(v, k, d); });
}

double CheckedSpecReader::RequiredDouble(const Napi::Value& value, const char* key) {
  Napi::Value present;
  if (!Value(value, key, &present)) {
    if (ok()) {
      ReportFailure<Napi::TypeError>(key, "is required");
    }
    return 0.0;
  }
  return Double(present, key, 0.0);
}

bool CheckedSpecReader::RequiredBool(const Napi::Object& owner, const char* key) {
  return ReadRequired<bool>(owner, key, [this](const Napi::Value& v, const char* k, bool d) { return Bool(v, k, d); });
}

int64_t CheckedSpecReader::NarrowI64(double number, const char* key, int64_t dflt) {
  if (!std::isfinite(number) || std::trunc(number) != number || number < -0x1p63 || number >= 0x1p63) {
    FailInteger(key, number, -0x1p63);
    return dflt;
  }
  if (number == -0x1p63) {
    return std::numeric_limits<int64_t>::min();
  }
  return static_cast<int64_t>(number);
}

int64_t CheckedSpecReader::I64(const Napi::Object& owner, const char* key, int64_t dflt, bool* present) {
  double value = static_cast<double>(dflt);
  if (!ReadNumber(owner, key, &value, present)) {
    return dflt;
  }
  return NarrowI64(value, key, dflt);
}

int64_t CheckedSpecReader::I64(const Napi::Value& value, const char* key, int64_t dflt) {
  Napi::Value present;
  if (!Value(value, key, &present)) {
    return dflt;
  }
  if (!present.IsNumber()) {
    FailType(key, "a number");
    return dflt;
  }
  const double number = present.As<Napi::Number>().DoubleValue();
  ObservePending();
  if (!ok()) {
    return dflt;
  }
  return NarrowI64(number, key, dflt);
}

double NumberValue(const Napi::Value& value, double dflt) {
  return value.IsNumber() ? value.As<Napi::Number>().DoubleValue() : dflt;
}

double NumberArg(const Napi::CallbackInfo& info, size_t idx, double dflt) {
  return NumberValue(info[idx], dflt);
}

std::string StringArg(const Napi::CallbackInfo& info, size_t idx) {
  const Napi::Value value = info[idx];
  return value.IsString() ? ToUtf8KeepingLoneSurrogates(value.As<Napi::String>()) : std::string();
}

bool ObjectArg(const Napi::CallbackInfo& info, size_t idx, Napi::Object* out) {
  const Napi::Value value = info[idx];
  if (!IsRecord(value)) {
    return false;
  }
  *out = value.As<Napi::Object>();
  return true;
}

bool ArrayArg(const Napi::CallbackInfo& info, size_t idx, Napi::Array* out) {
  const Napi::Value value = info[idx];
  if (!value.IsArray()) {
    return false;
  }
  *out = value.As<Napi::Array>();
  return true;
}

bool FunctionArg(const Napi::CallbackInfo& info, size_t idx, Napi::Function* out) {
  const Napi::Value value = info[idx];
  if (!value.IsFunction()) {
    return false;
  }
  *out = value.As<Napi::Function>();
  return true;
}

bool BytesArg(const Napi::CallbackInfo& info, size_t idx, Napi::Uint8Array* out) {
  const Napi::Value value = info[idx];
  if (!value.IsTypedArray() || value.As<Napi::TypedArray>().TypedArrayType() != napi_uint8_array) {
    return false;
  }
  *out = value.As<Napi::Uint8Array>();
  return true;
}

PatchKey ClassifyPatchKey(CheckedSpecReader& reader, const Napi::Value& value, const char* key, bool nullable) {
  if (!reader.ok() || value.IsUndefined()) {
    return PatchKey::kKeep;
  }
  if (value.IsNull()) {
    if (nullable) {
      return PatchKey::kClear;
    }
    reader.FailNull(key);
    return PatchKey::kKeep;
  }
  return PatchKey::kSet;
}

namespace {

template <typename Read>
fm_patch_op_t PatchField(CheckedSpecReader& reader, const Napi::Object& spec, const char* key, bool nullable,
                         Read&& read) {
  const Napi::Value value = reader.Get(spec, key);
  const PatchKey state = ClassifyPatchKey(reader, value, key, nullable);
  if (state == PatchKey::kSet) {
    read(value);
  }
  return static_cast<fm_patch_op_t>(state);
}

}  // namespace

fm_patch_op_t PatchBool(CheckedSpecReader& reader, const Napi::Object& spec, const char* key, int32_t* out) {
  return PatchField(reader, spec, key, false, [&](const Napi::Value& v) { *out = reader.Flag(v, key, false); });
}

fm_patch_op_t PatchI32(CheckedSpecReader& reader, const Napi::Object& spec, const char* key, int32_t* out) {
  return PatchField(reader, spec, key, false, [&](const Napi::Value& v) { *out = reader.I32(v, key, 0); });
}

fm_patch_op_t PatchU32(CheckedSpecReader& reader, const Napi::Object& spec, const char* key, uint32_t* out) {
  return PatchField(reader, spec, key, false, [&](const Napi::Value& v) { *out = reader.U32(v, key, 0U); });
}

fm_patch_op_t PatchI64(CheckedSpecReader& reader, const Napi::Object& spec, const char* key, int64_t* out) {
  return PatchField(reader, spec, key, false, [&](const Napi::Value& v) { *out = reader.I64(v, key, 0); });
}

fm_patch_op_t PatchColor(CheckedSpecReader& reader, const Napi::Object& spec, const char* key, bool nullable,
                         fm_color_t* out) {
  return PatchField(reader, spec, key, nullable, [&](const Napi::Value& v) { *out = ReadColorSpec(reader, v, key); });
}

fm_patch_op_t PatchNullableDouble(CheckedSpecReader& reader, const Napi::Object& spec, const char* key, double* out) {
  return PatchField(reader, spec, key, true, [&](const Napi::Value& v) { *out = reader.Double(v, key, 0.0); });
}

fm_patch_op_t PatchNullableBool(CheckedSpecReader& reader, const Napi::Object& spec, const char* key, int32_t* out) {
  return PatchField(reader, spec, key, true, [&](const Napi::Value& v) { *out = reader.Flag(v, key, false); });
}

fm_patch_op_t PatchNullableI32(CheckedSpecReader& reader, const Napi::Object& spec, const char* key, int32_t* out) {
  return PatchField(reader, spec, key, true, [&](const Napi::Value& v) { *out = reader.I32(v, key, 0); });
}

fm_patch_op_t PatchNullableU32(CheckedSpecReader& reader, const Napi::Object& spec, const char* key, uint32_t* out) {
  return PatchField(reader, spec, key, true, [&](const Napi::Value& v) { *out = reader.U32(v, key, 0U); });
}

fm_patch_op_t PatchNullablePosition(CheckedSpecReader& reader, const Napi::Object& spec, const char* key,
                                    uint32_t* out) {
  return PatchField(reader, spec, key, true, [&](const Napi::Value& v) { *out = reader.Position(v, key, 0U); });
}

fm_patch_op_t PatchDouble(CheckedSpecReader& reader, const Napi::Object& spec, const char* key, double* out) {
  return PatchField(reader, spec, key, false, [&](const Napi::Value& v) { *out = reader.Double(v, key, 0.0); });
}

fm_patch_op_t PatchString(CheckedSpecReader& reader, const Napi::Object& spec, const char* key, bool nullable,
                          std::string* store, const char** out) {
  return PatchField(reader, spec, key, nullable, [&](const Napi::Value& v) {
    if (reader.String(v, key, store)) {
      *out = store->c_str();
    }
  });
}

bool PatchRects(CheckedSpecReader& reader, const Napi::Object& spec, const char* key,
                std::vector<fm_cell_rect_t>* out) {
  const Napi::Value value = reader.Get(spec, key);
  return ClassifyPatchKey(reader, value, key, false) == PatchKey::kSet && ReadCellRects(reader, value, key, out);
}

bool PatchObject(CheckedSpecReader& reader, const Napi::Object& spec, const char* key, Napi::Object* out) {
  return ClassifyPatchKey(reader, reader.Get(spec, key), key, false) == PatchKey::kSet && reader.Object(spec, key, out);
}

bool PatchArray(CheckedSpecReader& reader, const Napi::Object& spec, const char* key, Napi::Array* out) {
  return ClassifyPatchKey(reader, reader.Get(spec, key), key, false) == PatchKey::kSet && reader.Array(spec, key, out);
}

void BuildDataFieldSpec(CheckedSpecReader& reader, const Napi::Object& spec, fm_pivot_data_field_t& out) {
  // An omitted `name` passes NULL through rather than the coerced literal
  // string "undefined" `.ToString()` would otherwise produce, so the C ABI
  // derives the data field's name from the workbook profile.
  out.name = reader.OptionalCString(spec, "name");
  out.number_format = reader.OptionalCString(spec, "numberFormat");
  out.field_index = reader.RequiredU32(spec, "fieldIndex");
  out.aggregation = static_cast<fm_pivot_aggregation_t>(reader.I32(spec, "aggregation", FM_PIVOT_AGGREGATION_SUM));
  out.show_as = static_cast<fm_pivot_show_values_as_t>(reader.I32(spec, "showAs", 0));
  bool base_field_present = false;
  out.show_as_base_field = reader.U32(spec, "showAsBaseField", 0U, &base_field_present);
  out.has_show_as_base_field = base_field_present ? 1 : 0;
  bool base_item_present = false;
  out.show_as_base_item = reader.U32(spec, "showAsBaseItem", 0U, &base_item_present);
  out.has_show_as_base_item = base_item_present ? 1 : 0;
}

// Reads a `{ firstRow, lastRow, firstCol, lastCol }` range object.
bool ReadCellRect(CheckedSpecReader& reader, const Napi::Object& range, fm_cell_rect_t* out) {
  out->first_row = reader.RequiredU32(range, "firstRow");
  out->first_col = reader.RequiredU32(range, "firstCol");
  out->last_row = reader.RequiredU32(range, "lastRow");
  out->last_col = reader.RequiredU32(range, "lastCol");
  return reader.ok();
}

bool ReadCellRectArg(CheckedSpecReader& reader, const Napi::CallbackInfo& info, size_t idx, fm_cell_rect_t* out) {
  Napi::Object object;
  if (!ObjectArg(info, idx, &object)) {
    ThrowPositionalTypeError(info.Env(), idx, IsNullish(info[idx]) ? "is required" : "must be an object");
    return false;
  }
  const std::string name = CurrentArgumentName(idx);
  const Napi::Value value = object;
  return reader.Object(value, name.c_str(), &object) && ReadCellRect(reader, object, out);
}

bool ReadRequiredCellRect(CheckedSpecReader& reader, const Napi::Value& value, const char* name, fm_cell_rect_t* out) {
  *out = fm_cell_rect_t{};
  Napi::Object object;
  if (!reader.Object(value, name, &object)) {
    if (reader.ok()) {
      reader.FailRequired(name);
    }
    return false;
  }
  return ReadCellRect(reader, object, out);
}

bool ReadCellRects(CheckedSpecReader& reader, const Napi::Value& value, const char* key,
                   std::vector<fm_cell_rect_t>* out) {
  out->clear();
  Napi::Array array;
  if (!reader.Array(value, key, &array)) {
    return reader.ok();
  }
  const uint32_t n = array.Length();
  out->reserve(n);
  for (uint32_t i = 0; i < n && reader.ok(); ++i) {
    Napi::Value element;
    Napi::Object object;
    fm_cell_rect_t range{};
    if (reader.ArrayElement(array, i, &element) && reader.Object(element, key, &object) &&
        ReadCellRect(reader, object, &range)) {
      out->push_back(range);
    }
  }
  return reader.ok();
}

namespace {

fm_color_t ColorSpecFields(CheckedSpecReader& reader, const Napi::Object& v) {
  fm_color_t spec{};
  spec.kind = reader.RequiredI32(v, "kind");
  spec.argb = reader.U32(v, "argb", 0U);
  spec.theme = reader.U32(v, "theme", 0U);
  spec.tint = reader.Double(v, "tint", 0.0);
  spec.indexed = reader.U32(v, "indexed", 0U);
  return spec;
}

}  // namespace

fm_color_t PullColorSpec(CheckedSpecReader& reader, const Napi::Object& owner, const char* key) {
  Napi::Object v;
  return reader.Object(owner, key, &v) ? ColorSpecFields(reader, v) : fm_color_t{};
}

fm_color_t ReadColorSpec(CheckedSpecReader& reader, const Napi::Value& value, const char* key) {
  Napi::Object v;
  return reader.Object(value, key, &v) ? ColorSpecFields(reader, v) : fm_color_t{};
}

}  // namespace formulon_node
