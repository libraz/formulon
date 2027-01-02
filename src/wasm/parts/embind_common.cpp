//
// Out-of-line implementation of the shared embind helpers declared in
// `parts/embind_common.h` that touch caller-controlled JavaScript: the
// failure builders record the thread-local diagnostic surface that follows
// every C-ABI call for the pre-js wrapper to throw, and the field readers
// pull caller-supplied JS records apart. Every `EM_JS` trampoline lives here.
// Record projections are in `embind_translate.cpp`, patch readers in
// `embind_patch.cpp`.

#include "wasm/parts/embind_common.h"

#include <emscripten/bind.h>
#include <emscripten/em_js.h>
#include <emscripten/val.h>

#include <cmath>
#include <cstddef>
#include <cstdint>
#include <cstring>
#include <initializer_list>
#include <limits>
#include <string>
#include <string_view>
#include <vector>

#include "c_api/binding_message.h"
#include "c_api/formulon_c.h"
#include "utils/heap_budget.h"

namespace formulon {
namespace wasm {
namespace parts {

namespace {

// The operation codes are deliberately kept private to this translation
// unit. Every operation that can invoke caller-controlled JavaScript runs in
// this one try/catch boundary; no C++ `val` property/call path is allowed to
// observe a user getter directly while exceptions are disabled.
enum SafeReaderOperation : int32_t {
  kSafeGet = 0,
  kSafeIsArray = 2,
  kSafeStringSnapshot = 3,
  kSafeBytesSnapshot = 4,
  kSafeOwnKeys = 5,
};

// The error class the pre-js wrapper raises for a reader rejection.
enum ArgumentErrorKind : int32_t {
  kArgumentErrorType = 0,
  kArgumentErrorRange = 1,
  kArgumentErrorAccess = 2,
};

/// Largest `uint8_t`, as the double bound handed to the numeric readers.
// @limit: format
constexpr double kMaxU8 = 255.0;
/// Largest `uint16_t`, as the double bound handed to the numeric readers.
// @limit: format
constexpr double kMaxU16 = 65535.0;

}  // namespace

// `success` reports whether the operation itself completed. A completed
// string/bytes snapshot may still return `undefined` for an unsupported
// input; the C++ reader turns that into its normal type error. A thrown proxy,
// getter, or typed-array hook reports success == 0 and returns an owned
// `undefined` handle. A string snapshot is returned unchanged, so a lone
// surrogate reaches the engine as ill-formed UTF-8 and the C ABI refuses it.
// The body is JavaScript source; keep formatting disabled so
// clang-format cannot rewrite its operators.
// FORMULON-ALLOW: this JavaScript try/catch is the required no-escape boundary
// for caller-owned getters and typed-array operations in a -fno-exceptions WASM
// build; a C++ try/catch cannot safely intercept those throws here.
// clang-format off
EM_JS(emscripten::EM_VAL, fm_wasm_safe_reader_operation,
      (emscripten::EM_VAL owner_handle, emscripten::EM_VAL key_handle, int32_t operation, int32_t* success), {
  try {
    var owner = Emval.toValue(owner_handle);
    var key = Emval.toValue(key_handle);
    var result;
    if (operation === 0) {
      result = owner[key];
    } else if (operation === 2) {
      result = Array.isArray(owner);
    } else if (operation === 3) {
      result = typeof owner === 'string' ? owner : undefined;
    } else if (operation === 4) {
      // `isView` is false for a Proxy, which the Node binding also rejects.
      if (ArrayBuffer.isView(owner) && owner instanceof Uint8Array) {
        var bytesCopy = new Uint8Array(owner.length);
        bytesCopy.set(owner);
        result = bytesCopy;
      } else {
        result = undefined;
      }
    } else if (operation === 5) {
      result = Object.keys(owner);
    } else {
      result = undefined;
    }
    HEAP32[success >> 2] = 1;
    return Emval.toHandle(result);
  } catch (e) {
    var errors = Module[Symbol.for('formulon.argumentErrors')];
    if (errors) {
      errors.thrown = { value: e };
    }
    HEAP32[success >> 2] = 0;
    return Emval.toHandle(undefined);
  }
});
// clang-format on

EM_JS_DEPS(fm_wasm_safe_reader, "$Emval");

// Hands a reader's first rejection to the pre-js method wrapper, which throws
// it once the native method has returned: kind 0 is a TypeError, 1 a
// RangeError, 2 rethrows the caller's getter exception. It displaces a
// recorded status failure (kind 3), so an argument error wins within a call.
// Outside a wrapped call there is no wrapper to throw, and it is dropped.
// clang-format off
EM_JS(void, fm_wasm_record_argument_error, (int32_t kind, const char* message), {
  var errors = Module[Symbol.for('formulon.argumentErrors')];
  if (!errors || errors.depth === 0 || (errors.pending !== undefined && errors.pending.kind !== 3)) {
    return;
  }
  if (errors.rawCalls && errors.rawCalls.length > 0) {
    errors.rawCalls[errors.rawCalls.length - 1].applied = false;
  }
  var thrown = kind === 2 ? errors.thrown : undefined;
  errors.thrown = undefined;
  errors.pending = { kind: kind, message: UTF8ToString(message), thrown: thrown };
});
// clang-format on

EM_JS_DEPS(fm_wasm_argument_error, "$UTF8ToString");

// Records whether a C-ABI status completed the current raw call.
// clang-format off
EM_JS(void, fm_wasm_record_counted_edit_outcome, (int32_t applied), {
  var errors = Module[Symbol.for('formulon.argumentErrors')];
  if (!errors || !errors.rawCalls || errors.rawCalls.length === 0) return;
  errors.rawCalls[errors.rawCalls.length - 1].applied = applied !== 0;
});
// clang-format on

// Records a failed status for the pre-js method wrapper, which throws it as
// `FormulonError(code, message, context, parseError)` once the native method
// has returned; `parse_error` is NULL unless the call recorded a formula
// syntax error. Any failure already recorded in the call is kept.
// clang-format off
EM_JS(void, fm_wasm_record_status_error,
      (int32_t code, const char* message, const char* context, const fm_parse_error_info_t* parse_error), {
  var errors = Module[Symbol.for('formulon.argumentErrors')];
  if (!errors || errors.depth === 0 || errors.pending !== undefined) {
    return;
  }
  var parsed = undefined;
  if (parse_error) {
    var base = parse_error >> 2;
    parsed = { code: HEAP32[base + 1], start: HEAPU32[base + 2], end: HEAPU32[base + 3],
               line: HEAPU32[base + 4], column: HEAPU32[base + 5] };
  }
  errors.pending = { kind: 3, code: code, message: UTF8ToString(message), context: UTF8ToString(context),
                     parseError: parsed };
});
// clang-format on

EM_JS_DEPS(fm_wasm_status_error, "$UTF8ToString");

// Copies a previously snapshotted plain Uint8Array into a C++ vector's
// allocation. The source is produced by the trampoline above, and both the
// length read and the typed-array copy are kept inside this second boundary so
// a modified intrinsic cannot throw through a C++ frame.
// FORMULON-ALLOW: this JavaScript try/catch is required to catch a hostile
// typed-array operation while C++ exceptions are disabled for the WASM ABI.
// clang-format off
EM_JS(int32_t, fm_wasm_copy_safe_bytes,
      (emscripten::EM_VAL source_handle, uintptr_t destination, uint32_t capacity, uint32_t* written), {
  try {
    var source = Emval.toValue(source_handle);
    if (!(source instanceof Uint8Array) || source.length > capacity) {
      HEAPU32[written >> 2] = 0;
      return 0;
    }
    HEAPU8.set(source, destination);
    HEAPU32[written >> 2] = source.length;
    return 1;
  } catch (e) {
    HEAPU32[written >> 2] = 0;
    return -1;
  }
});
// clang-format on

EM_JS_DEPS(fm_wasm_safe_bytes, "$Emval");

bool js_is_object_type(const emscripten::val& value) {
  return value.typeOf().strictlyEquals(emscripten::val("object"));
}

bool js_is_integer(const emscripten::val& value) {
  return emscripten::val::global("Number").call<bool>("isInteger", value);
}

bool js_is_function(const emscripten::val& value) {
  return value.typeOf().strictlyEquals(emscripten::val("function"));
}

bool js_value_present(const emscripten::val& value) {
  return !value.isUndefined() && !value.isNull();
}

emscripten::val js_object_or_empty(const emscripten::val& value) {
  return js_value_present(value) ? value : emscripten::val::object();
}

void record_binding_failure(int32_t code, const char* message, const char* context) {
  fm_wasm_record_counted_edit_outcome(0);
  fm_wasm_record_status_error(code, message != nullptr ? message : "", context != nullptr ? context : "", nullptr);
}

void record_type_error(const char* message) {
  fm_wasm_record_argument_error(kArgumentErrorType, message != nullptr ? message : "");
}

void record_range_error(const char* message) {
  fm_wasm_record_argument_error(kArgumentErrorRange, message != nullptr ? message : "");
}

void record_invalid_handle() {
  record_binding_failure(kBindingInvalidHandle, "the workbook is disposed");
}

fm_status_t unless_disposed(const fm_workbook_t* handle, fm_status_t rc) {
  return handle != nullptr ? rc : kBindingInvalidHandle;
}

void record_failure(fm_status_t rc) {
  if (rc == kBindingInvalidHandle) {
    // The thread-local diagnostics describe a NULL argument or an earlier call, not the disposed workbook.
    record_invalid_handle();
    return;
  }
  // The parse-error record first, then message and context, before any other `fm_*` call.
  fm_parse_error_info_t parse_error = FM_STRUCT_INIT(fm_parse_error_info_t);
  int32_t parse_error_present = 0;
  const bool has_parse_error =
      fm_get_last_parse_error(&parse_error_present, &parse_error) == 0 && parse_error_present != 0;
  const char* message = fm_get_last_error_message();
  const char* context = fm_get_last_error_context();
  constexpr std::string_view applied_marker = "edit=applied";
  constexpr std::string_view applied_suffix = " edit=applied";
  const std::string_view context_view = context != nullptr ? context : "";
  const bool applied = context_view == applied_marker ||
                       (context_view.size() >= applied_suffix.size() &&
                        context_view.substr(context_view.size() - applied_suffix.size()) == applied_suffix);
  fm_wasm_record_counted_edit_outcome(applied ? 1 : 0);
  fm_wasm_record_status_error(rc, message != nullptr ? message : "", context != nullptr ? context : "",
                              has_parse_error ? &parse_error : nullptr);
}

bool succeeded(fm_status_t rc) {
  if (rc == 0) {
    fm_wasm_record_counted_edit_outcome(1);
    return true;
  }
  record_failure(rc);
  return false;
}

emscripten::val optional_or_null(fm_status_t rc, int32_t present, emscripten::val item) {
  if (!succeeded(rc)) {
    return emscripten::val::undefined();
  }
  return present != 0 ? item : emscripten::val::null();
}

JsNarrowNumericReader::JsNarrowNumericReader(const char* operation)
    : operation_(operation != nullptr ? operation : "WASM binding") {}

std::string JsNarrowNumericReader::path_of(const char* field) const {
  const std::string_view name = field != nullptr ? field : "<field>";
  return binding::record_path(operation_, name);
}

void JsNarrowNumericReader::reject_with(const char* field, const char* constraint, int32_t kind) {
  if (!message_.empty()) {
    return;
  }
  message_ = binding::argument_message(operation_, path_of(field), constraint);
  fm_wasm_record_argument_error(kind, message_.c_str());
}

void JsNarrowNumericReader::reject_access(const char* key, const char* field) {
  reject_with(field != nullptr ? field : key, "could not be read", kArgumentErrorAccess);
}

void JsNarrowNumericReader::reject_negative(const char* field, double candidate) {
  if (!message_.empty()) {
    return;
  }
  const char* name = field != nullptr ? field : "<field>";
  message_ = binding::argument_message(operation_, path_of(field), "must not be negative");
  const long long shown = candidate > -9.0e18 ? static_cast<long long>(candidate) : -9000000000000000000LL;
  const std::string context = std::string(name) + "=" + std::to_string(shown);
  fm_wasm_record_status_error(FM_STATUS_INVALID_ARGUMENT, message_.c_str(), context.c_str(), nullptr);
}

void JsNarrowNumericReader::reject_integer(const char* field, double candidate, double lower) {
  if (!std::isfinite(candidate) || std::floor(candidate) != candidate) {
    reject_with(field, "must be an integer", kArgumentErrorRange);
  } else if (candidate < lower && lower == 0.0) {
    reject_negative(field, candidate);
  } else {
    reject_with(field, "is too large", kArgumentErrorRange);
  }
}

void JsNarrowNumericReader::reject_type(const char* field, const char* expected) {
  reject_with(field, (std::string("must be ") + (expected != nullptr ? expected : "the expected type")).c_str(),
              kArgumentErrorType);
}

emscripten::val JsNarrowNumericReader::safe_operation(const emscripten::val& owner, const emscripten::val& key,
                                                      int32_t operation, bool* succeeded) {
  int32_t success = 0;
  const emscripten::EM_VAL handle =
      fm_wasm_safe_reader_operation(owner.as_handle(), key.as_handle(), operation, &success);
  if (succeeded != nullptr) {
    *succeeded = success != 0;
  }
  return emscripten::val::take_ownership(handle);
}

emscripten::val JsNarrowNumericReader::safe_get(const emscripten::val& owner, const emscripten::val& key,
                                                const char* field, bool* succeeded) {
  bool completed = false;
  emscripten::val result = safe_operation(owner, key, kSafeGet, &completed);
  if (!completed) {
    reject_access(nullptr, field);
  }
  if (succeeded != nullptr) {
    *succeeded = completed;
  }
  return result;
}

bool JsNarrowNumericReader::present_number(const emscripten::val& value, const char* key, const char* field) {
  if (!js_value_present(value)) {
    return false;
  }
  // Check the JavaScript primitive before asking embind for a C++ value.
  // In particular, Symbol and BigInt must never reach val::as on this path.
  if (!value.isNumber()) {
    reject_type(field != nullptr ? field : key, "a number");
    return false;
  }
  return true;
}

bool JsNarrowNumericReader::read_integer(const emscripten::val& value, const char* key, const char* field, double lower,
                                         double upper, double* number) {
  if (!present_number(value, key, field)) {
    return false;
  }
  const double candidate = value.as<double>();
  if (!std::isfinite(candidate) || std::floor(candidate) != candidate || candidate < lower || candidate > upper) {
    reject_integer(field != nullptr ? field : key, candidate, lower);
    return false;
  }
  *number = candidate;
  return true;
}

bool JsNarrowNumericReader::read_number(const emscripten::val& value, const char* key, const char* field,
                                        double* number) {
  if (!present_number(value, key, field)) {
    return false;
  }
  *number = value.as<double>();
  return true;
}

emscripten::val JsNarrowNumericReader::fetch(const emscripten::val& owner, const char* key, const char* field,
                                             bool* fetched) {
  *fetched = false;
  if (!ok()) {
    return emscripten::val::undefined();
  }
  last_field_ = field != nullptr ? field : key;
  return safe_get(owner, emscripten::val(key), field != nullptr ? field : key, fetched);
}

emscripten::val JsNarrowNumericReader::fetch_required(const emscripten::val& owner, const char* key, const char* field,
                                                      bool* present) {
  *present = false;
  bool fetched = false;
  emscripten::val value = fetch(owner, key, field, &fetched);
  if (!fetched) {
    return value;
  }
  if (!js_value_present(value)) {
    fail_required(field != nullptr ? field : key);
    return value;
  }
  *present = true;
  return value;
}

double JsNarrowNumericReader::integer_value(const emscripten::val& value, double dflt, const char* field, double lower,
                                            double upper) {
  if (!ok()) {
    return dflt;
  }
  double number = 0.0;
  if (!read_integer(value, field, field, lower, upper, &number)) {
    return !js_value_present(value) ? dflt : 0.0;
  }
  return number;
}

uint32_t JsNarrowNumericReader::u32(const emscripten::val& owner, const char* key, uint32_t dflt, const char* field) {
  bool fetched = false;
  const emscripten::val value = fetch(owner, key, field, &fetched);
  return fetched ? u32_value(value, dflt, field != nullptr ? field : key) : dflt;
}

int32_t JsNarrowNumericReader::i32(const emscripten::val& owner, const char* key, int32_t dflt, const char* field) {
  bool fetched = false;
  const emscripten::val value = fetch(owner, key, field, &fetched);
  return fetched ? i32_value(value, dflt, field != nullptr ? field : key) : dflt;
}

uint8_t JsNarrowNumericReader::u8(const emscripten::val& owner, const char* key, uint8_t dflt, const char* field) {
  bool fetched = false;
  const emscripten::val value = fetch(owner, key, field, &fetched);
  return fetched ? u8_value(value, dflt, field != nullptr ? field : key) : dflt;
}

uint8_t JsNarrowNumericReader::u8_value(const emscripten::val& value, uint8_t dflt, const char* field) {
  return static_cast<uint8_t>(integer_value(value, dflt, field, 0.0, kMaxU8));
}

uint16_t JsNarrowNumericReader::u16(const emscripten::val& owner, const char* key, uint16_t dflt, const char* field) {
  bool fetched = false;
  const emscripten::val value = fetch(owner, key, field, &fetched);
  return fetched ? static_cast<uint16_t>(integer_value(value, dflt, field != nullptr ? field : key, 0.0, kMaxU16))
                 : dflt;
}

uint32_t JsNarrowNumericReader::u32_value(const emscripten::val& value, uint32_t dflt, const char* field) {
  return static_cast<uint32_t>(integer_value(value, dflt, field, 0.0, kMaxU32));
}

uint32_t JsNarrowNumericReader::position_value(const emscripten::val& value, uint32_t dflt, const char* field) {
  if (!ok() || !value.isNumber()) {
    return u32_value(value, dflt, field);
  }
  const double number = value.as<double>();
  if (!std::isfinite(number) || std::floor(number) != number || number >= 0.0) {
    return u32_value(value, dflt, field);
  }
  const std::string path = path_of(field);
  const long long shown = number > -9.0e18 ? static_cast<long long>(number) : -9000000000000000000LL;
  message_ = binding::argument_message(operation_, path, std::to_string(shown) + " is out of range");
  const std::string context = path + "=" + std::to_string(shown);
  fm_wasm_record_status_error(FM_STATUS_INDEX_OUT_OF_RANGE, message_.c_str(), context.c_str(), nullptr);
  return 0U;
}

uint32_t JsNarrowNumericReader::position(const emscripten::val& owner, const char* key, uint32_t dflt,
                                         const char* field) {
  bool fetched = false;
  const emscripten::val value = fetch(owner, key, field, &fetched);
  return fetched ? position_value(value, dflt, field) : dflt;
}

uint32_t JsNarrowNumericReader::required_position(const emscripten::val& owner, const char* key, const char* field) {
  bool present = false;
  const emscripten::val value = fetch_required(owner, key, field, &present);
  return present ? position_value(value, 0U, field) : 0U;
}

std::string JsNarrowNumericReader::required_string(const emscripten::val& owner, const char* key, const char* field) {
  bool present = false;
  const emscripten::val value = fetch_required(owner, key, field, &present);
  if (!present) {
    return std::string();
  }
  if (!value.isString()) {
    reject_type(field, "a string");
    return std::string();
  }
  return string_value(value, field);
}

void JsNarrowNumericReader::fail_type(const char* field, const char* expected) {
  reject_type(field, expected);
}

void JsNarrowNumericReader::fail_range(const char* field, const char* range) {
  if (!message_.empty()) {
    return;
  }
  // `[lo, hi]` reads `must be in lo..hi`, an InvalidArgument status.
  std::string bounds(range != nullptr ? range : "");
  if (bounds.size() >= 2 && bounds.front() == '[' && bounds.back() == ']') {
    bounds = bounds.substr(1, bounds.size() - 2);
  }
  const std::size_t comma = bounds.find(", ");
  if (comma != std::string::npos) {
    bounds.replace(comma, 2, "..");
  }
  const char* name = field != nullptr ? field : "<field>";
  message_ = binding::argument_message(operation_, path_of(field), "must be in " + bounds);
  fm_wasm_record_status_error(FM_STATUS_INVALID_ARGUMENT, message_.c_str(), name, nullptr);
}

void JsNarrowNumericReader::fail_invalid(const char* field, const char* constraint, const std::string& context) {
  if (!message_.empty()) {
    return;
  }
  message_ = binding::argument_message(operation_, path_of(field), constraint);
  fm_wasm_record_status_error(FM_STATUS_INVALID_ARGUMENT, message_.c_str(), context.c_str(), nullptr);
}

void JsNarrowNumericReader::fail_null(const char* field) {
  reject_with(field, "must not be null", kArgumentErrorType);
}

void JsNarrowNumericReader::fail_required(const char* field) {
  reject_with(field, "is required", kArgumentErrorType);
}

uint32_t JsNarrowNumericReader::required_u32(const emscripten::val& owner, const char* key, const char* field) {
  bool present = false;
  const emscripten::val value = fetch_required(owner, key, field, &present);
  double number = 0.0;
  if (!present || !read_integer(value, key, field, 0.0, kMaxU32, &number)) {
    return 0U;
  }
  return static_cast<uint32_t>(number);
}

int32_t JsNarrowNumericReader::required_i32(const emscripten::val& owner, const char* key, const char* field) {
  bool present = false;
  const emscripten::val value = fetch_required(owner, key, field, &present);
  double number = 0.0;
  if (!present || !read_integer(value, key, field, kMinI32, kMaxI32, &number)) {
    return 0;
  }
  return static_cast<int32_t>(number);
}

uint16_t JsNarrowNumericReader::required_u16(const emscripten::val& owner, const char* key, const char* field) {
  bool present = false;
  const emscripten::val value = fetch_required(owner, key, field, &present);
  double number = 0.0;
  if (!present || !read_integer(value, key, field, 0.0, kMaxU16, &number)) {
    return 0U;
  }
  return static_cast<uint16_t>(number);
}

int64_t JsNarrowNumericReader::required_i64(const emscripten::val& owner, const char* key, const char* field) {
  bool present = false;
  const emscripten::val value = fetch_required(owner, key, field, &present);
  return present ? i64_value(value, 0, key, field) : 0;
}

double JsNarrowNumericReader::required_number(const emscripten::val& owner, const char* key, const char* field) {
  bool present = false;
  const emscripten::val value = fetch_required(owner, key, field, &present);
  double number = 0.0;
  if (!present || !read_number(value, key, field, &number)) {
    return 0.0;
  }
  return number;
}

bool JsNarrowNumericReader::required_boolean(const emscripten::val& owner, const char* key, const char* field) {
  bool present = false;
  const emscripten::val value = fetch_required(owner, key, field, &present);
  return present && boolean_value(value, false, field != nullptr ? field : key);
}

int32_t JsNarrowNumericReader::i32_value(const emscripten::val& value, int32_t dflt, const char* field) {
  return static_cast<int32_t>(integer_value(value, dflt, field, kMinI32, kMaxI32));
}

int64_t JsNarrowNumericReader::i64(const emscripten::val& owner, const char* key, int64_t dflt, const char* field) {
  bool fetched = false;
  const emscripten::val value = fetch(owner, key, field, &fetched);
  return fetched ? i64_value(value, dflt, key, field) : dflt;
}

int64_t JsNarrowNumericReader::i64_value(const emscripten::val& value, int64_t dflt, const char* key,
                                         const char* field) {
  double number = 0.0;
  if (!read_integer(value, key, field, -0x1p63, 0x1p63, &number)) {
    return dflt;
  }
  if (number >= 0x1p63) {
    reject_integer(field != nullptr ? field : key, number, -0x1p63);
    return dflt;
  }
  // `-2^63` is exactly representable as a JS Number, but converting that
  // boundary through a floating-point cast is implementation-defined on
  // some targets. Spell out the one value that needs the full signed range.
  if (number == -0x1p63) {
    return std::numeric_limits<int64_t>::min();
  }
  return static_cast<int64_t>(number);
}

double JsNarrowNumericReader::number(const emscripten::val& owner, const char* key, double dflt, const char* field) {
  bool fetched = false;
  const emscripten::val value = fetch(owner, key, field, &fetched);
  if (!fetched) {
    return dflt;
  }
  return number_value(value, dflt, field != nullptr ? field : key);
}

double JsNarrowNumericReader::number_value(const emscripten::val& value, double dflt, const char* field) {
  if (!ok()) {
    return dflt;
  }
  double number = 0.0;
  if (!read_number(value, field, field, &number)) {
    return !js_value_present(value) ? dflt : 0.0;
  }
  return number;
}

bool JsNarrowNumericReader::boolean(const emscripten::val& owner, const char* key, bool dflt, const char* field) {
  bool fetched = false;
  const emscripten::val value = fetch(owner, key, field, &fetched);
  if (!fetched) {
    return dflt;
  }
  return boolean_value(value, dflt, field != nullptr ? field : key);
}

bool JsNarrowNumericReader::boolean_value(const emscripten::val& value, bool dflt, const char* field) {
  if (!ok()) {
    return dflt;
  }
  if (!js_value_present(value)) {
    return dflt;
  }
  if (value.isTrue()) {
    return true;
  }
  if (value.isFalse()) {
    return false;
  }
  reject_type(field != nullptr ? field : last_field_.c_str(), "a boolean");
  return dflt;
}

std::string JsNarrowNumericReader::string(const emscripten::val& owner, const char* key, const char* field) {
  bool fetched = false;
  const emscripten::val value = fetch(owner, key, field, &fetched);
  if (!fetched) {
    return std::string();
  }
  return string_value(value, field != nullptr ? field : key);
}

std::string JsNarrowNumericReader::string_value(const emscripten::val& value, const char* field) {
  if (!ok() || !js_value_present(value)) {
    return std::string();
  }
  bool completed = false;
  const emscripten::val safe_value =
      safe_operation(value, emscripten::val::undefined(), kSafeStringSnapshot, &completed);
  if (!completed) {
    reject_access(nullptr, field);
    return std::string();
  }
  if (!js_value_present(safe_value)) {
    reject_type(field, "a string");
    return std::string();
  }
  return safe_value.as<std::string>();
}

const char* JsNarrowNumericReader::optional_string(const emscripten::val& owner, const char* key, std::string& storage,
                                                   const char* field) {
  if (!js_value_present(owner)) {
    return nullptr;
  }
  bool fetched = false;
  const emscripten::val value = fetch(owner, key, field, &fetched);
  if (!fetched) {
    return nullptr;
  }
  return optional_string_value(value, storage, field != nullptr ? field : key);
}

const char* JsNarrowNumericReader::optional_string_value(const emscripten::val& value, std::string& storage,
                                                         const char* field) {
  if (!ok() || !js_value_present(value)) {
    return nullptr;
  }
  storage = string_value(value, field);
  return ok() ? storage.c_str() : nullptr;
}

emscripten::val JsNarrowNumericReader::value(const emscripten::val& owner, const char* key, const char* field) {
  if (!ok()) {
    return emscripten::val::undefined();
  }
  last_field_ = field != nullptr ? field : key;
  if (!js_value_present(owner)) {
    reject_type(field != nullptr ? field : key, "an object");
    return emscripten::val::undefined();
  }
  if (!js_is_object_type(owner)) {
    reject_type(field != nullptr ? field : key, "an object");
    return emscripten::val::undefined();
  }
  bool completed = false;
  return safe_get(owner, emscripten::val(key), field != nullptr ? field : key, &completed);
}

emscripten::val JsNarrowNumericReader::object_value(const emscripten::val& owner, const char* key, const char* field) {
  const emscripten::val result = value(owner, key, field);
  if (!ok() || !js_value_present(result)) {
    return emscripten::val::undefined();
  }
  return require_object(result, field) ? result : emscripten::val::undefined();
}

bool JsNarrowNumericReader::safe_predicate(const emscripten::val& owner, const emscripten::val& key, int32_t operation,
                                           const char* key_name, const char* field) {
  if (!ok() || !js_value_present(owner)) {
    return false;
  }
  bool completed = false;
  const emscripten::val result = safe_operation(owner, key, operation, &completed);
  if (!completed) {
    reject_access(key_name, field);
    return false;
  }
  return result.isTrue();
}

bool JsNarrowNumericReader::is_array(const emscripten::val& value, const char* field) {
  return safe_predicate(value, emscripten::val::undefined(), kSafeIsArray, nullptr, field);
}

uint32_t JsNarrowNumericReader::length(const emscripten::val& array, const char* field) {
  if (!ok()) {
    return 0U;
  }
  bool completed = false;
  const emscripten::val length_value = safe_get(array, emscripten::val("length"), field, &completed);
  if (!completed) {
    return 0U;
  }
  return u32_value(length_value, 0U, field != nullptr ? field : "length");
}

emscripten::val JsNarrowNumericReader::nullable_element(const emscripten::val& array, uint32_t index,
                                                        const char* field) {
  if (!ok()) {
    return emscripten::val::undefined();
  }
  if (!require_array(array, field)) {
    return emscripten::val::undefined();
  }
  bool completed = false;
  return safe_get(array, emscripten::val(index), field, &completed);
}

emscripten::val JsNarrowNumericReader::present_element(const emscripten::val& array, uint32_t index,
                                                       const char* field) {
  const emscripten::val element = nullable_element(array, index, field);
  if (ok() && !js_value_present(element)) {
    fail_null(field);
  }
  return element;
}

emscripten::val JsNarrowNumericReader::own_keys(const emscripten::val& owner, const char* field) {
  if (!require_object(owner, field)) {
    return emscripten::val::array();
  }
  bool completed = false;
  const emscripten::val keys = safe_operation(owner, emscripten::val::undefined(), kSafeOwnKeys, &completed);
  if (!completed) {
    reject_access(nullptr, field);
    return emscripten::val::array();
  }
  return keys;
}

bool JsNarrowNumericReader::require_array(const emscripten::val& value, const char* field) {
  if (ok() && !js_value_present(value)) {
    fail_required(field);
    return false;
  }
  if (is_array(value, field)) {
    return true;
  }
  if (ok()) {
    reject_type(field, "an array");
  }
  return false;
}

bool JsNarrowNumericReader::require_object(const emscripten::val& value, const char* field) {
  if (!ok()) {
    return false;
  }
  if (!js_value_present(value)) {
    fail_required(field);
    return false;
  }
  if (js_is_object_type(value)) {
    return true;
  }
  reject_type(field, "an object");
  return false;
}

bool JsNarrowNumericReader::ok() const {
  return message_.empty();
}

const std::string& JsNarrowNumericReader::message() const {
  return message_;
}

bool heap_holds(std::initializer_list<std::uint64_t> sizes) {
  const auto room = check_heap(sizes);
  if (!room) {
    record_binding_failure(FM_STATUS_OUT_OF_MEMORY, room.error().message().c_str(), room.error().context().c_str());
  }
  return static_cast<bool>(room);
}

bool val_to_bytes_checked(const emscripten::val& v, std::vector<uint8_t>* out) {
  out->clear();
  int32_t completed = 0;
  const emscripten::val snapshot = emscripten::val::take_ownership(fm_wasm_safe_reader_operation(
      v.as_handle(), emscripten::val::undefined().as_handle(), kSafeBytesSnapshot, &completed));
  if (completed == 0) {
    fm_wasm_record_argument_error(kArgumentErrorAccess, "bytes could not be read");
    return false;
  }
  if (!js_value_present(snapshot)) {
    fm_wasm_record_argument_error(kArgumentErrorType, "bytes must be a Uint8Array");
    return false;
  }

  JsNarrowNumericReader reader("bytes");
  const uint32_t length = reader.length(snapshot, "bytes.length");
  if (!reader.ok()) {
    return false;
  }
  if (length == 0U) {
    return true;
  }
  if (!heap_holds({length})) {
    return false;
  }
  out->resize(length);
  uint32_t written = 0;
  const int32_t copied =
      fm_wasm_copy_safe_bytes(snapshot.as_handle(), reinterpret_cast<uintptr_t>(out->data()), length, &written);
  if (copied != 1 || written != length) {
    out->clear();
    // The copy trampoline reports a throw as -1 without capturing it, so
    // both outcomes surface as a type error on the argument.
    fm_wasm_record_argument_error(kArgumentErrorType,
                                  copied < 0 ? "bytes could not be read" : "bytes must be a Uint8Array");
    return false;
  }
  return true;
}

const uint8_t* bytes_or_empty(const std::vector<uint8_t>& data) {
  static const uint8_t kEmpty = 0;
  return data.empty() ? &kEmpty : data.data();
}

namespace {

/// Records a `Value` type error for `path` and returns false.
bool reject_value(const char* path, const char* constraint) {
  const std::string message = binding::argument_message("Value", path, constraint);
  fm_wasm_record_argument_error(kArgumentErrorType, message.c_str());
  return false;
}

}  // namespace

bool val_to_value(const emscripten::val& in, fm_value_t* out, std::string& text) {
  *out = fm_value_t{};
  // A missing value is a wrong type here, not a missing argument: the native addon words it the same.
  if (!js_value_present(in)) {
    return reject_value("value", "must be an object");
  }
  JsNarrowNumericReader reader("Value");
  if (!reader.require_object(in, "value")) {
    return false;
  }
  const emscripten::val kind = reader.value(in, "kind", "value.kind");
  if (!reader.ok()) {
    return false;
  }
  if (!kind.isNumber()) {
    return reject_value("value.kind", "must be a ValueKind");
  }
  const double kind_number = kind.as<double>();
  if (!(kind_number >= static_cast<double>(FM_VALUE_KIND_BLANK) &&
        kind_number <= static_cast<double>(FM_VALUE_KIND_PICTURE)) ||
      std::floor(kind_number) != kind_number) {
    return reject_value("value.kind", "must be a ValueKind");
  }
  out->kind = static_cast<int32_t>(kind_number);
  switch (out->kind) {
    case FM_VALUE_KIND_NUMBER: {
      const emscripten::val number = reader.value(in, "number", "value.number");
      if (!reader.ok()) {
        return false;
      }
      if (!number.isNumber()) {
        return reject_value("value.number", "must be a number");
      }
      out->u.number = number.as<double>();
      return true;
    }
    case FM_VALUE_KIND_BOOL: {
      const emscripten::val flag = reader.value(in, "boolean", "value.boolean");
      if (!reader.ok()) {
        return false;
      }
      if (!flag.isTrue() && !flag.isFalse()) {
        return reject_value("value.boolean", "must be a boolean");
      }
      out->u.boolean = flag.isTrue() ? 1 : 0;
      return true;
    }
    case FM_VALUE_KIND_TEXT: {
      const emscripten::val string = reader.value(in, "text", "value.text");
      if (!reader.ok()) {
        return false;
      }
      if (!string.isString()) {
        return reject_value("value.text", js_value_present(string) ? "must be a string" : "is required");
      }
      text = reader.string_value(string, "value.text");
      if (!reader.ok()) {
        return false;
      }
      out->u.text = text.c_str();
      return true;
    }
    case FM_VALUE_KIND_ERROR: {
      const emscripten::val code = reader.value(in, "errorCode", "value.errorCode");
      if (!reader.ok()) {
        return false;
      }
      if (!code.isNumber()) {
        return reject_value("value.errorCode", "must be an ErrorCode");
      }
      out->u.error_code = reader.i32_value(code, 0, "value.errorCode");
      return reader.ok();
    }
    case FM_VALUE_KIND_PICTURE: {
      const emscripten::val id = reader.value(in, "pictureId", "value.pictureId");
      if (!reader.ok()) {
        return false;
      }
      if (!id.isNumber()) {
        return reject_value("value.pictureId", "must be a picture id");
      }
      out->u.picture_id = reader.u32_value(id, 0, "value.pictureId");
      return reader.ok();
    }
    default:
      // The remaining kinds carry no payload.
      return true;
  }
}

}  // namespace parts
}  // namespace wasm
}  // namespace formulon
