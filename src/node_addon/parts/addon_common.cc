// Shared translation helpers and module-global state for the Node.js
// N-API addon. See `addon_common.h` for the contract.

#include "node_addon/parts/addon_common.h"

#include <cmath>
#include <cstring>

#include "node_addon/parts/workbook_class.h"

namespace formulon_node {

Napi::Uint8Array CopyBytes(Napi::Env env, const uint8_t* bytes, std::size_t len) {
  Napi::Uint8Array copy = Napi::Uint8Array::New(env, len);
  // A failed allocation leaves a pending RangeError and no backing store.
  if (copy.IsEmpty() || env.IsExceptionPending()) {
    return copy;
  }
  if (len != 0 && bytes != nullptr) {
    std::memcpy(copy.Data(), bytes, len);
  }
  return copy;
}

Napi::Uint8Array TakeSavedBytes(Napi::Env env, uint8_t* bytes, std::size_t len) {
  Napi::Uint8Array copy = CopyBytes(env, bytes, len);
  fm_buffer_destroy(bytes);
  return copy;
}

namespace {

// Message of the `TypeError` thrown when a failure is due but the JS loader
// never injected the error class.
constexpr const char* kMissingErrorClassMessage = "FormulonError was not provided to the addon";

// The `parseError` argument of a failure: `{ code, start, end, line, column }`
// when the failing call recorded a formula syntax error, else `undefined`.
Napi::Value LastParseErrorToJs(Napi::Env env) {
  fm_parse_error_info_t record = FM_STRUCT_INIT(fm_parse_error_info_t);
  int32_t present = 0;
  if (fm_get_last_parse_error(&present, &record) != 0 || present == 0) {
    return env.Undefined();
  }
  Napi::Object out = Napi::Object::New(env);
  out.Set("code", Napi::Number::New(env, record.code));
  out.Set("start", Napi::Number::New(env, record.start));
  out.Set("end", Napi::Number::New(env, record.end));
  out.Set("line", Napi::Number::New(env, record.line));
  out.Set("column", Napi::Number::New(env, record.column));
  return out;
}

// Throws `new FormulonError(code, message, context, parseError)`; NULL strings become "".
Napi::Value ThrowFormulonError(Napi::Env env, fm_status_t code, const char* message, const char* context,
                               Napi::Value parse_error) {
  const Napi::FunctionReference& error_class = GetAddonData(env).error_class;
  if (error_class.IsEmpty()) {
    Napi::TypeError::New(env, kMissingErrorClassMessage).ThrowAsJavaScriptException();
    return env.Undefined();
  }
  const Napi::Object error = error_class.New({
      Napi::Number::New(env, static_cast<double>(code)),
      JsString(env, message),
      JsString(env, context),
      parse_error,
  });
  if (!env.IsExceptionPending()) {
    napi_throw(env, error);
  }
  return env.Undefined();
}

// Rejects a malformed input `Value`, throwing only when `throw_refusal` is set.
bool RejectValue(Napi::Env env, bool throw_refusal, const char* path, const char* constraint) {
  if (throw_refusal) {
    ThrowArgumentTypeError(env, path, constraint);
  }
  return false;
}

// Rejects a `Value` number field that is no integer in its range, worded as `ThrowIntegerRefusal` words it.
bool RejectValueInteger(Napi::Env env, bool throw_refusal, const char* path, const Napi::Value& number,
                        double min_value) {
  if (throw_refusal) {
    ThrowIntegerRefusal(env, CurrentCallLabel(), path, number.As<Napi::Number>().DoubleValue(), min_value);
  }
  return false;
}

// Reads `object[key]`; false when the getter threw.
bool ValueField(Napi::Env env, const Napi::Object& object, const char* key, Napi::Value* out) {
  *out = object.Get(key);
  return !env.IsExceptionPending();
}

}  // namespace

bool IsIntegerIn(const Napi::Value& value, double min_value, double max_value) {
  if (!value.IsNumber()) {
    return false;
  }
  const double number = value.As<Napi::Number>().DoubleValue();
  return std::isfinite(number) && std::trunc(number) == number && number >= min_value && number <= max_value;
}

AddonData& GetAddonData(Napi::Env env) {
  AddonData* data = env.GetInstanceData<AddonData>();
  if (data == nullptr) {
    data = new AddonData{};
    env.SetInstanceData(data);
  }
  return *data;
}

Napi::Value ThrowStatus(Napi::Env env, fm_status_t rc) {
  Workbook::RecordCurrentRawCallStatus(rc);
  if (env.IsExceptionPending()) {
    return env.Undefined();
  }
  // The parse-error record first, then message and context, before any other `fm_*` call.
  const Napi::Value parse_error = LastParseErrorToJs(env);
  const char* message = fm_get_last_error_message();
  const char* context = fm_get_last_error_context();
  return ThrowFormulonError(env, rc, message, context, parse_error);
}

Napi::Value SavedBytesOrThrow(Napi::Env env, fm_status_t rc, uint8_t* bytes, std::size_t len) {
  if (rc != 0) {
    fm_buffer_destroy(bytes);
    return ThrowStatus(env, rc);
  }
  return TakeSavedBytes(env, bytes, len);
}

Napi::Value ThrowBindingStatus(Napi::Env env, fm_status_t code, const std::string& message,
                               const std::string& context) {
  if (env.IsExceptionPending()) {
    return env.Undefined();
  }
  return ThrowFormulonError(env, code, message.c_str(), context.c_str(), env.Undefined());
}

Napi::Value ThrowInvalidHandle(Napi::Env env) {
  if (env.IsExceptionPending()) {
    return env.Undefined();
  }
  return ThrowFormulonError(env, kBindingInvalidHandle, "the workbook is disposed", "", env.Undefined());
}

Napi::Value ThrowReentrant(Napi::Env env, const char* message) {
  if (env.IsExceptionPending()) {
    return env.Undefined();
  }
  return ThrowFormulonError(env, FM_STATUS_GRAPH_RECALC_REENTRANT, message, "", env.Undefined());
}

Napi::Value ValueOrThrow(Napi::Env env, fm_status_t rc, Napi::Value ok_value) {
  if (rc != 0) {
    return ThrowStatus(env, rc);
  }
  Workbook::RecordCurrentRawCallStatus(rc);
  return ok_value;
}

Napi::Value OptionalOrNull(Napi::Env env, fm_status_t rc, int32_t present, Napi::Value item) {
  Workbook::RecordCurrentRawCallStatus(rc);
  if (rc != 0) {
    return ThrowStatus(env, rc);
  }
  return present != 0 ? item : env.Null();
}

bool OptionalSettled(Napi::Env env, fm_status_t rc, int32_t present, Napi::Value* out) {
  Workbook::RecordCurrentRawCallStatus(rc);
  if (rc != 0) {
    *out = ThrowStatus(env, rc);
    return true;
  }
  if (present == 0) {
    *out = env.Null();
    return true;
  }
  return false;
}

bool CallSettled(Napi::Env env, fm_status_t rc, Napi::Value* out) {
  Workbook::RecordCurrentRawCallStatus(rc);
  if (env.IsExceptionPending()) {
    *out = env.Undefined();
    return true;
  }
  if (rc != 0) {
    *out = ThrowStatus(env, rc);
    return true;
  }
  return false;
}

Napi::Value CallResultOrThrow(Napi::Env env, fm_status_t rc, Napi::Value value) {
  Napi::Value settled;
  return CallSettled(env, rc, &settled) ? settled : value;
}

bool ReadRequiredInt32Value(Napi::Env env, const Napi::Value& value, const std::string& call, const std::string& path,
                            std::int32_t* out) {
  if (IsNullish(value)) {
    Napi::TypeError::New(env, formulon::binding::argument_message(call, path, "is required"))
        .ThrowAsJavaScriptException();
    return false;
  }
  if (!value.IsNumber()) {
    Napi::TypeError::New(env, formulon::binding::argument_message(call, path, "must be a number"))
        .ThrowAsJavaScriptException();
    return false;
  }
  const double number = NumberValue(value, 0.0);
  if (!IsIntegerIn(value, kInt32MinNumber, kInt32MaxNumber)) {
    ThrowIntegerRefusal(env, call, path, number, kInt32MinNumber);
    return false;
  }
  *out = static_cast<std::int32_t>(number);
  return true;
}

Napi::Value ValueToJs(Napi::Env env, const fm_value_t& v) {
  Napi::Object o = Napi::Object::New(env);
  o.Set("kind", Napi::Number::New(env, static_cast<int32_t>(v.kind)));
  switch (v.kind) {
    case FM_VALUE_KIND_NUMBER:
      o.Set("number", Napi::Number::New(env, v.u.number));
      break;
    case FM_VALUE_KIND_BOOL:
      o.Set("boolean", JsBool(env, v.u.boolean));
      break;
    case FM_VALUE_KIND_TEXT:
      o.Set("text", JsString(env, v.u.text));
      break;
    case FM_VALUE_KIND_ERROR:
      o.Set("errorCode", Napi::Number::New(env, v.u.error_code));
      break;
    case FM_VALUE_KIND_PICTURE:
      o.Set("pictureId", Napi::Number::New(env, v.u.picture_id));
      break;
    default:
      break;
  }
  return o;
}

Napi::Object ValueArrayToJs(Napi::Env env, const fm_value_array_t* array) {
  uint32_t rows = 0;
  uint32_t cols = 0;
  fm_value_array_get_dimensions(array, &rows, &cols);
  Napi::Array cells = Napi::Array::New(env, rows);
  for (uint32_t r = 0; r < rows; ++r) {
    Napi::Array js_row = Napi::Array::New(env, cols);
    for (uint32_t c = 0; c < cols; ++c) {
      fm_value_t v{};
      fm_value_array_get_value_at(array, static_cast<std::size_t>(r) * cols + c, &v);
      js_row.Set(c, ValueToJs(env, v));
    }
    cells.Set(r, js_row);
  }
  Napi::Object out = Napi::Object::New(env);
  out.Set("rows", Napi::Number::New(env, rows));
  out.Set("cols", Napi::Number::New(env, cols));
  out.Set("cells", cells);
  return out;
}

bool JsToValue(Napi::Env env, Napi::Value in, fm_value_t* out, std::string* text, bool throw_refusal) {
  *out = fm_value_t{};
  if (env.IsExceptionPending()) {
    return false;
  }
  if (!in.IsObject()) {
    return RejectValue(env, throw_refusal, "value", "must be an object");
  }
  const Napi::Object object = in.As<Napi::Object>();
  Napi::Value kind;
  if (!ValueField(env, object, "kind", &kind)) {
    return false;
  }
  if (!IsIntegerIn(kind, static_cast<double>(FM_VALUE_KIND_BLANK), static_cast<double>(FM_VALUE_KIND_PICTURE))) {
    return RejectValue(env, throw_refusal, "value.kind", "must be a ValueKind");
  }
  out->kind = static_cast<int32_t>(kind.As<Napi::Number>().DoubleValue());
  Napi::Value field;
  switch (out->kind) {
    case FM_VALUE_KIND_NUMBER:
      if (!ValueField(env, object, "number", &field)) {
        return false;
      }
      if (!field.IsNumber()) {
        return RejectValue(env, throw_refusal, "value.number", "must be a number");
      }
      out->u.number = field.As<Napi::Number>().DoubleValue();
      break;
    case FM_VALUE_KIND_BOOL:
      if (!ValueField(env, object, "boolean", &field)) {
        return false;
      }
      if (!field.IsBoolean()) {
        return RejectValue(env, throw_refusal, "value.boolean", "must be a boolean");
      }
      out->u.boolean = field.As<Napi::Boolean>().Value() ? 1 : 0;
      break;
    case FM_VALUE_KIND_TEXT:
      if (!ValueField(env, object, "text", &field)) {
        return false;
      }
      if (!field.IsString()) {
        return RejectValue(env, throw_refusal, "value.text", IsNullish(field) ? "is required" : "must be a string");
      }
      *text = ToUtf8KeepingLoneSurrogates(field.As<Napi::String>());
      out->u.text = text->c_str();
      break;
    case FM_VALUE_KIND_ERROR:
      if (!ValueField(env, object, "errorCode", &field)) {
        return false;
      }
      if (!field.IsNumber()) {
        return RejectValue(env, throw_refusal, "value.errorCode", "must be an ErrorCode");
      }
      if (!IsIntegerIn(field, kInt32MinNumber, kInt32MaxNumber)) {
        return RejectValueInteger(env, throw_refusal, "value.errorCode", field, kInt32MinNumber);
      }
      out->u.error_code = static_cast<int32_t>(field.As<Napi::Number>().DoubleValue());
      break;
    case FM_VALUE_KIND_PICTURE:
      if (!ValueField(env, object, "pictureId", &field)) {
        return false;
      }
      if (!field.IsNumber()) {
        return RejectValue(env, throw_refusal, "value.pictureId", "must be a picture id");
      }
      if (!IsIntegerIn(field, 0.0, kUint32MaxNumber)) {
        return RejectValueInteger(env, throw_refusal, "value.pictureId", field, 0.0);
      }
      out->u.picture_id = static_cast<uint32_t>(field.As<Napi::Number>().DoubleValue());
      break;
    default:
      break;
  }
  return true;
}

Napi::Object TranslatePivotCell(Napi::Env env, const fm_pivot_cell_info_t& cell) {
  Napi::Object out = Napi::Object::New(env);
  out.Set("row", Napi::Number::New(env, cell.row));
  out.Set("col", Napi::Number::New(env, cell.col));
  out.Set("value", ValueToJs(env, cell.value));
  out.Set("kind", Napi::Number::New(env, static_cast<int32_t>(cell.kind)));
  out.Set("depth", Napi::Number::New(env, cell.depth));
  out.Set("fieldName", JsStringOrNull(env, cell.field_name));
  out.Set("numberFormat", JsStringOrNull(env, cell.number_format));
  out.Set("expansion", cell.expansion != FM_PIVOT_CELL_EXPANSION_ABSENT
                           ? Napi::Value(Napi::Number::New(env, cell.expansion))
                           : env.Null());
  return out;
}

Napi::Object TranslateCfMatch(Napi::Env env, const fm_cf_match_info_t& m) {
  Napi::Object o = Napi::Object::New(env);
  o.Set("kind", Napi::Number::New(env, static_cast<int32_t>(m.kind)));
  o.Set("priority", Napi::Number::New(env, m.priority));
  // Each kind carries only its own fields.
  switch (m.kind) {
    case FM_CF_MATCH_KIND_DIFFERENTIAL_FORMAT:
      o.Set("dxfIndex", JsNumberOrNull(env, m.has_dxf_index, m.dxf_index));
      break;
    case FM_CF_MATCH_KIND_COLOR_SCALE:
      o.Set("color", ColorSpecToJs(env, m.color));
      break;
    case FM_CF_MATCH_KIND_DATA_BAR: {
      Napi::Object bar = Napi::Object::New(env);
      bar.Set("lengthPct", Napi::Number::New(env, m.bar_length_pct));
      bar.Set("axisPositionPct", Napi::Number::New(env, m.bar_axis_position_pct));
      bar.Set("isNegative", JsBool(env, m.bar_is_negative));
      bar.Set("fill", ColorSpecToJs(env, m.bar_fill));
      bar.Set("border",
              m.bar_border.kind != FM_COLOR_KIND_NONE ? Napi::Value(ColorSpecToJs(env, m.bar_border)) : env.Null());
      bar.Set("gradient", JsBool(env, m.bar_gradient));
      bar.Set("direction", Napi::Number::New(env, static_cast<int32_t>(m.bar_direction)));
      o.Set("bar", bar);
      break;
    }
    case FM_CF_MATCH_KIND_ICON_SET: {
      Napi::Object icon = Napi::Object::New(env);
      icon.Set("iconSet", Napi::Number::New(env, m.icon_set));
      icon.Set("iconIndex", Napi::Number::New(env, static_cast<int32_t>(m.icon_index)));
      o.Set("icon", icon);
      break;
    }
    default:
      break;
  }
  return o;
}

const uint8_t* BytesOrEmpty(const uint8_t* data, std::size_t len) {
  static const uint8_t kEmptyInput = 0;
  return len == 0 ? &kEmptyInput : data;
}

Napi::Object ColorSpecToJs(Napi::Env env, const fm_color_t& spec) {
  Napi::Object out = Napi::Object::New(env);
  out.Set("kind", Napi::Number::New(env, static_cast<uint32_t>(spec.kind)));
  out.Set("argb", Napi::Number::New(env, spec.argb));
  out.Set("theme", Napi::Number::New(env, spec.theme));
  out.Set("tint", Napi::Number::New(env, spec.tint));
  out.Set("indexed", Napi::Number::New(env, spec.indexed));
  return out;
}

Napi::Value ColorSpecOrNull(Napi::Env env, const fm_color_t& spec) {
  return spec.kind != FM_COLOR_KIND_NONE ? Napi::Value(ColorSpecToJs(env, spec)) : env.Null();
}

Napi::Object RangeToJs(Napi::Env env, const fm_cell_rect_t& r) {
  Napi::Object item = Napi::Object::New(env);
  item.Set("firstRow", Napi::Number::New(env, r.first_row));
  item.Set("firstCol", Napi::Number::New(env, r.first_col));
  item.Set("lastRow", Napi::Number::New(env, r.last_row));
  item.Set("lastCol", Napi::Number::New(env, r.last_col));
  return item;
}

Napi::Object SheetRangeToJs(Napi::Env env, std::size_t sheet, const fm_cell_rect_t& rect) {
  Napi::Object o = Napi::Object::New(env);
  o.Set("sheet", JsNumber(env, static_cast<double>(sheet)));
  o.Set("rect", RangeToJs(env, rect));
  return o;
}

Napi::Object SheetRangeToJs(Napi::Env env, const fm_sheet_rect_t& r) {
  return SheetRangeToJs(env, r.sheet_index, r.rect);
}

Napi::Object SpillInfoToJs(Napi::Env env, const fm_spill_info_t& spill) {
  Napi::Object out = Napi::Object::New(env);
  Napi::Object anchor = Napi::Object::New(env);
  anchor.Set("row", Napi::Number::New(env, spill.anchor.row));
  anchor.Set("col", Napi::Number::New(env, spill.anchor.col));
  out.Set("anchor", anchor);
  out.Set("blocked", JsBool(env, spill.blocked));
  out.Set("cause",
          spill.cause != FM_SPILL_CAUSE_ABSENT ? Napi::Value(Napi::Number::New(env, spill.cause)) : env.Null());
  out.Set("rect", RangeToJs(env, spill.rect));
  return out;
}

Napi::Value JsString(Napi::Env env, const char* s) {
  return Napi::String::New(env, s != nullptr ? s : "");
}

Napi::Value JsNumber(Napi::Env env, double v) {
  return Napi::Number::New(env, v);
}

Napi::Value JsBool(Napi::Env env, int32_t v) {
  return Napi::Boolean::New(env, v != 0);
}

Napi::Value JsTristate(Napi::Env env, int32_t v) {
  return Napi::Boolean::New(env, v == FM_TRISTATE_TRUE);
}

Napi::Value JsStringOrNull(Napi::Env env, const char* s) {
  return s != nullptr && s[0] != '\0' ? Napi::Value(Napi::String::New(env, s)) : env.Null();
}

Napi::Value JsStringOrNullIfNull(Napi::Env env, const char* s) {
  return s != nullptr ? JsString(env, s) : env.Null();
}

Napi::Value JsIndexOrNull(Napi::Env env, int32_t v) {
  return v >= 0 ? Napi::Value(Napi::Number::New(env, v)) : env.Null();
}

Napi::Value JsNumberOrNull(Napi::Env env, int32_t present, double v) {
  return present != 0 ? Napi::Value(Napi::Number::New(env, v)) : env.Null();
}

Napi::Value JsBoolOrNull(Napi::Env env, int32_t present, int32_t v) {
  return present != 0 ? JsBool(env, v) : env.Null();
}

Napi::Value PrintTitlesToJs(Napi::Env env, const fm_print_titles_t& titles) {
  if (titles.has_rows == 0 && titles.has_columns == 0) {
    return env.Null();
  }
  const auto span = [&](int32_t present, uint32_t first, uint32_t last) -> Napi::Value {
    if (present == 0) {
      return env.Null();
    }
    Napi::Object o = Napi::Object::New(env);
    o.Set("first", Napi::Number::New(env, first));
    o.Set("last", Napi::Number::New(env, last));
    return o;
  };
  Napi::Object out = Napi::Object::New(env);
  out.Set("rows", span(titles.has_rows, titles.first_row, titles.last_row));
  out.Set("columns", span(titles.has_columns, titles.first_col, titles.last_col));
  return out;
}

}  // namespace formulon_node
