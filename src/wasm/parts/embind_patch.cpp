// Readers that pull caller-supplied JS records and patch keys into `fm_*`
// structs through `JsNarrowNumericReader`, declared in `parts/embind_common.h`.

#include <emscripten/bind.h>
#include <emscripten/val.h>

#include <cstddef>
#include <cstdint>
#include <string>
#include <string_view>
#include <vector>

#include "c_api/binding_message.h"
#include "c_api/formulon_c.h"
#include "wasm/parts/embind_common.h"

namespace formulon {
namespace wasm {
namespace parts {

fm_cell_rect_t js_pull_range(const emscripten::val& v, JsNarrowNumericReader* reader, std::string_view field) {
  if (reader == nullptr) {
    return fm_cell_rect_t{};
  }
  fm_cell_rect_t m{};
  if (!reader->require_object(v, std::string(field).c_str())) {
    return m;
  }
  m.first_row = reader->required_u32(v, "firstRow", binding::field_path(field, "firstRow").c_str());
  m.first_col = reader->required_u32(v, "firstCol", binding::field_path(field, "firstCol").c_str());
  m.last_row = reader->required_u32(v, "lastRow", binding::field_path(field, "lastRow").c_str());
  m.last_col = reader->required_u32(v, "lastCol", binding::field_path(field, "lastCol").c_str());
  return m;
}

std::vector<fm_cell_rect_t> js_pull_range_array(const emscripten::val& array, const char* key,
                                                JsNarrowNumericReader* reader) {
  if (reader == nullptr) {
    return {};
  }
  std::vector<fm_cell_rect_t> out;
  if (!js_value_present(array)) {
    return out;
  }
  if (!reader->require_array(array, key)) {
    return out;
  }
  const uint32_t n = reader->length(array, key);
  if (!reader->ok()) {
    return out;
  }
  out.reserve(n);
  for (uint32_t i = 0; i < n; ++i) {
    const std::string element = binding::element_path(key, i);
    const emscripten::val range = reader->present_element(array, i, element.c_str());
    if (!reader->ok()) {
      return out;
    }
    out.push_back(js_pull_range(range, reader, element));
  }
  return out;
}

fm_color_t js_pull_color_spec(const emscripten::val& v, const char* key, JsNarrowNumericReader* reader,
                              std::string_view parent) {
  if (reader == nullptr) {
    return fm_color_t{};
  }
  const std::string field = binding::field_path(parent, key);
  const emscripten::val f = reader->value(v, key, field.c_str());
  return js_pull_color_spec_value(f, field.c_str(), reader);
}

fm_color_t js_pull_color_spec_value(const emscripten::val& f, const char* field, JsNarrowNumericReader* reader) {
  fm_color_t spec{};
  if (reader == nullptr || !reader->ok() || !js_value_present(f)) {
    return spec;
  }
  if (!reader->require_object(f, field)) {
    return spec;
  }
  const std::string kind_path = binding::field_path(field, "kind");
  spec.kind = reader->required_i32(f, "kind", kind_path.c_str());
  spec.argb = reader->u32(f, "argb", 0U, binding::field_path(field, "argb").c_str());
  spec.theme = reader->u32(f, "theme", 0U, binding::field_path(field, "theme").c_str());
  spec.tint = reader->number(f, "tint", 0.0, binding::field_path(field, "tint").c_str());
  spec.indexed = reader->u32(f, "indexed", 0U, binding::field_path(field, "indexed").c_str());
  return spec;
}

fm_border_side_t js_pull_border_side(const emscripten::val& v, std::string_view field, JsNarrowNumericReader* reader) {
  fm_border_side_t s{};
  if (reader == nullptr || !js_value_present(v)) {
    return s;
  }
  s.style = reader->i32(v, "style", 0, binding::field_path(field, "style").c_str());
  s.color = js_pull_color_spec(v, "color", reader, field);
  return s;
}

JsPatchKey js_patch_key(JsNarrowNumericReader& reader, const emscripten::val& value, const char* field, bool nullable) {
  if (!reader.ok() || value.isUndefined()) {
    return JsPatchKey::kKeep;
  }
  if (value.isNull()) {
    if (nullable) {
      return JsPatchKey::kClear;
    }
    reader.fail_null(field);
    return JsPatchKey::kKeep;
  }
  return JsPatchKey::kSet;
}

void js_patch_flag(JsNarrowNumericReader& reader, const emscripten::val& owner, const char* key, const char* field,
                   fm_patch_op_t* op, int32_t* value) {
  const emscripten::val v = reader.value(owner, key, field);
  if (js_patch_key(reader, v, field, false) != JsPatchKey::kSet) {
    return;
  }
  *op = FM_PATCH_OP_SET;
  *value = reader.boolean_value(v, false) ? 1 : 0;
}

bool js_patch_begin(JsNarrowNumericReader& reader, const emscripten::val& owner, const char* key, const char* field,
                    bool nullable, fm_patch_op_t* op, emscripten::val* v) {
  *v = reader.value(owner, key, field);
  switch (js_patch_key(reader, *v, field, nullable)) {
    case JsPatchKey::kClear:
      *op = FM_PATCH_OP_CLEAR;
      return false;
    case JsPatchKey::kSet:
      *op = FM_PATCH_OP_SET;
      return true;
    case JsPatchKey::kKeep:
      break;
  }
  return false;
}

void js_patch_string(JsNarrowNumericReader& reader, const emscripten::val& owner, const char* key, const char* field,
                     bool nullable, std::string& storage, fm_patch_op_t* op, const char** value) {
  emscripten::val v;
  if (js_patch_begin(reader, owner, key, field, nullable, op, &v)) {
    *value = reader.optional_string_value(v, storage, field);
  }
}

void js_patch_number(JsNarrowNumericReader& reader, const emscripten::val& owner, const char* key, const char* field,
                     bool nullable, fm_patch_op_t* op, double* value) {
  emscripten::val v;
  if (js_patch_begin(reader, owner, key, field, nullable, op, &v)) {
    *value = reader.number_value(v, 0.0, field);
  }
}

void js_patch_int(JsNarrowNumericReader& reader, const emscripten::val& owner, const char* key, const char* field,
                  bool nullable, fm_patch_op_t* op, int32_t* value) {
  emscripten::val v;
  if (js_patch_begin(reader, owner, key, field, nullable, op, &v)) {
    *value = reader.i32_value(v, 0, field);
  }
}

void js_patch_u32(JsNarrowNumericReader& reader, const emscripten::val& owner, const char* key, const char* field,
                  bool nullable, fm_patch_op_t* op, uint32_t* value) {
  emscripten::val v;
  if (js_patch_begin(reader, owner, key, field, nullable, op, &v)) {
    *value = reader.u32_value(v, 0U, field);
  }
}

void js_patch_position(JsNarrowNumericReader& reader, const emscripten::val& owner, const char* key, const char* field,
                       bool nullable, fm_patch_op_t* op, uint32_t* value) {
  emscripten::val v;
  if (js_patch_begin(reader, owner, key, field, nullable, op, &v)) {
    *value = reader.position_value(v, 0U, field);
  }
}

int32_t js_tristate(JsNarrowNumericReader& reader, const emscripten::val& owner, const char* key, const char* field) {
  const emscripten::val value = reader.value(owner, key, field);
  if (!reader.ok() || !js_value_present(value)) {
    return FM_TRISTATE_DEFAULT;
  }
  return js_tristate_of(reader.boolean_value(value, false));
}

}  // namespace parts
}  // namespace wasm
}  // namespace formulon
