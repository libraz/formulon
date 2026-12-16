// Projections of `fm_*` records and values into JS objects, declared in
// `parts/embind_common.h`: the read side of every binding call.

#include <emscripten/bind.h>
#include <emscripten/val.h>

#include <cstddef>
#include <cstdint>
#include <string>
#include <string_view>

#include "c_api/binding_message.h"
#include "c_api/formulon_c.h"
#include "wasm/parts/embind_common.h"

namespace formulon {
namespace wasm {
namespace parts {

fm_status_t js_collect_list(const fm_workbook_t* handle, size_t sheet, JsListCount count, JsListItem item,
                            emscripten::val& list) {
  if (handle == nullptr) {
    return kBindingInvalidHandle;
  }
  size_t n = 0;
  fm_status_t rc = count(handle, sheet, &n);
  for (size_t i = 0; rc == 0 && i < n; ++i) {
    emscripten::val entry = emscripten::val::undefined();
    rc = item(handle, sheet, i, &entry);
    if (rc == 0) {
      list.set(i, entry);
    }
  }
  return rc;
}

emscripten::val js_list_or_undefined(const fm_workbook_t* handle, size_t sheet, JsListCount count, JsListItem item) {
  emscripten::val list = emscripten::val::array();
  if (!succeeded(js_collect_list(handle, sheet, count, item, list))) {
    return emscripten::val::undefined();
  }
  return list;
}

double js_count(const fm_workbook_t* handle, size_t sheet, JsListCount count) {
  size_t n = 0;
  if (!succeeded(handle != nullptr ? count(handle, sheet, &n) : kBindingInvalidHandle)) {
    return 0.0;
  }
  return static_cast<double>(n);
}

double count_or_zero(fm_status_t rc, const std::size_t& count) {
  return succeeded(rc) ? static_cast<double>(count) : 0.0;
}

emscripten::val value_to_val(const fm_value_t& v) {
  emscripten::val out = emscripten::val::object();
  out.set("kind", static_cast<int32_t>(v.kind));
  switch (v.kind) {
    case FM_VALUE_KIND_NUMBER:
      out.set("number", v.u.number);
      break;
    case FM_VALUE_KIND_BOOL:
      out.set("boolean", v.u.boolean != 0);
      break;
    case FM_VALUE_KIND_TEXT:
      out.set("text", string_from_cstr(v.u.text));
      break;
    case FM_VALUE_KIND_ERROR:
      out.set("errorCode", v.u.error_code);
      break;
    case FM_VALUE_KIND_PICTURE:
      out.set("pictureId", v.u.picture_id);
      break;
    case FM_VALUE_KIND_BLANK:
    case FM_VALUE_KIND_ARRAY:
    case FM_VALUE_KIND_REF:
    case FM_VALUE_KIND_LAMBDA:
    default:
      // Other variants carry no payload across this boundary.
      break;
  }
  return out;
}

emscripten::val value_array_to_val(const fm_value_array_t* array) {
  uint32_t rows = 0;
  uint32_t cols = 0;
  fm_value_array_get_dimensions(array, &rows, &cols);
  emscripten::val cells = emscripten::val::array();
  for (uint32_t r = 0; r < rows; ++r) {
    emscripten::val row = emscripten::val::array();
    for (uint32_t c = 0; c < cols; ++c) {
      fm_value_t v{};
      fm_value_array_get_value_at(array, static_cast<std::size_t>(r) * cols + c, &v);
      row.set(c, value_to_val(v));
    }
    cells.set(r, row);
  }
  emscripten::val out = emscripten::val::object();
  out.set("rows", rows);
  out.set("cols", cols);
  out.set("cells", cells);
  return out;
}

emscripten::val translate_cf_match(const fm_cf_match_info_t& m) {
  emscripten::val out = emscripten::val::object();
  out.set("kind", static_cast<int32_t>(m.kind));
  out.set("priority", m.priority);
  switch (m.kind) {
    case FM_CF_MATCH_KIND_DIFFERENTIAL_FORMAT:
      js_set_present_or_null(out, "dxfIndex", m.has_dxf_index, m.dxf_index);
      break;
    case FM_CF_MATCH_KIND_COLOR_SCALE:
      out.set("color", js_color_spec(m.color));
      break;
    case FM_CF_MATCH_KIND_DATA_BAR: {
      emscripten::val bar = emscripten::val::object();
      bar.set("lengthPct", m.bar_length_pct);
      bar.set("axisPositionPct", m.bar_axis_position_pct);
      bar.set("isNegative", m.bar_is_negative != 0);
      bar.set("fill", js_color_spec(m.bar_fill));
      bar.set("border", js_color_spec_or_null(m.bar_border));
      bar.set("gradient", m.bar_gradient != 0);
      bar.set("direction", static_cast<int32_t>(m.bar_direction));
      out.set("bar", bar);
      break;
    }
    case FM_CF_MATCH_KIND_ICON_SET: {
      emscripten::val icon = emscripten::val::object();
      icon.set("iconSet", m.icon_set);
      icon.set("iconIndex", static_cast<int32_t>(m.icon_index));
      out.set("icon", icon);
      break;
    }
    default:
      break;
  }
  return out;
}

emscripten::val cell_rect_to_val(const fm_cell_rect_t& m) {
  emscripten::val item = emscripten::val::object();
  item.set("firstRow", m.first_row);
  item.set("firstCol", m.first_col);
  item.set("lastRow", m.last_row);
  item.set("lastCol", m.last_col);
  return item;
}

emscripten::val spill_info_to_val(const fm_spill_info_t& info) {
  emscripten::val item = emscripten::val::object();
  emscripten::val anchor = emscripten::val::object();
  anchor.set("row", info.anchor.row);
  anchor.set("col", info.anchor.col);
  item.set("anchor", anchor);
  item.set("blocked", info.blocked != 0);
  js_set_unless_absent(item, "cause", info.cause, FM_SPILL_CAUSE_ABSENT);
  item.set("rect", cell_rect_to_val(info.rect));
  return item;
}

emscripten::val cell_rects_to_val(const fm_cell_rect_t* rects, std::size_t count) {
  emscripten::val arr = emscripten::val::array();
  for (std::size_t i = 0; i < count; ++i) {
    arr.call<void>("push", cell_rect_to_val(rects[i]));
  }
  return arr;
}

emscripten::val pivot_cell_to_val(const fm_pivot_cell_info_t& cell) {
  emscripten::val item = emscripten::val::object();
  item.set("row", cell.row);
  item.set("col", cell.col);
  item.set("value", value_to_val(cell.value));
  item.set("kind", static_cast<int32_t>(cell.kind));
  item.set("depth", cell.depth);
  js_set_cstr_or_null(item, "fieldName", cell.field_name);
  js_set_cstr_or_null(item, "numberFormat", cell.number_format);
  js_set_unless_absent(item, "expansion", cell.expansion, FM_PIVOT_CELL_EXPANSION_ABSENT);
  return item;
}

emscripten::val bytes_to_val(const uint8_t* data, std::size_t len) {
  emscripten::val u8 = emscripten::val::global("Uint8Array").new_(len);
  if (len != 0) {
    // The destination is a standalone JS buffer; `set` copies the transient
    // WASM view before the caller releases its C++ storage.
    u8.call<void>("set", emscripten::val(emscripten::typed_memory_view(len, data)));
  }
  return u8;
}

emscripten::val snapshot_bytes(fm_status_t rc, uint8_t* data, std::size_t len) {
  emscripten::val bytes = succeeded(rc) ? bytes_to_val(data, len) : emscripten::val::undefined();
  fm_buffer_destroy(data);
  return bytes;
}

std::string string_from_cstr(const char* s) {
  return s != nullptr ? std::string(s) : std::string();
}

void js_set_cstr(emscripten::val& o, const char* key, const char* s) {
  o.set(key, string_from_cstr(s));
}

void js_set_cstr_fields(emscripten::val& o, const JsStrField* fields, std::size_t n) {
  for (std::size_t i = 0; i < n; ++i) {
    js_set_cstr(o, fields[i].key, fields[i].value);
  }
}

emscripten::val print_titles_to_val(const fm_print_titles_t& titles) {
  if (titles.has_rows == 0 && titles.has_columns == 0) {
    return emscripten::val::null();
  }
  const auto span = [](int32_t present, uint32_t first, uint32_t last) {
    if (present == 0) {
      return emscripten::val::null();
    }
    emscripten::val o = emscripten::val::object();
    o.set("first", first);
    o.set("last", last);
    return o;
  };
  emscripten::val out = emscripten::val::object();
  out.set("rows", span(titles.has_rows, titles.first_row, titles.last_row));
  out.set("columns", span(titles.has_columns, titles.first_col, titles.last_col));
  return out;
}

emscripten::val cstr_or_null(const char* s) {
  return s != nullptr && s[0] != '\0' ? emscripten::val(std::string(s)) : emscripten::val::null();
}

void js_set_unless_absent(emscripten::val& o, const char* key, int32_t value, int32_t absent) {
  o.set(key, value != absent ? emscripten::val(value) : emscripten::val::null());
}

emscripten::val js_cstr_nullable(const char* s) {
  return s != nullptr ? emscripten::val(std::string(s)) : emscripten::val::null();
}

void js_set_cstr_or_null(emscripten::val& o, const char* key, const char* s) {
  o.set(key, cstr_or_null(s));
}

void js_set_cstr_or_null_fields(emscripten::val& o, const JsStrField* fields, std::size_t n) {
  for (std::size_t i = 0; i < n; ++i) {
    js_set_cstr_or_null(o, fields[i].key, fields[i].value);
  }
}

emscripten::val js_color_spec(const fm_color_t& spec) {
  emscripten::val o = emscripten::val::object();
  o.set("kind", static_cast<uint32_t>(spec.kind));
  o.set("argb", spec.argb);
  o.set("theme", spec.theme);
  o.set("tint", spec.tint);
  o.set("indexed", spec.indexed);
  return o;
}

emscripten::val js_color_spec_or_null(const fm_color_t& spec) {
  return spec.kind != FM_COLOR_KIND_NONE ? js_color_spec(spec) : emscripten::val::null();
}

emscripten::val sheet_rect_to_val(uint32_t sheet, const fm_cell_rect_t& rect) {
  emscripten::val o = emscripten::val::object();
  o.set("sheet", sheet);
  o.set("rect", cell_rect_to_val(rect));
  return o;
}

emscripten::val js_border_side(const fm_border_side_t& s) {
  emscripten::val o = emscripten::val::object();
  o.set("style", static_cast<uint32_t>(s.style));
  o.set("color", js_color_spec(s.color));
  return o;
}

}  // namespace parts
}  // namespace wasm
}  // namespace formulon
