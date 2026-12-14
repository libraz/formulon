//
// JsWorkbook drawing-shape and sparkline-group surface: reading, inserting and
// updating the shapes of a sheet's drawing, and the sparkline groups of its
// worksheet extension list.

#include <emscripten/val.h>

#include <cstdint>
#include <deque>
#include <string>
#include <vector>

#include "c_api/formulon_c.h"
#include "wasm/parts/embind_common.h"
#include "wasm/parts/workbook.h"

namespace formulon {
namespace wasm {
namespace parts {

namespace {

constexpr const char* kSparklineColorKeys[] = {"colorSeries", "colorNegative", "colorAxis", "colorMarkers",
                                               "colorFirst",  "colorLast",     "colorHigh", "colorLow"};

/// True when `owner[key]` is neither undefined nor null.
bool present(JsNarrowNumericReader& reader, const emscripten::val& owner, const char* key) {
  return reader.ok() && js_value_present(reader.value(owner, key, key));
}

emscripten::val connection_to_val(int32_t has, const fm_shape_connection_t& connection) {
  if (has == 0) {
    return emscripten::val::null();
  }
  emscripten::val o = emscripten::val::object();
  o.set("objectId", connection.object_id);
  o.set("siteIndex", connection.site_index);
  return o;
}

/// The `DrawingColor` of `color`, `null` when it states none.
emscripten::val drawing_color_val(const fm_drawing_color_t& color) {
  return color.base.kind == FM_COLOR_KIND_NONE ? emscripten::val::null() : drawing_color_to_val(color);
}

/// `value` when `has` is set, else `null`.
emscripten::val optional_number(int32_t has, double value) {
  return has != 0 ? emscripten::val(value) : emscripten::val::null();
}

emscripten::val shape_to_val(const fm_shape_info_t& s) {
  emscripten::val o = emscripten::val::object();
  o.set("objectId", s.object_id);
  o.set("kind", s.kind);
  o.set("presetGeometry", cstr_or_null(s.preset_geometry));
  js_set_cstr_fields(o, {{"text", s.text}});
  o.set("textBox", s.text_box != 0);
  o.set("fill", chart_fill_to_val(s.fill));
  o.set("line", chart_line_to_val(s.line));
  o.set("rotationDeg", s.rotation_deg);
  o.set("flipH", s.flip_h != 0);
  o.set("flipV", s.flip_v != 0);
  o.set("startConnection", connection_to_val(s.has_start_connection, s.start_connection));
  o.set("endConnection", connection_to_val(s.has_end_connection, s.end_connection));
  emscripten::val adjust = emscripten::val::object();
  for (uint32_t i = 0; i < s.adjust_values_count; ++i) {
    adjust.set(s.adjust_values[i].name, s.adjust_values[i].value);
  }
  o.set("adjustValues", adjust);
  o.set("textVert", s.text_vert == FM_SHAPE_TEXT_VERT_ABSENT ? emscripten::val::null() : emscripten::val(s.text_vert));
  o.set("textAnchor",
        s.text_anchor == FM_SHAPE_TEXT_ANCHOR_ABSENT ? emscripten::val::null() : emscripten::val(s.text_anchor));
  o.set("textAlign",
        s.text_align == FM_SHAPE_TEXT_ALIGN_ABSENT ? emscripten::val::null() : emscripten::val(s.text_align));
  o.set("textInsetLeftPt", optional_number(s.has_text_inset_left_pt, s.text_inset_left_pt));
  o.set("textInsetTopPt", optional_number(s.has_text_inset_top_pt, s.text_inset_top_pt));
  o.set("textInsetRightPt", optional_number(s.has_text_inset_right_pt, s.text_inset_right_pt));
  o.set("textInsetBottomPt", optional_number(s.has_text_inset_bottom_pt, s.text_inset_bottom_pt));
  o.set("fontSizePt", optional_number(s.has_font_size_pt, s.font_size_pt));
  o.set("fontColor", drawing_color_val(s.font_color));
  return o;
}

/// Reads the optional boolean flip `owner[key]` as an `fm_tristate_t`; `null` is a type error, an omitted key is
/// `FM_TRISTATE_DEFAULT`.
int32_t pull_flip(JsNarrowNumericReader& reader, const emscripten::val& owner, const char* key, const char* field) {
  const emscripten::val value = reader.value(owner, key, field);
  if (!reader.ok() || value.isUndefined()) {
    return FM_TRISTATE_DEFAULT;
  }
  if (value.isNull()) {
    reader.fail_null(field);
    return FM_TRISTATE_DEFAULT;
  }
  return reader.boolean_value(value, false, field) ? FM_TRISTATE_TRUE : FM_TRISTATE_FALSE;
}

struct ShapeText {
  std::string name;
  std::string description;
  std::string preset_geometry;
  std::string text;
  /// Owns the paint transforms and the adjust-value names the records point into.
  ChartPatchArena arena;
  std::vector<fm_shape_adjust_t> adjust;
  std::vector<fm_shape_adjust_patch_t> adjust_patch;
};

/// Calls `each(name, value, path)` for every own key of `owner.adjustValues` whose value is not `undefined`; the names
/// live in `names`. `null` for the whole map is a type error.
template <class Each>
void for_each_adjust(JsNarrowNumericReader& reader, const emscripten::val& owner, const char* field,
                     std::deque<std::string>& names, Each each) {
  const emscripten::val map = reader.value(owner, "adjustValues", field);
  if (!reader.ok() || map.isUndefined()) {
    return;
  }
  if (map.isNull()) {
    reader.fail_null(field);
    return;
  }
  const emscripten::val keys = reader.own_keys(map, field);
  const uint32_t count = reader.length(keys, field);
  for (uint32_t i = 0; i < count && reader.ok(); ++i) {
    names.push_back(reader.string_value(reader.array_element(keys, i, field), field));
    const std::string path = std::string(field) + "." + names.back();
    const emscripten::val value = reader.value(map, names.back().c_str(), path.c_str());
    if (reader.ok() && !value.isUndefined()) {
      each(names.back().c_str(), value, path.c_str());
    }
  }
}

/// Reads the optional `owner.textVert` into `*has` / `*value`; `null` is as omitted.
void pull_text_vert(JsNarrowNumericReader& reader, const emscripten::val& owner, int32_t* has, int32_t* value) {
  const emscripten::val v = reader.value(owner, "textVert", "spec.textVert");
  if (!reader.ok() || !js_value_present(v)) {
    return;
  }
  *has = 1;
  *value = reader.i32_value(v, 0, "spec.textVert");
}

/// Reads the optional `owner[key]` as a `has` flag and an enum or number; `null` is as omitted.
template <class T, class Read>
void pull_text_key(JsNarrowNumericReader& reader, const emscripten::val& owner, const char* key, int32_t* has, T* value,
                   Read read) {
  const std::string path = std::string("spec.") + key;
  const emscripten::val v = reader.value(owner, key, path.c_str());
  if (!reader.ok() || !js_value_present(v)) {
    return;
  }
  *has = 1;
  *value = read(v, path.c_str());
}

/// Reads the eight text keys of a shape spec; `fontColor` is a `DrawingColorInput`, `null` as omitted.
void pull_text_props_spec(JsNarrowNumericReader& reader, const emscripten::val& spec, fm_shape_spec_t* s,
                          ChartPatchArena& arena) {
  const auto i32 = [&](const emscripten::val& v, const char* path) { return reader.i32_value(v, 0, path); };
  const auto num = [&](const emscripten::val& v, const char* path) { return reader.number_value(v, 0.0, path); };
  pull_text_key(reader, spec, "textAnchor", &s->has_text_anchor, &s->text_anchor, i32);
  pull_text_key(reader, spec, "textAlign", &s->has_text_align, &s->text_align, i32);
  pull_text_key(reader, spec, "textInsetLeftPt", &s->has_text_inset_left_pt, &s->text_inset_left_pt, num);
  pull_text_key(reader, spec, "textInsetTopPt", &s->has_text_inset_top_pt, &s->text_inset_top_pt, num);
  pull_text_key(reader, spec, "textInsetRightPt", &s->has_text_inset_right_pt, &s->text_inset_right_pt, num);
  pull_text_key(reader, spec, "textInsetBottomPt", &s->has_text_inset_bottom_pt, &s->text_inset_bottom_pt, num);
  pull_text_key(reader, spec, "fontSizePt", &s->has_font_size_pt, &s->font_size_pt, num);
  const emscripten::val color = reader.value(spec, "fontColor", "spec.fontColor");
  if (reader.ok() && js_value_present(color)) {
    s->font_color = read_drawing_color(reader, arena, color, "spec.fontColor");
  }
}

/// Reads the eight text keys of a shape patch: omitted keeps, `null` clears, a value sets.
void pull_text_props_patch(JsNarrowNumericReader& reader, const emscripten::val& patch, fm_shape_patch_t* s,
                           ChartPatchArena& arena) {
  const auto field = [](const char* key) { return std::string("patch.") + key; };
  const auto i32 = [&](const char* key, fm_patch_op_t* op, int32_t* value) {
    const std::string path = field(key);
    js_patch_value(reader, patch, key, path.c_str(), true, op, value,
                   [&](const emscripten::val& v) { return reader.i32_value(v, 0, path.c_str()); });
  };
  const auto num = [&](const char* key, fm_patch_op_t* op, double* value) {
    const std::string path = field(key);
    js_patch_value(reader, patch, key, path.c_str(), true, op, value,
                   [&](const emscripten::val& v) { return reader.number_value(v, 0.0, path.c_str()); });
  };
  i32("textAnchor", &s->text_anchor_op, &s->text_anchor);
  i32("textAlign", &s->text_align_op, &s->text_align);
  num("textInsetLeftPt", &s->text_inset_left_pt_op, &s->text_inset_left_pt);
  num("textInsetTopPt", &s->text_inset_top_pt_op, &s->text_inset_top_pt);
  num("textInsetRightPt", &s->text_inset_right_pt_op, &s->text_inset_right_pt);
  num("textInsetBottomPt", &s->text_inset_bottom_pt_op, &s->text_inset_bottom_pt);
  num("fontSizePt", &s->font_size_pt_op, &s->font_size_pt);
  const emscripten::val color = reader.value(patch, "fontColor", "patch.fontColor");
  if (!reader.ok() || color.isUndefined()) {
    return;
  }
  if (color.isNull()) {
    s->font_color_op = FM_PATCH_OP_CLEAR;
    return;
  }
  s->font_color = read_drawing_color(reader, arena, color, "patch.fontColor");
  s->font_color_op = FM_PATCH_OP_SET;
}

/// Reads the shape fields `patch` carries; an omitted field is `KEEP`. `fill` / `line` take the chart paint
/// patches, `null` there removing the shape's own paint; `null` on any other shape field is a type error.
fm_shape_patch_t pull_shape_patch(JsNarrowNumericReader& reader, const emscripten::val& patch, ShapeText& store) {
  fm_shape_patch_t s = FM_STRUCT_INIT(fm_shape_patch_t);
  js_patch_string(reader, patch, "presetGeometry", "patch.presetGeometry", false, store.preset_geometry,
                  &s.preset_geometry_op, &s.preset_geometry);
  js_patch_string(reader, patch, "text", "patch.text", false, store.text, &s.text_op, &s.text);
  js_patch_value(reader, patch, "textBox", "patch.textBox", false, &s.text_box_op, &s.text_box,
                 [&](const emscripten::val& v) { return reader.boolean_value(v, false) ? 1 : 0; });
  pull_chart_fill_patch(reader, store.arena, patch, "patch", &s.fill);
  pull_chart_line_patch(reader, store.arena, patch, "patch", &s.line);
  js_patch_value(reader, patch, "rotationDeg", "patch.rotationDeg", false, &s.rotation_deg_op, &s.rotation_deg,
                 [&](const emscripten::val& v) { return reader.number_value(v, 0.0, "patch.rotationDeg"); });
  js_patch_value(reader, patch, "flipH", "patch.flipH", false, &s.flip_h_op, &s.flip_h,
                 [&](const emscripten::val& v) { return reader.boolean_value(v, false, "patch.flipH") ? 1 : 0; });
  js_patch_value(reader, patch, "flipV", "patch.flipV", false, &s.flip_v_op, &s.flip_v,
                 [&](const emscripten::val& v) { return reader.boolean_value(v, false, "patch.flipV") ? 1 : 0; });
  for_each_adjust(reader, patch, "patch.adjustValues", store.arena,
                  [&](const char* name, const emscripten::val& v, const char* path) {
                    fm_shape_adjust_patch_t entry{};
                    entry.name = name;
                    if (v.isNull()) {
                      entry.value_op = FM_PATCH_OP_CLEAR;
                    } else {
                      entry.value_op = FM_PATCH_OP_SET;
                      entry.value = reader.i32_value(v, 0, path);
                    }
                    store.adjust_patch.push_back(entry);
                  });
  if (!store.adjust_patch.empty()) {
    s.adjust_values = store.adjust_patch.data();
    s.adjust_values_count = static_cast<uint32_t>(store.adjust_patch.size());
  }
  js_patch_value(reader, patch, "textVert", "patch.textVert", true, &s.text_vert_op, &s.text_vert,
                 [&](const emscripten::val& v) { return reader.i32_value(v, 0, "patch.textVert"); });
  pull_text_props_patch(reader, patch, &s, store.arena);
  return s;
}

/// Reads a shape spec: the placement keys (`name`, `description`, `hidden`, `anchor`) and the shape fields; an
/// absent key takes the default of a new shape.
fm_shape_spec_t pull_shape_spec(JsNarrowNumericReader& reader, const emscripten::val& spec, ShapeText& store) {
  fm_shape_spec_t s = FM_STRUCT_INIT(fm_shape_spec_t);
  s.placement = pull_drawing_placement(reader, spec, "spec", store.name, store.description);
  s.fill = pull_chart_fill(reader, store.arena, spec, "spec");
  s.line = pull_chart_line(reader, store.arena, spec, "spec");
  s.rotation_deg = reader.number(spec, "rotationDeg", 0.0, "spec.rotationDeg");
  s.text_box = reader.boolean(spec, "textBox", false, "spec.textBox") ? 1 : 0;
  s.preset_geometry = reader.optional_string(spec, "presetGeometry", store.preset_geometry, "spec.presetGeometry");
  s.text = reader.optional_string(spec, "text", store.text, "spec.text");
  s.flip_h = pull_flip(reader, spec, "flipH", "spec.flipH");
  s.flip_v = pull_flip(reader, spec, "flipV", "spec.flipV");
  for_each_adjust(reader, spec, "spec.adjustValues", store.arena,
                  [&](const char* name, const emscripten::val& v, const char* path) {
                    if (v.isNull()) {
                      reader.fail_null(path);
                      return;
                    }
                    store.adjust.push_back(fm_shape_adjust_t{name, reader.i32_value(v, 0, path)});
                  });
  if (!store.adjust.empty()) {
    s.adjust_values = store.adjust.data();
    s.adjust_values_count = static_cast<uint32_t>(store.adjust.size());
  }
  pull_text_vert(reader, spec, &s.has_text_vert, &s.text_vert);
  pull_text_props_spec(reader, spec, &s, store.arena);
  return s;
}

fm_color_t* group_color(fm_sparkline_group_t& g, std::size_t i) {
  fm_color_t* const colors[] = {&g.color_series, &g.color_negative, &g.color_axis, &g.color_markers,
                                &g.color_first,  &g.color_last,     &g.color_high, &g.color_low};
  return colors[i];
}

emscripten::val sparkline_group_to_val(fm_sparkline_group_t g, emscripten::val sparklines) {
  emscripten::val o = emscripten::val::object();
  js_set_cstr_fields(o, {{"id", g.id}});
  for (std::size_t i = 0; i < 8U; ++i) {
    o.set(kSparklineColorKeys[i], js_color_spec_or_null(*group_color(g, i)));
  }
  o.set("type", g.type);
  o.set("markers", g.markers != 0);
  o.set("high", g.high != 0);
  o.set("low", g.low != 0);
  o.set("first", g.first != 0);
  o.set("last", g.last != 0);
  o.set("negative", g.negative != 0);
  o.set("displayXAxis", g.display_x_axis != 0);
  o.set("displayHidden", g.display_hidden != 0);
  o.set("rightToLeft", g.right_to_left != 0);
  o.set("minAxisType", g.min_axis_type);
  o.set("maxAxisType", g.max_axis_type);
  o.set("manualMin", g.has_manual_min != 0 ? emscripten::val(g.manual_min) : emscripten::val::null());
  o.set("manualMax", g.has_manual_max != 0 ? emscripten::val(g.manual_max) : emscripten::val::null());
  o.set("dateAxis", g.date_axis != 0);
  js_set_cstr_or_null(o, "dateAxisRef", g.date_axis_ref);
  o.set("lineWidthPt", g.line_width_pt);
  o.set("emptyCellsAs", g.empty_cells_as);
  o.set("sparklines", sparklines);
  return o;
}

/// Reads a group spec; absent keys take the defaults of a new line group.
fm_sparkline_group_t pull_group(JsNarrowNumericReader& reader, const emscripten::val& spec, std::string& ref_store) {
  fm_sparkline_group_t g = FM_STRUCT_INIT(fm_sparkline_group_t);
  for (std::size_t i = 0; i < 8U; ++i) {
    *group_color(g, i) = js_pull_color_spec(spec, kSparklineColorKeys[i], &reader);
  }
  g.type = reader.i32(spec, "type", FM_SPARKLINE_TYPE_LINE, "spec.type");
  g.markers = reader.boolean(spec, "markers", false, "spec.markers") ? 1 : 0;
  g.high = reader.boolean(spec, "high", false, "spec.high") ? 1 : 0;
  g.low = reader.boolean(spec, "low", false, "spec.low") ? 1 : 0;
  g.first = reader.boolean(spec, "first", false, "spec.first") ? 1 : 0;
  g.last = reader.boolean(spec, "last", false, "spec.last") ? 1 : 0;
  g.negative = reader.boolean(spec, "negative", false, "spec.negative") ? 1 : 0;
  g.display_x_axis = reader.boolean(spec, "displayXAxis", false, "spec.displayXAxis") ? 1 : 0;
  g.display_hidden = reader.boolean(spec, "displayHidden", false, "spec.displayHidden") ? 1 : 0;
  g.right_to_left = reader.boolean(spec, "rightToLeft", false, "spec.rightToLeft") ? 1 : 0;
  g.min_axis_type = reader.i32(spec, "minAxisType", FM_SPARKLINE_AXIS_TYPE_INDIVIDUAL, "spec.minAxisType");
  g.max_axis_type = reader.i32(spec, "maxAxisType", FM_SPARKLINE_AXIS_TYPE_INDIVIDUAL, "spec.maxAxisType");
  if (present(reader, spec, "manualMin")) {
    g.has_manual_min = 1;
    g.manual_min = reader.number(spec, "manualMin", 0.0, "spec.manualMin");
  }
  if (present(reader, spec, "manualMax")) {
    g.has_manual_max = 1;
    g.manual_max = reader.number(spec, "manualMax", 0.0, "spec.manualMax");
  }
  g.date_axis = reader.boolean(spec, "dateAxis", false, "spec.dateAxis") ? 1 : 0;
  g.date_axis_ref = reader.optional_string(spec, "dateAxisRef", ref_store, "spec.dateAxisRef");
  g.line_width_pt = reader.number(spec, "lineWidthPt", 0.75, "spec.lineWidthPt");
  g.empty_cells_as = reader.i32(spec, "emptyCellsAs", FM_BLANKS_AS_GAP, "spec.emptyCellsAs");
  return g;
}

/// Reads `[{ formula, location }]`; `texts` keeps the strings `items` points into. An absent or `null` `formula` is
/// the NULL pointer (a deleted source); an empty one is passed on.
bool pull_sparklines(JsNarrowNumericReader& reader, const emscripten::val& array, std::vector<std::string>& texts,
                     std::vector<fm_sparkline_t>& items) {
  if (!reader.is_array(array, "sparklines")) {
    return false;
  }
  const uint32_t count = reader.length(array, "sparklines");
  texts.reserve(2U * count);
  std::vector<bool> has_formula;
  for (uint32_t i = 0; reader.ok() && i < count; ++i) {
    const emscripten::val item = reader.array_element(array, i, "sparklines");
    const emscripten::val formula = reader.value(item, "formula", "sparkline.formula");
    has_formula.push_back(reader.ok() && js_value_present(formula));
    texts.push_back(has_formula.back() ? reader.string_value(formula, "sparkline.formula") : std::string());
    texts.push_back(reader.string(item, "location", "sparkline.location"));
  }
  for (std::size_t i = 0; reader.ok() && i < texts.size(); i += 2U) {
    items.push_back(fm_sparkline_t{has_formula[i / 2U] ? texts[i].c_str() : nullptr, texts[i + 1U].c_str()});
  }
  return reader.ok();
}

// Reads sparkline group `index` with its sparklines nested under `sparklines`;
// a failed read leaves `*out` untouched.
fm_status_t sparkline_group_item(const fm_workbook_t* handle, size_t sheet, size_t index, emscripten::val* out) {
  fm_sparkline_group_t g = FM_STRUCT_INIT(fm_sparkline_group_t);
  fm_status_t rc = fm_sheet_get_sparkline_group_at(handle, sheet, index, &g);
  if (rc != 0) {
    return rc;
  }
  emscripten::val group = sparkline_group_to_val(g, emscripten::val::array());
  for (size_t k = 0; rc == 0 && k < g.sparkline_count; ++k) {
    fm_sparkline_t item{};
    rc = fm_sheet_get_sparkline_at(handle, sheet, index, k, &item);
    if (rc == 0) {
      emscripten::val o = emscripten::val::object();
      js_set_cstr_fields(o, {{"formula", item.formula}, {"location", item.location}});
      group["sparklines"].call<void>("push", o);
    }
  }
  if (rc == 0) {
    *out = group;
  }
  return rc;
}

}  // namespace

uint32_t JsWorkbook::insertShape(uint32_t sheet, emscripten::val spec) {
  if (handle_ == nullptr) {
    record_invalid_handle();
    return 0U;
  }
  JsNarrowNumericReader reader("Sheet.addShape");
  ShapeText store;
  const emscripten::val options = js_object_or_empty(spec);
  const fm_shape_spec_t shape = pull_shape_spec(reader, options, store);
  if (!reader.ok()) {
    return 0U;
  }
  uint32_t id = 0;
  if (!succeeded(fm_sheet_add_shape(handle_, sheet, &shape, &id))) {
    return 0U;
  }
  return id;
}

void JsWorkbook::updateShape(uint32_t sheet, uint32_t objectId, emscripten::val spec) {
  if (handle_ == nullptr) {
    record_invalid_handle();
    return;
  }
  JsNarrowNumericReader reader("Shape.update");
  ShapeText store;
  const emscripten::val options = js_object_or_empty(spec);
  const fm_drawing_patch_t common = pull_drawing_patch(reader, options, "patch", store.name, store.description);
  const fm_shape_patch_t shape = pull_shape_patch(reader, options, store);
  if (!reader.ok()) {
    return;
  }
  succeeded(fm_sheet_update_shape(handle_, sheet, objectId, &common, &shape));
}

void JsWorkbook::updatePicture(uint32_t sheet, uint32_t objectId, emscripten::val spec) {
  if (handle_ == nullptr) {
    record_invalid_handle();
    return;
  }
  JsNarrowNumericReader reader("Picture.update");
  ShapeText store;
  const emscripten::val options = js_object_or_empty(spec);
  const fm_drawing_patch_t common = pull_drawing_patch(reader, options, "patch", store.name, store.description);
  fm_picture_patch_t picture = FM_STRUCT_INIT(fm_picture_patch_t);
  js_patch_value(reader, options, "rotationDeg", "patch.rotationDeg", false, &picture.rotation_deg_op,
                 &picture.rotation_deg,
                 [&](const emscripten::val& v) { return reader.number_value(v, 0.0, "patch.rotationDeg"); });
  js_patch_value(reader, options, "flipH", "patch.flipH", false, &picture.flip_h_op, &picture.flip_h,
                 [&](const emscripten::val& v) { return reader.boolean_value(v, false, "patch.flipH") ? 1 : 0; });
  js_patch_value(reader, options, "flipV", "patch.flipV", false, &picture.flip_v_op, &picture.flip_v,
                 [&](const emscripten::val& v) { return reader.boolean_value(v, false, "patch.flipV") ? 1 : 0; });
  if (!reader.ok()) {
    return;
  }
  succeeded(fm_sheet_update_picture(handle_, sheet, objectId, &common, &picture));
}

emscripten::val JsWorkbook::getShape(uint32_t sheet, uint32_t objectId) const {
  fm_shape_info_t s = FM_STRUCT_INIT(fm_shape_info_t);
  int32_t present = 0;
  const fm_status_t rc =
      handle_ != nullptr ? fm_sheet_get_shape(handle_, sheet, objectId, &present, &s) : kBindingInvalidHandle;
  return optional_or_null(rc, present, rc == 0 && present != 0 ? shape_to_val(s) : emscripten::val::null());
}

emscripten::val JsWorkbook::getShapeEffectiveStyle(uint32_t sheet, uint32_t objectId) const {
  fm_shape_effective_style_info_t s = FM_STRUCT_INIT(fm_shape_effective_style_info_t);
  int32_t present = 0;
  const fm_status_t rc = handle_ != nullptr ? fm_sheet_get_shape_effective_style(handle_, sheet, objectId, &present, &s)
                                            : kBindingInvalidHandle;
  emscripten::val o = emscripten::val::null();
  if (rc == 0 && present != 0) {
    o = emscripten::val::object();
    o.set("fill", chart_fill_to_val(s.fill));
    o.set("line", chart_line_to_val(s.line));
    o.set("fontScheme", s.font_scheme);
    o.set("fontColor", drawing_color_val(s.font_color));
    o.set("fontSizePt", s.font_size_pt);
  }
  return optional_or_null(rc, present, o);
}

double JsWorkbook::getSparklineGroupCount(uint32_t sheet) const {
  return js_count(handle_, sheet, &fm_sheet_get_sparkline_group_count);
}

emscripten::val JsWorkbook::getSparklineGroup(uint32_t sheet, emscripten::val sparklineGroup) const {
  if (handle_ == nullptr) {
    record_invalid_handle();
    return emscripten::val::undefined();
  }
  size_t index = 0;
  if (sparklineGroup.isString()) {
    // A string key is a group id: absent -> null, else its position (the sparklines are read by position).
    const std::string id = sparklineGroup.as<std::string>();
    fm_sparkline_group_t found = FM_STRUCT_INIT(fm_sparkline_group_t);
    int32_t present = 0;
    const fm_status_t rc = fm_sheet_get_sparkline_group(handle_, sheet, id.c_str(), &present, &found);
    if (rc != 0 || present == 0) {
      return optional_or_null(rc, present, emscripten::val::null());
    }
    size_t count = 0;
    fm_status_t count_rc = fm_sheet_get_sparkline_group_count(handle_, sheet, &count);
    for (; count_rc == 0 && index < count; ++index) {
      fm_sparkline_group_t probe = FM_STRUCT_INIT(fm_sparkline_group_t);
      count_rc = fm_sheet_get_sparkline_group_at(handle_, sheet, index, &probe);
      if (count_rc == 0 && id == probe.id) {
        break;
      }
    }
    if (!succeeded(count_rc)) {
      return emscripten::val::undefined();
    }
  } else {
    JsNarrowNumericReader reader("Sheet.getSparklineGroup");
    if (!sparklineGroup.isNumber()) {
      reader.fail_type("sparklineGroup", "a number or string");
    }
    const uint32_t position = reader.u32_value(sparklineGroup, 0U, "sparklineGroup");
    if (!reader.ok()) {
      return emscripten::val::undefined();
    }
    index = position;
  }
  emscripten::val group = emscripten::val::undefined();
  if (!succeeded(sparkline_group_item(handle_, sheet, index, &group))) {
    return emscripten::val::undefined();
  }
  return group;
}

emscripten::val JsWorkbook::addSparklineGroup(uint32_t sheet, emscripten::val spec) {
  if (handle_ == nullptr) {
    record_invalid_handle();
    return emscripten::val::undefined();
  }
  JsNarrowNumericReader reader("Sheet.addSparklineGroup");
  std::string ref_store;
  std::vector<std::string> texts;
  std::vector<fm_sparkline_t> items;
  const fm_sparkline_group_t group = pull_group(reader, spec, ref_store);
  if (reader.ok()) {
    pull_sparklines(reader, reader.value(spec, "sparklines", "spec.sparklines"), texts, items);
  }
  if (!reader.ok()) {
    return emscripten::val::undefined();
  }
  // An empty array reaches the core, which rejects it; keep a valid pointer to pass.
  fm_sparkline_t none{};
  const char* id = nullptr;
  if (!succeeded(fm_sheet_add_sparkline_group(handle_, sheet, &group, items.empty() ? &none : items.data(),
                                              items.size(), &id))) {
    return emscripten::val::undefined();
  }
  return emscripten::val(string_from_cstr(id));
}

void JsWorkbook::updateSparklineGroup(uint32_t sheet, const std::string& groupId, emscripten::val spec) {
  if (handle_ == nullptr) {
    record_invalid_handle();
    return;
  }
  JsNarrowNumericReader reader("Sheet.updateSparklineGroup");
  std::string ref_store;
  std::vector<std::string> texts;
  std::vector<fm_sparkline_t> items;
  fm_sparkline_group_patch_t p = FM_STRUCT_INIT(fm_sparkline_group_patch_t);
  fm_patch_op_t* const color_ops[] = {&p.color_series_op, &p.color_negative_op, &p.color_axis_op, &p.color_markers_op,
                                      &p.color_first_op,  &p.color_last_op,     &p.color_high_op, &p.color_low_op};
  fm_color_t* const colors[] = {&p.color_series, &p.color_negative, &p.color_axis, &p.color_markers,
                                &p.color_first,  &p.color_last,     &p.color_high, &p.color_low};
  for (std::size_t i = 0; i < 8U; ++i) {
    const std::string field = std::string("patch.") + kSparklineColorKeys[i];
    js_patch_value(reader, spec, kSparklineColorKeys[i], field.c_str(), true, color_ops[i], colors[i],
                   [&](const emscripten::val& v) { return js_pull_color_spec_value(v, field.c_str(), &reader); });
  }
  const auto num = [&](const char* key, bool nullable, fm_patch_op_t* op, double* value) {
    const std::string field = std::string("patch.") + key;
    js_patch_value(reader, spec, key, field.c_str(), nullable, op, value,
                   [&](const emscripten::val& v) { return reader.number_value(v, 0.0, field.c_str()); });
  };
  const auto i32 = [&](const char* key, fm_patch_op_t* op, int32_t* value) {
    const std::string field = std::string("patch.") + key;
    js_patch_value(reader, spec, key, field.c_str(), false, op, value,
                   [&](const emscripten::val& v) { return reader.i32_value(v, 0, field.c_str()); });
  };
  const auto flag = [&](const char* key, fm_patch_op_t* op, int32_t* value) {
    const std::string field = std::string("patch.") + key;
    js_patch_value(reader, spec, key, field.c_str(), false, op, value,
                   [&](const emscripten::val& v) { return reader.boolean_value(v, false) ? 1 : 0; });
  };
  num("manualMin", true, &p.manual_min_op, &p.manual_min);
  num("manualMax", true, &p.manual_max_op, &p.manual_max);
  num("lineWidthPt", false, &p.line_width_pt_op, &p.line_width_pt);
  i32("type", &p.type_op, &p.type);
  flag("markers", &p.markers_op, &p.markers);
  flag("high", &p.high_op, &p.high);
  flag("low", &p.low_op, &p.low);
  flag("first", &p.first_op, &p.first);
  flag("last", &p.last_op, &p.last);
  flag("negative", &p.negative_op, &p.negative);
  flag("displayXAxis", &p.display_x_axis_op, &p.display_x_axis);
  flag("displayHidden", &p.display_hidden_op, &p.display_hidden);
  flag("rightToLeft", &p.right_to_left_op, &p.right_to_left);
  i32("minAxisType", &p.min_axis_type_op, &p.min_axis_type);
  i32("maxAxisType", &p.max_axis_type_op, &p.max_axis_type);
  flag("dateAxis", &p.date_axis_op, &p.date_axis);
  i32("emptyCellsAs", &p.empty_cells_as_op, &p.empty_cells_as);
  js_patch_string(reader, spec, "dateAxisRef", "patch.dateAxisRef", true, ref_store, &p.date_axis_ref_op,
                  &p.date_axis_ref);
  const emscripten::val sparklines = reader.value(spec, "sparklines", "patch.sparklines");
  if (reader.ok() && js_patch_key(reader, sparklines, "patch.sparklines", false) == JsPatchKey::kSet &&
      pull_sparklines(reader, sparklines, texts, items)) {
    p.items_op = FM_PATCH_OP_SET;
    p.items = items.data();
    p.items_count = static_cast<uint32_t>(items.size());
  }
  if (!reader.ok()) {
    return;
  }
  succeeded(fm_sheet_update_sparkline_group(handle_, sheet, groupId.c_str(), &p));
}

void JsWorkbook::removeSparklineGroup(uint32_t sheet, const std::string& groupId) {
  succeeded(handle_ != nullptr ? fm_sheet_remove_sparkline_group(handle_, sheet, groupId.c_str())
                               : kBindingInvalidHandle);
}

}  // namespace parts
}  // namespace wasm
}  // namespace formulon
