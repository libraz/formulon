//
// JsWorkbook conditional-formatting surface: read / add / remove / clear
// rules plus `evaluateCfRange` which projects matched rules onto a
// requested cell window. Visual rule kinds (`ColorScale`, `DataBar`,
// `IconSet`) are exposed as structured payload objects on both read and
// add paths.

#include <emscripten/val.h>

#include <cstddef>
#include <cstdint>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "c_api/binding_message.h"
#include "c_api/borrowed_arena.h"
#include "c_api/formulon_c.h"
#include "utils/strings.h"
#include "wasm/parts/embind_common.h"
#include "wasm/parts/workbook.h"

namespace formulon {
namespace wasm {
namespace parts {
namespace {

/// Reads the cfvo `v` found at `field`; a present non-object is refused at `field`.
fm_cfvo_t js_pull_cfvo(emscripten::val v, const std::string& field, formulon::c_api::BorrowedStringArena* strings,
                       JsNarrowNumericReader& reader) {
  fm_cfvo_t out{};
  if (js_value_present(v) && !reader.require_object(v, field.c_str())) {
    return out;
  }
  out.type = reader.required_i32(v, "type", binding::field_path(field, "type").c_str());
  out.gte = js_tristate_of(reader.boolean(v, "gte", true, binding::field_path(field, "gte").c_str()));
  const std::string value_path = binding::field_path(field, "value");
  const emscripten::val value = reader.value(v, "value", value_path.c_str());
  if (js_value_present(value)) {
    out.value = strings->emplace(reader.string_value(value, value_path.c_str()));
  }
  return out;
}

/// Appends every cfvo of the JS array `array` to `out`.
void pull_cfvo_array(JsNarrowNumericReader& reader, const emscripten::val& array, const char* field,
                     formulon::c_api::BorrowedStringArena* strings, std::vector<fm_cfvo_t>& out) {
  const uint32_t n = reader.length(array, field);
  out.reserve(n);
  for (uint32_t i = 0; reader.ok() && i < n; ++i) {
    const std::string element = binding::element_path(field, i);
    out.push_back(js_pull_cfvo(reader.present_element(array, i, element.c_str()), element, strings, reader));
  }
}

/// Appends every colour of the JS array `array` to `out`.
void pull_color_array(JsNarrowNumericReader& reader, const emscripten::val& array, const char* field,
                      std::vector<fm_color_t>& out) {
  const uint32_t n = reader.length(array, field);
  out.reserve(n);
  for (uint32_t i = 0; reader.ok() && i < n; ++i) {
    const std::string element = binding::element_path(field, i);
    out.push_back(
        js_pull_color_spec_value(reader.present_element(array, i, element.c_str()), element.c_str(), &reader));
  }
}

/// Appends every icon of the JS array `icons` to `out`.
void pull_icon_array(JsNarrowNumericReader& reader, const emscripten::val& icons, std::vector<fm_cf_icon_t>& out) {
  const uint32_t n = reader.length(icons, "iconSet.icons");
  out.reserve(n);
  for (uint32_t i = 0; reader.ok() && i < n; ++i) {
    const std::string element = binding::element_path("iconSet.icons", i);
    const emscripten::val icon = reader.present_element(icons, i, element.c_str());
    if (!reader.require_object(icon, element.c_str())) {
      break;
    }
    // `iconSet` is required; `null` is a level that names no icon (ABSENT).
    const std::string set_path = binding::field_path(element, "iconSet");
    const emscripten::val set = reader.value(icon, "iconSet", set_path.c_str());
    int32_t icon_set = FM_ICON_SET_NAME_ABSENT;
    if (set.isUndefined()) {
      reader.fail_required(set_path.c_str());
    } else if (!set.isNull()) {
      icon_set = reader.i32_value(set, 0, set_path.c_str());
    }
    out.push_back(fm_cf_icon_t{
        icon_set, reader.required_i32(icon, "iconIndex", binding::field_path(element, "iconIndex").c_str())});
  }
}

emscripten::val cfvo_to_js(const fm_cfvo_t& cfvo) {
  emscripten::val out = emscripten::val::object();
  out.set("type", static_cast<uint32_t>(cfvo.type));
  out.set("gte", cfvo.gte != FM_TRISTATE_FALSE);
  out.set("value", js_cstr_nullable(cfvo.value));
  return out;
}

/// Whether a rule of kind `type` requires the input `key` its kind is evaluated from.
bool cf_rule_requires(int32_t type, std::string_view key) {
  switch (type) {
    case FM_CF_RULE_TYPE_EXPRESSION:
      return key == "formula1";
    case FM_CF_RULE_TYPE_CELL_IS:
      return key == "operator" || key == "formula1";
    case FM_CF_RULE_TYPE_COLOR_SCALE:
      return key == "colorScale";
    case FM_CF_RULE_TYPE_DATA_BAR:
      return key == "dataBar";
    case FM_CF_RULE_TYPE_ICON_SET:
      return key == "iconSet";
    case FM_CF_RULE_TYPE_CONTAINS_TEXT:
    case FM_CF_RULE_TYPE_NOT_CONTAINS_TEXT:
    case FM_CF_RULE_TYPE_BEGINS_WITH:
    case FM_CF_RULE_TYPE_ENDS_WITH:
      return key == "text";
    case FM_CF_RULE_TYPE_TIME_PERIOD:
      return key == "timePeriod";
    default:
      return false;
  }
}

}  // namespace

emscripten::val JsWorkbook::evaluateCfRange(uint32_t sheet, emscripten::val range, emscripten::val options) const {
  emscripten::val cells = emscripten::val::array();
  if (!live()) {
    return emscripten::val::undefined();
  }
  JsNarrowNumericReader reader("Sheet.evaluateCfRange");
  const fm_cell_rect_t rect = js_pull_range(range, &reader);
  // `options` is `{ timePeriodRules?, todaySerial? }`; an omitted key is the C default: `timePeriod` rules on,
  // measured from the pinned clock, else today.
  fm_cf_range_evaluation_spec_t spec = FM_STRUCT_INIT(fm_cf_range_evaluation_spec_t);
  if (js_value_present(options) && reader.require_object(options, "options")) {
    const emscripten::val rules = reader.value(options, "timePeriodRules", "options.timePeriodRules");
    if (js_value_present(rules)) {
      spec.time_period_rules = js_tristate_of(reader.boolean_value(rules, true));
    }
    const emscripten::val today = reader.value(options, "todaySerial", "options.todaySerial");
    if (js_value_present(today)) {
      spec.has_today_serial = 1;
      spec.today_serial = reader.number_value(today, 0.0, "options.todaySerial");
    }
  }
  if (!reader.ok()) {
    return emscripten::val::undefined();
  }
  fm_cf_results_t* results = nullptr;
  fm_status_t rc = fm_sheet_evaluate_cf_range(handle_, sheet, &rect, &spec, &results);
  if (!succeeded(rc)) {
    return emscripten::val::undefined();
  }
  std::size_t cell_count = 0;
  rc = fm_cf_results_get_cell_count(results, &cell_count);
  if (!succeeded(rc)) {
    fm_cf_results_destroy(results);
    return emscripten::val::undefined();
  }
  for (std::size_t i = 0; i < cell_count; ++i) {
    uint32_t row = 0;
    uint32_t col = 0;
    std::size_t match_count = 0;
    rc = fm_cf_results_get_cell_at(results, i, &row, &col, &match_count);
    if (!succeeded(rc)) {
      fm_cf_results_destroy(results);
      return emscripten::val::undefined();
    }
    emscripten::val cell = emscripten::val::object();
    emscripten::val matches = emscripten::val::array();
    for (std::size_t j = 0; j < match_count; ++j) {
      fm_cf_match_info_t m = FM_STRUCT_INIT(fm_cf_match_info_t);
      rc = fm_cf_results_get_match_at(results, i, j, &m);
      if (!succeeded(rc)) {
        fm_cf_results_destroy(results);
        return emscripten::val::undefined();
      }
      matches.set(j, translate_cf_match(m));
    }
    cell.set("row", row);
    cell.set("col", col);
    cell.set("matches", matches);
    cells.set(i, cell);
  }
  fm_cf_results_destroy(results);
  return cells;
}

namespace {

// Reads CF rule `index` of `sheet` into its `ConditionalFormatEntry` shape.
emscripten::val cf_rule_to_val(const fm_cf_rule_t& rule) {
  const emscripten::val null = emscripten::val::null();
  emscripten::val item = emscripten::val::object();
  js_set_cstr(item, "id", rule.id);
  item.set("type", static_cast<uint32_t>(rule.type));
  item.set("priority", rule.priority);
  item.set("stopIfTrue", rule.stop_if_true != 0);
  item.set("ranges", cell_rects_to_val(rule.ranges, rule.range_count));
  js_set_present_or_null(item, "dxfIndex", rule.has_dxf_index, rule.dxf_index);
  js_set_cstr_or_null(item, "formula1", rule.formula1);
  js_set_cstr_or_null(item, "formula2", rule.formula2);
  js_set_present_or_null(item, "operator", rule.has_op, static_cast<uint32_t>(rule.op));
  js_set_present_or_null(item, "rank", rule.has_rank, rule.rank);
  js_set_present_or_null(item, "percent", rule.has_rank, rule.percent != 0);
  js_set_present_or_null(item, "bottom", rule.has_rank, rule.bottom != 0);
  // The average flags belong to the AboveAverage rule type only.
  const bool above_average_rule = rule.type == FM_CF_RULE_TYPE_ABOVE_AVERAGE;
  item.set("aboveAverage", above_average_rule ? emscripten::val(rule.above_average == FM_TRISTATE_TRUE) : null);
  item.set("equalAverage", above_average_rule ? emscripten::val(rule.equal_average != 0) : null);
  js_set_present_or_null(item, "stdDev", above_average_rule ? rule.has_std_dev : 0, rule.std_dev);
  // An empty text is a value (an empty operand); only a NULL pointer reads as absent.
  item.set("text", js_cstr_nullable(rule.text));
  js_set_present_or_null(item, "timePeriod", rule.has_time_period, static_cast<uint32_t>(rule.time_period));
  if (rule.color_scale_count > 0 && rule.color_scale_thresholds != nullptr && rule.color_scale_colors != nullptr) {
    emscripten::val color_scale = emscripten::val::object();
    emscripten::val thresholds = emscripten::val::array();
    emscripten::val colors = emscripten::val::array();
    for (uint32_t j = 0; j < rule.color_scale_count; ++j) {
      thresholds.set(j, cfvo_to_js(rule.color_scale_thresholds[j]));
      colors.set(j, js_color_spec(rule.color_scale_colors[j]));
    }
    color_scale.set("thresholds", thresholds);
    color_scale.set("colors", colors);
    item.set("colorScale", color_scale);
  } else {
    item.set("colorScale", null);
  }
  if (rule.has_data_bar != 0) {
    emscripten::val data_bar = emscripten::val::object();
    data_bar.set("min", cfvo_to_js(rule.data_bar_min));
    data_bar.set("max", cfvo_to_js(rule.data_bar_max));
    data_bar.set("fill", js_color_spec(rule.data_bar_fill));
    data_bar.set("showValue", rule.data_bar_show_value == FM_TRISTATE_TRUE);
    data_bar.set("minLengthPct", static_cast<uint32_t>(rule.data_bar_min_length_pct));
    data_bar.set("maxLengthPct", static_cast<uint32_t>(rule.data_bar_max_length_pct));
    data_bar.set("gradient", rule.data_bar_gradient == FM_TRISTATE_TRUE);
    data_bar.set("axisPosition", static_cast<uint32_t>(rule.data_bar_axis_position));
    data_bar.set("negativeFill", js_color_spec_or_null(rule.data_bar_negative_fill));
    data_bar.set("border", js_color_spec_or_null(rule.data_bar_border));
    data_bar.set("negativeBorder", js_color_spec_or_null(rule.data_bar_negative_border));
    data_bar.set("axisColor", js_color_spec_or_null(rule.data_bar_axis_color));
    data_bar.set("direction", static_cast<uint32_t>(rule.data_bar_direction));
    item.set("dataBar", data_bar);
  } else {
    item.set("dataBar", null);
  }
  if (rule.has_icon_set != 0) {
    emscripten::val icon_set = emscripten::val::object();
    icon_set.set("name", static_cast<uint32_t>(rule.icon_set));
    emscripten::val thresholds = emscripten::val::array();
    for (uint32_t j = 0; j < rule.icon_set_threshold_count; ++j) {
      thresholds.set(j, cfvo_to_js(rule.icon_set_thresholds[j]));
    }
    icon_set.set("thresholds", thresholds);
    icon_set.set("reverse", rule.icon_set_reverse != 0);
    icon_set.set("showValue", rule.icon_set_show_value == FM_TRISTATE_TRUE);
    icon_set.set("percent", rule.icon_set_percent == FM_TRISTATE_TRUE);
    icon_set.set("floor", rule.has_icon_set_floor != 0 ? cfvo_to_js(rule.icon_set_floor) : null);
    if (rule.icon_set_icon_count != 0U) {
      emscripten::val icons = emscripten::val::array();
      for (uint32_t j = 0; j < rule.icon_set_icon_count; ++j) {
        emscripten::val icon = emscripten::val::object();
        js_set_unless_absent(icon, "iconSet", rule.icon_set_icons[j].icon_set, FM_ICON_SET_NAME_ABSENT);
        icon.set("iconIndex", rule.icon_set_icons[j].icon_index);
        icons.set(j, icon);
      }
      icon_set.set("icons", icons);
    } else {
      icon_set.set("icons", null);
    }
    item.set("iconSet", icon_set);
  } else {
    item.set("iconSet", null);
  }
  return item;
}

// A `CfRuleRef`: an id, or a position in the flattened rule list.
struct CfRuleRef {
  bool is_id = false;
  std::string id;
  uint32_t index = 0;
};

// Reads `ref` (a string or a number) for `reader`'s operation; a bad type or number is left on `reader`.
CfRuleRef read_cf_rule_ref(JsNarrowNumericReader& reader, const emscripten::val& ref) {
  CfRuleRef out;
  if (ref.isString()) {
    out.is_id = true;
    out.id = ref.as<std::string>();
    return out;
  }
  if (!ref.isNumber()) {
    reader.fail_type("cfRule", "a number or a string");
    return out;
  }
  out.index = reader.u32_value(ref, 0U, "cfRule");
  return out;
}

// The position of the first rule whose id matches `id` ignoring case, or false after recording `NotFound`.
bool find_cf_rule_position(fm_workbook_t* handle, uint32_t sheet, const std::string& id, uint32_t* out) {
  size_t count = 0;
  if (!succeeded(fm_sheet_get_cf_rule_count(handle, sheet, &count))) {
    return false;
  }
  const std::string wanted = formulon::strings::to_ascii_lower(id);
  for (size_t i = 0; i < count; ++i) {
    fm_cf_rule_t rule = FM_STRUCT_INIT(fm_cf_rule_t);
    if (!succeeded(fm_sheet_get_cf_rule_at(handle, sheet, i, &rule))) {
      return false;
    }
    if (rule.id != nullptr && formulon::strings::to_ascii_lower(rule.id) == wanted) {
      *out = static_cast<uint32_t>(i);
      return true;
    }
  }
  const std::string context = id.empty() ? std::string("id=") : "id=\"" + id + "\"";
  record_binding_failure(FM_STATUS_NOT_FOUND, "cfRule names no conditional-format rule", context.c_str());
  return false;
}

}  // namespace

double JsWorkbook::getCfRuleCount(uint32_t sheet) const {
  return js_count(handle_, sheet, &fm_sheet_get_cf_rule_count);
}

emscripten::val JsWorkbook::getCfRule(uint32_t sheet, emscripten::val cfRule) const {
  if (!live()) {
    return emscripten::val::undefined();
  }
  fm_cf_rule_t rule = FM_STRUCT_INIT(fm_cf_rule_t);
  if (cfRule.isString()) {
    const std::string id = cfRule.as<std::string>();
    int32_t present = 0;
    const fm_status_t rc = fm_sheet_get_cf_rule(handle_, sheet, id.c_str(), &present, &rule);
    return optional_or_null(rc, present, [&] { return cf_rule_to_val(rule); });
  }
  JsNarrowNumericReader reader("Sheet.getCfRule");
  if (!cfRule.isNumber()) {
    reader.fail_type("cfRule", "a number or a string");
  }
  const uint32_t index = reader.u32_value(cfRule, 0U, "cfRule");
  if (!reader.ok()) {
    return emscripten::val::undefined();
  }
  if (!succeeded(fm_sheet_get_cf_rule_at(handle_, sheet, index, &rule))) {
    return emscripten::val::undefined();
  }
  return cf_rule_to_val(rule);
}

emscripten::val JsWorkbook::addConditionalFormat(uint32_t sheet, emscripten::val v) {
  if (!live()) {
    return emscripten::val::undefined();
  }
  // Pull every JS field into local storage; the C ABI receives
  // borrowed `const char*` views that must stay valid for the
  // duration of the call. Threshold value strings go into an arena
  // rather than a vector: the colorScale, dataBar and iconSet branches
  // below all feed the same store, and a vector would relocate the
  // earlier strings as the later branches add theirs.
  std::vector<fm_cfvo_t> color_scale_thresholds;
  std::vector<fm_color_t> color_scale_colors;
  std::vector<fm_cfvo_t> icon_set_thresholds;
  std::vector<fm_cf_icon_t> icon_set_icons;
  formulon::c_api::BorrowedStringArena cfvo_strings;
  JsNarrowNumericReader reader("Sheet.addCfRule");
  const emscripten::val ranges_value = reader.value(v, "ranges", "rule.ranges");
  std::vector<fm_cell_rect_t> merge_ranges;
  if (reader.require_array(ranges_value, "rule.ranges")) {
    merge_ranges = js_pull_range_array(ranges_value, "rule.ranges", &reader);
  }
  std::string id;
  std::string formula1;
  std::string formula2;
  std::string text;

  fm_cf_rule_t rule = FM_STRUCT_INIT(fm_cf_rule_t);
  rule.id = reader.optional_string(v, "id", id, "rule.id");
  rule.type = reader.required_i32(v, "type", "rule.type");
  rule.priority = reader.i32(v, "priority", 0, "rule.priority");
  rule.stop_if_true = reader.boolean(v, "stopIfTrue", false, "rule.stopIfTrue") ? 1 : 0;
  const emscripten::val dxf_index = reader.value(v, "dxfIndex", "rule.dxfIndex");
  if (js_value_present(dxf_index)) {
    rule.has_dxf_index = 1;
    rule.dxf_index = reader.position_value(dxf_index, 0U, "rule.dxfIndex");
  }
  DxfStore format_store;
  fm_dxf_t format{};
  const emscripten::val format_value = reader.value(v, "format", "rule.format");
  if (js_value_present(format_value) && reader.require_object(format_value, "rule.format")) {
    pull_dxf(reader, format_value, "rule.format", format_store, format);
    rule.format = &format;
  }
  rule.ranges = merge_ranges.empty() ? nullptr : merge_ranges.data();
  rule.range_count = merge_ranges.size();
  // The input a rule's kind is evaluated from is required of that kind: absent or null is refused at its path.
  const emscripten::val formula1_value = reader.value(v, "formula1", "rule.formula1");
  if (cf_rule_requires(rule.type, "formula1") && !js_value_present(formula1_value)) {
    reader.fail_required("rule.formula1");
  }
  rule.formula1 = reader.optional_string_value(formula1_value, formula1, "rule.formula1");
  rule.formula2 = reader.optional_string(v, "formula2", formula2, "rule.formula2");
  const emscripten::val op = reader.value(v, "operator", "rule.operator");
  if (cf_rule_requires(rule.type, "operator") && !js_value_present(op)) {
    reader.fail_required("rule.operator");
  }
  if (js_value_present(op)) {
    rule.has_op = 1;
    rule.op = reader.i32_value(op, 0, "rule.operator");
  }
  const emscripten::val rank = reader.value(v, "rank", "rule.rank");
  if (js_value_present(rank)) {
    rule.has_rank = 1;
    rule.rank = reader.i32_value(rank, 0, "rule.rank");
  }
  rule.percent = reader.boolean(v, "percent", false, "rule.percent") ? 1 : 0;
  rule.bottom = reader.boolean(v, "bottom", false, "rule.bottom") ? 1 : 0;
  rule.above_average = js_tristate(reader, v, "aboveAverage", "rule.aboveAverage");
  rule.equal_average = reader.boolean(v, "equalAverage", false, "rule.equalAverage") ? 1 : 0;
  const emscripten::val std_dev = reader.value(v, "stdDev", "rule.stdDev");
  if (js_value_present(std_dev)) {
    rule.has_std_dev = 1;
    rule.std_dev = reader.number_value(std_dev, 0.0, "rule.stdDev");
  }
  const emscripten::val text_value = reader.value(v, "text", "rule.text");
  if (cf_rule_requires(rule.type, "text") && !js_value_present(text_value)) {
    reader.fail_required("rule.text");
  }
  rule.text = reader.optional_string_value(text_value, text, "rule.text");
  const emscripten::val time_period = reader.value(v, "timePeriod", "rule.timePeriod");
  if (cf_rule_requires(rule.type, "timePeriod") && !js_value_present(time_period)) {
    reader.fail_required("rule.timePeriod");
  }
  if (js_value_present(time_period)) {
    rule.has_time_period = 1;
    rule.time_period = reader.i32_value(time_period, 0, "rule.timePeriod");
  }
  const emscripten::val color_scale = reader.value(v, "colorScale", "colorScale");
  if (cf_rule_requires(rule.type, "colorScale") && !js_value_present(color_scale)) {
    reader.fail_required("colorScale");
  }
  if (js_value_present(color_scale) && reader.require_object(color_scale, "colorScale")) {
    const emscripten::val thresholds = reader.value(color_scale, "thresholds", "colorScale.thresholds");
    if (reader.require_array(thresholds, "colorScale.thresholds")) {
      pull_cfvo_array(reader, thresholds, "colorScale.thresholds", &cfvo_strings, color_scale_thresholds);
    }
    const emscripten::val colors = reader.value(color_scale, "colors", "colorScale.colors");
    if (reader.require_array(colors, "colorScale.colors")) {
      pull_color_array(reader, colors, "colorScale.colors", color_scale_colors);
    }
    if (reader.ok() && color_scale_thresholds.size() != color_scale_colors.size()) {
      reader.fail_invalid("colorScale", "must hold as many thresholds as colors",
                          "rule.colorScale.thresholds=[] count=" + std::to_string(color_scale_thresholds.size()) +
                              " colors=" + std::to_string(color_scale_colors.size()));
    }
    rule.color_scale_thresholds = color_scale_thresholds.empty() ? nullptr : color_scale_thresholds.data();
    rule.color_scale_colors = color_scale_colors.empty() ? nullptr : color_scale_colors.data();
    rule.color_scale_count = static_cast<uint32_t>(color_scale_thresholds.size());
  }
  const emscripten::val data_bar = reader.value(v, "dataBar", "dataBar");
  if (cf_rule_requires(rule.type, "dataBar") && !js_value_present(data_bar)) {
    reader.fail_required("dataBar");
  }
  if (js_value_present(data_bar) && reader.require_object(data_bar, "dataBar")) {
    rule.has_data_bar = 1;
    // min, max and fill are required: absent or null is refused at the key's path.
    const auto required = [&](const char* key, const char* field) {
      const emscripten::val value = reader.value(data_bar, key, field);
      if (reader.ok() && !js_value_present(value)) {
        reader.fail_required(field);
      }
      return value;
    };
    rule.data_bar_min = js_pull_cfvo(required("min", "dataBar.min"), "dataBar.min", &cfvo_strings, reader);
    rule.data_bar_max = js_pull_cfvo(required("max", "dataBar.max"), "dataBar.max", &cfvo_strings, reader);
    const emscripten::val fill = required("fill", "dataBar.fill");
    if (reader.ok()) {
      rule.data_bar_fill = js_pull_color_spec_value(fill, "dataBar.fill", &reader);
    }
    rule.data_bar_show_value = js_tristate(reader, data_bar, "showValue", "dataBar.showValue");
    const emscripten::val min_length = reader.value(data_bar, "minLengthPct", "dataBar.minLengthPct");
    if (js_value_present(min_length)) {
      rule.has_data_bar_min_length_pct = 1;
      rule.data_bar_min_length_pct = reader.u32_value(min_length, 0U, "dataBar.minLengthPct");
    }
    const emscripten::val max_length = reader.value(data_bar, "maxLengthPct", "dataBar.maxLengthPct");
    if (js_value_present(max_length)) {
      rule.has_data_bar_max_length_pct = 1;
      rule.data_bar_max_length_pct = reader.u32_value(max_length, 0U, "dataBar.maxLengthPct");
    }
    rule.data_bar_gradient = js_tristate(reader, data_bar, "gradient", "dataBar.gradient");
    const emscripten::val axis_position = reader.value(data_bar, "axisPosition", "dataBar.axisPosition");
    if (js_value_present(axis_position)) {
      rule.data_bar_axis_position = reader.i32_value(axis_position, 0, "dataBar.axisPosition");
    }
    const emscripten::val negative_fill = reader.value(data_bar, "negativeFill", "dataBar.negativeFill");
    if (js_value_present(negative_fill)) {
      rule.data_bar_negative_fill = js_pull_color_spec_value(negative_fill, "dataBar.negativeFill", &reader);
    }
    const emscripten::val border = reader.value(data_bar, "border", "dataBar.border");
    if (js_value_present(border)) {
      rule.data_bar_border = js_pull_color_spec_value(border, "dataBar.border", &reader);
    }
    const emscripten::val negative_border = reader.value(data_bar, "negativeBorder", "dataBar.negativeBorder");
    if (js_value_present(negative_border)) {
      rule.data_bar_negative_border = js_pull_color_spec_value(negative_border, "dataBar.negativeBorder", &reader);
    }
    const emscripten::val axis_color = reader.value(data_bar, "axisColor", "dataBar.axisColor");
    if (js_value_present(axis_color)) {
      rule.data_bar_axis_color = js_pull_color_spec_value(axis_color, "dataBar.axisColor", &reader);
    }
    rule.data_bar_direction = reader.i32(data_bar, "direction", 0, "dataBar.direction");
  }
  const emscripten::val icon_set = reader.value(v, "iconSet", "iconSet");
  if (cf_rule_requires(rule.type, "iconSet") && !js_value_present(icon_set)) {
    reader.fail_required("iconSet");
  }
  if (js_value_present(icon_set) && reader.require_object(icon_set, "iconSet")) {
    rule.has_icon_set = 1;
    rule.icon_set = reader.required_i32(icon_set, "name", "iconSet.name");
    const emscripten::val thresholds = reader.value(icon_set, "thresholds", "iconSet.thresholds");
    if (reader.require_array(thresholds, "iconSet.thresholds")) {
      pull_cfvo_array(reader, thresholds, "iconSet.thresholds", &cfvo_strings, icon_set_thresholds);
    }
    rule.icon_set_thresholds = icon_set_thresholds.empty() ? nullptr : icon_set_thresholds.data();
    rule.icon_set_threshold_count = static_cast<uint32_t>(icon_set_thresholds.size());
    rule.icon_set_reverse = reader.boolean(icon_set, "reverse", false, "iconSet.reverse") ? 1 : 0;
    rule.icon_set_show_value = js_tristate(reader, icon_set, "showValue", "iconSet.showValue");
    rule.icon_set_percent = js_tristate(reader, icon_set, "percent", "iconSet.percent");
    // An omitted floor keeps Excel's default, `percent 0`.
    const emscripten::val floor = reader.value(icon_set, "floor", "iconSet.floor");
    if (js_value_present(floor)) {
      rule.has_icon_set_floor = 1;
      rule.icon_set_floor = js_pull_cfvo(floor, "iconSet.floor", &cfvo_strings, reader);
    }
    const emscripten::val icons = reader.value(icon_set, "icons", "iconSet.icons");
    if (js_value_present(icons) && reader.require_array(icons, "iconSet.icons")) {
      pull_icon_array(reader, icons, icon_set_icons);
      rule.icon_set_icons = icon_set_icons.empty() ? nullptr : icon_set_icons.data();
      rule.icon_set_icon_count = static_cast<uint32_t>(icon_set_icons.size());
    }
  }
  if (!reader.ok()) {
    return emscripten::val::undefined();
  }

  const char* out_id = nullptr;
  if (!succeeded(fm_sheet_add_cf_rule(handle_, sheet, &rule, &out_id))) {
    return emscripten::val::undefined();
  }
  return emscripten::val(string_from_cstr(out_id));
}

void JsWorkbook::updateCfRule(uint32_t sheet, emscripten::val cfRule, emscripten::val patch) {
  if (!live()) {
    return;
  }
  JsNarrowNumericReader reader("Sheet.updateCfRule");
  const CfRuleRef ref = read_cf_rule_ref(reader, cfRule);
  formulon::c_api::BorrowedStringArena cfvo_strings;
  std::vector<fm_cfvo_t> color_scale_thresholds;
  std::vector<fm_color_t> color_scale_colors;
  std::vector<fm_cfvo_t> icon_set_thresholds;
  std::vector<fm_cf_icon_t> icon_set_icons;
  std::vector<fm_cell_rect_t> ranges;
  std::string text[3];
  fm_cf_rule_patch_t p = FM_STRUCT_INIT(fm_cf_rule_patch_t);

  // `null` on a clearable key writes CLEAR, which the C layer resolves to the field's default.
  const auto flag = [&](const emscripten::val& owner, const char* key, const char* field, bool nullable,
                        fm_patch_op_t* op, int32_t* value) {
    emscripten::val v;
    if (js_patch_begin(reader, owner, key, field, nullable, op, &v)) {
      *value = reader.boolean_value(v, false) ? 1 : 0;
    }
  };
  const auto cfvo = [&](const emscripten::val& owner, const char* key, const char* field, bool nullable,
                        fm_patch_op_t* op, fm_cfvo_t* value) {
    emscripten::val v;
    if (js_patch_begin(reader, owner, key, field, nullable, op, &v)) {
      *value = js_pull_cfvo(v, field, &cfvo_strings, reader);
    }
  };
  const auto color = [&](const emscripten::val& owner, const char* key, const char* field, bool nullable,
                         fm_patch_op_t* op, fm_color_t* value) {
    emscripten::val v;
    if (js_patch_begin(reader, owner, key, field, nullable, op, &v)) {
      *value = js_pull_color_spec_value(v, field, &reader);
    }
  };
  const auto cfvo_list = [&](const emscripten::val& owner, const char* key, const char* field, fm_patch_op_t* op,
                             std::vector<fm_cfvo_t>& store, const fm_cfvo_t** data, uint32_t* count) {
    const emscripten::val v = reader.value(owner, key, field);
    if (js_patch_key(reader, v, field, false) != JsPatchKey::kSet || !reader.require_array(v, field)) {
      return;
    }
    pull_cfvo_array(reader, v, field, &cfvo_strings, store);
    *op = FM_PATCH_OP_SET;
    *data = store.empty() ? nullptr : store.data();
    *count = static_cast<uint32_t>(store.size());
  };
  // A nested payload patch: an object whose own keys are the payload's fields.
  const auto nested = [&](const char* key, const char* field, emscripten::val* out) {
    const emscripten::val v = reader.value(patch, key, field);
    if (js_patch_key(reader, v, field, false) != JsPatchKey::kSet || !reader.require_object(v, field)) {
      return false;
    }
    *out = v;
    return true;
  };

  js_patch_int(reader, patch, "priority", "priority", false, &p.priority_op, &p.priority);
  js_patch_flag(reader, patch, "stopIfTrue", "stopIfTrue", &p.stop_if_true_op, &p.stop_if_true);
  js_patch_position(reader, patch, "dxfIndex", "dxfIndex", true, &p.dxf_index_op, &p.dxf_index);
  const emscripten::val ranges_value = reader.value(patch, "ranges", "ranges");
  if (reader.ok() && js_patch_key(reader, ranges_value, "ranges", false) == JsPatchKey::kSet &&
      reader.require_array(ranges_value, "ranges")) {
    ranges = js_pull_range_array(ranges_value, "ranges", &reader);
    p.ranges_op = FM_PATCH_OP_SET;
    p.ranges = ranges.empty() ? nullptr : ranges.data();
    p.range_count = ranges.size();
  }
  js_patch_string(reader, patch, "formula1", "formula1", true, text[0], &p.formula1_op, &p.formula1);
  js_patch_string(reader, patch, "formula2", "formula2", true, text[1], &p.formula2_op, &p.formula2);
  js_patch_int(reader, patch, "operator", "operator", false, &p.op_op, &p.op);
  js_patch_int(reader, patch, "rank", "rank", false, &p.rank_op, &p.rank);
  js_patch_flag(reader, patch, "percent", "percent", &p.percent_op, &p.percent);
  js_patch_flag(reader, patch, "bottom", "bottom", &p.bottom_op, &p.bottom);
  js_patch_flag(reader, patch, "aboveAverage", "aboveAverage", &p.above_average_op, &p.above_average);
  js_patch_flag(reader, patch, "equalAverage", "equalAverage", &p.equal_average_op, &p.equal_average);
  js_patch_number(reader, patch, "stdDev", "stdDev", false, &p.std_dev_op, &p.std_dev);
  js_patch_string(reader, patch, "text", "text", false, text[2], &p.text_op, &p.text);
  js_patch_int(reader, patch, "timePeriod", "timePeriod", false, &p.time_period_op, &p.time_period);

  emscripten::val color_scale;
  if (nested("colorScale", "colorScale", &color_scale)) {
    fm_cf_color_scale_patch_t& cs = p.color_scale;
    cfvo_list(color_scale, "thresholds", "colorScale.thresholds", &cs.thresholds_op, color_scale_thresholds,
              &cs.thresholds, &cs.thresholds_count);
    const emscripten::val colors = reader.value(color_scale, "colors", "colorScale.colors");
    if (js_patch_key(reader, colors, "colorScale.colors", false) == JsPatchKey::kSet &&
        reader.require_array(colors, "colorScale.colors")) {
      pull_color_array(reader, colors, "colorScale.colors", color_scale_colors);
      cs.colors_op = FM_PATCH_OP_SET;
      cs.colors = color_scale_colors.empty() ? nullptr : color_scale_colors.data();
      cs.colors_count = static_cast<uint32_t>(color_scale_colors.size());
    }
  }
  emscripten::val data_bar;
  if (nested("dataBar", "dataBar", &data_bar)) {
    fm_cf_data_bar_patch_t& db = p.data_bar;
    cfvo(data_bar, "min", "dataBar.min", false, &db.min_op, &db.min);
    cfvo(data_bar, "max", "dataBar.max", false, &db.max_op, &db.max);
    color(data_bar, "fill", "dataBar.fill", false, &db.fill_op, &db.fill);
    flag(data_bar, "showValue", "dataBar.showValue", true, &db.show_value_op, &db.show_value);
    js_patch_u32(reader, data_bar, "minLengthPct", "dataBar.minLengthPct", true, &db.min_length_pct_op,
                 &db.min_length_pct);
    js_patch_u32(reader, data_bar, "maxLengthPct", "dataBar.maxLengthPct", true, &db.max_length_pct_op,
                 &db.max_length_pct);
    flag(data_bar, "gradient", "dataBar.gradient", true, &db.gradient_op, &db.gradient);
    js_patch_int(reader, data_bar, "axisPosition", "dataBar.axisPosition", true, &db.axis_position_op,
                 &db.axis_position);
    color(data_bar, "negativeFill", "dataBar.negativeFill", true, &db.negative_fill_op, &db.negative_fill);
    color(data_bar, "border", "dataBar.border", true, &db.border_op, &db.border);
    color(data_bar, "negativeBorder", "dataBar.negativeBorder", true, &db.negative_border_op, &db.negative_border);
    color(data_bar, "axisColor", "dataBar.axisColor", true, &db.axis_color_op, &db.axis_color);
    js_patch_int(reader, data_bar, "direction", "dataBar.direction", true, &db.direction_op, &db.direction);
  }
  emscripten::val icon_set;
  if (nested("iconSet", "iconSet", &icon_set)) {
    fm_cf_icon_set_patch_t& is = p.icon_set;
    js_patch_int(reader, icon_set, "name", "iconSet.name", false, &is.name_op, &is.name);
    cfvo_list(icon_set, "thresholds", "iconSet.thresholds", &is.thresholds_op, icon_set_thresholds, &is.thresholds,
              &is.thresholds_count);
    flag(icon_set, "reverse", "iconSet.reverse", false, &is.reverse_op, &is.reverse);
    flag(icon_set, "showValue", "iconSet.showValue", true, &is.show_value_op, &is.show_value);
    flag(icon_set, "percent", "iconSet.percent", true, &is.percent_op, &is.percent);
    cfvo(icon_set, "floor", "iconSet.floor", true, &is.floor_op, &is.floor);
    emscripten::val icons;
    if (js_patch_begin(reader, icon_set, "icons", "iconSet.icons", true, &is.icons_op, &icons) &&
        reader.require_array(icons, "iconSet.icons")) {
      pull_icon_array(reader, icons, icon_set_icons);
      is.icons = icon_set_icons.empty() ? nullptr : icon_set_icons.data();
      is.icons_count = static_cast<uint32_t>(icon_set_icons.size());
    }
  }
  if (!reader.ok()) {
    return;
  }
  succeeded(ref.is_id ? fm_sheet_update_cf_rule(handle_, sheet, ref.id.c_str(), &p)
                      : fm_sheet_update_cf_rule_at(handle_, sheet, ref.index, &p));
}

void JsWorkbook::removeConditionalFormatAt(uint32_t sheet, emscripten::val cfRule) {
  if (!live()) {
    return;
  }
  JsNarrowNumericReader reader("Sheet.removeCfRule");
  const CfRuleRef ref = read_cf_rule_ref(reader, cfRule);
  if (!reader.ok()) {
    return;
  }
  succeeded(ref.is_id ? fm_sheet_remove_cf_rule(handle_, sheet, ref.id.c_str())
                      : fm_sheet_remove_cf_rule_at(handle_, sheet, ref.index));
}

void JsWorkbook::setCfRulePriority(uint32_t sheet, emscripten::val cfRule, emscripten::val priority) {
  if (!live()) {
    return;
  }
  JsNarrowNumericReader reader("Sheet.setCfRulePriority");
  const CfRuleRef ref = read_cf_rule_ref(reader, cfRule);
  if (!priority.isNumber()) {
    reader.fail_type("priority", "a number");
  }
  const int32_t value = reader.i32_value(priority, 0, "priority");
  if (!reader.ok()) {
    return;
  }
  uint32_t index = ref.index;
  if (ref.is_id && !find_cf_rule_position(handle_, sheet, ref.id, &index)) {
    return;
  }
  succeeded(fm_sheet_set_cf_rule_priority_at(handle_, sheet, index, value));
}

void JsWorkbook::clearConditionalFormats(uint32_t sheet) {
  succeeded(handle_ != nullptr ? fm_sheet_clear_cf_rules(handle_, sheet) : kBindingInvalidHandle);
}

}  // namespace parts
}  // namespace wasm
}  // namespace formulon
