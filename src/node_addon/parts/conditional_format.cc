// Conditional-formatting bindings: the `evaluateCfRange` evaluator plus the
// read / mutate surface for per-sheet conditional-format rules.

#include <cctype>
#include <cstddef>
#include <cstdint>
#include <string>
#include <string_view>
#include <vector>

#include "c_api/borrowed_arena.h"
#include "node_addon/parts/styles_internal.h"
#include "node_addon/parts/workbook_class.h"

namespace formulon_node {
namespace {

fm_cfvo_t PullCfvo(CheckedSpecReader& reader, const Napi::Object& spec, formulon::c_api::BorrowedStringArena* strings) {
  fm_cfvo_t out{};
  out.type = reader.RequiredI32(spec, "type");
  out.gte = reader.Tristate(spec, "gte");
  std::string value;
  if (reader.String(spec, "value", &value)) {
    out.value = strings->emplace(value);
  }
  return out;
}

Napi::Object CfvoToJs(Napi::Env env, const fm_cfvo_t& cfvo) {
  Napi::Object out = Napi::Object::New(env);
  out.Set("type", Napi::Number::New(env, static_cast<uint32_t>(cfvo.type)));
  out.Set("gte", JsBool(env, cfvo.gte != FM_TRISTATE_FALSE));
  out.Set("value", JsStringOrNullIfNull(env, cfvo.value));
  return out;
}

/// A custom icon level's required `iconSet`; `null` is a level that names no icon (ABSENT).
int32_t IconLevelSet(CheckedSpecReader& reader, const Napi::Object& icon) {
  const Napi::Value set = reader.Get(icon, "iconSet");
  if (!reader.ok()) {
    return FM_ICON_SET_NAME_ABSENT;
  }
  if (set.IsUndefined()) {
    reader.FailRequired("iconSet");
    return FM_ICON_SET_NAME_ABSENT;
  }
  return set.IsNull() ? static_cast<int32_t>(FM_ICON_SET_NAME_ABSENT)
                      : reader.I32(set, "iconSet", FM_ICON_SET_NAME_ABSENT);
}

/// A custom icon level: its `iconSet` as `IconLevelSet` reads it and its required `iconIndex`.
fm_cf_icon_t PullIcon(CheckedSpecReader& reader, const Napi::Object& icon) {
  const int32_t icon_set = IconLevelSet(reader, icon);
  return fm_cf_icon_t{icon_set, reader.RequiredI32(icon, "iconIndex")};
}

/// Whether a rule of kind `type` requires the input `key` its kind is evaluated from.
bool CfRuleRequires(int32_t type, std::string_view key) {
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

// ---- Conditional formatting -----------------------------------------

Napi::Value Workbook::EvaluateCfRange(const Napi::CallbackInfo& info) {
  Napi::Env env = info.Env();
  const uint32_t sheet = ArgU32(info, 0);
  CheckedSpecReader reader(env);
  fm_cell_rect_t rect{};
  if (!ReadCellRectArg(reader, info, 1, &rect)) {
    return env.Undefined();
  }
  // `options` is `{ timePeriodRules?, todaySerial? }`; an omitted key is the C default: `timePeriod` rules on,
  // measured from the pinned clock, else today.
  fm_cf_range_evaluation_spec_t options = FM_STRUCT_INIT(fm_cf_range_evaluation_spec_t);
  Napi::Object in;
  if (reader.Object(info[2], "", &in)) {
    options.time_period_rules = reader.Tristate(in, "timePeriodRules");
    bool has_today = false;
    options.today_serial = reader.Double(in, "todaySerial", 0.0, &has_today);
    options.has_today_serial = has_today ? 1 : 0;
  }
  if (!reader.ok()) {
    return env.Undefined();
  }
  fm_cf_results_t* results = nullptr;
  fm_status_t rc = fm_sheet_evaluate_cf_range(handle_, sheet, &rect, &options, &results);
  if (rc != 0) {
    return ThrowStatus(env, rc);
  }
  std::size_t cell_count = 0;
  rc = fm_cf_results_get_cell_count(results, &cell_count);
  if (rc != 0) {
    fm_cf_results_destroy(results);
    return ThrowStatus(env, rc);
  }
  Napi::Array cells = Napi::Array::New(env, cell_count);
  for (std::size_t i = 0; i < cell_count; ++i) {
    uint32_t row = 0;
    uint32_t col = 0;
    std::size_t match_count = 0;
    rc = fm_cf_results_get_cell_at(results, i, &row, &col, &match_count);
    if (rc != 0) {
      fm_cf_results_destroy(results);
      return ThrowStatus(env, rc);
    }
    Napi::Array matches = Napi::Array::New(env, match_count);
    for (std::size_t j = 0; j < match_count; ++j) {
      fm_cf_match_info_t m = FM_STRUCT_INIT(fm_cf_match_info_t);
      rc = fm_cf_results_get_match_at(results, i, j, &m);
      if (rc != 0) {
        fm_cf_results_destroy(results);
        return ThrowStatus(env, rc);
      }
      matches.Set(static_cast<uint32_t>(j), TranslateCfMatch(env, m));
    }
    Napi::Object cell = Napi::Object::New(env);
    cell.Set("row", Napi::Number::New(env, row));
    cell.Set("col", Napi::Number::New(env, col));
    cell.Set("matches", matches);
    cells.Set(static_cast<uint32_t>(i), cell);
  }
  fm_cf_results_destroy(results);
  return cells;
}

// ---- Conditional formatting (read / mutate) -------------------------

namespace {

// Builds the `ConditionalFormatEntry` shape of `rule`.
Napi::Object CfRuleToJs(Napi::Env env, const fm_cf_rule_t& rule) {
  Napi::Object item = Napi::Object::New(env);
  item.Set("id", JsString(env, rule.id));
  item.Set("type", Napi::Number::New(env, static_cast<uint32_t>(rule.type)));
  item.Set("priority", Napi::Number::New(env, rule.priority));
  item.Set("stopIfTrue", JsBool(env, rule.stop_if_true));
  Napi::Array ranges = Napi::Array::New(env, rule.range_count);
  for (size_t r = 0; r < rule.range_count; ++r) {
    ranges.Set(static_cast<uint32_t>(r), RangeToJs(env, rule.ranges[r]));
  }
  item.Set("ranges", ranges);
  item.Set("dxfIndex", JsNumberOrNull(env, rule.has_dxf_index, rule.dxf_index));
  item.Set("formula1", JsStringOrNull(env, rule.formula1));
  item.Set("formula2", JsStringOrNull(env, rule.formula2));
  item.Set("operator", JsNumberOrNull(env, rule.has_op, static_cast<uint32_t>(rule.op)));
  item.Set("rank", JsNumberOrNull(env, rule.has_rank, rule.rank));
  item.Set("percent", JsBoolOrNull(env, rule.has_rank, rule.percent));
  item.Set("bottom", JsBoolOrNull(env, rule.has_rank, rule.bottom));
  // The average flags are meaningful only for the AboveAverage rule type.
  const bool above_average_rule = rule.type == FM_CF_RULE_TYPE_ABOVE_AVERAGE;
  item.Set("aboveAverage", above_average_rule ? JsTristate(env, rule.above_average) : env.Null());
  item.Set("equalAverage", JsBoolOrNull(env, above_average_rule ? 1 : 0, rule.equal_average));
  item.Set("stdDev", JsNumberOrNull(env, above_average_rule ? rule.has_std_dev : 0, rule.std_dev));
  // An empty text is a value (an empty operand); only a NULL pointer reads as absent.
  item.Set("text", JsStringOrNullIfNull(env, rule.text));
  item.Set("timePeriod", JsNumberOrNull(env, rule.has_time_period, static_cast<uint32_t>(rule.time_period)));
  item.Set("colorScale", env.Null());
  if (rule.color_scale_count > 0 && rule.color_scale_thresholds != nullptr && rule.color_scale_colors != nullptr) {
    Napi::Object color_scale = Napi::Object::New(env);
    Napi::Array thresholds = Napi::Array::New(env, rule.color_scale_count);
    Napi::Array colors = Napi::Array::New(env, rule.color_scale_count);
    for (uint32_t j = 0; j < rule.color_scale_count; ++j) {
      thresholds.Set(j, CfvoToJs(env, rule.color_scale_thresholds[j]));
      colors.Set(j, ColorSpecToJs(env, rule.color_scale_colors[j]));
    }
    color_scale.Set("thresholds", thresholds);
    color_scale.Set("colors", colors);
    item.Set("colorScale", color_scale);
  }
  item.Set("dataBar", env.Null());
  if (rule.has_data_bar != 0) {
    Napi::Object data_bar = Napi::Object::New(env);
    data_bar.Set("min", CfvoToJs(env, rule.data_bar_min));
    data_bar.Set("max", CfvoToJs(env, rule.data_bar_max));
    data_bar.Set("fill", ColorSpecToJs(env, rule.data_bar_fill));
    data_bar.Set("showValue", JsTristate(env, rule.data_bar_show_value));
    data_bar.Set("minLengthPct", Napi::Number::New(env, static_cast<uint32_t>(rule.data_bar_min_length_pct)));
    data_bar.Set("maxLengthPct", Napi::Number::New(env, static_cast<uint32_t>(rule.data_bar_max_length_pct)));
    // The negative fill and the borders read `null` when the rule states none; the other keys read the value in force.
    data_bar.Set("gradient", JsTristate(env, rule.data_bar_gradient));
    data_bar.Set("axisPosition", Napi::Number::New(env, static_cast<uint32_t>(rule.data_bar_axis_position)));
    data_bar.Set("negativeFill", ColorSpecOrNull(env, rule.data_bar_negative_fill));
    data_bar.Set("border", ColorSpecOrNull(env, rule.data_bar_border));
    data_bar.Set("negativeBorder", ColorSpecOrNull(env, rule.data_bar_negative_border));
    data_bar.Set("axisColor", ColorSpecToJs(env, rule.data_bar_axis_color));
    data_bar.Set("direction", Napi::Number::New(env, static_cast<uint32_t>(rule.data_bar_direction)));
    item.Set("dataBar", data_bar);
  }
  item.Set("iconSet", env.Null());
  if (rule.has_icon_set != 0) {
    Napi::Object icon_set = Napi::Object::New(env);
    icon_set.Set("name", Napi::Number::New(env, static_cast<uint32_t>(rule.icon_set)));
    Napi::Array thresholds = Napi::Array::New(env, rule.icon_set_threshold_count);
    for (uint32_t j = 0; j < rule.icon_set_threshold_count; ++j) {
      thresholds.Set(j, CfvoToJs(env, rule.icon_set_thresholds[j]));
    }
    icon_set.Set("thresholds", thresholds);
    icon_set.Set("reverse", JsBool(env, rule.icon_set_reverse));
    icon_set.Set("showValue", JsTristate(env, rule.icon_set_show_value));
    icon_set.Set("percent", JsTristate(env, rule.icon_set_percent));
    icon_set.Set("floor", rule.has_icon_set_floor != 0 ? Napi::Value(CfvoToJs(env, rule.icon_set_floor)) : env.Null());
    icon_set.Set("icons", env.Null());
    if (rule.icon_set_icon_count != 0U) {
      Napi::Array icons = Napi::Array::New(env, rule.icon_set_icon_count);
      for (uint32_t j = 0; j < rule.icon_set_icon_count; ++j) {
        Napi::Object icon = Napi::Object::New(env);
        const int32_t set = rule.icon_set_icons[j].icon_set;
        icon.Set("iconSet", JsNumberOrNull(env, set != FM_ICON_SET_NAME_ABSENT, set));
        icon.Set("iconIndex", Napi::Number::New(env, rule.icon_set_icons[j].icon_index));
        icons.Set(j, icon);
      }
      icon_set.Set("icons", icons);
    }
    item.Set("iconSet", icon_set);
  }
  return item;
}

// A `CfRuleRef` argument: an id, or a position in the flattened rule list.
struct CfRuleRef {
  bool is_id = false;
  std::string id;
  uint32_t index = 0;
};

// Reads `info[at]` as a `CfRuleRef`; a bad type or number is left on `reader`.
bool ReadCfRuleRef(CheckedSpecReader& reader, const Napi::CallbackInfo& info, std::size_t at, CfRuleRef* out) {
  const Napi::Value value = info[at];
  if (value.IsString()) {
    out->is_id = true;
    out->id = Workbook::ArgString(info, at);
    return true;
  }
  if (!value.IsNumber()) {
    reader.FailType("cfRule", "a number or a string");
    return false;
  }
  out->index = reader.U32(value, "cfRule", 0U);
  return reader.ok();
}

// The position of the first rule whose id matches `id` ignoring case; throws `NotFound` when none does.
bool FindCfRulePosition(Napi::Env env, const fm_workbook_t* handle, uint32_t sheet, const std::string& id,
                        uint32_t* out) {
  std::size_t count = 0;
  if (const fm_status_t rc = fm_sheet_get_cf_rule_count(handle, sheet, &count); rc != 0) {
    ThrowStatus(env, rc);
    return false;
  }
  const auto lower = [](const std::string& text) {
    std::string folded = text;
    for (char& c : folded) {
      c = static_cast<char>(std::tolower(static_cast<unsigned char>(c)));
    }
    return folded;
  };
  const std::string wanted = lower(id);
  for (std::size_t i = 0; i < count; ++i) {
    fm_cf_rule_t rule = FM_STRUCT_INIT(fm_cf_rule_t);
    if (const fm_status_t rc = fm_sheet_get_cf_rule_at(handle, sheet, i, &rule); rc != 0) {
      ThrowStatus(env, rc);
      return false;
    }
    if (rule.id != nullptr && lower(rule.id) == wanted) {
      *out = static_cast<uint32_t>(i);
      return true;
    }
  }
  ThrowBindingStatus(env, FM_STATUS_NOT_FOUND, "cfRule names no conditional-format rule",
                     id.empty() ? std::string("id=") : "id=\"" + id + "\"");
  return false;
}

}  // namespace

Napi::Value Workbook::GetCfRuleCount(const Napi::CallbackInfo& info) {
  return IndexCall(info, [&](fm_workbook_t* handle, std::size_t* out) {
    return fm_sheet_get_cf_rule_count(handle, ArgU32(info, 0), out);
  });
}

Napi::Value Workbook::GetCfRule(const Napi::CallbackInfo& info) {
  return SheetKeyedItemResult(info, handle_, &fm_sheet_get_cf_rule_at, &fm_sheet_get_cf_rule, &CfRuleToJs, "cfRule");
}

Napi::Value Workbook::AddConditionalFormat(const Napi::CallbackInfo& info) {
  Napi::Env env = info.Env();
  const std::size_t sheet = static_cast<std::size_t>(ArgU32(info, 0));
  Napi::Object v = ArgObject(info, 1);

  // Pull every JS field into local storage first; the C ABI receives
  // borrowed `const char*` views that must stay valid until
  // `fm_sheet_add_cf_rule` returns. Threshold value strings go into an
  // arena rather than a vector: the colorScale, dataBar and iconSet
  // branches below all feed the same store, and a vector would relocate
  // the earlier strings as the later branches add theirs.
  std::vector<fm_cell_rect_t> ranges_buf;
  std::vector<fm_cfvo_t> color_scale_thresholds;
  std::vector<fm_color_t> color_scale_colors;
  std::vector<fm_cfvo_t> icon_set_thresholds;
  std::vector<fm_cf_icon_t> icon_set_icons;
  formulon::c_api::BorrowedStringArena cfvo_strings;
  CheckedSpecReader reader(env);
  Napi::Array ranges_arr;
  if (reader.RequiredArray(v, "ranges", &ranges_arr)) {
    (void)ReadCellRects(reader, ranges_arr, "ranges", &ranges_buf);
  }
  std::string id;
  std::string formula1;
  std::string formula2;
  std::string text;
  const bool has_id = reader.String(v, "id", &id);
  // `type` decides which later fields are required, so it is read before them.
  const int32_t type = reader.RequiredI32(v, "type");
  const Napi::Value formula1_value = reader.Get(v, "formula1");
  const bool has_formula1 = reader.String(formula1_value, "formula1", &formula1);
  const bool has_formula2 = reader.String(v, "formula2", &formula2);
  const Napi::Value text_value = reader.Get(v, "text");
  const bool has_text = reader.String(text_value, "text", &text);

  fm_cf_rule_t rule = FM_STRUCT_INIT(fm_cf_rule_t);
  rule.id = has_id ? id.c_str() : nullptr;
  rule.type = type;
  // The input a rule's kind is evaluated from is required of that kind: absent or null is refused at its path.
  if (CfRuleRequires(rule.type, "formula1") && IsNullish(formula1_value)) {
    reader.FailRequired("formula1");
  }
  if (CfRuleRequires(rule.type, "text") && IsNullish(text_value)) {
    reader.FailRequired("text");
  }
  rule.priority = reader.I32(v, "priority", 0);
  rule.stop_if_true = reader.Flag(v, "stopIfTrue", false);
  bool dxf_index_present = false;
  rule.dxf_index = reader.Position(v, "dxfIndex", 0U, &dxf_index_present);
  if (dxf_index_present) {
    rule.has_dxf_index = 1;
  }
  detail::DxfStorage format_storage;
  Napi::Object format;
  if (reader.Object(v, "format", &format)) {
    detail::PullDxfRecord(reader, format, &format_storage);
    rule.format = &format_storage.dxf;
  }
  rule.ranges = ranges_buf.empty() ? nullptr : ranges_buf.data();
  rule.range_count = ranges_buf.size();
  rule.formula1 = has_formula1 ? formula1.c_str() : nullptr;
  rule.formula2 = has_formula2 ? formula2.c_str() : nullptr;
  const Napi::Value op = reader.Get(v, "operator");
  if (CfRuleRequires(rule.type, "operator") && IsNullish(op)) {
    reader.FailRequired("operator");
  }
  rule.op = reader.I32(op, "operator", 0);
  if (reader.ok() && !IsNullish(op)) {
    rule.has_op = 1;
  }
  bool rank_present = false;
  rule.rank = reader.I32(v, "rank", 0, &rank_present);
  if (rank_present) {
    rule.has_rank = 1;
  }
  rule.percent = reader.Flag(v, "percent", false);
  rule.bottom = reader.Flag(v, "bottom", false);
  rule.above_average = reader.Tristate(v, "aboveAverage");
  rule.equal_average = reader.Flag(v, "equalAverage", false);
  bool std_dev_present = false;
  rule.std_dev = reader.Double(v, "stdDev", 0.0, &std_dev_present);
  if (std_dev_present) {
    rule.has_std_dev = 1;
  }
  rule.text = has_text ? text.c_str() : nullptr;
  const Napi::Value time_period = reader.Get(v, "timePeriod");
  if (CfRuleRequires(rule.type, "timePeriod") && IsNullish(time_period)) {
    reader.FailRequired("timePeriod");
  }
  rule.time_period = reader.I32(time_period, "timePeriod", 0);
  if (reader.ok() && !IsNullish(time_period)) {
    rule.has_time_period = 1;
  }
  const Napi::Value color_scale = reader.Get(v, "colorScale");
  if (CfRuleRequires(rule.type, "colorScale") && IsNullish(color_scale)) {
    reader.FailRequired("colorScale");
  }
  Napi::Object cs;
  if (reader.Object(color_scale, "colorScale", &cs)) {
    Napi::Array arr;
    if (reader.RequiredArray(cs, "thresholds", &arr)) {
      color_scale_thresholds.reserve(arr.Length());
      for (uint32_t i = 0; i < arr.Length(); ++i) {
        if (!reader.ok()) {
          break;
        }
        Napi::Value threshold;
        if (!reader.ArrayElement(arr, i, &threshold)) {
          if (!reader.ok()) {
            break;
          }
          continue;
        }
        Napi::Object cfvo;
        if (!reader.Object(threshold, "thresholds[]", &cfvo)) {
          break;
        }
        color_scale_thresholds.push_back(PullCfvo(reader, cfvo, &cfvo_strings));
      }
    }
    if (reader.RequiredArray(cs, "colors", &arr)) {
      color_scale_colors.reserve(arr.Length());
      for (uint32_t i = 0; i < arr.Length(); ++i) {
        if (!reader.ok()) {
          break;
        }
        Napi::Value color;
        if (!reader.ArrayElement(arr, i, &color)) {
          if (!reader.ok()) {
            break;
          }
          continue;
        }
        color_scale_colors.push_back(ReadColorSpec(reader, color, "colors[]"));
      }
    }
    if (reader.ok() && color_scale_thresholds.size() != color_scale_colors.size()) {
      reader.FailInvalid(v, "colorScale", "must hold as many thresholds as colors",
                         "rule.colorScale.thresholds=[] count=" + std::to_string(color_scale_thresholds.size()) +
                             " colors=" + std::to_string(color_scale_colors.size()));
    }
    rule.color_scale_thresholds = color_scale_thresholds.empty() ? nullptr : color_scale_thresholds.data();
    rule.color_scale_colors = color_scale_colors.empty() ? nullptr : color_scale_colors.data();
    rule.color_scale_count = static_cast<uint32_t>(color_scale_thresholds.size());
  }
  const Napi::Value data_bar = reader.Get(v, "dataBar");
  if (CfRuleRequires(rule.type, "dataBar") && IsNullish(data_bar)) {
    reader.FailRequired("dataBar");
  }
  Napi::Object db;
  if (reader.Object(data_bar, "dataBar", &db)) {
    rule.has_data_bar = 1;
    // min, max and fill are required: absent or null is refused at the key's path.
    const auto required = [&](const char* key, Napi::Object* out) {
      const bool present = reader.Object(db, key, out);
      if (!present && reader.ok()) {
        reader.FailRequired(key);
      }
      return present;
    };
    Napi::Object min;
    if (required("min", &min)) {
      rule.data_bar_min = PullCfvo(reader, min, &cfvo_strings);
    }
    Napi::Object max;
    if (required("max", &max)) {
      rule.data_bar_max = PullCfvo(reader, max, &cfvo_strings);
    }
    Napi::Object fill;
    if (required("fill", &fill)) {
      rule.data_bar_fill = ReadColorSpec(reader, fill, "fill");
    }
    rule.data_bar_show_value = reader.Tristate(db, "showValue");
    bool min_length_present = false;
    rule.data_bar_min_length_pct = reader.U32(db, "minLengthPct", 0U, &min_length_present);
    rule.has_data_bar_min_length_pct = min_length_present ? 1 : 0;
    bool max_length_present = false;
    rule.data_bar_max_length_pct = reader.U32(db, "maxLengthPct", 0U, &max_length_present);
    rule.has_data_bar_max_length_pct = max_length_present ? 1 : 0;
    rule.data_bar_gradient = reader.Tristate(db, "gradient");
    rule.data_bar_axis_position = reader.I32(db, "axisPosition", 0);
    Napi::Object negative_fill;
    if (reader.Object(db, "negativeFill", &negative_fill)) {
      rule.data_bar_negative_fill = ReadColorSpec(reader, negative_fill, "negativeFill");
    }
    Napi::Object border;
    if (reader.Object(db, "border", &border)) {
      rule.data_bar_border = ReadColorSpec(reader, border, "border");
    }
    Napi::Object negative_border;
    if (reader.Object(db, "negativeBorder", &negative_border)) {
      rule.data_bar_negative_border = ReadColorSpec(reader, negative_border, "negativeBorder");
    }
    Napi::Object axis_color;
    if (reader.Object(db, "axisColor", &axis_color)) {
      rule.data_bar_axis_color = ReadColorSpec(reader, axis_color, "axisColor");
    }
    rule.data_bar_direction = reader.I32(db, "direction", 0);
  }
  const Napi::Value icon_set = reader.Get(v, "iconSet");
  if (CfRuleRequires(rule.type, "iconSet") && IsNullish(icon_set)) {
    reader.FailRequired("iconSet");
  }
  Napi::Object is;
  if (reader.Object(icon_set, "iconSet", &is)) {
    rule.has_icon_set = 1;
    rule.icon_set = reader.RequiredI32(is, "name");
    Napi::Array arr;
    if (reader.RequiredArray(is, "thresholds", &arr)) {
      icon_set_thresholds.reserve(arr.Length());
      for (uint32_t i = 0; i < arr.Length(); ++i) {
        if (!reader.ok()) {
          break;
        }
        Napi::Value threshold;
        if (!reader.ArrayElement(arr, i, &threshold)) {
          if (!reader.ok()) {
            break;
          }
          continue;
        }
        Napi::Object cfvo;
        if (!reader.Object(threshold, "thresholds[]", &cfvo)) {
          break;
        }
        icon_set_thresholds.push_back(PullCfvo(reader, cfvo, &cfvo_strings));
      }
    }
    rule.icon_set_thresholds = icon_set_thresholds.empty() ? nullptr : icon_set_thresholds.data();
    rule.icon_set_threshold_count = static_cast<uint32_t>(icon_set_thresholds.size());
    rule.icon_set_reverse = reader.Flag(is, "reverse", false);
    rule.icon_set_show_value = reader.Tristate(is, "showValue");
    rule.icon_set_percent = reader.Tristate(is, "percent");
    // An omitted floor keeps Excel's default, `percent 0`.
    Napi::Object floor;
    if (reader.Object(is, "floor", &floor)) {
      rule.has_icon_set_floor = 1;
      rule.icon_set_floor = PullCfvo(reader, floor, &cfvo_strings);
    }
    Napi::Array icons;
    if (reader.Array(is, "icons", &icons)) {
      icon_set_icons.reserve(icons.Length());
      for (uint32_t i = 0; i < icons.Length(); ++i) {
        Napi::Value element;
        if (!reader.ArrayElement(icons, i, &element)) {
          if (!reader.ok()) {
            break;
          }
          continue;
        }
        Napi::Object icon;
        if (!reader.Object(element, "icons[]", &icon)) {
          break;
        }
        icon_set_icons.push_back(PullIcon(reader, icon));
      }
      rule.icon_set_icons = icon_set_icons.empty() ? nullptr : icon_set_icons.data();
      rule.icon_set_icon_count = static_cast<uint32_t>(icon_set_icons.size());
    }
  }
  if (!reader.ok()) {
    // See the matching guard in AddFont. The return value is discarded
    // in favor of the pending exception either way.
    return env.Undefined();
  }
  const char* added_id = nullptr;
  const fm_status_t rc = fm_sheet_add_cf_rule(handle_, sheet, &rule, &added_id);
  return ValueOrThrow(env, rc, rc == 0 ? JsString(env, added_id) : env.Undefined());
}

// Every member is optional: an omitted key keeps the stored value. `null` clears `dxfIndex`, `formula1` and
// `formula2`, and on a data-bar or icon-set setting that has a default it restores that default.
Napi::Value Workbook::UpdateCfRule(const Napi::CallbackInfo& info) {
  Napi::Env env = info.Env();
  const Napi::Object in = ArgObject(info, 2);
  CheckedSpecReader reader(env);
  CfRuleRef ref;
  ReadCfRuleRef(reader, info, 1, &ref);
  fm_cf_rule_patch_t patch = FM_STRUCT_INIT(fm_cf_rule_patch_t);
  std::string text[3];
  std::vector<fm_cell_rect_t> ranges;
  std::vector<fm_cfvo_t> color_scale_thresholds;
  std::vector<fm_color_t> color_scale_colors;
  std::vector<fm_cfvo_t> icon_set_thresholds;
  std::vector<fm_cf_icon_t> icon_set_icons;
  formulon::c_api::BorrowedStringArena cfvo_strings;

  const auto cfvo_list = [&](const Napi::Object& owner, const char* key, std::vector<fm_cfvo_t>* list) {
    const Napi::Value value = reader.Get(owner, key);
    const PatchKey state = ClassifyPatchKey(reader, value, key, false);
    Napi::Array array;
    if (state == PatchKey::kSet && reader.Array(value, key, &array)) {
      for (uint32_t i = 0; i < array.Length() && reader.ok(); ++i) {
        Napi::Value element;
        Napi::Object cfvo;
        if (reader.ArrayElement(array, i, &element) && reader.Object(element, "thresholds[]", &cfvo)) {
          list->push_back(PullCfvo(reader, cfvo, &cfvo_strings));
        }
      }
    }
    return static_cast<fm_patch_op_t>(state);
  };
  const auto cfvo_one = [&](const Napi::Object& owner, const char* key, fm_cfvo_t* out, bool nullable) {
    const Napi::Value value = reader.Get(owner, key);
    const PatchKey state = ClassifyPatchKey(reader, value, key, nullable);
    Napi::Object object;
    if (state == PatchKey::kSet && reader.Object(value, key, &object)) {
      *out = PullCfvo(reader, object, &cfvo_strings);
    }
    return static_cast<fm_patch_op_t>(state);
  };

  patch.priority_op = PatchI32(reader, in, "priority", &patch.priority);
  patch.stop_if_true_op = PatchBool(reader, in, "stopIfTrue", &patch.stop_if_true);
  patch.dxf_index_op = PatchNullablePosition(reader, in, "dxfIndex", &patch.dxf_index);
  PatchRanges(reader, in, &ranges, &patch);
  patch.formula1_op = PatchString(reader, in, "formula1", true, &text[0], &patch.formula1);
  patch.formula2_op = PatchString(reader, in, "formula2", true, &text[1], &patch.formula2);
  patch.op_op = PatchI32(reader, in, "operator", &patch.op);
  patch.rank_op = PatchI32(reader, in, "rank", &patch.rank);
  patch.percent_op = PatchBool(reader, in, "percent", &patch.percent);
  patch.bottom_op = PatchBool(reader, in, "bottom", &patch.bottom);
  patch.above_average_op = PatchBool(reader, in, "aboveAverage", &patch.above_average);
  patch.equal_average_op = PatchBool(reader, in, "equalAverage", &patch.equal_average);
  patch.std_dev_op = PatchDouble(reader, in, "stdDev", &patch.std_dev);
  patch.text_op = PatchString(reader, in, "text", false, &text[2], &patch.text);
  patch.time_period_op = PatchI32(reader, in, "timePeriod", &patch.time_period);

  Napi::Object color_scale;
  if (PatchObject(reader, in, "colorScale", &color_scale)) {
    fm_cf_color_scale_patch_t& cs = patch.color_scale;
    cs.thresholds_op = cfvo_list(color_scale, "thresholds", &color_scale_thresholds);
    const Napi::Value colors = reader.Get(color_scale, "colors");
    const PatchKey colors_state = ClassifyPatchKey(reader, colors, "colors", false);
    cs.colors_op = static_cast<fm_patch_op_t>(colors_state);
    Napi::Array colors_array;
    if (colors_state == PatchKey::kSet && reader.Array(colors, "colors", &colors_array)) {
      for (uint32_t i = 0; i < colors_array.Length() && reader.ok(); ++i) {
        Napi::Value color;
        if (reader.ArrayElement(colors_array, i, &color)) {
          color_scale_colors.push_back(ReadColorSpec(reader, color, "colors[]"));
        }
      }
    }
  }
  Napi::Object data_bar;
  if (PatchObject(reader, in, "dataBar", &data_bar)) {
    fm_cf_data_bar_patch_t& db = patch.data_bar;
    db.min_op = cfvo_one(data_bar, "min", &db.min, false);
    db.max_op = cfvo_one(data_bar, "max", &db.max, false);
    db.fill_op = PatchColor(reader, data_bar, "fill", false, &db.fill);
    db.show_value_op = PatchNullableBool(reader, data_bar, "showValue", &db.show_value);
    db.min_length_pct_op = PatchNullableU32(reader, data_bar, "minLengthPct", &db.min_length_pct);
    db.max_length_pct_op = PatchNullableU32(reader, data_bar, "maxLengthPct", &db.max_length_pct);
    db.gradient_op = PatchNullableBool(reader, data_bar, "gradient", &db.gradient);
    db.axis_position_op = PatchNullableI32(reader, data_bar, "axisPosition", &db.axis_position);
    db.negative_fill_op = PatchColor(reader, data_bar, "negativeFill", true, &db.negative_fill);
    db.border_op = PatchColor(reader, data_bar, "border", true, &db.border);
    db.negative_border_op = PatchColor(reader, data_bar, "negativeBorder", true, &db.negative_border);
    db.axis_color_op = PatchColor(reader, data_bar, "axisColor", true, &db.axis_color);
    db.direction_op = PatchNullableI32(reader, data_bar, "direction", &db.direction);
  }
  Napi::Object icon_set;
  if (PatchObject(reader, in, "iconSet", &icon_set)) {
    fm_cf_icon_set_patch_t& is = patch.icon_set;
    is.name_op = PatchI32(reader, icon_set, "name", &is.name);
    is.thresholds_op = cfvo_list(icon_set, "thresholds", &icon_set_thresholds);
    is.reverse_op = PatchBool(reader, icon_set, "reverse", &is.reverse);
    is.show_value_op = PatchNullableBool(reader, icon_set, "showValue", &is.show_value);
    is.percent_op = PatchNullableBool(reader, icon_set, "percent", &is.percent);
    is.floor_op = cfvo_one(icon_set, "floor", &is.floor, true);
    const Napi::Value icons = reader.Get(icon_set, "icons");
    const PatchKey icons_state = ClassifyPatchKey(reader, icons, "icons", true);
    is.icons_op = static_cast<fm_patch_op_t>(icons_state);
    Napi::Array icons_array;
    if (icons_state == PatchKey::kSet && reader.Array(icons, "icons", &icons_array)) {
      for (uint32_t i = 0; i < icons_array.Length() && reader.ok(); ++i) {
        Napi::Value element;
        Napi::Object icon;
        if (reader.ArrayElement(icons_array, i, &element) && reader.Object(element, "icons[]", &icon)) {
          icon_set_icons.push_back(PullIcon(reader, icon));
        }
      }
    }
  }
  if (!reader.ok()) {
    return env.Undefined();
  }
  patch.color_scale.thresholds = color_scale_thresholds.empty() ? nullptr : color_scale_thresholds.data();
  patch.color_scale.thresholds_count = static_cast<uint32_t>(color_scale_thresholds.size());
  patch.color_scale.colors = color_scale_colors.empty() ? nullptr : color_scale_colors.data();
  patch.color_scale.colors_count = static_cast<uint32_t>(color_scale_colors.size());
  patch.icon_set.thresholds = icon_set_thresholds.empty() ? nullptr : icon_set_thresholds.data();
  patch.icon_set.thresholds_count = static_cast<uint32_t>(icon_set_thresholds.size());
  patch.icon_set.icons = icon_set_icons.empty() ? nullptr : icon_set_icons.data();
  patch.icon_set.icons_count = static_cast<uint32_t>(icon_set_icons.size());
  const fm_status_t rc = ref.is_id ? fm_sheet_update_cf_rule(handle_, ArgU32(info, 0), ref.id.c_str(), &patch)
                                   : fm_sheet_update_cf_rule_at(handle_, ArgU32(info, 0), ref.index, &patch);
  return ValueOrThrow(env, rc, env.Undefined());
}

Napi::Value Workbook::RemoveConditionalFormatAt(const Napi::CallbackInfo& info) {
  Napi::Env env = info.Env();
  CheckedSpecReader reader(env);
  CfRuleRef ref;
  if (!ReadCfRuleRef(reader, info, 1, &ref)) {
    return env.Undefined();
  }
  const fm_status_t rc = ref.is_id ? fm_sheet_remove_cf_rule(handle_, ArgU32(info, 0), ref.id.c_str())
                                   : fm_sheet_remove_cf_rule_at(handle_, ArgU32(info, 0), ref.index);
  return ValueOrThrow(env, rc, env.Undefined());
}

Napi::Value Workbook::SetCfRulePriority(const Napi::CallbackInfo& info) {
  Napi::Env env = info.Env();
  CheckedSpecReader reader(env);
  CfRuleRef ref;
  if (!ReadCfRuleRef(reader, info, 1, &ref)) {
    return env.Undefined();
  }
  uint32_t index = ref.index;
  if (ref.is_id && !FindCfRulePosition(env, handle_, ArgU32(info, 0), ref.id, &index)) {
    return env.Undefined();
  }
  return ValueOrThrow(env, fm_sheet_set_cf_rule_priority_at(handle_, ArgU32(info, 0), index, ArgI32(info, 2)),
                      env.Undefined());
}

Napi::Value Workbook::ClearConditionalFormats(const Napi::CallbackInfo& info) {
  Napi::Env env = info.Env();
  const std::size_t sheet = static_cast<std::size_t>(ArgU32(info, 0));
  return ValueOrThrow(env, fm_sheet_clear_cf_rules(handle_, sheet), env.Undefined());
}
}  // namespace formulon_node
