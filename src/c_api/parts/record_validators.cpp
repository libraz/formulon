//
// C ABI - field validation for the records callers pass in: conditional
// formatting rules, data validations, fonts, fills, borders and pivot specs.

#include <algorithm>
#include <cmath>
#include <cstddef>
#include <cstdint>
#include <cstring>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "c_api/formulon_c.h"
#include "c_api/parts/common.h"
#include "c_api/parts/enum_map.h"
#include "c_api/parts/styles_records.h"
#include "cf/cf_types.h"
#include "styles.h"
#include "utils/error.h"
#include "utils/resource_budget.h"
#include "utils/strings.h"

namespace formulon {
namespace c_api {
namespace parts {

namespace {

// A gradient's numbers: degree, left, right, top, bottom, then every stop position.
std::vector<double> gradient_numbers(const formulon::GradientFill& gradient) {
  std::vector<double> out = {gradient.degree, gradient.left, gradient.right, gradient.top, gradient.bottom};
  for (const formulon::GradientStop& stop : gradient.stops) {
    out.push_back(stop.position);
  }
  return out;
}

bool same_bits(double a, double b) {
  return std::memcmp(&a, &b, sizeof(double)) == 0;
}

// Whether the non-finite `value`, member `k` of `fill`, restates what `held` holds. `fill` has passed the structural
// checks `fill_from_c` relies on.
bool restates_held(const fm_fill_t& fill, double value, std::size_t k, const HeldFills& held) {
  if (!held.whole) {
    return !held.records.empty() &&
           std::all_of(held.records.begin(), held.records.end(), [&](const formulon::FillRecord* record) {
             if (record == nullptr || !record->has_gradient) {
               return false;
             }
             const std::vector<double> numbers = gradient_numbers(record->gradient);
             return k < numbers.size() && same_bits(numbers[k], value);
           });
  }
  const formulon::FillRecord candidate = fill_from_c(fill);
  const std::vector<double> numbers = gradient_numbers(candidate.gradient);
  const std::string key = fill_key(candidate);
  return std::any_of(held.records.begin(), held.records.end(), [&](const formulon::FillRecord* record) {
    if (record == nullptr || !record->has_gradient) {
      return false;
    }
    // The key alone writes a NaN as 0, so the numbers are compared by their bits as well.
    const std::vector<double> other = gradient_numbers(record->gradient);
    return std::equal(numbers.begin(), numbers.end(), other.begin(), other.end(), same_bits) &&
           fill_key(*record) == key;
  });
}

// Rejects a string that is not GUID-shaped (`{XXXXXXXX-XXXX-XXXX-XXXX-XXXXXXXXXXXX}`,
// hexadecimal digits). NULL passes: the entry point synthesizes an id. `""` is refused like any other non-GUID,
// since `ST_Guid` attributes holding anything else make Excel drop the whole block.
fm_status_t check_guid(const char* text, const std::string& field) {
  if (text == nullptr) {
    return 0;
  }
  // `{8-4-4-4-12}`: 32 hexadecimal digits, four hyphens, two braces.
  static constexpr std::string_view kShape = "{XXXXXXXX-XXXX-XXXX-XXXX-XXXXXXXXXXXX}";
  const std::string_view value(text);
  bool shaped = value.size() == kShape.size();
  for (std::size_t i = 0; shaped && i < kShape.size(); ++i) {
    switch (kShape[i]) {
      case 'X':
        shaped = formulon::strings::hex_digit_value(value[i]) >= 0;
        break;
      default:
        shaped = value[i] == kShape[i];
        break;
    }
  }
  if (shaped) {
    return 0;
  }
  return invalid_argument((field + " is not a GUID").c_str(), quoted_context(field, value));
}

}  // namespace

namespace {

// Checks the `type` and `gte` (`fm_tristate_t`) domains of every `fm_cfvo_t`
// in a threshold array and refuses an empty `value`; `path` names the threshold, or the array when `indexed`.
// `max_type` is the highest `type` the array accepts.
// The array bound is the caller's, so an entry point that has not yet
// established `count` against its pointer must not reach here.
fm_status_t check_cfvos(const fm_cfvo_t* thresholds, std::uint32_t count, const std::string& path, bool indexed,
                        cf::CfvoType max_type = cf::CfvoType::AutoMax) {
  for (std::uint32_t i = 0; i < count; ++i) {
    const std::string at = indexed ? element_path(path, i) : path;
    if (thresholds[i].value != nullptr && thresholds[i].value[0] == '\0') {
      const std::string value_path = member_path(at, "value");
      return invalid_argument((value_path + " must not be empty").c_str(), "field=" + value_path);
    }
    if (auto rc = check_enum_domain(thresholds[i].type, 0, static_cast<std::int64_t>(max_type),
                                    member_path(at, "type").c_str());
        rc != 0) {
      return rc;
    }
    if (auto rc = check_tristate(thresholds[i].gte, member_path(at, "gte").c_str()); rc != 0) {
      return rc;
    }
  }
  return 0;
}

}  // namespace

fm_status_t validate(const fm_cf_rule_t& rule, const std::string& path) {
  const auto at = [&path](const char* member) { return cf_rule_member(path, member); };
  // A range the A1 encoder cannot spell reaches the writer as an empty
  // reference, which Excel reads as a broken conditional-formatting
  // block. Rejecting it here names the offending rectangle at set time
  // instead of losing the format at save time.
  if (auto rc = check_rect_list(rule.ranges, rule.range_count, path); rc != 0) {
    return rc;
  }
  if (auto rc =
          check_enum_domain(rule.type, 0, static_cast<std::int64_t>(cf::RuleType::UniqueValues), at("type").c_str());
      rc != 0) {
    return rc;
  }
  const std::pair<std::int32_t, const char*> flags[] = {{rule.has_op, "has_op"},
                                                        {rule.has_time_period, "has_time_period"},
                                                        {rule.stop_if_true, "stop_if_true"},
                                                        {rule.has_dxf_index, "has_dxf_index"},
                                                        {rule.has_rank, "has_rank"},
                                                        {rule.percent, "percent"},
                                                        {rule.bottom, "bottom"},
                                                        {rule.equal_average, "equal_average"},
                                                        {rule.has_std_dev, "has_std_dev"},
                                                        {rule.has_data_bar, "has_data_bar"},
                                                        {rule.has_icon_set, "has_icon_set"}};
  for (const auto& [value, member] : flags) {
    if (auto rc = check_flag(value, at(member).c_str()); rc != 0) {
      return rc;
    }
  }
  if (rule.has_op != 0) {
    if (auto rc = check_enum_domain(rule.op, 0, FM_COMPARISON_OPERATOR_GREATER_THAN_OR_EQUAL, at("op").c_str());
        rc != 0) {
      return rc;
    }
  }
  if (rule.has_time_period != 0) {
    if (auto rc = check_enum_domain(rule.time_period, 0, FM_DATE_PERIOD_NEXT_WEEK, at("time_period").c_str());
        rc != 0) {
      return rc;
    }
  }
  if (auto rc = check_tristate(rule.above_average, at("above_average").c_str()); rc != 0) {
    return rc;
  }
  if (rule.has_std_dev != 0) {
    if (auto rc = check_finite(rule.std_dev, at("std_dev").c_str()); rc != 0) {
      return rc;
    }
  }
  if (rule.has_data_bar != 0) {
    if (auto rc = check_flag(rule.has_data_bar_min_length_pct, at("has_data_bar_min_length_pct").c_str()); rc != 0) {
      return rc;
    }
    if (auto rc = check_flag(rule.has_data_bar_max_length_pct, at("has_data_bar_max_length_pct").c_str()); rc != 0) {
      return rc;
    }
    if (auto rc = check_tristate(rule.data_bar_show_value, at("data_bar_show_value").c_str()); rc != 0) {
      return rc;
    }
    if (auto rc = check_tristate(rule.data_bar_gradient, at("data_bar_gradient").c_str()); rc != 0) {
      return rc;
    }
    if (auto rc = check_cfvos(&rule.data_bar_min, 1U, at("data_bar_min"), false); rc != 0) {
      return rc;
    }
    if (auto rc = check_cfvos(&rule.data_bar_max, 1U, at("data_bar_max"), false); rc != 0) {
      return rc;
    }
    // The automatic bounds are per end: autoMin is a lower bound only and autoMax an upper one.
    const auto crossed = [&at](const char* field, const char* bound) {
      const std::string type = member_path(at(field), "type");
      return invalid_argument((type + " must not be the automatic " + bound).c_str(), "field=" + type);
    };
    if (rule.data_bar_min.type == FM_CF_VALUE_OBJECT_TYPE_AUTO_MAX) {
      return crossed("data_bar_min", "maximum");
    }
    if (rule.data_bar_max.type == FM_CF_VALUE_OBJECT_TYPE_AUTO_MIN) {
      return crossed("data_bar_max", "minimum");
    }
    if (auto rc = check_enum_domain(rule.data_bar_axis_position, 0, FM_CF_DATA_BAR_AXIS_POSITION_NONE,
                                    at("data_bar_axis_position").c_str());
        rc != 0) {
      return rc;
    }
    if (auto rc = check_enum_domain(rule.data_bar_direction, 0, FM_CF_DATA_BAR_DIRECTION_RIGHT_TO_LEFT,
                                    at("data_bar_direction").c_str());
        rc != 0) {
      return rc;
    }
  }
  // The colour-scale scan is bounded by the array shape the entry point
  // accepts, so a record that declares more thresholds than the schema
  // allows is rejected there rather than scanned here. AutoMin and AutoMax are data-bar types.
  if (rule.color_scale_thresholds != nullptr && rule.color_scale_count >= 2U && rule.color_scale_count <= 3U) {
    if (auto rc = check_cfvos(rule.color_scale_thresholds, rule.color_scale_count, at("color_scale_thresholds"), true,
                              cf::CfvoType::Formula);
        rc != 0) {
      return rc;
    }
  }
  // AutoMin and AutoMax have no icon-set threshold form in either file format.
  if (rule.has_icon_set != 0) {
    if (auto rc = check_flag(rule.icon_set_reverse, at("icon_set_reverse").c_str()); rc != 0) {
      return rc;
    }
    if (auto rc = check_flag(rule.has_icon_set_floor, at("has_icon_set_floor").c_str()); rc != 0) {
      return rc;
    }
    if (auto rc = check_tristate(rule.icon_set_show_value, at("icon_set_show_value").c_str()); rc != 0) {
      return rc;
    }
    if (auto rc = check_tristate(rule.icon_set_percent, at("icon_set_percent").c_str()); rc != 0) {
      return rc;
    }
    if (auto rc = check_enum_domain(rule.icon_set, 0, static_cast<std::int64_t>(cf::IconSetName::Five_Boxes),
                                    at("icon_set").c_str());
        rc != 0) {
      return rc;
    }
    if (rule.icon_set_thresholds != nullptr) {
      if (auto rc = check_cfvos(rule.icon_set_thresholds, rule.icon_set_threshold_count, at("icon_set_thresholds"),
                                true, cf::CfvoType::Formula);
          rc != 0) {
        return rc;
      }
    }
    if (rule.has_icon_set_floor != 0) {
      if (auto rc = check_cfvos(&rule.icon_set_floor, 1U, at("icon_set_floor"), false, cf::CfvoType::Formula);
          rc != 0) {
        return rc;
      }
    }
    if (rule.icon_set_icon_count != 0U) {
      // One icon per level, each naming an icon its source set has.
      const std::size_t levels = cf::icon_count(static_cast<cf::IconSetName>(rule.icon_set));
      if (rule.icon_set_icons == nullptr || rule.icon_set_icon_count != levels) {
        const std::string icons = at("icon_set_icons");
        return invalid_argument(
            (icons + " must hold one icon per level").c_str(),
            icons + " count=" + std::to_string(rule.icon_set_icon_count) + " levels=" + std::to_string(levels));
      }
      for (std::uint32_t i = 0; i < rule.icon_set_icon_count; ++i) {
        const fm_cf_icon_t& icon = rule.icon_set_icons[i];
        if (icon.icon_set == FM_ICON_SET_NAME_ABSENT && icon.icon_index == 0) {
          continue;
        }
        const std::size_t available = icon.icon_set < 0 || icon.icon_set > FM_ICON_SET_NAME_NO_ICONS
                                          ? 0U
                                          : cf::cf_icon_set_icon_count(token_of(kIconSetNameTokens, icon.icon_set));
        if (available == 0U || icon.icon_index < 0 || static_cast<std::size_t>(icon.icon_index) >= available) {
          return invalid_argument((element_path(at("icon_set_icons"), i) + " names no icon").c_str(),
                                  element_path(at("icon_set_icons"), i));
        }
      }
    }
  }
  if (auto rc = check_utf8({rule.text}); rc != 0) {
    return rc;
  }
  for (const auto& [value, field] : {std::pair<const char*, const char*>{rule.formula1, "formula1"},
                                     std::pair<const char*, const char*>{rule.formula2, "formula2"}}) {
    if (value != nullptr && value[0] == '\0') {
      return empty_field(at(field).c_str());
    }
  }
  // The id reaches the file as `<x14:cfRule id="...">` and `<x14:id>`,
  // both of schema type `ST_Guid`. Excel repairs a workbook whose
  // extension block holds anything else, and repairing means dropping
  // every conditional format in it.
  return check_guid(rule.id, at("id"));
}

fm_status_t validate(const fm_data_validation_t& v, const std::string& path) {
  const auto at = [&path](const char* member) { return member_path(path, member); };
  if (auto rc = check_rect_list(v.ranges, v.range_count, path); rc != 0) {
    return rc;
  }
  // The three domains the writer's attribute tables spell out
  // (`sheet_xml_builder.cpp`): a value past them is emitted as an absent
  // attribute, so a mistyped `type` saves as "no validation at all".
  if (auto rc = check_enum_domain(v.type, 0, 7, at("type").c_str()); rc != 0) {
    return rc;
  }
  if (auto rc = check_enum_domain(v.op, 0, FM_COMPARISON_OPERATOR_GREATER_THAN_OR_EQUAL, at("op").c_str()); rc != 0) {
    return rc;
  }
  if (auto rc = check_enum_domain(v.error_style, 0, 2, at("error_style").c_str()); rc != 0) {
    return rc;
  }
  if (auto rc = check_tristate(v.allow_blank, at("allow_blank").c_str()); rc != 0) {
    return rc;
  }
  if (auto rc = check_tristate(v.show_input_message, at("show_input_message").c_str()); rc != 0) {
    return rc;
  }
  if (auto rc = check_tristate(v.show_error_message, at("show_error_message").c_str()); rc != 0) {
    return rc;
  }
  if (auto rc = check_tristate(v.show_in_cell_dropdown, at("show_in_cell_dropdown").c_str()); rc != 0) {
    return rc;
  }
  return check_utf8({v.error_title, v.error_message, v.prompt_title, v.prompt_message});
}

fm_status_t validate(const fm_font_t& font, const std::string& path) {
  if (fm_status_t rc = check_finite_non_negative(font.size_pt, member_path(path, "size_pt").c_str()); rc != 0) {
    return rc;
  }
  if (fm_status_t rc = check_font_enums(font, path); rc != 0) {
    return rc;
  }
  return check_utf8({font.name});
}

fm_status_t check_font_enums(const fm_font_t& font, const std::string& path) {
  const auto at = [&path](const char* member) { return member_path(path, member); };
  // `bold` to `extend` are checked whatever their `has_*` says: a 1 applies without it.
  const std::pair<std::int32_t, const char*> flags[] = {{font.bold, "bold"},
                                                        {font.italic, "italic"},
                                                        {font.strike, "strike"},
                                                        {font.outline, "outline"},
                                                        {font.shadow, "shadow"},
                                                        {font.condense, "condense"},
                                                        {font.extend, "extend"},
                                                        {font.has_bold, "has_bold"},
                                                        {font.has_italic, "has_italic"},
                                                        {font.has_strike, "has_strike"},
                                                        {font.has_family, "has_family"},
                                                        {font.has_charset, "has_charset"},
                                                        {font.has_size_pt, "has_size_pt"},
                                                        {font.has_outline, "has_outline"},
                                                        {font.has_shadow, "has_shadow"},
                                                        {font.has_condense, "has_condense"},
                                                        {font.has_extend, "has_extend"}};
  for (const auto& [value, name] : flags) {
    if (fm_status_t rc = check_flag(value, at(name).c_str()); rc != 0) {
      return rc;
    }
  }
  if (fm_status_t rc =
          check_enum_domain(font.underline, 0, FM_UNDERLINE_STYLE_DOUBLE_ACCOUNTING, at("underline").c_str());
      rc != 0) {
    return rc;
  }
  if (fm_status_t rc =
          check_enum_domain(font.vert_align, 0, FM_FONT_VERTICAL_ALIGN_SUBSCRIPT, at("vert_align").c_str());
      rc != 0) {
    return rc;
  }
  if (fm_status_t rc = check_enum_domain(font.family, 0, FM_FONT_FAMILY_DECORATIVE, at("family").c_str()); rc != 0) {
    return rc;
  }
  if (font.has_charset != 0) {
    if (fm_status_t rc = check_enum_domain(font.charset, 0, kMaxFontCharset, at("charset").c_str()); rc != 0) {
      return rc;
    }
  }
  if (fm_status_t rc = check_enum_domain(font.scheme, 0, FM_FONT_SCHEME_MINOR, at("scheme").c_str()); rc != 0) {
    return rc;
  }
  return check_color(font.color, at("color"));
}

fm_status_t validate(const fm_fill_t& fill, const std::string& path, const HeldFills& held) {
  const auto at = [&path](const char* member) { return member_path(path, member); };
  if (fm_status_t rc = check_enum_domain(fill.pattern, 0, FM_FILL_PATTERN_GRAY0625, at("pattern").c_str()); rc != 0) {
    return rc;
  }
  if (fm_status_t rc = check_enum_domain(fill.gradient_type, 0, FM_GRADIENT_TYPE_PATH, at("gradient_type").c_str());
      rc != 0) {
    return rc;
  }
  if (fm_status_t rc = check_flag(fill.has_gradient, at("has_gradient").c_str()); rc != 0) {
    return rc;
  }
  // A gradient fill carries its colours in the stops; the pattern colours do not exist on it.
  if (fill.has_gradient == 0) {
    if (fm_status_t rc = check_color(fill.foreground, at("foreground")); rc != 0) {
      return rc;
    }
    return check_color(fill.background, at("background"));
  }
  if (fill.gradient_stop_count > 0U && fill.gradient_stops == nullptr) {
    return null_field(at("gradient_stops"));
  }
  if (fill.gradient_stop_count > formulon::kMaxGradientStops) {
    return set_binding_error(
        formulon::FormulonErrorCode::kSecurityResourceLimit,
        (at("gradient_stop_count") + " is above the limit").c_str(),
        formulon::limit_context("gradient_stops", fill.gradient_stop_count, formulon::kMaxGradientStops));
  }
  for (std::uint32_t i = 0; i < fill.gradient_stop_count; ++i) {
    const std::string color = member_path(element_path(at("gradient_stops"), i), "color");
    if (fm_status_t rc = check_color(fill.gradient_stops[i].color, color); rc != 0) {
      return rc;
    }
  }
  // Member `k` is in `gradient_numbers` order: the five geometry numbers, then the stop positions.
  const auto check_number = [&](double value, std::size_t k, const std::string& member) -> fm_status_t {
    if (std::isfinite(value) || restates_held(fill, value, k, held)) {
      return 0;
    }
    return check_finite(value, member_path(path, member).c_str());
  };
  const std::pair<double, const char*> geometry[] = {{fill.gradient_angle_deg, "gradient_angle_deg"},
                                                     {fill.gradient_left, "gradient_left"},
                                                     {fill.gradient_right, "gradient_right"},
                                                     {fill.gradient_top, "gradient_top"},
                                                     {fill.gradient_bottom, "gradient_bottom"}};
  std::size_t k = 0;
  for (const auto& [value, member] : geometry) {
    if (fm_status_t rc = check_number(value, k++, member); rc != 0) {
      return rc;
    }
  }
  for (std::uint32_t i = 0; i < fill.gradient_stop_count; ++i) {
    const std::string member = "gradient_stops[" + std::to_string(i) + "].position";
    if (fm_status_t rc = check_number(fill.gradient_stops[i].position, k++, member); rc != 0) {
      return rc;
    }
  }
  return 0;
}

fm_status_t validate(const fm_border_t& border, const std::string& path) {
  const std::pair<const fm_border_side_t*, const char*> sides[] = {{&border.left, "left"},
                                                                   {&border.right, "right"},
                                                                   {&border.top, "top"},
                                                                   {&border.bottom, "bottom"},
                                                                   {&border.diagonal, "diagonal"}};
  for (const auto& [side, name] : sides) {
    const std::string at = member_path(path, name);
    if (fm_status_t rc =
            check_enum_domain(side->style, 0, FM_BORDER_STYLE_SLANT_DASH_DOT, member_path(at, "style").c_str());
        rc != 0) {
      return rc;
    }
    if (fm_status_t rc = check_color(side->color, member_path(at, "color")); rc != 0) {
      return rc;
    }
  }
  if (fm_status_t rc = check_flag(border.diagonal_up, member_path(path, "diagonal_up").c_str()); rc != 0) {
    return rc;
  }
  return check_flag(border.diagonal_down, member_path(path, "diagonal_down").c_str());
}

fm_status_t validate(const fm_alignment_t& alignment, const std::string& path,
                     std::optional<std::uint32_t> held_text_rotation) {
  const auto at = [&path](const char* member) { return member_path(path, member); };
  const std::pair<std::int32_t, const char*> presence[] = {{alignment.has_horizontal, "has_horizontal"},
                                                           {alignment.has_vertical, "has_vertical"},
                                                           {alignment.has_wrap_text, "has_wrap_text"},
                                                           {alignment.has_shrink_to_fit, "has_shrink_to_fit"},
                                                           {alignment.has_indent, "has_indent"},
                                                           {alignment.has_text_rotation, "has_text_rotation"},
                                                           {alignment.has_reading_order, "has_reading_order"},
                                                           {alignment.has_justify_last_line, "has_justify_last_line"},
                                                           {alignment.has_relative_indent, "has_relative_indent"}};
  for (const auto& [value, name] : presence) {
    if (fm_status_t rc = check_flag(value, at(name).c_str()); rc != 0) {
      return rc;
    }
  }
  // A value whose presence flag is 0 is ignored, malformed or not.
  const struct {
    std::int32_t has;
    std::int32_t value;
    const char* name;
  } stated[] = {{alignment.has_wrap_text, alignment.wrap_text, "wrap_text"},
                {alignment.has_shrink_to_fit, alignment.shrink_to_fit, "shrink_to_fit"},
                {alignment.has_justify_last_line, alignment.justify_last_line, "justify_last_line"}};
  for (const auto& flag : stated) {
    if (flag.has != 0) {
      if (fm_status_t rc = check_flag(flag.value, at(flag.name).c_str()); rc != 0) {
        return rc;
      }
    }
  }
  if (alignment.has_horizontal != 0 &&
      (alignment.horizontal < 0 || alignment.horizontal > FM_HORIZONTAL_ALIGN_DISTRIBUTED)) {
    return invalid_argument((at("horizontal") + " must be in 0..7").c_str(),
                            "horizontal=" + std::to_string(alignment.horizontal));
  }
  if (alignment.has_vertical != 0 && (alignment.vertical < 0 || alignment.vertical > FM_VERTICAL_ALIGN_DISTRIBUTED)) {
    return invalid_argument((at("vertical") + " must be in 0..4").c_str(),
                            "vertical=" + std::to_string(alignment.vertical));
  }
  const std::int32_t rotation = alignment.text_rotation;
  if (alignment.has_text_rotation != 0 && (rotation < 0 || rotation > kMaxTextRotation) &&
      rotation != kVerticalTextRotation && !is_held_setting(rotation, held_text_rotation)) {
    return invalid_argument((at("text_rotation") + " must be in 0..180 or 255").c_str(),
                            "text_rotation=" + std::to_string(alignment.text_rotation));
  }
  if (alignment.has_indent != 0) {
    if (fm_status_t rc = check_enum_domain(alignment.indent, 0, kMaxIndent, at("indent").c_str()); rc != 0) {
      return rc;
    }
  }
  if (alignment.has_reading_order != 0 &&
      (alignment.reading_order < 0 || alignment.reading_order > kLastReadingOrder)) {
    return invalid_argument((at("reading_order") + " must be in 0..2").c_str(),
                            "reading_order=" + std::to_string(alignment.reading_order));
  }
  return 0;
}

fm_status_t validate(const fm_cell_protection_t& protection, const std::string& path) {
  if (fm_status_t rc = check_flag(protection.has_locked, member_path(path, "has_locked").c_str()); rc != 0) {
    return rc;
  }
  if (fm_status_t rc = check_flag(protection.has_hidden, member_path(path, "has_hidden").c_str()); rc != 0) {
    return rc;
  }
  if (protection.has_locked != 0) {
    if (fm_status_t rc = check_flag(protection.locked, member_path(path, "locked").c_str()); rc != 0) {
      return rc;
    }
  }
  return protection.has_hidden != 0 ? check_flag(protection.hidden, member_path(path, "hidden").c_str()) : 0;
}

fm_status_t validate(const fm_pivot_data_field_t& spec, const std::string& path) {
  if (auto rc = check_utf8({spec.name}); rc != 0) {
    return rc;
  }
  if (auto rc =
          check_enum_domain(spec.aggregation, 0, FM_PIVOT_AGGREGATION_VARP, member_path(path, "aggregation").c_str());
      rc != 0) {
    return rc;
  }
  return check_enum_domain(spec.show_as, 0, FM_PIVOT_SHOW_VALUES_AS_RANK_DESCENDING,
                           member_path(path, "show_as").c_str());
}

fm_status_t validate(const fm_pivot_filter_t& spec, const std::string& path) {
  if (auto rc = check_utf8({spec.value_text, spec.value_high_text}); rc != 0) {
    return rc;
  }
  return check_enum_domain(spec.kind, 0, FM_PIVOT_FILTER_KIND_M12, member_path(path, "kind").c_str());
}

}  // namespace parts
}  // namespace c_api
}  // namespace formulon
