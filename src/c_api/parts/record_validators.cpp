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
fm_status_t check_guid(const char* text, const char* field) {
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
  return invalid_argument((std::string(field) + " is not a GUID").c_str(),
                          std::string(field) + "=" + std::string(value));
}

}  // namespace

namespace {

// Checks the `type` and `gte` (`fm_tristate_t`) domains of every `fm_cfvo_t`
// in a threshold array and refuses an empty `value`; `field` names the array in the diagnostic.
// `max_type` is the highest `type` the array accepts.
// The array bound is the caller's, so an entry point that has not yet
// established `count` against its pointer must not reach here.
fm_status_t check_cfvos(const fm_cfvo_t* thresholds, std::uint32_t count, const char* field,
                        cf::CfvoType max_type = cf::CfvoType::AutoMax) {
  const std::string type_field = std::string(field) + ".type";
  const std::string gte_field = std::string(field) + ".gte";
  for (std::uint32_t i = 0; i < count; ++i) {
    if (thresholds[i].value != nullptr && thresholds[i].value[0] == '\0') {
      return invalid_argument((std::string(field) + ".value must not be empty").c_str(),
                              std::string("field=") + field + ".value");
    }
    if (auto rc = check_enum_domain(thresholds[i].type, 0, static_cast<std::int64_t>(max_type), type_field.c_str());
        rc != 0) {
      return rc;
    }
    if (auto rc = check_tristate(thresholds[i].gte, gte_field.c_str()); rc != 0) {
      return rc;
    }
  }
  return 0;
}

}  // namespace

fm_status_t validate(const fm_cf_rule_t& rule) {
  // A range the A1 encoder cannot spell reaches the writer as an empty
  // reference, which Excel reads as a broken conditional-formatting
  // block. Rejecting it here names the offending rectangle at set time
  // instead of losing the format at save time.
  if (auto rc = check_rect_list(rule.ranges, rule.range_count); rc != 0) {
    return rc;
  }
  if (auto rc = check_enum_domain(rule.type, 0, static_cast<std::int64_t>(cf::RuleType::UniqueValues), "type");
      rc != 0) {
    return rc;
  }
  if (rule.has_op != 0) {
    if (auto rc = check_enum_domain(rule.op, 0, FM_COMPARISON_OPERATOR_GREATER_THAN_OR_EQUAL, "op"); rc != 0) {
      return rc;
    }
  }
  if (rule.has_time_period != 0) {
    if (auto rc = check_enum_domain(rule.time_period, 0, FM_DATE_PERIOD_NEXT_WEEK, "time_period"); rc != 0) {
      return rc;
    }
  }
  if (auto rc = check_tristate(rule.above_average, "above_average"); rc != 0) {
    return rc;
  }
  if (rule.has_std_dev != 0) {
    if (auto rc = check_finite(rule.std_dev, "std_dev"); rc != 0) {
      return rc;
    }
  }
  if (rule.has_data_bar != 0) {
    if (auto rc = check_tristate(rule.data_bar_show_value, "data_bar_show_value"); rc != 0) {
      return rc;
    }
    if (auto rc = check_tristate(rule.data_bar_gradient, "data_bar_gradient"); rc != 0) {
      return rc;
    }
    if (auto rc = check_cfvos(&rule.data_bar_min, 1U, "data_bar_min"); rc != 0) {
      return rc;
    }
    if (auto rc = check_cfvos(&rule.data_bar_max, 1U, "data_bar_max"); rc != 0) {
      return rc;
    }
    if (auto rc = check_enum_domain(rule.data_bar_axis_position, 0, FM_CF_DATA_BAR_AXIS_POSITION_NONE,
                                    "data_bar_axis_position");
        rc != 0) {
      return rc;
    }
    if (auto rc =
            check_enum_domain(rule.data_bar_direction, 0, FM_CF_DATA_BAR_DIRECTION_RIGHT_TO_LEFT, "data_bar_direction");
        rc != 0) {
      return rc;
    }
  }
  // The colour-scale scan is bounded by the array shape the entry point
  // accepts, so a record that declares more thresholds than the schema
  // allows is rejected there rather than scanned here. AutoMin and AutoMax are data-bar types.
  if (rule.color_scale_thresholds != nullptr && rule.color_scale_count >= 2U && rule.color_scale_count <= 3U) {
    if (auto rc = check_cfvos(rule.color_scale_thresholds, rule.color_scale_count, "color_scale_thresholds[]",
                              cf::CfvoType::Formula);
        rc != 0) {
      return rc;
    }
  }
  if (rule.has_icon_set != 0) {
    if (auto rc = check_tristate(rule.icon_set_show_value, "icon_set_show_value"); rc != 0) {
      return rc;
    }
    if (auto rc = check_tristate(rule.icon_set_percent, "icon_set_percent"); rc != 0) {
      return rc;
    }
    if (auto rc =
            check_enum_domain(rule.icon_set, 0, static_cast<std::int64_t>(cf::IconSetName::Five_Boxes), "icon_set");
        rc != 0) {
      return rc;
    }
    if (rule.icon_set_thresholds != nullptr) {
      if (auto rc = check_cfvos(rule.icon_set_thresholds, rule.icon_set_threshold_count, "icon_set_thresholds[]");
          rc != 0) {
        return rc;
      }
    }
    if (rule.has_icon_set_floor != 0) {
      if (auto rc = check_cfvos(&rule.icon_set_floor, 1U, "icon_set_floor"); rc != 0) {
        return rc;
      }
    }
    if (rule.icon_set_icon_count != 0U) {
      // One icon per level, each naming an icon its source set has.
      const std::size_t levels = cf::icon_count(static_cast<cf::IconSetName>(rule.icon_set));
      if (rule.icon_set_icons == nullptr || rule.icon_set_icon_count != levels) {
        return invalid_argument(
            "icon_set_icons must hold one icon per level",
            "icon_set_icons count=" + std::to_string(rule.icon_set_icon_count) + " levels=" + std::to_string(levels));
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
          return invalid_argument(("icon_set_icons[" + std::to_string(i) + "] names no icon").c_str(),
                                  "icon_set_icons[" + std::to_string(i) + "]");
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
      return empty_field(field);
    }
  }
  // The id reaches the file as `<x14:cfRule id="...">` and `<x14:id>`,
  // both of schema type `ST_Guid`. Excel repairs a workbook whose
  // extension block holds anything else, and repairing means dropping
  // every conditional format in it.
  return check_guid(rule.id, "id");
}

fm_status_t validate(const fm_data_validation_t& v) {
  if (auto rc = check_rect_list(v.ranges, v.range_count); rc != 0) {
    return rc;
  }
  // The three domains the writer's attribute tables spell out
  // (`sheet_xml_builder.cpp`): a value past them is emitted as an absent
  // attribute, so a mistyped `type` saves as "no validation at all".
  if (auto rc = check_enum_domain(v.type, 0, 7, "type"); rc != 0) {
    return rc;
  }
  if (auto rc = check_enum_domain(v.op, 0, FM_COMPARISON_OPERATOR_GREATER_THAN_OR_EQUAL, "op"); rc != 0) {
    return rc;
  }
  if (auto rc = check_enum_domain(v.error_style, 0, 2, "error_style"); rc != 0) {
    return rc;
  }
  if (auto rc = check_tristate(v.allow_blank, "allow_blank"); rc != 0) {
    return rc;
  }
  if (auto rc = check_tristate(v.show_input_message, "show_input_message"); rc != 0) {
    return rc;
  }
  if (auto rc = check_tristate(v.show_error_message, "show_error_message"); rc != 0) {
    return rc;
  }
  if (auto rc = check_tristate(v.show_in_cell_dropdown, "show_in_cell_dropdown"); rc != 0) {
    return rc;
  }
  return check_utf8({v.error_title, v.error_message, v.prompt_title, v.prompt_message});
}

fm_status_t validate(const fm_font_t& font) {
  if (fm_status_t rc = check_finite_non_negative(font.size_pt, "font.size_pt"); rc != 0) {
    return rc;
  }
  if (fm_status_t rc = check_font_enums(font); rc != 0) {
    return rc;
  }
  return check_utf8({font.name});
}

fm_status_t check_font_enums(const fm_font_t& font) {
  if (fm_status_t rc = check_enum_domain(font.underline, 0, FM_UNDERLINE_STYLE_DOUBLE_ACCOUNTING, "font.underline");
      rc != 0) {
    return rc;
  }
  if (fm_status_t rc = check_enum_domain(font.vert_align, 0, FM_FONT_VERTICAL_ALIGN_SUBSCRIPT, "font.vert_align");
      rc != 0) {
    return rc;
  }
  if (fm_status_t rc = check_enum_domain(font.family, 0, FM_FONT_FAMILY_DECORATIVE, "font.family"); rc != 0) {
    return rc;
  }
  if (font.has_charset != 0) {
    if (fm_status_t rc = check_enum_domain(font.charset, 0, kMaxFontCharset, "font.charset"); rc != 0) {
      return rc;
    }
  }
  if (fm_status_t rc = check_enum_domain(font.scheme, 0, FM_FONT_SCHEME_MINOR, "font.scheme"); rc != 0) {
    return rc;
  }
  return check_color_kind(font.color, "font.color.kind");
}

fm_status_t validate(const fm_fill_t& fill, const std::string& path, const HeldFills& held) {
  const auto at = [&path](const char* member) { return path + "." + member; };
  if (fm_status_t rc = check_enum_domain(fill.pattern, 0, FM_FILL_PATTERN_GRAY0625, at("pattern").c_str()); rc != 0) {
    return rc;
  }
  if (fm_status_t rc = check_enum_domain(fill.gradient_type, 0, FM_GRADIENT_TYPE_PATH, at("gradient_type").c_str());
      rc != 0) {
    return rc;
  }
  // A gradient fill carries its colours in the stops; the pattern colours do not exist on it.
  if (fill.has_gradient == 0) {
    if (fm_status_t rc = check_color_kind(fill.foreground, at("foreground.kind").c_str()); rc != 0) {
      return rc;
    }
    return check_color_kind(fill.background, at("background.kind").c_str());
  }
  if (fill.gradient_stop_count > 0U && fill.gradient_stops == nullptr) {
    return null_field(at("gradient_stops"));
  }
  if (fill.gradient_stop_count > formulon::kMaxGradientStops) {
    return set_binding_error(
        formulon::FormulonErrorCode::kSecurityResourceLimit, "gradient_stop_count is above the limit",
        formulon::limit_context("gradient_stops", fill.gradient_stop_count, formulon::kMaxGradientStops));
  }
  for (std::uint32_t i = 0; i < fill.gradient_stop_count; ++i) {
    const std::string kind = at("gradient_stops") + "[" + std::to_string(i) + "].color.kind";
    if (fm_status_t rc = check_color_kind(fill.gradient_stops[i].color, kind.c_str()); rc != 0) {
      return rc;
    }
  }
  // Member `k` is in `gradient_numbers` order: the five geometry numbers, then the stop positions.
  const auto check_number = [&](double value, std::size_t k, const std::string& member) -> fm_status_t {
    if (std::isfinite(value) || restates_held(fill, value, k, held)) {
      return 0;
    }
    return check_finite(value, at(member).c_str());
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

fm_status_t validate(const fm_border_t& border) {
  struct Side {
    const fm_border_side_t* side;
    const char* style_field;
    const char* color_field;
  };
  const Side sides[] = {{&border.left, "border.left.style", "border.left.color.kind"},
                        {&border.right, "border.right.style", "border.right.color.kind"},
                        {&border.top, "border.top.style", "border.top.color.kind"},
                        {&border.bottom, "border.bottom.style", "border.bottom.color.kind"},
                        {&border.diagonal, "border.diagonal.style", "border.diagonal.color.kind"}};
  for (const Side& entry : sides) {
    if (fm_status_t rc = check_enum_domain(entry.side->style, 0, FM_BORDER_STYLE_SLANT_DASH_DOT, entry.style_field);
        rc != 0) {
      return rc;
    }
    if (fm_status_t rc = check_color_kind(entry.side->color, entry.color_field); rc != 0) {
      return rc;
    }
  }
  return 0;
}

fm_status_t validate(const fm_alignment_t& alignment, std::optional<std::uint32_t> held_text_rotation) {
  // A value whose presence flag is 0 is ignored, malformed or not.
  if (alignment.has_horizontal != 0 &&
      (alignment.horizontal < 0 || alignment.horizontal > FM_HORIZONTAL_ALIGN_DISTRIBUTED)) {
    return invalid_argument("horizontal must be in 0..7", "horizontal=" + std::to_string(alignment.horizontal));
  }
  if (alignment.has_vertical != 0 && (alignment.vertical < 0 || alignment.vertical > FM_VERTICAL_ALIGN_DISTRIBUTED)) {
    return invalid_argument("vertical must be in 0..4", "vertical=" + std::to_string(alignment.vertical));
  }
  const std::int32_t rotation = alignment.text_rotation;
  if (alignment.has_text_rotation != 0 && (rotation < 0 || rotation > kMaxTextRotation) &&
      rotation != kVerticalTextRotation && !is_held_setting(rotation, held_text_rotation)) {
    return invalid_argument("text_rotation must be in 0..180 or 255",
                            "text_rotation=" + std::to_string(alignment.text_rotation));
  }
  if (alignment.has_indent != 0) {
    if (fm_status_t rc = check_enum_domain(alignment.indent, 0, kMaxIndent, "indent"); rc != 0) {
      return rc;
    }
  }
  if (alignment.has_reading_order != 0 &&
      (alignment.reading_order < 0 || alignment.reading_order > kLastReadingOrder)) {
    return invalid_argument("reading_order must be in 0..2",
                            "reading_order=" + std::to_string(alignment.reading_order));
  }
  return 0;
}

fm_status_t validate(const fm_pivot_data_field_t& spec) {
  if (auto rc = check_utf8({spec.name}); rc != 0) {
    return rc;
  }
  if (auto rc = check_enum_domain(spec.aggregation, 0, FM_PIVOT_AGGREGATION_VARP, "aggregation"); rc != 0) {
    return rc;
  }
  return check_enum_domain(spec.show_as, 0, FM_PIVOT_SHOW_VALUES_AS_RANK_DESCENDING, "show_as");
}

fm_status_t validate(const fm_pivot_filter_t& spec) {
  if (auto rc = check_utf8({spec.value_text, spec.value_high_text}); rc != 0) {
    return rc;
  }
  return check_enum_domain(spec.kind, 0, FM_PIVOT_FILTER_KIND_M12, "kind");
}

}  // namespace parts
}  // namespace c_api
}  // namespace formulon
