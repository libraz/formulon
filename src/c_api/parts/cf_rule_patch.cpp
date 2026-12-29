//
// C ABI - conditional-format rule patches: checking a patch against the rule it
// updates and merging it over the rule's current record.

#include "c_api/parts/cf_rule_patch.h"

#include <cstddef>
#include <cstdint>
#include <string>
#include <string_view>
#include <tuple>
#include <utility>

#include "c_api/formulon_c.h"
#include "c_api/parts/common.h"
#include "cf/cf_types.h"

using formulon::c_api::parts::check_flag;
using formulon::c_api::parts::check_patch_op;
using formulon::c_api::parts::invalid_argument;
using formulon::c_api::parts::invalid_argument_at;
using formulon::c_api::parts::member_path;
using formulon::c_api::parts::null_field;
using formulon::c_api::parts::tristate_of;

namespace {

// One scalar or string field of `fm_cf_rule_patch_t`: its op, name, whether
// the rule's type uses it, and whether it can be cleared.
struct PatchField {
  fm_patch_op_t op;
  const char* name;
  bool used;
  bool clearable;
};

bool is_text_type(formulon::cf::RuleType type) {
  return type >= formulon::cf::RuleType::ContainsText && type <= formulon::cf::RuleType::EndsWith;
}

// A SET array must be present when its count is non-zero.
fm_status_t check_set_array(fm_patch_op_t op, const void* data, std::size_t count, const char* path) {
  if (op == FM_PATCH_OP_SET && count != 0U && data == nullptr) {
    return null_field(path);
  }
  return 0;
}

// A SET string must be present.
fm_status_t check_set_string(fm_patch_op_t op, const char* value, const char* path) {
  if (op == FM_PATCH_OP_SET && value == nullptr) {
    return null_field(path);
  }
  return 0;
}

// Writes a data-bar patch's SET and CLEAR fields over `merged`.
void merge_data_bar_patch(const fm_cf_data_bar_patch_t& db, fm_cf_rule_t* merged) {
  merged->has_data_bar = 1;
  if (db.min_op == FM_PATCH_OP_SET) {
    merged->data_bar_min = db.min;
  }
  if (db.max_op == FM_PATCH_OP_SET) {
    merged->data_bar_max = db.max;
  }
  if (db.fill_op == FM_PATCH_OP_SET) {
    merged->data_bar_fill = db.fill;
  }
  if (db.show_value_op == FM_PATCH_OP_SET) {
    merged->data_bar_show_value = tristate_of(db.show_value != 0);
  } else if (db.show_value_op == FM_PATCH_OP_CLEAR) {
    merged->data_bar_show_value = FM_TRISTATE_TRUE;
  }
  if (db.min_length_pct_op == FM_PATCH_OP_SET) {
    merged->has_data_bar_min_length_pct = 1;
    merged->data_bar_min_length_pct = db.min_length_pct;
  } else if (db.min_length_pct_op == FM_PATCH_OP_CLEAR) {
    merged->has_data_bar_min_length_pct = 0;
    merged->data_bar_min_length_pct = 0;
  }
  if (db.max_length_pct_op == FM_PATCH_OP_SET) {
    merged->has_data_bar_max_length_pct = 1;
    merged->data_bar_max_length_pct = db.max_length_pct;
  } else if (db.max_length_pct_op == FM_PATCH_OP_CLEAR) {
    merged->has_data_bar_max_length_pct = 0;
    merged->data_bar_max_length_pct = 0;
  }
  if (db.gradient_op == FM_PATCH_OP_SET) {
    merged->data_bar_gradient = tristate_of(db.gradient != 0);
  } else if (db.gradient_op == FM_PATCH_OP_CLEAR) {
    merged->data_bar_gradient = FM_TRISTATE_TRUE;
  }
  if (db.axis_position_op == FM_PATCH_OP_SET) {
    merged->data_bar_axis_position = db.axis_position;
  } else if (db.axis_position_op == FM_PATCH_OP_CLEAR) {
    merged->data_bar_axis_position = FM_CF_DATA_BAR_AXIS_POSITION_AUTOMATIC;
  }
  if (db.negative_fill_op == FM_PATCH_OP_SET) {
    merged->data_bar_negative_fill = db.negative_fill;
  } else if (db.negative_fill_op == FM_PATCH_OP_CLEAR) {
    merged->data_bar_negative_fill = fm_color_t{};
  }
  if (db.border_op == FM_PATCH_OP_SET) {
    merged->data_bar_border = db.border;
  } else if (db.border_op == FM_PATCH_OP_CLEAR) {
    merged->data_bar_border = fm_color_t{};
  }
  if (db.negative_border_op == FM_PATCH_OP_SET) {
    merged->data_bar_negative_border = db.negative_border;
  } else if (db.negative_border_op == FM_PATCH_OP_CLEAR) {
    merged->data_bar_negative_border = fm_color_t{};
  }
  if (db.axis_color_op == FM_PATCH_OP_SET) {
    merged->data_bar_axis_color = db.axis_color;
  } else if (db.axis_color_op == FM_PATCH_OP_CLEAR) {
    merged->data_bar_axis_color = fm_color_t{};
  }
  if (db.direction_op == FM_PATCH_OP_SET) {
    merged->data_bar_direction = db.direction;
  } else if (db.direction_op == FM_PATCH_OP_CLEAR) {
    merged->data_bar_direction = FM_CF_DATA_BAR_DIRECTION_CONTEXT;
  }
}

// Writes an icon-set patch's SET and CLEAR fields over `merged`.
void merge_icon_set_patch(const fm_cf_icon_set_patch_t& is, fm_cf_rule_t* merged) {
  merged->has_icon_set = 1;
  if (is.name_op == FM_PATCH_OP_SET) {
    merged->icon_set = is.name;
  }
  if (is.thresholds_op == FM_PATCH_OP_SET) {
    merged->icon_set_thresholds = is.thresholds;
    merged->icon_set_threshold_count = is.thresholds_count;
  }
  if (is.reverse_op == FM_PATCH_OP_SET) {
    merged->icon_set_reverse = is.reverse;
  }
  if (is.show_value_op == FM_PATCH_OP_SET) {
    merged->icon_set_show_value = tristate_of(is.show_value != 0);
  } else if (is.show_value_op == FM_PATCH_OP_CLEAR) {
    merged->icon_set_show_value = FM_TRISTATE_TRUE;
  }
  if (is.percent_op == FM_PATCH_OP_SET) {
    merged->icon_set_percent = tristate_of(is.percent != 0);
  } else if (is.percent_op == FM_PATCH_OP_CLEAR) {
    merged->icon_set_percent = FM_TRISTATE_TRUE;
  }
  if (is.floor_op == FM_PATCH_OP_SET) {
    merged->has_icon_set_floor = 1;
    merged->icon_set_floor = is.floor;
  } else if (is.floor_op == FM_PATCH_OP_CLEAR) {
    merged->has_icon_set_floor = 0;
    merged->icon_set_floor = fm_cfvo_t{};
  }
  if (is.icons_op == FM_PATCH_OP_SET) {
    merged->icon_set_icons = is.icons;
    merged->icon_set_icon_count = is.icons_count;
  } else if (is.icons_op == FM_PATCH_OP_CLEAR) {
    merged->icon_set_icons = nullptr;
    merged->icon_set_icon_count = 0;
  }
}

}  // namespace

namespace formulon::c_api::parts {

// Types whose first formula Excel derives from the rule's other settings.
bool has_derived_formula(formulon::cf::RuleType type) {
  return type >= formulon::cf::RuleType::ContainsText && type <= formulon::cf::RuleType::TimePeriod;
}

// Refuses a patch field the rule's type does not use, a malformed op, a SET
// value that is missing, and counts or percentages out of range.
fm_status_t check_update_patch(const fm_cf_rule_patch_t& patch, const formulon::cf::CFRule& current) {
  using formulon::cf::RuleType;
  const RuleType type = current.type;
  const bool top10 = type == RuleType::Top10;
  const bool average = type == RuleType::AboveAverage;
  const bool color_scale = type == RuleType::ColorScale;
  const bool data_bar = type == RuleType::DataBar;
  const bool icon_set = type == RuleType::IconSet;
  const bool cell_is = type == RuleType::CellIs;
  const fm_cf_color_scale_patch_t& cs = patch.color_scale;
  const fm_cf_data_bar_patch_t& db = patch.data_bar;
  const fm_cf_icon_set_patch_t& is = patch.icon_set;

  const PatchField fields[] = {
      {patch.priority_op, "priority", true, false},
      {patch.stop_if_true_op, "stop_if_true", true, false},
      {patch.dxf_index_op, "dxf_index", true, true},
      {patch.ranges_op, "ranges", true, false},
      {patch.formula1_op, "formula1", cell_is || type == RuleType::Expression, true},
      {patch.formula2_op, "formula2", cell_is, true},
      {patch.op_op, "op", cell_is, false},
      {patch.rank_op, "rank", top10, false},
      {patch.percent_op, "percent", top10, false},
      {patch.bottom_op, "bottom", top10, false},
      {patch.above_average_op, "above_average", average, false},
      {patch.equal_average_op, "equal_average", average, false},
      {patch.std_dev_op, "std_dev", average, false},
      {patch.text_op, "text", is_text_type(type), false},
      {patch.time_period_op, "time_period", type == RuleType::TimePeriod, false},
      {cs.thresholds_op, "color_scale.thresholds", color_scale, false},
      {cs.colors_op, "color_scale.colors", color_scale, false},
      {db.min_op, "data_bar.min", data_bar, false},
      {db.max_op, "data_bar.max", data_bar, false},
      {db.fill_op, "data_bar.fill", data_bar, false},
      {db.show_value_op, "data_bar.show_value", data_bar, true},
      {db.min_length_pct_op, "data_bar.min_length_pct", data_bar, true},
      {db.max_length_pct_op, "data_bar.max_length_pct", data_bar, true},
      {db.gradient_op, "data_bar.gradient", data_bar, true},
      {db.axis_position_op, "data_bar.axis_position", data_bar, true},
      {db.negative_fill_op, "data_bar.negative_fill", data_bar, true},
      {db.border_op, "data_bar.border", data_bar, true},
      {db.negative_border_op, "data_bar.negative_border", data_bar, true},
      {db.axis_color_op, "data_bar.axis_color", data_bar, true},
      {db.direction_op, "data_bar.direction", data_bar, true},
      {is.name_op, "icon_set.name", icon_set, false},
      {is.thresholds_op, "icon_set.thresholds", icon_set, false},
      {is.reverse_op, "icon_set.reverse", icon_set, false},
      {is.show_value_op, "icon_set.show_value", icon_set, true},
      {is.percent_op, "icon_set.percent", icon_set, true},
      {is.floor_op, "icon_set.floor", icon_set, true},
      {is.icons_op, "icon_set.icons", icon_set, true},
  };
  for (const PatchField& f : fields) {
    if (auto rc = check_patch_op(f.op, f.name, f.clearable); rc != 0) {
      return rc;
    }
    if (f.op != FM_PATCH_OP_KEEP && !f.used) {
      return invalid_argument_at(std::string(f.name), " is not used by the rule type", std::string("field=") + f.name);
    }
  }
  // The merge reads a SET flag as `!= 0`, so its domain is checked on the patch.
  const std::tuple<fm_patch_op_t, std::int32_t, const char*> flags[] = {
      {patch.stop_if_true_op, patch.stop_if_true, "stop_if_true"},
      {patch.percent_op, patch.percent, "percent"},
      {patch.bottom_op, patch.bottom, "bottom"},
      {patch.above_average_op, patch.above_average, "above_average"},
      {patch.equal_average_op, patch.equal_average, "equal_average"},
      {db.show_value_op, db.show_value, "data_bar.show_value"},
      {db.gradient_op, db.gradient, "data_bar.gradient"},
      {is.reverse_op, is.reverse, "icon_set.reverse"},
      {is.show_value_op, is.show_value, "icon_set.show_value"},
      {is.percent_op, is.percent, "icon_set.percent"}};
  for (const auto& [op, value, name] : flags) {
    if (op != FM_PATCH_OP_SET) {
      continue;
    }
    if (auto rc = check_flag(value, name); rc != 0) {
      return rc;
    }
  }
  if (auto rc = check_set_string(patch.formula1_op, patch.formula1, "formula1"); rc != 0) {
    return rc;
  }
  if (auto rc = check_set_string(patch.formula2_op, patch.formula2, "formula2"); rc != 0) {
    return rc;
  }
  if (auto rc = check_set_string(patch.text_op, patch.text, "text"); rc != 0) {
    return rc;
  }
  if (auto rc = check_set_array(patch.ranges_op, patch.ranges, patch.range_count, "ranges"); rc != 0) {
    return rc;
  }
  if (auto rc = check_set_array(cs.thresholds_op, cs.thresholds, cs.thresholds_count, "color_scale.thresholds");
      rc != 0) {
    return rc;
  }
  if (auto rc = check_set_array(cs.colors_op, cs.colors, cs.colors_count, "color_scale.colors"); rc != 0) {
    return rc;
  }
  if (auto rc = check_set_array(is.thresholds_op, is.thresholds, is.thresholds_count, "icon_set.thresholds"); rc != 0) {
    return rc;
  }
  if (auto rc = check_set_array(is.icons_op, is.icons, is.icons_count, "icon_set.icons"); rc != 0) {
    return rc;
  }
  if (cs.thresholds_op == FM_PATCH_OP_SET || cs.colors_op == FM_PATCH_OP_SET) {
    const std::size_t stored_thresholds = current.color_scale.has_value() ? current.color_scale->thresholds.size() : 0U;
    const std::size_t stored_colors = current.color_scale.has_value() ? current.color_scale->colors.size() : 0U;
    const std::size_t thresholds = cs.thresholds_op == FM_PATCH_OP_SET ? cs.thresholds_count : stored_thresholds;
    const std::size_t colors = cs.colors_op == FM_PATCH_OP_SET ? cs.colors_count : stored_colors;
    if (thresholds != colors) {
      return invalid_argument(
          "color_scale must hold as many thresholds as colors",
          "color_scale.thresholds=[] count=" + std::to_string(thresholds) + " colors=" + std::to_string(colors));
    }
  }
  if (data_bar) {
    if (db.min_length_pct_op == FM_PATCH_OP_SET && db.min_length_pct > 100U) {
      return invalid_argument("data_bar.min_length_pct must be in 0..100",
                              "data_bar.min_length_pct=" + std::to_string(db.min_length_pct) + " max=100");
    }
    if (db.max_length_pct_op == FM_PATCH_OP_SET && db.max_length_pct > 100U) {
      return invalid_argument("data_bar.max_length_pct must be in 0..100",
                              "data_bar.max_length_pct=" + std::to_string(db.max_length_pct) + " max=100");
    }
  }
  return 0;
}

// Writes every SET and CLEAR field of `patch` over `merged`, the rule as it reads today.
void merge_update_patch(const fm_cf_rule_patch_t& patch, formulon::cf::RuleType type, fm_cf_rule_t* merged) {
  const fm_cf_color_scale_patch_t& cs = patch.color_scale;
  if (patch.priority_op == FM_PATCH_OP_SET) {
    merged->priority = patch.priority;
  }
  if (patch.stop_if_true_op == FM_PATCH_OP_SET) {
    merged->stop_if_true = patch.stop_if_true;
  }
  if (patch.dxf_index_op == FM_PATCH_OP_SET) {
    merged->has_dxf_index = 1;
    merged->dxf_index = patch.dxf_index;
  } else if (patch.dxf_index_op == FM_PATCH_OP_CLEAR) {
    merged->has_dxf_index = 0;
    merged->dxf_index = 0;
  }
  if (patch.ranges_op == FM_PATCH_OP_SET) {
    merged->ranges = patch.ranges;
    merged->range_count = patch.range_count;
  }
  // A derived formula follows the rule's settings and ranges, so it is
  // derived again; the other types take the formula as input.
  if (has_derived_formula(type)) {
    merged->formula1 = nullptr;
  }
  if (patch.formula1_op == FM_PATCH_OP_SET) {
    merged->formula1 = patch.formula1;
  } else if (patch.formula1_op == FM_PATCH_OP_CLEAR) {
    merged->formula1 = nullptr;
  }
  if (patch.formula2_op == FM_PATCH_OP_SET) {
    merged->formula2 = patch.formula2;
  } else if (patch.formula2_op == FM_PATCH_OP_CLEAR) {
    merged->formula2 = nullptr;
  }
  if (patch.op_op == FM_PATCH_OP_SET) {
    merged->has_op = 1;
    merged->op = patch.op;
  }
  if (patch.rank_op == FM_PATCH_OP_SET) {
    merged->has_rank = 1;
    merged->rank = patch.rank;
  }
  if (patch.percent_op == FM_PATCH_OP_SET) {
    merged->percent = patch.percent;
  }
  if (patch.bottom_op == FM_PATCH_OP_SET) {
    merged->bottom = patch.bottom;
  }
  if (patch.above_average_op == FM_PATCH_OP_SET) {
    merged->above_average = tristate_of(patch.above_average != 0);
  }
  if (patch.equal_average_op == FM_PATCH_OP_SET) {
    merged->equal_average = patch.equal_average;
  }
  if (patch.std_dev_op == FM_PATCH_OP_SET) {
    merged->has_std_dev = 1;
    merged->std_dev = patch.std_dev;
  }
  if (patch.text_op == FM_PATCH_OP_SET) {
    merged->text = patch.text;
  }
  if (patch.time_period_op == FM_PATCH_OP_SET) {
    merged->has_time_period = 1;
    merged->time_period = patch.time_period;
  }
  if (cs.thresholds_op == FM_PATCH_OP_SET) {
    merged->color_scale_thresholds = cs.thresholds;
    merged->color_scale_count = cs.thresholds_count;
  }
  if (cs.colors_op == FM_PATCH_OP_SET) {
    merged->color_scale_colors = cs.colors;
    merged->color_scale_count = cs.colors_count;
  }
  if (type == formulon::cf::RuleType::DataBar) {
    merge_data_bar_patch(patch.data_bar, merged);
  }
  if (type == formulon::cf::RuleType::IconSet) {
    merge_icon_set_patch(patch.icon_set, merged);
  }
}

std::string cf_rule_member(std::string_view path, std::string_view member) {
  if (!path.empty()) {
    return member_path(path, member);
  }
  // The members `fm_cf_rule_patch_t` nests; the others are spelled as in the record.
  static constexpr std::pair<std::string_view, std::string_view> kPatchMembers[] = {
      {"color_scale_thresholds", "color_scale.thresholds"},
      {"color_scale_colors", "color_scale.colors"},
      {"data_bar_min", "data_bar.min"},
      {"data_bar_max", "data_bar.max"},
      {"data_bar_fill", "data_bar.fill"},
      {"data_bar_show_value", "data_bar.show_value"},
      {"data_bar_gradient", "data_bar.gradient"},
      {"data_bar_axis_position", "data_bar.axis_position"},
      {"data_bar_negative_fill", "data_bar.negative_fill"},
      {"data_bar_border", "data_bar.border"},
      {"data_bar_negative_border", "data_bar.negative_border"},
      {"data_bar_axis_color", "data_bar.axis_color"},
      {"data_bar_direction", "data_bar.direction"},
      {"icon_set", "icon_set.name"},
      {"icon_set_thresholds", "icon_set.thresholds"},
      {"icon_set_show_value", "icon_set.show_value"},
      {"icon_set_percent", "icon_set.percent"},
      {"icon_set_floor", "icon_set.floor"},
      {"icon_set_icons", "icon_set.icons"}};
  for (const auto& [record, patch] : kPatchMembers) {
    if (member == record) {
      return std::string(patch);
    }
  }
  return std::string(member);
}

}  // namespace formulon::c_api::parts
