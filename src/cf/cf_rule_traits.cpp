//
// Implementation of the conditional-format rule properties. See cf_rule_traits.h.

#include "cf/cf_rule_traits.h"

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <initializer_list>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "cf/cf_types.h"
#include "parser/parser.h"
#include "utils/double_parse.h"

namespace formulon::cf {
namespace {

bool CfvoReferencesOtherSheet(const CfValueObject& v, std::string_view own_sheet,
                              const std::vector<std::string>* sheet_list) {
  return cfvo_holds_formula(v) && parser::formula_references_other_sheet(v.value, own_sheet, sheet_list);
}

// True when `pred` holds for a threshold of `rule`, tried in order: colour-scale stops, data-bar min then max, icon
// floor then icon thresholds.
template <typename Rule, typename Pred>
bool any_threshold(Rule& rule, Pred pred) {
  if (rule.color_scale.has_value()) {
    for (auto& v : rule.color_scale->thresholds) {
      if (pred(v)) {
        return true;
      }
    }
  }
  if (rule.data_bar.has_value() && (pred(rule.data_bar->min) || pred(rule.data_bar->max))) {
    return true;
  }
  if (rule.icon_set.has_value()) {
    if (pred(rule.icon_set->floor)) {
      return true;
    }
    for (auto& v : rule.icon_set->thresholds) {
      if (pred(v)) {
        return true;
      }
    }
  }
  return false;
}

}  // namespace

std::optional<std::string_view> missing_required_part(const CFRule& rule) {
  const auto lacks = [](const std::optional<std::string>& formula) { return !formula.has_value() || formula->empty(); };
  switch (rule.type) {
    case RuleType::Expression:
      return lacks(rule.formula1) ? std::optional<std::string_view>("formula1") : std::nullopt;
    case RuleType::CellIs:
      if (!rule.op.has_value()) {
        return "op";
      }
      if (lacks(rule.formula1)) {
        return "formula1";
      }
      if ((*rule.op == CellIsOperator::Between || *rule.op == CellIsOperator::NotBetween) && lacks(rule.formula2)) {
        return "formula2";
      }
      return std::nullopt;
    case RuleType::ContainsText:
    case RuleType::NotContainsText:
    case RuleType::BeginsWith:
    case RuleType::EndsWith:
      return rule.text.has_value() ? std::nullopt : std::optional<std::string_view>("text");
    case RuleType::TimePeriod:
      return rule.time_period.has_value() ? std::nullopt : std::optional<std::string_view>("time_period");
    default:
      return std::nullopt;
  }
}

bool cfvo_holds_formula(const CfValueObject& v) {
  if (v.type == CfvoType::Formula) {
    return true;
  }
  double literal = 0;
  return (v.type == CfvoType::Number || v.type == CfvoType::Percent || v.type == CfvoType::Percentile) &&
         !v.value.empty() && !parse_double_exact(v.value, &literal);
}

void for_each_rule_formula(CFRule& rule, RuleFormulaVisit visit, void* ctx) {
  for (std::optional<std::string>* text : {&rule.formula1, &rule.formula2}) {
    if (text->has_value() && !(*text)->empty()) {
      visit(ctx, **text);
    }
  }
  any_threshold(rule, [visit, ctx](CfValueObject& value) {
    if (cfvo_holds_formula(value) && !value.value.empty()) {
      visit(ctx, value.value);
    }
    return false;
  });
}

bool rule_is_x14_only(const CFRule& rule, std::string_view own_sheet, const std::vector<std::string>* sheet_list) {
  if (rule.icon_set.has_value() && is_x14_icon_set(rule.icon_set->name)) {
    return true;
  }
  if (own_sheet.empty()) {
    return false;
  }
  for (const std::optional<std::string>* formula : {&rule.formula1, &rule.formula2}) {
    if (formula->has_value() && parser::formula_references_other_sheet(**formula, own_sheet, sheet_list)) {
      return true;
    }
  }
  return any_threshold(rule, [own_sheet, sheet_list](const CfValueObject& v) {
    return CfvoReferencesOtherSheet(v, own_sheet, sheet_list);
  });
}

bool x14_only_rule_carries_stop_if_true(const CFRule& rule) {
  if (rule.type == RuleType::DataBar) {
    return false;
  }
  return !(rule.type == RuleType::IconSet && rule.icon_set.has_value() && rule.icon_set->custom_icons.empty());
}

bool far_edge_edit_splits_type(RuleType type) {
  return type == RuleType::Top10 || type == RuleType::AboveAverage || type == RuleType::DuplicateValues ||
         type == RuleType::UniqueValues;
}

bool far_edge_edit_splits_threshold(CfvoType type) {
  return type == CfvoType::Min || type == CfvoType::Max || type == CfvoType::Percent || type == CfvoType::AutoMin ||
         type == CfvoType::AutoMax;
}

bool far_edge_edit_splits_rule(const CFRule& rule) {
  return far_edge_edit_splits_type(rule.type) ||
         any_threshold(rule, [](const CfValueObject& v) { return far_edge_edit_splits_threshold(v.type); });
}

namespace {

// The most thresholds a surplus is cut from, an icon set's floor included.
constexpr std::size_t kTrimmableCfvos = 5U;

}  // namespace

void trim_color_scale(ColorScaleSpec& scale) {
  const std::size_t stops = std::min<std::size_t>(scale.colors.size(), 3U);
  if (stops >= 2U && scale.thresholds.size() >= stops && scale.thresholds.size() <= kTrimmableCfvos) {
    scale.thresholds.resize(stops);
    scale.colors.resize(stops);
  }
}

void trim_icon_set(IconSetSpec& set) {
  const std::size_t boundaries = icon_count(set.name) - 1U;
  if (set.thresholds.size() > boundaries && set.thresholds.size() < kTrimmableCfvos) {
    set.thresholds.resize(boundaries);
  }
}

void settle_data_bar_lengths(DataBarSpec& bar, std::uint8_t legacy_min, std::uint8_t legacy_max) {
  const bool legacy_default = legacy_min == kDefaultDataBarMinLengthPct && legacy_max == kDefaultDataBarMaxLengthPct;
  if (legacy_default && bar.min_length_pct == 0U && bar.max_length_pct == 100U) {
    return;
  }
  bar.min_length_pct = legacy_min;
  bar.max_length_pct = legacy_max;
}

bool data_bar_lengths_need_x14(const DataBarSpec& bar) {
  return bar.min_length_pct == 0U || bar.max_length_pct == 100U;
}

std::pair<std::uint8_t, std::uint8_t> legacy_data_bar_lengths(const DataBarSpec& bar) {
  if (bar.min_length_pct == 0U && bar.max_length_pct == 100U) {
    return {kDefaultDataBarMinLengthPct, kDefaultDataBarMaxLengthPct};
  }
  return {bar.min_length_pct, bar.max_length_pct};
}

bool is_automatic_bound(CfvoType type) {
  return type == CfvoType::AutoMin || type == CfvoType::AutoMax;
}

void settle_data_bar_bounds(DataBarSpec& bar, CfvoType x14_min, CfvoType x14_max) {
  if (bar.min.type == CfvoType::Min && x14_min == CfvoType::AutoMin) {
    bar.min.type = CfvoType::AutoMin;
  }
  if (bar.max.type == CfvoType::Max && x14_max == CfvoType::AutoMax) {
    bar.max.type = CfvoType::AutoMax;
  }
}

bool data_bar_bounds_need_x14(const DataBarSpec& bar) {
  return is_automatic_bound(bar.min.type) || is_automatic_bound(bar.max.type);
}

CfValueObject legacy_data_bar_bound(const CfValueObject& v) {
  CfValueObject out = v;
  if (v.type == CfvoType::AutoMin) {
    out.type = CfvoType::Min;
  } else if (v.type == CfvoType::AutoMax) {
    out.type = CfvoType::Max;
  }
  return out;
}

}  // namespace formulon::cf
