//
// Properties of a conditional-format rule that the structural edits and the
// readers and writers all decide by, kept in one definition.

#ifndef FORMULON_CF_CF_RULE_TRAITS_H_
#define FORMULON_CF_CF_RULE_TRAITS_H_

#include <cstdint>
#include <initializer_list>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "cf/cf_types.h"

namespace formulon::cf {

/// True when threshold `v` holds a formula: a formula threshold, or a number, percent or percentile one whose value
/// is not a decimal literal (Excel stores a reference, a name or an expression there and evaluates it).
bool cfvo_holds_formula(const CfValueObject& v);

/// Calls `visit` with each non-empty formula text `rule` holds: `formula1`, `formula2`, then every threshold that
/// holds a formula (colour scale, data bar min and max, icon set floor and thresholds). `Rule` is `CFRule` or
/// `const CFRule`, so `visit` may rewrite the text in place.
template <typename Rule, typename Visit>
void for_each_rule_formula(Rule& rule, Visit&& visit) {
  for (auto* text : {&rule.formula1, &rule.formula2}) {
    if (text->has_value() && !(*text)->empty()) {
      visit(**text);
    }
  }
  const auto threshold = [&visit](auto& value) {
    if (cfvo_holds_formula(value) && !value.value.empty()) {
      visit(value.value);
    }
  };
  if (rule.color_scale.has_value()) {
    for (auto& value : rule.color_scale->thresholds) {
      threshold(value);
    }
  }
  if (rule.data_bar.has_value()) {
    threshold(rule.data_bar->min);
    threshold(rule.data_bar->max);
  }
  if (rule.icon_set.has_value()) {
    threshold(rule.icon_set->floor);
    for (auto& value : rule.icon_set->thresholds) {
      threshold(value);
    }
  }
}

/// True when `rule` is stored only in the x14 extension: it draws an x14-only
/// icon set, or a formula or `cfvo` of it names a sheet other than
/// `own_sheet`, spellings resolved among `sheet_list`. An empty `own_sheet`
/// places no rule there by reference.
bool rule_is_x14_only(const CFRule& rule, std::string_view own_sheet, const std::vector<std::string>* sheet_list);

/// True when an x14-only `rule` keeps `stopIfTrue` across an Excel save. Excel drops it from a data bar and from a
/// stock icon set stored only in the x14 extension, so both writers leave it out for those.
bool x14_only_rule_carries_stop_if_true(const CFRule& rule);

/// The first part `rule`'s type requires that it lacks, by its field name: `op`, `formula1`, `formula2` (between
/// and not between), `text` (the four text kinds) or `time_period`; an empty formula counts as absent. `nullopt`
/// when nothing is missing. Excel refuses to author such a rule, though it keeps one read from a file.
std::optional<std::string_view> missing_required_part(const CFRule& rule);

/// True when a structural edit at a range's far edge splits the range for `rule`: it ranks the range (top/bottom N,
/// above/below average, duplicate/unique values) or has a min, max or percent threshold (autoMin/autoMax count as
/// min/max).
bool far_edge_edit_splits_rule(const CFRule& rule);

/// True when every rule of `type` splits on such an edit, since it ranks the range.
bool far_edge_edit_splits_type(RuleType type);

/// True when a threshold of `type` splits a rule on such an edit: min, max, percent, autoMin or autoMax.
bool far_edge_edit_splits_threshold(CfvoType type);

/// Settles the lengths of a data bar read with both elements, as Excel keeps them: `bar` holds the x14 element's
/// (absent attributes 10/90), `legacy_min` / `legacy_max` the legacy element's. The legacy pair wins unless it is
/// 10/90; then 0/100 is kept only when the x14 element states exactly that, and any other x14 pair reads as 10/90.
void settle_data_bar_lengths(DataBarSpec& bar, std::uint8_t legacy_min, std::uint8_t legacy_max);

/// True when `bar`'s lengths need the x14 element, as Excel saves them: a length of 0 or 100.
bool data_bar_lengths_need_x14(const DataBarSpec& bar);

/// The lengths `bar`'s legacy element carries: 10/90 for 0/100, which only the x14 element states, else its own.
std::pair<std::uint8_t, std::uint8_t> legacy_data_bar_lengths(const DataBarSpec& bar);

}  // namespace formulon::cf

#endif  // FORMULON_CF_CF_RULE_TRAITS_H_
