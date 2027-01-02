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
#include <type_traits>
#include <utility>
#include <vector>

#include "cf/cf_types.h"

namespace formulon::cf {

/// True when threshold `v` holds a formula: a formula threshold, or a number, percent or percentile one whose value
/// is not a decimal literal (Excel stores a reference, a name or an expression there and evaluates it).
bool cfvo_holds_formula(const CfValueObject& v);

/// The callback of `for_each_rule_formula`; `ctx` is the pointer passed to the walk.
using RuleFormulaVisit = void (*)(void* ctx, std::string& text);

/// Calls `visit` with each non-empty formula text `rule` holds: `formula1`, `formula2`, then every threshold that
/// holds a formula (colour scale, data bar min and max, icon set floor and thresholds). `visit` may rewrite the text
/// in place.
void for_each_rule_formula(CFRule& rule, RuleFormulaVisit visit, void* ctx);

/// The walk above for a callable `visit(text)`. `Rule` is `CFRule` or `const CFRule`; a const rule's texts reach
/// `visit` as `const std::string&` and are never written.
template <typename Rule, typename Visit>
void for_each_rule_formula(Rule& rule, Visit&& visit) {
  for_each_rule_formula(
      const_cast<CFRule&>(rule),
      [](void* self, std::string& text) {
        if constexpr (std::is_const_v<Rule>) {
          (*static_cast<std::remove_reference_t<Visit>*>(self))(static_cast<const std::string&>(text));
        } else {
          (*static_cast<std::remove_reference_t<Visit>*>(self))(text);
        }
      },
      // A const callable is only ever called, never written through.
      const_cast<void*>(static_cast<const void*>(&visit)));
}

/// True for the four kinds that test a cell's text: contains, does not contain, begins with and ends with.
constexpr bool rule_tests_text(RuleType type) {
  return type == RuleType::ContainsText || type == RuleType::NotContainsText || type == RuleType::BeginsWith ||
         type == RuleType::EndsWith;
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

/// Cuts a loaded colour scale to the stops Excel saves: its colours up to three, with as many thresholds. One with
/// fewer thresholds than that, which Excel opens and refuses to save, or with more than five stays as it is.
void trim_color_scale(ColorScaleSpec& scale);

/// Cuts a loaded icon set of up to five thresholds, the floor included, to the one per icon Excel saves. A longer
/// list, on which Excel raises the repair prompt, stays as it is.
void trim_icon_set(IconSetSpec& set);

/// Settles the lengths of a data bar read with both elements, as Excel keeps them: `bar` holds the x14 element's
/// (absent attributes 10/90), `legacy_min` / `legacy_max` the legacy element's. The legacy pair wins unless it is
/// 10/90; then 0/100 is kept only when the x14 element states exactly that, and any other x14 pair reads as 10/90.
void settle_data_bar_lengths(DataBarSpec& bar, std::uint8_t legacy_min, std::uint8_t legacy_max);

/// True when `bar`'s lengths need the x14 element, as Excel saves them: a length of 0 or 100.
bool data_bar_lengths_need_x14(const DataBarSpec& bar);

/// The lengths `bar`'s legacy element carries: 10/90 for 0/100, which only the x14 element states, else its own.
std::pair<std::uint8_t, std::uint8_t> legacy_data_bar_lengths(const DataBarSpec& bar);

/// True for an automatic bound, autoMin or autoMax: a data bar threshold only the x14 element states.
bool is_automatic_bound(CfvoType type);

/// Settles the bounds of a data bar read with both elements: `bar` holds the legacy element's, `x14_min` / `x14_max`
/// the x14 element's types. A legacy min (max) the x14 element states as autoMin (autoMax) becomes that bound.
void settle_data_bar_bounds(DataBarSpec& bar, CfvoType x14_min, CfvoType x14_max);

/// True when `bar`'s bounds need the x14 element: either is automatic.
bool data_bar_bounds_need_x14(const DataBarSpec& bar);

/// The threshold `v` the legacy element carries: min for autoMin, max for autoMax, else `v` itself.
CfValueObject legacy_data_bar_bound(const CfValueObject& v);

}  // namespace formulon::cf

#endif  // FORMULON_CF_CF_RULE_TRAITS_H_
