//
// ColorScale / DataBar / IconSet resolution. See scale_evaluator.h for
// the contract and cf/cf_evaluator.h for the public-facing rule kinds.

#include "cf/scale_evaluator.h"

#include <algorithm>
#include <cmath>
#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <utility>
#include <vector>

#include "cf/cf_evaluator.h"
#include "cf/cf_helpers.h"
#include "cf/cf_match.h"
#include "cf/cf_rule_traits.h"
#include "cf/cf_types.h"
#include "color_resolve.h"
#include "eval/builtin_names.h"
#include "eval/coerce.h"
#include "eval/eval_context.h"
#include "parser/ast.h"
#include "theme.h"
#include "utils/arena.h"
#include "utils/expected.h"
#include "value.h"

namespace formulon::cf::scales {

namespace {

constexpr double kColorChannelMax = 255.0;

// ---------------------------------------------------------------------------
// CFVO resolution — shared by ColorScale / DataBar / IconSet.
// ---------------------------------------------------------------------------

// A scale threshold belongs to the rule, not to the cell being rendered: Excel resolves it once at the authoring cell,
// so the target is pinned to the anchor and the relative-reference shift is the identity across the block.
Value evaluate_at_anchor(const std::string& source, const CFEvalContext& ctx) {
  CFEvalContext anchored_ctx = ctx;
  anchored_ctx.target = ctx.anchor;
  return helpers::parse_shift_evaluate(source, anchored_ctx);
}

// A formula threshold resolves to a number or a boolean.
std::optional<double> formula_threshold(const std::string& source, const CFEvalContext& ctx) {
  const Value evaluated = evaluate_at_anchor(source, ctx);
  if (evaluated.is_number()) {
    return evaluated.as_number();
  }
  if (evaluated.is_boolean()) {
    return evaluated.as_boolean() ? 1.0 : 0.0;
  }
  return std::nullopt;
}

// A number, percent or percentile threshold holds a decimal literal, or a formula whose value its type then
// transforms: an empty cell reads as 0 and numeric text as its number.
std::optional<double> stated_threshold(const CfValueObject& cfvo, const CFEvalContext& ctx) {
  if (!cfvo_holds_formula(cfvo)) {
    return helpers::parse_double(cfvo.value);
  }
  const Expected<double, ErrorCode> number = eval::coerce_to_number(evaluate_at_anchor(cfvo.value, ctx));
  return number ? std::optional<double>(number.value()) : std::nullopt;
}

enum class PercentileFormula : std::uint8_t { kValue, kZero, kUnresolved };

// A percentile threshold's formula supplies its value only as an unparenthesised cell reference or a name standing
// for a value; a name standing for a reference leaves the rule unresolved, and any other formula puts the threshold
// at 0.
PercentileFormula classify_percentile_formula(const std::string& source, const CFEvalContext& ctx) {
  Arena arena;
  const parser::AstNode* root = eval::parse_formula_entry(source, arena);
  if (root == nullptr) {
    return PercentileFormula::kUnresolved;
  }
  if (root->paren_depth() != 0) {
    return PercentileFormula::kZero;
  }
  switch (root->kind()) {
    case parser::NodeKind::Ref:
      return PercentileFormula::kValue;
    case parser::NodeKind::NameRef: {
      const Value is_ref = evaluate_at_anchor("ISREF(" + source + ")", ctx);
      return is_ref.is_boolean() && !is_ref.as_boolean() ? PercentileFormula::kValue : PercentileFormula::kUnresolved;
    }
    default:
      return PercentileFormula::kZero;
  }
}

// Resolves a single `<cfvo>` to its threshold value, or nullopt when it cannot be resolved (a malformed literal, a
// formula that does not evaluate to a number, an empty population for a population-relative type).
std::optional<double> resolve_cfvo(const CfValueObject& cfvo, const ColorScalePopulation& pop,
                                   const CFEvalContext& ctx) {
  switch (cfvo.type) {
    case CfvoType::Number:
      return stated_threshold(cfvo, ctx);
    case CfvoType::Percent: {
      auto pct = stated_threshold(cfvo, ctx);
      if (!pct.has_value()) {
        return std::nullopt;
      }
      return helpers::interpolate_interval(pop.min, pop.max, *pct / helpers::kPercentDivisor);
    }
    case CfvoType::Percentile: {
      if (pop.sorted.empty()) {
        return std::nullopt;
      }
      if (cfvo_holds_formula(cfvo)) {
        const PercentileFormula kind = classify_percentile_formula(cfvo.value, ctx);
        if (kind == PercentileFormula::kZero) {
          return 0.0;
        }
        if (kind == PercentileFormula::kUnresolved) {
          return std::nullopt;
        }
      }
      auto pct = stated_threshold(cfvo, ctx);
      if (!pct.has_value()) {
        return std::nullopt;
      }
      return helpers::percentile_inc(pop.sorted, *pct / helpers::kPercentDivisor);
    }
    case CfvoType::Min:
    case CfvoType::AutoMin:
      return pop.sorted.empty() ? std::optional<double>() : std::optional<double>(pop.min);
    case CfvoType::Max:
    case CfvoType::AutoMax:
      return pop.sorted.empty() ? std::optional<double>() : std::optional<double>(pop.max);
    case CfvoType::Formula:
      return formula_threshold(cfvo.value, ctx);
  }
  return std::nullopt;
}

std::optional<std::vector<double>> resolve_cfvo_list(const std::vector<CfValueObject>& cfvos,
                                                     const ColorScalePopulation& pop, const CFEvalContext& ctx) {
  std::vector<double> resolved;
  resolved.reserve(cfvos.size());
  for (const CfValueObject& cfvo : cfvos) {
    auto value = resolve_cfvo(cfvo, pop, ctx);
    if (!value.has_value()) {
      return std::nullopt;
    }
    resolved.push_back(*value);
  }
  return resolved;
}

/// Resolves a theme / indexed / auto colour to literal channels. Uses the
/// workbook behind `ctx.eval_ctx` (theme part and `<indexedColors>`); without
/// one, the default theme and built-in palette.
Color effective_color(const Color& color, const CFEvalContext& ctx, ColorContext usage) {
  if (!color.is_symbolic()) {
    return color;
  }
  const Workbook* wb = ctx.eval_ctx != nullptr ? ctx.eval_ctx->workbook() : nullptr;
  const ResolvedColor resolved =
      wb != nullptr ? resolve_color(*wb, color.spec, usage)
                    : resolve_color(color.spec, default_theme(), ThemeSource::kDefault, IndexedPalette{}, usage);
  Color out;
  out.a = static_cast<std::uint8_t>((resolved.argb >> 24U) & 0xFFU);
  out.r = static_cast<std::uint8_t>((resolved.argb >> 16U) & 0xFFU);
  out.g = static_cast<std::uint8_t>((resolved.argb >> 8U) & 0xFFU);
  out.b = static_cast<std::uint8_t>(resolved.argb & 0xFFU);
  return out;
}

// ---------------------------------------------------------------------------
// ColorScale — resolve `<cfvo>` thresholds against the sqref population
// and linearly interpolate the bounding stop colours in RGB space.
// ---------------------------------------------------------------------------

// Linear interpolation between two sRGB colours. `fraction` is clamped
// to [0, 1] by the caller. Each channel moves from `start` by its step
// truncated toward zero, as Excel draws it; alpha moves alongside RGB.
Color interpolate_color(Color start, Color end, double fraction) {
  const auto blend = [fraction](std::uint8_t low_channel, std::uint8_t high_channel) {
    const double step = std::trunc(fraction * (static_cast<double>(high_channel) - static_cast<double>(low_channel)));
    const double clamped = std::max(0.0, std::min(kColorChannelMax, static_cast<double>(low_channel) + step));
    return static_cast<std::uint8_t>(clamped);
  };
  Color out;
  out.r = blend(start.r, end.r);
  out.g = blend(start.g, end.g);
  out.b = blend(start.b, end.b);
  out.a = blend(start.a, end.a);
  return out;
}

// ---------------------------------------------------------------------------
// DataBar axis placement.
//
// `length_pct` is the bar length expressed as a 0..100 percent of the
// bar area (the cell width less a fixed padding): cells at `min_threshold`
// produce `min_length_pct`; cells at `max_threshold` produce
// `max_length_pct`; cells outside clamp.
// `axis_position_pct` follows OOXML semantics: `Automatic` splits at the
// proportional negative offset, `Middle` pins to 50, `None` pins to 0.
// `is_negative` is set when the cell value is strictly negative so the
// host can flip the fill side.
// ---------------------------------------------------------------------------

constexpr double kAxisMid = 50.0;
constexpr double kAxisLeft = 0.0;
constexpr double kAxisRight = 100.0;

double automatic_axis_position(double threshold_min, double threshold_max) {
  // All non-negative → bar grows from the left edge.
  if (threshold_min >= 0.0) {
    return kAxisLeft;
  }
  // All non-positive → bar grows from the right edge.
  if (threshold_max <= 0.0) {
    return kAxisRight;
  }
  // Mixed sign: split proportionally so equal-magnitude positive and
  // negative bars meet at the same axis. Rare degenerate case
  // (threshold_min == 0 == threshold_max) is handled by the branches
  // above.
  const double negative_span = -threshold_min;
  const double total_span = negative_span + threshold_max;
  if (std::isfinite(total_span)) {
    return (negative_span / total_span) * kAxisRight;
  }
  return helpers::interval_fraction(0.0, threshold_min, threshold_max) * kAxisRight;
}

DataBarRender make_data_bar_render(const DataBarSpec& spec, double length_pct, double cell, double threshold_min,
                                   double threshold_max, const CFEvalContext& ctx) {
  DataBarRender render;
  render.length_pct = length_pct;
  render.is_negative = cell < 0.0;
  render.fill = effective_color(render.is_negative ? spec.negative_fill.value_or(spec.fill) : spec.fill, ctx,
                                ColorContext::kFillForeground);
  const std::optional<Color>& border = render.is_negative ? spec.negative_border : spec.border;
  if (border.has_value()) {
    render.border = effective_color(*border, ctx, ColorContext::kBorder);
  }
  render.gradient = spec.gradient;
  render.direction = spec.direction;
  switch (spec.axis_position) {
    case DataBarAxisPosition::None:
      render.axis_position_pct = kAxisLeft;
      break;
    case DataBarAxisPosition::Middle:
      render.axis_position_pct = kAxisMid;
      break;
    case DataBarAxisPosition::Automatic:
      render.axis_position_pct = automatic_axis_position(threshold_min, threshold_max);
      break;
  }
  return render;
}

}  // namespace

// ---------------------------------------------------------------------------
// Public resolvers.
// ---------------------------------------------------------------------------

std::optional<Color> resolve_color_scale(const CFRule& rule, const Value& cell_value, const CFEvalContext& ctx) {
  if (!rule.color_scale.has_value()) {
    return std::nullopt;
  }
  const ColorScaleSpec& spec = *rule.color_scale;
  if (spec.thresholds.size() != spec.colors.size() || spec.thresholds.size() < 2) {
    return std::nullopt;
  }

  ColorScalePopulation fallback;
  const ColorScalePopulation* pop = helpers::numeric_population_for_cell(cell_value, ctx, fallback);
  if (pop == nullptr) {
    return std::nullopt;
  }

  auto resolved_thresholds = resolve_cfvo_list(spec.thresholds, *pop, ctx);
  if (!resolved_thresholds.has_value()) {
    return std::nullopt;
  }

  const double cell = cell_value.as_number();
  // Locate the segment that contains the cell value. Cells outside the
  // outermost stops clamp to the boundary colour.
  if (cell <= resolved_thresholds->front()) {
    return effective_color(spec.colors.front(), ctx, ColorContext::kFillForeground);
  }
  if (cell >= resolved_thresholds->back()) {
    return effective_color(spec.colors.back(), ctx, ColorContext::kFillForeground);
  }
  for (std::size_t i = 0; i + 1 < resolved_thresholds->size(); ++i) {
    const double lower_bound = (*resolved_thresholds)[i];
    const double upper_bound = (*resolved_thresholds)[i + 1];
    if (cell >= lower_bound && cell <= upper_bound) {
      // When the segment collapses (lower == upper), pick the upper
      // colour; the cell is exactly at a stop so either end is correct.
      const double span = upper_bound - lower_bound;
      const double fraction = span == 0.0 ? 1.0 : helpers::interval_fraction(cell, lower_bound, upper_bound);
      // The stops sit evenly on a 0..1 gradient; the cell takes its position there and the segment fraction is
      // read back from that position, as Excel computes it.
      const double width = 1.0 / static_cast<double>(resolved_thresholds->size() - 1U);
      const double stop_position = static_cast<double>(i) * width;
      const double position = stop_position + (fraction * width);
      return interpolate_color(effective_color(spec.colors[i], ctx, ColorContext::kFillForeground),
                               effective_color(spec.colors[i + 1], ctx, ColorContext::kFillForeground),
                               (position - stop_position) / width);
    }
  }
  return effective_color(spec.colors.back(), ctx, ColorContext::kFillForeground);
}

std::optional<DataBarRender> resolve_data_bar(const CFRule& rule, const Value& cell_value, const CFEvalContext& ctx) {
  if (!rule.data_bar.has_value()) {
    return std::nullopt;
  }
  const DataBarSpec& spec = *rule.data_bar;

  ColorScalePopulation fallback;
  const ColorScalePopulation* pop = helpers::numeric_population_for_cell(cell_value, ctx, fallback);
  if (pop == nullptr) {
    return std::nullopt;
  }

  auto threshold_min = resolve_cfvo(spec.min, *pop, ctx);
  auto threshold_max = resolve_cfvo(spec.max, *pop, ctx);
  if (!threshold_min.has_value() || !threshold_max.has_value()) {
    return std::nullopt;
  }
  // An automatic bar bound keeps zero in the span, so bars stay proportional to their values.
  if (spec.min.type == CfvoType::AutoMin) {
    threshold_min = std::min(0.0, *threshold_min);
  }
  if (spec.max.type == CfvoType::AutoMax) {
    threshold_max = std::max(0.0, *threshold_max);
  }
  // An automatic axis reads the bounds in order. Without an axis they stay as stored, and the bar shrinks as the value
  // grows.
  const bool automatic = spec.axis_position == DataBarAxisPosition::Automatic;
  if (automatic && *threshold_min > *threshold_max) {
    std::swap(*threshold_min, *threshold_max);
  }
  // Excel renders a constant population as a full bar. Returning no match
  // here makes every data bar disappear for a range such as [42, 42, 42].
  if (*threshold_min == *threshold_max) {
    return make_data_bar_render(spec, static_cast<double>(spec.max_length_pct), cell_value.as_number(), *threshold_min,
                                *threshold_max, ctx);
  }

  const double cell = cell_value.as_number();
  const auto min_len = static_cast<double>(spec.min_length_pct);
  const auto max_len = static_cast<double>(spec.max_length_pct);

  // OOXML's "automatic axis" semantics split mixed-sign data (min < 0 <
  // max) at the axis instead of interpolating linearly across the whole
  // [min, max] span: a positive value's bar grows rightward from the
  // axis proportional to `value / max`, a negative value's bar grows
  // leftward proportional to `value / min` (both negative, so this is a
  // positive fraction). Using the plain whole-range linear map here
  // would draw negative bars as if they were mirrored positive ones
  // instead of shrinking toward the axis as their magnitude drops.
  //
  // Same-sign data maps linearly over [min, max]; non-positive data pinned to the right edge grows leftward, so
  // the bar lengthens toward the minimum, as the negative side of mixed data does.
  const bool mixed_sign = automatic && *threshold_min < 0.0 && *threshold_max > 0.0;
  double clamped_fraction;
  if (mixed_sign) {
    const double raw_fraction = (cell >= 0.0) ? cell / *threshold_max : cell / *threshold_min;
    clamped_fraction = std::max(0.0, std::min(1.0, raw_fraction));
  } else if (automatic && *threshold_max <= 0.0) {
    const double raw_fraction = helpers::interval_fraction(cell, *threshold_max, *threshold_min);
    clamped_fraction = std::max(0.0, std::min(1.0, raw_fraction));
  } else if (spec.axis_position == DataBarAxisPosition::Middle) {
    // A midpoint axis scales both sides by the larger bound magnitude, so equal magnitudes draw equal bars; a value
    // past a bound draws that bound's bar.
    const double lo = std::min(*threshold_min, *threshold_max);
    const double hi = std::max(*threshold_min, *threshold_max);
    clamped_fraction = std::abs(std::clamp(cell, lo, hi)) / std::max(std::abs(lo), std::abs(hi));
  } else {
    const double raw_fraction = helpers::interval_fraction(cell, *threshold_min, *threshold_max);
    clamped_fraction = std::max(0.0, std::min(1.0, raw_fraction));
  }

  return make_data_bar_render(spec, min_len + clamped_fraction * (max_len - min_len), cell, *threshold_min,
                              *threshold_max, ctx);
}

// ---------------------------------------------------------------------------
// IconSet — bucket the cell value across `N - 1` thresholds and assign
// an icon index in `[0, N - 1]` for an N-icon set.
//
// Each threshold's `gte` flag toggles `>=` vs. `>` at that boundary. The
// loop walks every threshold and bumps the index for each one the cell
// passes — assuming the OOXML reader populated thresholds in ascending
// order, which Excel always emits. `reverse` flips the index so the
// default-up direction can be inverted without re-sorting the colour /
// icon resources.
// ---------------------------------------------------------------------------

std::optional<IconRender> resolve_icon_set(const CFRule& rule, const Value& cell_value, const CFEvalContext& ctx) {
  if (!rule.icon_set.has_value()) {
    return std::nullopt;
  }
  const IconSetSpec& spec = *rule.icon_set;
  if (spec.thresholds.empty()) {
    return std::nullopt;  // A 1-icon "set" has no boundaries to match against.
  }

  ColorScalePopulation fallback;
  const ColorScalePopulation* pop = helpers::numeric_population_for_cell(cell_value, ctx, fallback);
  if (pop == nullptr) {
    return std::nullopt;
  }

  auto resolved = resolve_cfvo_list(spec.thresholds, *pop, ctx);
  const std::optional<double> floor = resolve_cfvo(spec.floor, *pop, ctx);
  if (!resolved.has_value() || !floor.has_value()) {
    return std::nullopt;
  }

  const double cell = cell_value.as_number();
  // Below the floor Excel draws no icon at all (for number,
  // formula and percent floors, with and without `gte`).
  if (spec.floor.gte ? cell < *floor : cell <= *floor) {
    return std::nullopt;
  }
  // A loaded file may list more thresholds than the set has icons; the
  // surplus boundaries are ignored so the index stays inside the set.
  const std::size_t boundaries = std::min(resolved->size(), icon_count(spec.name) - 1U);
  std::uint8_t icon_index = 0;
  for (std::size_t i = 0; i < boundaries; ++i) {
    const bool above = spec.thresholds[i].gte ? (cell >= (*resolved)[i]) : (cell > (*resolved)[i]);
    if (above) {
      icon_index = static_cast<std::uint8_t>(i + 1);
    }
  }

  if (spec.reverse) {
    const auto bucket_count = static_cast<std::uint8_t>(boundaries + 1);
    icon_index = static_cast<std::uint8_t>(bucket_count - 1 - icon_index);
  }

  IconRender render;
  render.set_name = spec.name;
  render.icon_index = icon_index;
  return render;
}

}  // namespace formulon::cf::scales
