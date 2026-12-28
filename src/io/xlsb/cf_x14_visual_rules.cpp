// Standalone data bar and colour scale BrtBeginCFRule14 records read into the model and written back, and the
// BrtBeginDataBar14 / BrtColor14 codecs the linked data-bar payload shares with them.

#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <utility>
#include <vector>

#include "cf/cf_rule_traits.h"
#include "io/cf_writer.h"
#include "io/xlsb/cf_records.h"
#include "io/xlsb/cf_x14_link.h"
#include "io/xlsb/cf_x14_records_internal.h"
#include "io/xlsb/feature_formula.h"
#include "io/xlsb/frt_records.h"
#include "io/xlsb/record.h"
#include "io/xlsb/record_writer.h"
#include "utils/status_macros.h"

namespace formulon {
namespace io {
namespace xlsb {

using detail::kColor14;

namespace {

void EmitColor14(std::vector<std::uint8_t>& dst, const cf::Color& c) {
  std::vector<std::uint8_t> payload(4U, 0U);
  const auto bytes = EncodeColor(c);
  payload.insert(payload.end(), bytes.begin(), bytes.end());
  emit_record(dst, kColor14, payload);
}

}  // namespace

namespace detail {

std::optional<cf::Color> DecodeColor14(std::uint16_t type, ByteSpan p) {
  if (type != kColor14 || p.size != 12U || load_u32(p.data) != 0U) {
    return std::nullopt;
  }
  return DecodeColor(ByteSpan{p.data + 4, 8U});
}

/// BrtBeginDataBar14 and the BrtColor14 run for `bar` after the fill. `show_value` is the record's showValue byte.
void EmitDataBar14(std::vector<std::uint8_t>& head, std::vector<std::uint8_t>& colors, const cf::DataBarSpec& bar,
                   std::uint8_t show_value) {
  const bool border = bar.border.has_value();
  const bool negative_fill = bar.negative_fill != bar.fill;
  const bool negative_border = border && bar.negative_border.has_value();
  const std::uint16_t flags = static_cast<std::uint16_t>(
      (border ? kBar14Border : 0U) | (bar.gradient ? kBar14Gradient : 0U) | (negative_fill ? kBar14NegativeFill : 0U) |
      (negative_border ? kBar14NegativeBorder : 0U));
  std::vector<std::uint8_t> p(4U, 0U);
  p.push_back(bar.min_length_pct);
  p.push_back(bar.max_length_pct);
  p.push_back(show_value);
  p.push_back(static_cast<std::uint8_t>(bar.direction));
  p.push_back(static_cast<std::uint8_t>(bar.axis_position));
  emit_u16(p, flags);
  emit_record(head, kBeginDataBar14, p);
  if (border) {
    EmitColor14(colors, *bar.border);
  }
  if (negative_fill) {
    EmitColor14(colors, bar.negative_fill);
  }
  if (negative_border) {
    EmitColor14(colors, *bar.negative_border);
  }
  if (bar.axis_position != cf::DataBarAxisPosition::None) {
    EmitColor14(colors, bar.axis_color);
  }
}

/// `rule` as a standalone data bar: BrtBeginCFRule14, BrtBeginDataBar14, two BrtCFVO14, the BrtColor14 run (fill
/// first) and BrtEndDataBar14.
Expected<void, Error> EmitDataBarRule14(std::vector<std::uint8_t>& dst, const cf::CFRule& rule, const std::string& id,
                                        const MergeRange& base, const FeatureFormulaWriteContext& ctx) {
  if (!rule.data_bar) {
    return refuse_write("XLSB data bar rule has no data bar");
  }
  const cf::DataBarSpec& bar = *rule.data_bar;
  if (bar.axis_position == cf::DataBarAxisPosition::Middle) {
    return refuse_write("XLSB x14 data bar with a middle axis has no record form");
  }
  if (bar.negative_border.has_value() && !bar.border.has_value()) {
    return refuse_write(
        "XLSB x14 data bar with a negative border and no border has no record form: Excel moves that colour into the "
        "axis slot and loses the axis colour");
  }
  ASSIGN_OR_RETURN(const auto guid, detail::VisualRule14Guid(rule, id));
  detail::EmitRule14Head(dst, detail::kRule14TypeDataBar, detail::kRule14TemplateDataBar, rule.priority, guid);
  std::vector<std::uint8_t> colors;
  EmitDataBar14(dst, colors, bar, static_cast<std::uint8_t>(bar.show_value ? 1U : 0U));
  for (const cf::CfValueObject* v : {&bar.min, &bar.max}) {
    if (auto s = detail::EmitCfvo14(dst, *v, /*icon=*/false, base, ctx); !s) {
      return s;
    }
  }
  EmitColor14(dst, bar.fill);
  dst.insert(dst.end(), colors.begin(), colors.end());
  emit_empty_record(dst, kEndDataBar14);
  emit_empty_record(dst, kEndCfRule14);
  return Expected<void, Error>::Ok();
}

/// `rule` as a standalone colour scale: BrtBeginCFRule14, BrtBeginColorScale14, one BrtCFVO14 and one BrtColor14
/// per stop, BrtEndColorScale14.
Expected<void, Error> EmitColorScaleRule14(std::vector<std::uint8_t>& dst, const cf::CFRule& rule,
                                           const std::string& id, const MergeRange& base,
                                           const FeatureFormulaWriteContext& ctx) {
  if (!rule.color_scale || rule.color_scale->colors.size() != rule.color_scale->thresholds.size() ||
      rule.color_scale->colors.size() < 2U || rule.color_scale->colors.size() > 3U) {
    return refuse_write("XLSB colour scale needs two or three matched stops");
  }
  ASSIGN_OR_RETURN(const auto guid, detail::VisualRule14Guid(rule, id));
  detail::EmitRule14Head(dst, detail::kRule14TypeColorScale, detail::kRule14TemplateColorScale, rule.priority, guid);
  emit_empty_record(dst, detail::kBeginColorScale14);
  for (const cf::CfValueObject& v : rule.color_scale->thresholds) {
    if (cf::is_automatic_bound(v.type)) {
      return refuse_write(
          "XLSB colour scale threshold must be a number, percent, percentile, minimum, maximum or formula");
    }
    if (auto s = detail::EmitCfvo14(dst, v, /*icon=*/false, base, ctx); !s) {
      return s;
    }
  }
  for (const cf::Color& c : rule.color_scale->colors) {
    EmitColor14(dst, c);
  }
  emit_empty_record(dst, detail::kEndColorScale14);
  emit_empty_record(dst, kEndCfRule14);
  return Expected<void, Error>::Ok();
}

/// The standalone data bar `recs[first..last]`, or nothing for any record outside the shape
/// `EmitDataBarRule14` writes.
std::optional<cf::CFRule> DecodeDataBarRule14(const std::vector<FramedRecord>& recs, std::size_t first,
                                              std::size_t last, const MergeRange& base,
                                              const FeatureFormulaReadContext& ctx) {
  std::int32_t priority = 0;
  std::string id;
  if (last < first + 5U || recs[first + 1U].type != kBeginDataBar14 ||
      !detail::ParseVisualRule14Head(recs[first].payload, detail::kRule14TypeDataBar, detail::kRule14TemplateDataBar,
                                     priority, id)) {
    return std::nullopt;
  }
  const ByteSpan p = recs[first + 1U].payload;
  const std::uint8_t* d = p.data;
  if (p.size != kDataBar14Bytes || load_u32(d) != 0U || d[4] > 100U || d[5] > 100U || d[6] > 1U || d[7] > 2U ||
      d[8] == 1U || d[8] > 2U || (d[9] & 0xF0U) != 0U || d[10] != 0U) {
    return std::nullopt;
  }
  const bool border = (d[9] & kBar14Border) != 0U;
  const bool negative_fill = (d[9] & kBar14NegativeFill) != 0U;
  const bool negative_border = (d[9] & kBar14NegativeBorder) != 0U;
  const bool axis = d[8] != static_cast<std::uint8_t>(cf::DataBarAxisPosition::None);
  if (negative_border && !border) {
    return std::nullopt;
  }
  const std::size_t colors = 1U + static_cast<std::size_t>(border) + static_cast<std::size_t>(negative_fill) +
                             static_cast<std::size_t>(negative_border) + static_cast<std::size_t>(axis);
  if (last != first + 5U + colors || recs[last - 1U].type != kEndDataBar14 || recs[last - 1U].payload.size != 0U ||
      recs[last].payload.size != 0U) {
    return std::nullopt;
  }
  cf::DataBarSpec bar;
  bar.min_length_pct = d[4];
  bar.max_length_pct = d[5];
  bar.show_value = d[6] == 1U;
  bar.direction = static_cast<cf::DataBarDirection>(d[7]);
  bar.axis_position = static_cast<cf::DataBarAxisPosition>(d[8]);
  bar.gradient = (d[9] & kBar14Gradient) != 0U;
  for (std::size_t i = 0; i < 2U; ++i) {
    const FramedRecord& rec = recs[first + 2U + i];
    std::optional<cf::CfValueObject> v =
        rec.type == kCfvo14 ? detail::DecodeCfvo14(rec.payload, /*icon=*/false, base, ctx) : std::nullopt;
    if (!v) {
      return std::nullopt;
    }
    (i == 0U ? bar.min : bar.max) = std::move(*v);
  }
  std::vector<cf::Color> run;
  for (std::size_t i = 0; i < colors; ++i) {
    std::optional<cf::Color> c = DecodeColor14(recs[first + 4U + i].type, recs[first + 4U + i].payload);
    if (!c) {
      return std::nullopt;
    }
    run.push_back(*c);
  }
  std::size_t next = 0;
  bar.fill = run[next++];
  if (border) {
    bar.border = run[next++];
  }
  bar.negative_fill = negative_fill ? run[next++] : bar.fill;
  if (negative_border) {
    bar.negative_border = run[next++];
  }
  if (axis) {
    bar.axis_color = run[next++];
  }
  cf::CFRule rule;
  rule.type = cf::RuleType::DataBar;
  rule.priority = priority;
  rule.id = std::move(id);
  rule.data_bar = std::move(bar);
  return rule;
}

/// The standalone colour scale `recs[first..last]`, or nothing for any record outside the shape
/// `EmitColorScaleRule14` writes.
std::optional<cf::CFRule> DecodeColorScaleRule14(const std::vector<FramedRecord>& recs, std::size_t first,
                                                 std::size_t last, const MergeRange& base,
                                                 const FeatureFormulaReadContext& ctx) {
  std::int32_t priority = 0;
  std::string id;
  const std::size_t span = last - first;
  if (last < first + 7U || (span - 3U) % 2U != 0U || span > 9U ||
      !detail::ParseVisualRule14Head(recs[first].payload, detail::kRule14TypeColorScale,
                                     detail::kRule14TemplateColorScale, priority, id)) {
    return std::nullopt;
  }
  const std::size_t stops = (span - 3U) / 2U;
  if (recs[first + 1U].type != detail::kBeginColorScale14 || recs[first + 1U].payload.size != 0U ||
      recs[last - 1U].type != detail::kEndColorScale14 || recs[last - 1U].payload.size != 0U ||
      recs[last].payload.size != 0U) {
    return std::nullopt;
  }
  cf::ColorScaleSpec scale;
  for (std::size_t i = 0; i < stops; ++i) {
    const FramedRecord& rec = recs[first + 2U + i];
    std::optional<cf::CfValueObject> v =
        rec.type == kCfvo14 ? detail::DecodeCfvo14(rec.payload, /*icon=*/false, base, ctx) : std::nullopt;
    const FramedRecord& color = recs[first + 2U + stops + i];
    std::optional<cf::Color> c = DecodeColor14(color.type, color.payload);
    if (!v || !c || cf::is_automatic_bound(v->type)) {
      return std::nullopt;
    }
    scale.thresholds.push_back(std::move(*v));
    scale.colors.push_back(*c);
  }
  cf::CFRule rule;
  rule.type = cf::RuleType::ColorScale;
  rule.priority = priority;
  rule.id = std::move(id);
  rule.color_scale = std::move(scale);
  return rule;
}

}  // namespace detail
}  // namespace xlsb
}  // namespace io
}  // namespace formulon
