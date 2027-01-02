// @size-budget: 41 KB

#include "io/xlsb/cf_records.h"

#include <algorithm>
#include <array>
#include <cmath>
#include <limits>
#include <optional>
#include <string>
#include <unordered_map>
#include <utility>

#include "cf/cf_rule_traits.h"
#include "io/cf_writer.h"
#include "io/xlsb/brt_color.h"
#include "io/xlsb/cf_x14_link.h"
#include "io/xlsb/dxf_props.h"
#include "io/xlsb/frt_records.h"
#include "io/xlsb/ptg_reader.h"
#include "io/xlsb/record.h"
#include "io/xlsb/record_ids.h"
#include "io/xlsb/record_writer.h"
#include "io/xml_utils.h"
#include "io/xsd_double.h"
#include "parser/ast_format.h"
#include "parser/parser.h"
#include "utils/arena.h"
#include "utils/number_text.h"
#include "utils/status_macros.h"
#include "utils/structured_log.h"

namespace formulon {
namespace io {
namespace xlsb {
namespace {

// Record ids inside a block.
constexpr std::uint16_t kCfRuleExt = 1146;

// BrtBeginCFRule flag bits; every other bit was zero in every sample.
constexpr std::uint16_t kFlagStopIfTrue = 0x02;
constexpr std::uint16_t kFlagAbove = 0x04;
constexpr std::uint16_t kFlagBottom = 0x08;
constexpr std::uint16_t kFlagPercent = 0x10;
constexpr std::uint16_t kKnownFlags = kFlagStopIfTrue | kFlagAbove | kFlagBottom | kFlagPercent;

// BrtBeginCFRule iType.
constexpr std::uint32_t kTypeCellIs = 1;
constexpr std::uint32_t kTypeExpression = 2;
constexpr std::uint32_t kTypeColorScale = 3;
constexpr std::uint32_t kTypeDataBar = 4;
constexpr std::uint32_t kTypeTop10 = 5;
constexpr std::uint32_t kTypeIconSet = 6;

/// One (rule type, iType, iTemplate, iParam) row. `param` is fixed for
/// every row except cellIs (operator), top10 (rank) and aboveAverage
/// (stdDev), which carry a value there and set `param_is_value`.
struct RuleShape {
  cf::RuleType type;
  std::uint32_t itype;
  std::uint32_t tmpl;
  std::uint32_t param;
  bool param_is_value;
};

constexpr std::array<RuleShape, 17> kShapes = {{
    {cf::RuleType::CellIs, kTypeCellIs, 0, 0, true},
    {cf::RuleType::Expression, kTypeExpression, 1, 0, false},
    {cf::RuleType::ColorScale, kTypeColorScale, 2, 0, false},
    {cf::RuleType::DataBar, kTypeDataBar, 3, 0, false},
    {cf::RuleType::IconSet, kTypeIconSet, 4, 0, false},
    {cf::RuleType::Top10, kTypeTop10, 5, 0, true},
    {cf::RuleType::UniqueValues, kTypeExpression, 7, 0, false},
    {cf::RuleType::ContainsText, kTypeExpression, 8, 0, false},
    {cf::RuleType::NotContainsText, kTypeExpression, 8, 1, false},
    {cf::RuleType::BeginsWith, kTypeExpression, 8, 2, false},
    {cf::RuleType::EndsWith, kTypeExpression, 8, 3, false},
    {cf::RuleType::ContainsBlanks, kTypeExpression, 9, 0, false},
    {cf::RuleType::NotContainsBlanks, kTypeExpression, 10, 0, false},
    {cf::RuleType::ContainsErrors, kTypeExpression, 11, 0, false},
    {cf::RuleType::NotContainsErrors, kTypeExpression, 12, 0, false},
    {cf::RuleType::DuplicateValues, kTypeExpression, 27, 0, false},
    {cf::RuleType::AboveAverage, kTypeExpression, 25, 0, true},
}};

/// aboveAverage templates: above, below, above-or-equal, below-or-equal.
constexpr std::uint32_t kTmplAbove = 25;
constexpr std::uint32_t kTmplBelow = 26;
constexpr std::uint32_t kTmplAboveEqual = 29;
constexpr std::uint32_t kTmplBelowEqual = 30;

/// timePeriod (template, iParam), indexed by `cf::TimePeriod`.
constexpr std::array<std::pair<std::uint32_t, std::uint32_t>, 10> kTimePeriods = {{
    {15, 0},
    {17, 1},
    {16, 6},
    {18, 2},
    {21, 3},
    {23, 4},
    {22, 7},
    {24, 9},
    {19, 5},
    {20, 8},
}};

/// The formula Excel generates for each timePeriod, as it stores it: its own
/// fixed tokens (value classes, a reference-class WEEKDAY, redundant
/// parentheses), the same bytes whatever the anchor. Indexed by
/// `cf::TimePeriod`.
constexpr std::uint8_t kTimePeriodToday[] = {0x19, 0x01, 0xFE, 0xFF, 0x4C, 0x00, 0x00, 0x00, 0x00, 0x00, 0xC0,
                                             0x1E, 0x01, 0x00, 0x41, 0x1D, 0x01, 0x41, 0xDD, 0x00, 0x0B};
constexpr std::uint8_t kTimePeriodYesterday[] = {0x19, 0x01, 0xFE, 0xFF, 0x4C, 0x00, 0x00, 0x00, 0x00,
                                                 0x00, 0xC0, 0x1E, 0x01, 0x00, 0x41, 0x1D, 0x01, 0x41,
                                                 0xDD, 0x00, 0x1E, 0x01, 0x00, 0x04, 0x0B};
constexpr std::uint8_t kTimePeriodTomorrow[] = {0x19, 0x01, 0xFE, 0xFF, 0x4C, 0x00, 0x00, 0x00, 0x00,
                                                0x00, 0xC0, 0x1E, 0x01, 0x00, 0x41, 0x1D, 0x01, 0x41,
                                                0xDD, 0x00, 0x1E, 0x01, 0x00, 0x03, 0x0B};
constexpr std::uint8_t kTimePeriodLast7Days[] = {0x19, 0x01, 0x00, 0x00, 0x41, 0xDD, 0x00, 0x4C, 0x00, 0x00, 0x00, 0x00,
                                                 0x00, 0xC0, 0x1E, 0x01, 0x00, 0x41, 0x1D, 0x01, 0x04, 0x1E, 0x06, 0x00,
                                                 0x0A, 0x4C, 0x00, 0x00, 0x00, 0x00, 0x00, 0xC0, 0x1E, 0x01, 0x00, 0x41,
                                                 0x1D, 0x01, 0x41, 0xDD, 0x00, 0x0A, 0x42, 0x02, 0x24, 0x00};
constexpr std::uint8_t kTimePeriodThisWeek[] = {
    0x19, 0x01, 0x00, 0x00, 0x41, 0xDD, 0x00, 0x4C, 0x00, 0x00, 0x00, 0x00, 0x00, 0xC0, 0x1E, 0x00, 0x00,
    0x41, 0xD5, 0x00, 0x04, 0x41, 0xDD, 0x00, 0x22, 0x01, 0x46, 0x00, 0x1E, 0x01, 0x00, 0x04, 0x0A, 0x4C,
    0x00, 0x00, 0x00, 0x00, 0x00, 0xC0, 0x1E, 0x00, 0x00, 0x41, 0xD5, 0x00, 0x41, 0xDD, 0x00, 0x04, 0x1E,
    0x07, 0x00, 0x41, 0xDD, 0x00, 0x22, 0x01, 0x46, 0x00, 0x04, 0x0A, 0x42, 0x02, 0x24, 0x00};
constexpr std::uint8_t kTimePeriodLastWeek[] = {
    0x19, 0x01, 0x00, 0x00, 0x41, 0xDD, 0x00, 0x4C, 0x00, 0x00, 0x00, 0x00, 0x00, 0xC0, 0x1E, 0x00,
    0x00, 0x41, 0xD5, 0x00, 0x04, 0x41, 0xDD, 0x00, 0x22, 0x01, 0x46, 0x00, 0x15, 0x0C, 0x41, 0xDD,
    0x00, 0x4C, 0x00, 0x00, 0x00, 0x00, 0x00, 0xC0, 0x1E, 0x00, 0x00, 0x41, 0xD5, 0x00, 0x04, 0x41,
    0xDD, 0x00, 0x22, 0x01, 0x46, 0x00, 0x1E, 0x07, 0x00, 0x03, 0x15, 0x09, 0x42, 0x02, 0x24, 0x00};
constexpr std::uint8_t kTimePeriodNextWeek[] = {
    0x19, 0x01, 0xFC, 0xFF, 0x4C, 0x00, 0x00, 0x00, 0x00, 0x00, 0xC0, 0x1E, 0x00, 0x00, 0x41, 0xD5, 0x00,
    0x41, 0xDD, 0x00, 0x04, 0x1E, 0x07, 0x00, 0x41, 0xDD, 0x00, 0x22, 0x01, 0x46, 0x00, 0x04, 0x15, 0x0D,
    0x4C, 0x00, 0x00, 0x00, 0x00, 0x00, 0xC0, 0x1E, 0x00, 0x00, 0x41, 0xD5, 0x00, 0x41, 0xDD, 0x00, 0x04,
    0x1E, 0x0F, 0x00, 0x41, 0xDD, 0x00, 0x22, 0x01, 0x46, 0x00, 0x04, 0x15, 0x09, 0x42, 0x02, 0x24, 0x00};
constexpr std::uint8_t kTimePeriodThisMonth[] = {0x19, 0x01, 0xFC, 0xFF, 0x4C, 0x00, 0x00, 0x00, 0x00, 0x00, 0xC0,
                                                 0x41, 0x44, 0x00, 0x41, 0xDD, 0x00, 0x41, 0x44, 0x00, 0x0B, 0x4C,
                                                 0x00, 0x00, 0x00, 0x00, 0x00, 0xC0, 0x41, 0x45, 0x00, 0x41, 0xDD,
                                                 0x00, 0x41, 0x45, 0x00, 0x0B, 0x42, 0x02, 0x24, 0x00};
constexpr std::uint8_t kTimePeriodLastMonth[] = {
    0x19, 0x01, 0xFC, 0xFF, 0x4C, 0x00, 0x00, 0x00, 0x00, 0x00, 0xC0, 0x41, 0x44, 0x00, 0x41, 0xDD,
    0x00, 0x1E, 0x00, 0x00, 0x1E, 0x01, 0x00, 0x04, 0x42, 0x02, 0xC1, 0x01, 0x41, 0x44, 0x00, 0x0B,
    0x4C, 0x00, 0x00, 0x00, 0x00, 0x00, 0xC0, 0x41, 0x45, 0x00, 0x41, 0xDD, 0x00, 0x1E, 0x00, 0x00,
    0x1E, 0x01, 0x00, 0x04, 0x42, 0x02, 0xC1, 0x01, 0x41, 0x45, 0x00, 0x0B, 0x42, 0x02, 0x24, 0x00};
constexpr std::uint8_t kTimePeriodNextMonth[] = {
    0x19, 0x01, 0xFC, 0xFF, 0x4C, 0x00, 0x00, 0x00, 0x00, 0x00, 0xC0, 0x41, 0x44, 0x00, 0x41, 0xDD,
    0x00, 0x1E, 0x00, 0x00, 0x1E, 0x01, 0x00, 0x03, 0x42, 0x02, 0xC1, 0x01, 0x41, 0x44, 0x00, 0x0B,
    0x4C, 0x00, 0x00, 0x00, 0x00, 0x00, 0xC0, 0x41, 0x45, 0x00, 0x41, 0xDD, 0x00, 0x1E, 0x00, 0x00,
    0x1E, 0x01, 0x00, 0x03, 0x42, 0x02, 0xC1, 0x01, 0x41, 0x45, 0x00, 0x0B, 0x42, 0x02, 0x24, 0x00};
constexpr std::array<std::pair<const std::uint8_t*, std::size_t>, 10> kTimePeriodFormulas = {{
    {kTimePeriodToday, sizeof(kTimePeriodToday)},
    {kTimePeriodYesterday, sizeof(kTimePeriodYesterday)},
    {kTimePeriodTomorrow, sizeof(kTimePeriodTomorrow)},
    {kTimePeriodLast7Days, sizeof(kTimePeriodLast7Days)},
    {kTimePeriodThisWeek, sizeof(kTimePeriodThisWeek)},
    {kTimePeriodLastWeek, sizeof(kTimePeriodLastWeek)},
    {kTimePeriodNextWeek, sizeof(kTimePeriodNextWeek)},
    {kTimePeriodThisMonth, sizeof(kTimePeriodThisMonth)},
    {kTimePeriodLastMonth, sizeof(kTimePeriodLastMonth)},
    {kTimePeriodNextMonth, sizeof(kTimePeriodNextMonth)},
}};

/// cellIs iParam, indexed by `cf::CellIsOperator`.
constexpr std::array<std::uint32_t, 8> kCellIsParam = {6, 8, 3, 4, 7, 5, 1, 2};

/// BrtCFVO iType, indexed by `cf::CfvoType`; 0 marks the x14-only kinds.
constexpr std::array<std::uint32_t, 8> kCfvoTypes = {1, 4, 5, 2, 3, 7, 0, 0};

bool Consumed(const ByteSpan& p) {
  return p.size == 0U;
}

// ---------------------------------------------------------------------------
// Decode
// ---------------------------------------------------------------------------

class BlockCursor {
 public:
  explicit BlockCursor(ByteSpan block) : cursor_(block) {}
  bool next(XlsbRecord& rec) {
    if (cursor_.size == 0U) {
      return false;
    }
    auto r = read_record(cursor_);
    if (!r) {
      return false;
    }
    rec = r.value();
    return true;
  }
  bool at_end() const { return cursor_.size == 0U; }

 private:
  ByteSpan cursor_;
};

std::optional<cf::CfValueObject> DecodeCfvo(ByteSpan p, bool in_icon_set, const MergeRange& base,
                                            const FeatureFormulaReadContext& ctx) {
  auto itype = read_u32(p);
  auto num_or = read_double(p);
  if (!itype || !num_or) {
    return std::nullopt;
  }
  const double num = num_or.value();
  auto saved_gte = read_u32(p);
  auto gte = read_u32(p);
  auto cb_fmla = read_u32(p);
  if (!saved_gte || !gte || !cb_fmla || saved_gte.value() != (in_icon_set ? 1U : 0U) || gte.value() > 1U ||
      (!in_icon_set && gte.value() != 0U)) {
    return std::nullopt;
  }
  cf::CfValueObject out;
  out.gte = in_icon_set ? gte.value() != 0U : true;
  std::size_t kind = 0;
  while (kind < kCfvoTypes.size() && (kCfvoTypes[kind] == 0U || kCfvoTypes[kind] != itype.value())) {
    ++kind;
  }
  if (kind == kCfvoTypes.size()) {
    return std::nullopt;
  }
  out.type = static_cast<cf::CfvoType>(kind);
  // A number, percent or percentile threshold may hold a formula too, stored as a formula threshold's is.
  if (out.type == cf::CfvoType::Formula ||
      (cb_fmla.value() != 0U && out.type != cf::CfvoType::Min && out.type != cf::CfvoType::Max)) {
    if (cb_fmla.value() == 0U || num != 0.0) {
      return std::nullopt;
    }
    auto text = read_feature_formula(p, base.first_row, base.first_col, ctx);
    if (!text || text.value().empty()) {
      return std::nullopt;
    }
    out.value = std::move(text).value();
  } else {
    if (cb_fmla.value() != 0U || !std::isfinite(num)) {
      return std::nullopt;
    }
    if (out.type == cf::CfvoType::Min || out.type == cf::CfvoType::Max) {
      if (num != 0.0) {
        return std::nullopt;
      }
    } else {
      append_xml_number(out.value, num);
    }
  }
  if (!Consumed(p)) {
    return std::nullopt;
  }
  return out;
}

/// Decodes the visual payload and x14 link that follow a BrtBeginCFRule, up
/// to and including its BrtEndCFRule.
bool DecodeRuleBody(BlockCursor& blocks, cf::CFRule& rule, const MergeRange& base,
                    const FeatureFormulaReadContext& ctx) {
  XlsbRecord rec{};
  bool visual = false;
  while (blocks.next(rec)) {
    switch (rec.type) {
      case kBrtEndCFRule: {
        const bool wants_visual = rule.type == cf::RuleType::ColorScale || rule.type == cf::RuleType::DataBar ||
                                  rule.type == cf::RuleType::IconSet;
        return rec.payload.size == 0U && visual == wants_visual;
      }
      case kBrtBeginColorScale: {
        if (visual || rule.type != cf::RuleType::ColorScale || rec.payload.size != 0U) {
          return false;
        }
        cf::ColorScaleSpec spec;
        while (blocks.next(rec) && rec.type != kBrtEndColorScale) {
          if (rec.type == kBrtCFVO && spec.colors.empty()) {
            auto v = DecodeCfvo(rec.payload, false, base, ctx);
            if (!v) {
              return false;
            }
            spec.thresholds.push_back(std::move(*v));
          } else if (rec.type == kBrtColor) {
            auto c = DecodeColor(rec.payload);
            if (!c) {
              return false;
            }
            spec.colors.push_back(*c);
          } else {
            return false;
          }
        }
        cf::trim_color_scale(spec);
        if (rec.type != kBrtEndColorScale || spec.colors.size() != spec.thresholds.size() || spec.colors.size() < 2U ||
            spec.colors.size() > 3U) {
          return false;
        }
        rule.color_scale = std::move(spec);
        visual = true;
        break;
      }
      case kBrtBeginDataBar: {
        if (visual || rule.type != cf::RuleType::DataBar || rec.payload.size != 3U) {
          return false;
        }
        cf::DataBarSpec spec;
        const std::uint8_t* d = rec.payload.data;
        if (d[0] > 100U || d[1] > 100U || (d[2] & ~1U) != 0U) {
          return false;
        }
        spec.min_length_pct = d[0];
        spec.max_length_pct = d[1];
        spec.show_value = (d[2] & 1U) != 0U;
        std::optional<cf::CfValueObject> lo;
        std::optional<cf::CfValueObject> hi;
        std::optional<cf::Color> fill;
        if (blocks.next(rec) && rec.type == kBrtCFVO) {
          lo = DecodeCfvo(rec.payload, false, base, ctx);
        }
        if (lo && blocks.next(rec) && rec.type == kBrtCFVO) {
          hi = DecodeCfvo(rec.payload, false, base, ctx);
        }
        if (hi && blocks.next(rec) && rec.type == kBrtColor) {
          fill = DecodeColor(rec.payload);
        }
        if (!fill || !blocks.next(rec) || rec.type != kBrtEndDataBar) {
          return false;
        }
        spec.min = std::move(*lo);
        spec.max = std::move(*hi);
        spec.fill = *fill;
        // A bar without a BrtCFRuleExt counterpart has no axis, as in the xlsx reader.
        spec.axis_position = cf::DataBarAxisPosition::None;
        rule.data_bar = std::move(spec);
        visual = true;
        break;
      }
      case kBrtBeginIconSet: {
        ByteSpan p = rec.payload;
        auto set = read_u32(p);
        auto flags = read_u16(p);
        if (visual || rule.type != cf::RuleType::IconSet || !set || !flags || !Consumed(p) ||
            set.value() > static_cast<std::uint32_t>(cf::IconSetName::Five_Quarters) ||
            (flags.value() & ~0x7EU) != 0U) {
          return false;
        }
        cf::IconSetSpec spec;
        spec.name = static_cast<cf::IconSetName>(set.value());
        spec.show_value = (flags.value() & 0x02U) == 0U;
        spec.reverse = (flags.value() & 0x04U) != 0U;
        std::size_t index = 0;
        while (blocks.next(rec) && rec.type == kBrtCFVO) {
          auto v = DecodeCfvo(rec.payload, true, base, ctx);
          // Bits 3..6 repeat the gte of the first four cfvos.
          if (!v || (index < 4U && ((flags.value() >> (3U + index)) & 1U) != (v->gte ? 1U : 0U))) {
            return false;
          }
          if (index == 0U) {
            spec.floor = std::move(*v);
          } else {
            spec.thresholds.push_back(std::move(*v));
          }
          ++index;
        }
        if (rec.type != kBrtEndIconSet || index != cf::icon_count(spec.name) ||
            (index < 4U && (flags.value() >> (3U + index)) != 0U)) {
          return false;
        }
        rule.icon_set = std::move(spec);
        visual = true;
        break;
      }
      case kFrtBegin: {
        if (!rule.id.empty() || rec.payload.size != kFrtVersion.size() ||
            !std::equal(kFrtVersion.begin(), kFrtVersion.end(), rec.payload.data) || !blocks.next(rec) ||
            rec.type != kCfRuleExt || rec.payload.size != 4U + kGuidBytes) {
          return false;
        }
        const std::uint8_t* d = rec.payload.data;
        if (d[0] != 0U || d[1] != 0U || d[2] != 0U || d[3] != 0U) {
          return false;
        }
        rule.id = FormatGuid(d + 4);
        if (!blocks.next(rec) || rec.type != kFrtEnd || rec.payload.size != 0U) {
          return false;
        }
        break;
      }
      default:
        return false;
    }
  }
  return false;
}

std::optional<cf::CFRule> DecodeRuleHeader(ByteSpan p, const MergeRange& base, const FeatureFormulaReadContext& ctx) {
  const std::optional<CfRuleHead> head = read_cf_rule_head(p);
  if (!head || !head->reserved_zero || head->formula_bytes[2] != 0U || (head->fields.flags & ~kKnownFlags) != 0U) {
    return std::nullopt;
  }
  // A null string (length 0xFFFFFFFF) is an absent text attribute, which
  // `read_xlnullablewidestring` reports the same as an empty one.
  const bool text_is_null = p.size >= 4U && load_u32(p.data) == 0xFFFFFFFFU;
  auto text = read_xlnullablewidestring(p);
  if (!text) {
    return std::nullopt;
  }
  cf::CFRule rule;
  if (!decode_cf_rule_fields(head->fields,
                             text_is_null ? std::nullopt : std::optional<std::string>(std::move(text).value()), rule)) {
    return std::nullopt;
  }
  // A negative priority is kept, as the xlsx reader does.
  rule.priority = head->priority;
  if (head->dxf != kNoDxf) {
    rule.dxf_id = head->dxf;
  }
  if (!cf_rule_has_formulas(rule.type) && (head->formula_bytes[0] != 0U || head->formula_bytes[1] != 0U)) {
    return std::nullopt;
  }
  // Each formula keeps its slot: an absent first one (cbFmla1 = 0, or an empty token list) leaves the second in place.
  std::optional<std::string>* slots[2] = {&rule.formula1, &rule.formula2};
  const std::uint32_t cbs[2] = {head->formula_bytes[0], head->formula_bytes[1]};
  for (std::size_t i = 0; i < 2U; ++i) {
    if (cbs[i] == 0U) {
      continue;
    }
    auto f = read_feature_formula(p, base.first_row, base.first_col, ctx);
    if (!f) {
      StructuredLog("xlsb.cf.formula_not_decoded").field("reason", f.error().message()).warn();
      return std::nullopt;
    }
    if (!f.value().empty()) {
      *slots[i] = std::move(f).value();
    }
  }
  if (!Consumed(p)) {
    return std::nullopt;
  }
  return rule;
}

// ---------------------------------------------------------------------------
// Encode
// ---------------------------------------------------------------------------

void EmitColor(std::vector<std::uint8_t>& dst, cf::Color c) {
  const auto bytes = EncodeColor(c);
  emit_record(dst, kBrtColor, ByteSpan{bytes.data(), bytes.size()});
}

Expected<void, Error> EmitCfvo(std::vector<std::uint8_t>& dst, const cf::CfValueObject& v, bool in_icon_set,
                               const MergeRange& base, const FeatureFormulaWriteContext& ctx) {
  const std::uint32_t itype = kCfvoTypes[static_cast<std::size_t>(v.type)];
  if (itype == 0U) {
    return refuse_write(
        in_icon_set ? "XLSB icon set threshold must be a number, percent, percentile, minimum, maximum or formula"
                    : "XLSB colour scale threshold must be a number, percent, percentile, minimum, maximum or "
                      "formula");
  }
  double num = 0;
  EncodedFeatureFormula formula;
  if (cf::cfvo_holds_formula(v)) {
    ASSIGN_OR_RETURN(formula, encode_cf_formula(v.value, base, ctx));
  } else if (v.type != cf::CfvoType::Min && v.type != cf::CfvoType::Max) {
    ASSIGN_OR_RETURN(num, parse_threshold_number(v.value));
  }
  std::vector<std::uint8_t> p;
  emit_u32(p, itype);
  emit_double(p, num);
  emit_u32(p, in_icon_set ? 1U : 0U);
  emit_u32(p, in_icon_set && v.gte ? 1U : 0U);
  emit_u32(p, formula.cb_fmla);
  p.insert(p.end(), formula.bytes.begin(), formula.bytes.end());
  emit_record(dst, kBrtCFVO, p);
  return Expected<void, Error>::Ok();
}

/// Excel's stored form of a timePeriod rule's formula, when the rule carries
/// the one Excel generates for its period at `base`.
std::optional<EncodedFeatureFormula> TimePeriodFormula(const cf::CFRule& rule, const MergeRange& base) {
  if (rule.type != cf::RuleType::TimePeriod || !rule.time_period.has_value() || !rule.formula1.has_value()) {
    return std::nullopt;
  }
  const auto& [bytes, size] = kTimePeriodFormulas[static_cast<std::size_t>(*rule.time_period)];
  Arena arena;
  auto generated = decode_ptgs(ByteSpan{bytes, size}, ByteSpan{}, arena, {}, {}, {}, {}, -1,
                               PtgBaseCell{base.first_row, base.first_col});
  parser::Parser parser(*rule.formula1, arena);
  const parser::AstNode* written = parser.parse();
  if (!generated || written == nullptr || !parser.errors().empty() ||
      parser::format_formula(*generated.value()) != parser::format_formula(*written)) {
    return std::nullopt;
  }
  EncodedFeatureFormula out;
  out.cb_fmla = static_cast<std::uint32_t>(size);
  emit_u32(out.bytes, static_cast<std::uint32_t>(size));
  out.bytes.insert(out.bytes.end(), bytes, bytes + size);
  emit_u32(out.bytes, 0U);
  return out;
}

Expected<void, Error> EmitRule(std::vector<std::uint8_t>& dst, const cf::CFRule& rule, const MergeRange& base,
                               const FeatureFormulaWriteContext& ctx, bool has_payload) {
  ASSIGN_OR_RETURN(const auto fields, encode_cf_rule_fields(rule));
  std::array<std::uint8_t, kGuidBytes> guid{};
  if (!rule.id.empty() && !ParseGuid(rule.id, guid)) {
    return refuse_write("XLSB conditional format x14 link id is not a GUID: " + rule.id);
  }
  std::array<EncodedFeatureFormula, 2> formulas;
  if (cf_rule_has_formulas(rule.type)) {
    const std::optional<std::string>* sources[2] = {&rule.formula1, &rule.formula2};
    for (std::size_t i = 0; i < 2U; ++i) {
      if (!sources[i]->has_value() || (*sources[i])->empty()) {
        continue;
      }
      if (i == 0U) {
        if (std::optional<EncodedFeatureFormula> generated = TimePeriodFormula(rule, base)) {
          formulas[i] = std::move(*generated);
          continue;
        }
      }
      ASSIGN_OR_RETURN(formulas[i], encode_cf_formula(**sources[i], base, ctx));
    }
  }
  std::vector<std::uint8_t> p;
  emit_cf_rule_head(p, fields, rule, {formulas[0].cb_fmla, formulas[1].cb_fmla});
  const bool has_text = rule.text.has_value() && cf::rule_tests_text(rule.type);
  emit_xlnullablewidestring(p, has_text ? std::optional<std::string_view>(*rule.text) : std::nullopt);
  for (const EncodedFeatureFormula& f : formulas) {
    if (f.cb_fmla != 0U) {
      p.insert(p.end(), f.bytes.begin(), f.bytes.end());
    }
  }
  emit_record(dst, kBrtBeginCFRule, p);

  if (rule.type == cf::RuleType::ColorScale) {
    if (!rule.color_scale || rule.color_scale->colors.size() != rule.color_scale->thresholds.size() ||
        rule.color_scale->colors.size() < 2U || rule.color_scale->colors.size() > 3U) {
      return refuse_write("XLSB colour scale needs two or three matched stops");
    }
    emit_empty_record(dst, kBrtBeginColorScale);
    for (const cf::CfValueObject& v : rule.color_scale->thresholds) {
      if (auto s = EmitCfvo(dst, v, false, base, ctx); !s) {
        return s;
      }
    }
    for (cf::Color c : rule.color_scale->colors) {
      EmitColor(dst, c);
    }
    emit_empty_record(dst, kBrtEndColorScale);
  } else if (rule.type == cf::RuleType::DataBar) {
    if (!rule.data_bar) {
      return refuse_write("XLSB data bar rule has no data bar");
    }
    const cf::DataBarSpec& bar = *rule.data_bar;
    const auto [min_length, max_length] = cf::legacy_data_bar_lengths(bar);
    const std::vector<std::uint8_t> head = {min_length, max_length,
                                            static_cast<std::uint8_t>(bar.show_value ? 1U : 0U)};
    emit_record(dst, kBrtBeginDataBar, head);
    for (const cf::CfValueObject* v : {&bar.min, &bar.max}) {
      if (auto s = EmitCfvo(dst, cf::legacy_data_bar_bound(*v), false, base, ctx); !s) {
        return s;
      }
    }
    EmitColor(dst, bar.fill);
    emit_empty_record(dst, kBrtEndDataBar);
  } else if (rule.type == cf::RuleType::IconSet) {
    if (!rule.icon_set || rule.icon_set->thresholds.size() + 1U != cf::icon_count(rule.icon_set->name)) {
      return refuse_write("XLSB icon set threshold count does not match its icons");
    }
    const cf::IconSetSpec& set = *rule.icon_set;
    std::uint16_t set_flags = static_cast<std::uint16_t>((set.show_value ? 0U : 0x02U) | (set.reverse ? 0x04U : 0U) |
                                                         ((set.floor.gte ? 1U : 0U) << 3U));
    for (std::size_t i = 0; i < set.thresholds.size() && i < 3U; ++i) {
      set_flags = static_cast<std::uint16_t>(set_flags | ((set.thresholds[i].gte ? 1U : 0U) << (4U + i)));
    }
    std::vector<std::uint8_t> head;
    emit_u32(head, static_cast<std::uint32_t>(set.name));
    emit_u16(head, set_flags);
    emit_record(dst, kBrtBeginIconSet, head);
    if (auto s = EmitCfvo(dst, set.floor, true, base, ctx); !s) {
      return s;
    }
    for (const cf::CfValueObject& v : set.thresholds) {
      if (auto s = EmitCfvo(dst, v, true, base, ctx); !s) {
        return s;
      }
    }
    emit_empty_record(dst, kBrtEndIconSet);
  }
  if (has_payload) {
    emit_frt_begin(dst, kFrtVersionWord);
    std::vector<std::uint8_t> ext(4U, 0U);
    ext.insert(ext.end(), guid.begin(), guid.end());
    emit_record(dst, kCfRuleExt, ext);
    emit_empty_record(dst, kFrtEnd);
  }
  emit_empty_record(dst, kBrtEndCFRule);
  return Expected<void, Error>::Ok();
}

}  // namespace

Expected<double, Error> parse_threshold_number(const std::string& text) {
  double num = 0;
  if (!text.empty() && !parse_xsd_double(text, &num)) {
    return refuse_write("XLSB conditional format threshold is not a number: " + text);
  }
  return num;
}

bool cf_rule_type_has_dxf(std::uint32_t itype) {
  return itype != kTypeColorScale && itype != kTypeDataBar && itype != kTypeIconSet;
}

bool cf_rule_has_formulas(cf::RuleType type) {
  switch (type) {
    case cf::RuleType::ColorScale:
    case cf::RuleType::DataBar:
    case cf::RuleType::IconSet:
    case cf::RuleType::Top10:
    case cf::RuleType::AboveAverage:
    case cf::RuleType::DuplicateValues:
    case cf::RuleType::UniqueValues:
      return false;
    default:
      return true;
  }
}

std::optional<CfRuleHead> read_cf_rule_head(ByteSpan& p) {
  auto itype = read_u32(p);
  auto tmpl = read_u32(p);
  auto dxf = read_u32(p);
  auto pri = read_u32(p);
  auto param = read_u32(p);
  auto reserved1 = read_u32(p);
  auto reserved2 = read_u32(p);
  auto flags = read_u16(p);
  auto cb1 = read_u32(p);
  auto cb2 = read_u32(p);
  auto cb3 = read_u32(p);
  if (!itype || !tmpl || !dxf || !pri || !param || !reserved1 || !reserved2 || !flags || !cb1 || !cb2 || !cb3) {
    return std::nullopt;
  }
  return CfRuleHead{CfRuleFields{itype.value(), tmpl.value(), param.value(), flags.value()},
                    dxf.value(),
                    static_cast<std::int32_t>(pri.value()),
                    reserved1.value() == 0U && reserved2.value() == 0U,
                    {cb1.value(), cb2.value(), cb3.value()}};
}

bool decode_cf_rule_fields(const CfRuleFields& fields, std::optional<std::string> text, cf::CFRule& rule) {
  if ((fields.flags & ~kKnownFlags) != 0U) {
    return false;
  }
  bool matched = false;
  const std::uint32_t t = fields.tmpl;
  const std::uint32_t v = fields.param;
  const bool above_template = t == kTmplAbove || t == kTmplBelow || t == kTmplAboveEqual || t == kTmplBelowEqual;
  for (const RuleShape& s : kShapes) {
    const bool tmpl_ok = s.type == cf::RuleType::AboveAverage ? above_template : s.tmpl == t;
    if (s.itype == fields.itype && tmpl_ok && (s.param_is_value || s.param == v)) {
      rule.type = s.type;
      matched = true;
      break;
    }
  }
  if (!matched && fields.itype == kTypeExpression) {
    for (std::size_t i = 0; i < kTimePeriods.size(); ++i) {
      if (kTimePeriods[i].first == t && kTimePeriods[i].second == v) {
        rule.type = cf::RuleType::TimePeriod;
        rule.time_period = static_cast<cf::TimePeriod>(i);
        matched = true;
      }
    }
  }
  if (!matched) {
    return false;
  }
  const bool above = (fields.flags & kFlagAbove) != 0U;
  const bool rank_flags = (fields.flags & (kFlagBottom | kFlagPercent)) != 0U;
  if ((above && rule.type != cf::RuleType::AboveAverage) || (rank_flags && rule.type != cf::RuleType::Top10)) {
    return false;
  }
  switch (rule.type) {
    case cf::RuleType::CellIs: {
      std::size_t op = 0;
      while (op < kCellIsParam.size() && kCellIsParam[op] != v) {
        ++op;
      }
      if (op == kCellIsParam.size()) {
        return false;
      }
      rule.op = static_cast<cf::CellIsOperator>(op);
      break;
    }
    case cf::RuleType::Top10:
      if (v > static_cast<std::uint32_t>(std::numeric_limits<std::int32_t>::max())) {
        return false;
      }
      rule.rank = static_cast<std::int32_t>(v);
      rule.percent = (fields.flags & kFlagPercent) != 0U;
      rule.bottom = (fields.flags & kFlagBottom) != 0U;
      break;
    case cf::RuleType::AboveAverage:
      rule.above_average = t == kTmplAbove || t == kTmplAboveEqual;
      rule.equal_average = t == kTmplAboveEqual || t == kTmplBelowEqual;
      if (above != rule.above_average || (rule.equal_average && v != 0U)) {
        return false;
      }
      if (v != 0U) {
        rule.std_dev = static_cast<double>(v);
      }
      break;
    case cf::RuleType::ContainsText:
    case cf::RuleType::NotContainsText:
    case cf::RuleType::BeginsWith:
    case cf::RuleType::EndsWith:
      rule.text = std::move(text);
      break;
    default:
      if (text.has_value() && !text->empty()) {
        return false;
      }
      break;
  }
  rule.stop_if_true = (fields.flags & kFlagStopIfTrue) != 0U;
  return true;
}

void emit_cf_rule_head(std::vector<std::uint8_t>& p, const CfRuleFields& fields, const cf::CFRule& rule,
                       const std::array<std::uint32_t, 2>& formula_bytes) {
  emit_u32(p, fields.itype);
  emit_u32(p, fields.tmpl);
  emit_u32(p, rule.dxf_id.value_or(kNoDxf));
  emit_u32(p, static_cast<std::uint32_t>(rule.priority));
  emit_u32(p, fields.param);
  emit_u32(p, 0U);
  emit_u32(p, 0U);
  emit_u16(p, fields.flags);
  emit_u32(p, formula_bytes[0]);
  emit_u32(p, formula_bytes[1]);
  emit_u32(p, 0U);
}

Expected<CfRuleFields, Error> encode_cf_rule_fields(const cf::CFRule& rule) {
  CfRuleFields out;
  out.flags = rule.stop_if_true ? kFlagStopIfTrue : 0U;
  if (rule.type == cf::RuleType::TimePeriod) {
    const auto& tp = kTimePeriods[static_cast<std::size_t>(rule.time_period.value_or(cf::TimePeriod::Today))];
    out.itype = kTypeExpression;
    out.tmpl = tp.first;
    out.param = tp.second;
    return out;
  }
  for (const RuleShape& s : kShapes) {
    if (s.type != rule.type) {
      continue;
    }
    out.itype = s.itype;
    out.tmpl = s.tmpl;
    out.param = s.param;
    if (rule.type == cf::RuleType::CellIs) {
      out.param = kCellIsParam[static_cast<std::size_t>(rule.op.value_or(cf::CellIsOperator::Equal))];
    } else if (rule.type == cf::RuleType::Top10) {
      out.param = static_cast<std::uint32_t>(rule.rank.value_or(10));
      out.flags |= (rule.bottom ? kFlagBottom : 0U) | (rule.percent ? kFlagPercent : 0U);
    } else if (rule.type == cf::RuleType::AboveAverage) {
      // As the rule is applied: a deviation of 0 is none, and a deviation rule ignores equalAverage.
      const bool deviates = rule.std_dev.has_value() && *rule.std_dev > 0.0;
      const bool equal = rule.equal_average && !deviates;
      out.tmpl = rule.above_average ? (equal ? kTmplAboveEqual : kTmplAbove) : (equal ? kTmplBelowEqual : kTmplBelow);
      if (rule.above_average) {
        out.flags |= kFlagAbove;
      }
      if (deviates) {
        const double sd = *rule.std_dev;
        // The record holds a whole count of deviations, as the reader takes it.
        if (!(sd >= 1.0 && sd <= std::numeric_limits<std::uint32_t>::max()) || sd != std::floor(sd)) {
          return refuse_write("XLSB aboveAverage standard deviation is not representable");
        }
        out.param = static_cast<std::uint32_t>(sd);
      }
    }
    return out;
  }
  return refuse_write("XLSB conditional format rule type has no record form");
}

std::optional<cf::ConditionalFormat> decode_cf_block(ByteSpan block, const FeatureFormulaReadContext& ctx) {
  BlockCursor blocks(block);
  XlsbRecord rec{};
  if (!blocks.next(rec) || rec.type != kBrtBeginConditionalFormatting) {
    return std::nullopt;
  }
  ByteSpan p = rec.payload;
  auto count = read_u32(p);
  auto pivot = read_u32(p);
  std::vector<MergeRange> ranges;
  if (!count || !pivot || pivot.value() > 1U || !read_sqref(p, ranges) || !Consumed(p)) {
    return std::nullopt;
  }
  const MergeRange base = sqref_base(ranges);
  cf::ConditionalFormat out;
  out.pivot_scope = pivot.value() == 1U;
  out.sqref = cf::sqref_of(ranges);
  while (blocks.next(rec)) {
    if (rec.type == kBrtEndConditionalFormatting) {
      if (rec.payload.size != 0U || !blocks.at_end() || out.rules.size() != count.value()) {
        return std::nullopt;
      }
      return out;
    }
    if (rec.type != kBrtBeginCFRule) {
      return std::nullopt;
    }
    auto rule = DecodeRuleHeader(rec.payload, base, ctx);
    if (!rule || !DecodeRuleBody(blocks, *rule, base, ctx)) {
      return std::nullopt;
    }
    out.rules.push_back(std::move(*rule));
  }
  return std::nullopt;
}

std::optional<cf::ConditionalFormat> read_cf_block_kinds(const std::vector<FramedRecord>& recs, std::size_t first,
                                                         std::size_t last) {
  constexpr std::size_t kRuleParamOffset = 16U;
  constexpr std::size_t kRuleFlagsOffset = 28U;
  constexpr std::size_t kCfvoFormulaSizeOffset = 20U;
  cf::ConditionalFormat out;
  bool floor_read = false;
  for (std::size_t i = first; i <= last && i < recs.size(); ++i) {
    const ByteSpan p = recs[i].payload;
    if (recs[i].type == kBrtBeginCFRule) {
      cf::CFRule rule;
      if (p.size < kRuleFlagsOffset + 2U ||
          !decode_cf_rule_fields(CfRuleFields{load_u32(p.data), load_u32(p.data + 4),
                                              load_u32(p.data + kRuleParamOffset), load_u16(p.data + kRuleFlagsOffset)},
                                 std::nullopt, rule)) {
        return std::nullopt;
      }
      if (rule.type == cf::RuleType::IconSet) {
        rule.icon_set.emplace();
      }
      floor_read = false;
      out.rules.push_back(std::move(rule));
    } else if (recs[i].type == kCfRuleExt && p.size == 4U + kGuidBytes && !out.rules.empty()) {
      out.rules.back().id = FormatGuid(p.data + 4);
    } else if (recs[i].type == kBrtCFVO && !out.rules.empty()) {
      if (p.size < kCfvoFormulaSizeOffset + 4U) {
        return std::nullopt;
      }
      const std::uint32_t itype = load_u32(p.data);
      const auto kind = std::find(kCfvoTypes.begin(), kCfvoTypes.end(), itype);
      if (itype == 0U || kind == kCfvoTypes.end()) {
        return std::nullopt;
      }
      cf::CfValueObject threshold;
      threshold.type = static_cast<cf::CfvoType>(kind - kCfvoTypes.begin());
      threshold.value = load_u32(p.data + kCfvoFormulaSizeOffset) != 0U ? "=" : "";
      cf::CFRule& rule = out.rules.back();
      if (!rule.icon_set.has_value()) {
        if (!rule.color_scale.has_value()) {
          rule.color_scale.emplace();
        }
        rule.color_scale->thresholds.push_back(std::move(threshold));
      } else if (!floor_read) {
        rule.icon_set->floor = std::move(threshold);
        floor_read = true;
      } else {
        rule.icon_set->thresholds.push_back(std::move(threshold));
      }
    }
  }
  return out;
}

Expected<void, Error> emit_cf_block(std::vector<std::uint8_t>& dst, const CfBlockView& view,
                                    const FeatureFormulaWriteContext& ctx,
                                    const std::unordered_set<std::string>& linked,
                                    const std::unordered_set<std::string>& payload_ids, std::string_view own_sheet) {
  if (view.sqref->empty() || view.rules.empty()) {
    return Expected<void, Error>::Ok();
  }
  const std::vector<MergeRange> ranges = cf::merge_ranges_of(*view.sqref);
  const MergeRange base = sqref_base(ranges);
  const auto legacy =
      static_cast<std::size_t>(std::count_if(view.rules.begin(), view.rules.end(), [&](const cf::CFRule* r) {
        return !is_x14_only_rule(*r, own_sheet, &ctx.sheet_names);
      }));
  if (legacy == 0U) {
    return Expected<void, Error>::Ok();
  }
  std::vector<std::uint8_t> head;
  emit_u32(head, static_cast<std::uint32_t>(legacy));
  emit_u32(head, view.pivot_scope ? 1U : 0U);
  emit_sqref(head, ranges);
  std::vector<std::uint8_t> body;
  emit_record(body, kBrtBeginConditionalFormatting, head);
  for (const cf::CFRule* rule_ptr : view.rules) {
    const cf::CFRule& rule = *rule_ptr;
    if (is_x14_only_rule(rule, own_sheet, &ctx.sheet_names)) {
      continue;
    }
    const bool is_linked = !rule.id.empty() && linked.count(rule.id) != 0U;
    const bool has_payload = is_linked || (!rule.id.empty() && payload_ids.count(rule.id) != 0U);
    if (auto s = EmitRule(body, rule, base, ctx, has_payload); !s) {
      return s;
    }
  }
  emit_empty_record(body, kBrtEndConditionalFormatting);
  dst.insert(dst.end(), body.begin(), body.end());
  return Expected<void, Error>::Ok();
}

std::size_t unwritten_cf_extensions(const std::vector<cf::ConditionalFormat>& formats) {
  std::size_t count = 0;
  for (const cf::ConditionalFormat& block : formats) {
    count += block.ext_lst_raw.has_value() ? 1U : 0U;
    for (const cf::CFRule& rule : block.rules) {
      count += rule_extension_beyond_link(rule) ? 1U : 0U;
    }
  }
  return count;
}

std::size_t unwritten_cf_attributes(const std::vector<cf::ConditionalFormat>& formats) {
  std::size_t count = 0;
  for (const cf::ConditionalFormat& block : formats) {
    for (const cf::CFRule& rule : block.rules) {
      count += rule.icon_set.has_value() && !rule.icon_set->percent ? 1U : 0U;
    }
  }
  return count;
}

}  // namespace xlsb
}  // namespace io
}  // namespace formulon
