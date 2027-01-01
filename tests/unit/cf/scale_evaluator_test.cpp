//
// Unit tests for the visual conditional-format rule kinds: colour scales,
// data bars and icon sets.

#include "cf/scale_evaluator.h"

#include <cstdint>
#include <string>
#include <utility>
#include <vector>

#include "cf/cf_evaluator.h"
#include "cf/cf_helpers.h"
#include "cf/cf_match.h"
#include "cf/cf_types.h"
#include "cf_evaluator_fixtures.h"
#include "gtest/gtest.h"
#include "value.h"

namespace formulon::cf {
namespace {

using scales::resolve_color_scale;
using scales::resolve_data_bar;
using scales::resolve_icon_set;
using test::At;
using test::CFEvalHarness;
using test::Cfvo;
using test::MakeRange;
using test::MakeRule;
using test::PopulateLinearPopulation;
using test::RGB;
using test::SqrefContext;
using test::TwoStopMinMax;

// ---------------------------------------------------------------------------
// ColorScale
// ---------------------------------------------------------------------------

ColorScaleSpec ThreeStopMinMidMax(Color lo, Color mid, Color hi, std::string mid_percent = "50") {
  ColorScaleSpec spec;
  spec.thresholds = {Cfvo(CfvoType::Min), Cfvo(CfvoType::Percentile, std::move(mid_percent)), Cfvo(CfvoType::Max)};
  spec.colors = {lo, mid, hi};
  return spec;
}

TEST(CFEvaluator, ColorScaleWithoutSqrefDoesNotMatch) {
  CFEvalHarness harness;
  PopulateLinearPopulation(harness);
  CFRule r = MakeRule(RuleType::ColorScale);
  r.color_scale = TwoStopMinMax(RGB(255, 0, 0), RGB(0, 255, 0));
  EXPECT_FALSE(match_rule(r, Value::number(30.0), harness.context(At(0, 0), At(0, 0))));
}

TEST(CFEvaluator, ColorScaleTwoStopMinMaxInterpolatesBetweenStops) {
  // Population [10, 20, 30, 40, 50]; min = 10 (red), max = 50 (green).
  // Cell 30 is the midpoint: each channel steps by half its span, truncated toward zero → R=128, G=127, B=0.
  CFEvalHarness harness;
  PopulateLinearPopulation(harness);
  const std::vector<CFCellRange> sqref{MakeRange(0, 0, 4, 0)};
  CFRule r = MakeRule(RuleType::ColorScale);
  r.color_scale = TwoStopMinMax(RGB(255, 0, 0), RGB(0, 255, 0));
  const auto ctx = SqrefContext(harness, sqref);

  CFMatch match = make_match(r, Value::number(30.0), ctx);
  EXPECT_EQ(match.kind, CFMatchKind::ColorScale);
  ASSERT_TRUE(match.resolved_fill_color.has_value());
  EXPECT_EQ(match.resolved_fill_color->r, 128);
  EXPECT_EQ(match.resolved_fill_color->g, 127);
  EXPECT_EQ(match.resolved_fill_color->b, 0);
}

TEST(CFEvaluator, ColorScaleInterpolatesAcrossExtremeFiniteThresholds) {
  CFEvalHarness harness;
  harness.sheet.set_cell_value(0, 0, Value::number(-9e307));
  harness.sheet.set_cell_value(1, 0, Value::number(0.0));
  harness.sheet.set_cell_value(2, 0, Value::number(9e307));
  const std::vector<CFCellRange> sqref{MakeRange(0, 0, 2, 0)};
  CFRule r = MakeRule(RuleType::ColorScale);
  r.color_scale = TwoStopMinMax(RGB(255, 0, 0), RGB(0, 255, 0));

  CFMatch match = make_match(r, Value::number(0.0), SqrefContext(harness, sqref));
  ASSERT_TRUE(match.resolved_fill_color.has_value());
  EXPECT_EQ(*match.resolved_fill_color, RGB(128, 127, 0));
}

TEST(CFEvaluator, ColorScaleClampsToOuterStops) {
  CFEvalHarness harness;
  PopulateLinearPopulation(harness);
  const std::vector<CFCellRange> sqref{MakeRange(0, 0, 4, 0)};
  CFRule r = MakeRule(RuleType::ColorScale);
  r.color_scale = TwoStopMinMax(RGB(255, 0, 0), RGB(0, 255, 0));
  const auto ctx = SqrefContext(harness, sqref);

  // Below min: clamps to red.
  CFMatch lo = make_match(r, Value::number(-100.0), ctx);
  ASSERT_TRUE(lo.resolved_fill_color.has_value());
  EXPECT_EQ(*lo.resolved_fill_color, RGB(255, 0, 0));
  // Above max: clamps to green.
  CFMatch hi = make_match(r, Value::number(1000.0), ctx);
  ASSERT_TRUE(hi.resolved_fill_color.has_value());
  EXPECT_EQ(*hi.resolved_fill_color, RGB(0, 255, 0));
}

TEST(CFEvaluator, ColorScaleAtMinAndMaxReturnsExactStopColors) {
  CFEvalHarness harness;
  PopulateLinearPopulation(harness);
  const std::vector<CFCellRange> sqref{MakeRange(0, 0, 4, 0)};
  CFRule r = MakeRule(RuleType::ColorScale);
  r.color_scale = TwoStopMinMax(RGB(255, 0, 0), RGB(0, 255, 0));
  const auto ctx = SqrefContext(harness, sqref);

  CFMatch low = make_match(r, Value::number(10.0), ctx);
  ASSERT_TRUE(low.resolved_fill_color.has_value());
  EXPECT_EQ(*low.resolved_fill_color, RGB(255, 0, 0));
  CFMatch high = make_match(r, Value::number(50.0), ctx);
  ASSERT_TRUE(high.resolved_fill_color.has_value());
  EXPECT_EQ(*high.resolved_fill_color, RGB(0, 255, 0));
}

TEST(CFEvaluator, ColorScaleThreeStopUsesMiddleStopAtMedian) {
  // Population [10, 20, 30, 40, 50]; mid = percentile(50) = 30 (white).
  CFEvalHarness harness;
  PopulateLinearPopulation(harness);
  const std::vector<CFCellRange> sqref{MakeRange(0, 0, 4, 0)};
  CFRule r = MakeRule(RuleType::ColorScale);
  r.color_scale = ThreeStopMinMidMax(RGB(255, 0, 0), RGB(255, 255, 255), RGB(0, 255, 0));
  const auto ctx = SqrefContext(harness, sqref);

  CFMatch mid = make_match(r, Value::number(30.0), ctx);
  ASSERT_TRUE(mid.resolved_fill_color.has_value());
  EXPECT_EQ(*mid.resolved_fill_color, RGB(255, 255, 255));
}

TEST(CFEvaluator, ColorScaleThreeStopInterpolatesWithinSegment) {
  // Population [10, 20, 30, 40, 50]; segments 10..30 (red→white) and
  // 30..50 (white→green). Cell 20 is the midpoint of the lower segment.
  // Lower segment blend: (255, 0, 0) → (255, 255, 255), fraction 0.5
  // → (255, 127, 127), each step truncated toward zero.
  CFEvalHarness harness;
  PopulateLinearPopulation(harness);
  const std::vector<CFCellRange> sqref{MakeRange(0, 0, 4, 0)};
  CFRule r = MakeRule(RuleType::ColorScale);
  r.color_scale = ThreeStopMinMidMax(RGB(255, 0, 0), RGB(255, 255, 255), RGB(0, 255, 0));
  const auto ctx = SqrefContext(harness, sqref);

  CFMatch match = make_match(r, Value::number(20.0), ctx);
  ASSERT_TRUE(match.resolved_fill_color.has_value());
  EXPECT_EQ(match.resolved_fill_color->r, 255);
  EXPECT_EQ(match.resolved_fill_color->g, 127);
  EXPECT_EQ(match.resolved_fill_color->b, 127);
}

Color HexColor(std::uint32_t rgb) {
  return RGB(static_cast<std::uint8_t>(rgb >> 16U), static_cast<std::uint8_t>(rgb >> 8U),
             static_cast<std::uint8_t>(rgb));
}

// Fills Mac Excel drew for column A holding `low` and then `first`, `first` + 1, ... (`count` values); each channel
// steps from the segment's start stop by a truncated step, the fraction read back from an evenly spaced gradient.
TEST(CFEvaluator, ColorScaleChannelsStepAsExcelDraws) {
  struct Case {
    const char* name;
    int low;
    int first;
    std::uint32_t count;
    std::vector<CfValueObject> thresholds;
    std::vector<std::uint32_t> colors;
    std::vector<std::pair<int, std::uint32_t>> cells;
  };
  // clang-format off
  const std::vector<Case> cases = {
      {"three_num4", 1, 1, 10, {Cfvo(CfvoType::Min), Cfvo(CfvoType::Number, "4"), Cfvo(CfvoType::Max)},
       {0xF8696BU, 0xFFEB84U, 0x63BE7BU},
       {{1, 0xF8696BU}, {2, 0xFA9473U}, {3, 0xFCBF7BU}, {4, 0xFFEB84U}, {5, 0xE5E483U}, {6, 0xCCDD82U},
        {7, 0xB1D580U}, {8, 0x98CE7FU}, {9, 0x7DC67DU}, {10, 0x63BE7BU}}},
      {"three_pctl", 1, 1, 10, {Cfvo(CfvoType::Min), Cfvo(CfvoType::Percentile, "50"), Cfvo(CfvoType::Max)},
       {0x0000FFU, 0x00FF00U, 0xFF0000U},
       {{1, 0x0000FFU}, {2, 0x0038C7U}, {3, 0x00718EU}, {4, 0x00AA55U}, {5, 0x00E21DU}, {6, 0x1CE300U},
        {7, 0x54AB00U}, {8, 0x8D7200U}, {9, 0xC63900U}, {10, 0xFF0000U}}},
      {"two_arbitrary", 1, 1, 10, {Cfvo(CfvoType::Min), Cfvo(CfvoType::Max)},
       {0x123456U, 0xFEDCBAU},
       {{1, 0x123456U}, {2, 0x2C4661U}, {3, 0x46596CU}, {4, 0x606C77U}, {5, 0x7A7E82U}, {6, 0x95918DU},
        {7, 0xAFA498U}, {8, 0xC9B6A3U}, {9, 0xE3C9AEU}, {10, 0xFEDCBAU}}},
      {"two_odd", 1, 1, 10, {Cfvo(CfvoType::Min), Cfvo(CfvoType::Max)},
       {0x010203U, 0xFAF0E1U},
       {{1, 0x010203U}, {2, 0x1C1C1BU}, {3, 0x383634U}, {4, 0x54514DU}, {5, 0x6F6B65U}, {6, 0x8B867EU},
        {7, 0xA7A097U}, {8, 0xC2BBAFU}, {9, 0xDED5C8U}, {10, 0xFAF0E1U}}},
      {"m10_bwb", 1, 1, 19, {Cfvo(CfvoType::Min), Cfvo(CfvoType::Number, "10"), Cfvo(CfvoType::Max)},
       {0x000000U, 0xFFFFFFU, 0x000000U},
       {{1, 0x000000U}, {2, 0x1C1C1CU}, {3, 0x383838U}, {4, 0x555555U}, {5, 0x717171U}, {6, 0x8D8D8DU},
        {7, 0xAAAAAAU}, {8, 0xC6C6C6U}, {9, 0xE2E2E2U}, {10, 0xFFFFFFU}, {11, 0xE3E3E3U}, {12, 0xC7C7C7U},
        {13, 0xABABABU}, {14, 0x8E8E8EU}, {15, 0x727272U}, {16, 0x565656U}, {17, 0x393939U}, {18, 0x1D1D1DU},
        {19, 0x000000U}}},
      {"m10_wbw", 1, 1, 19, {Cfvo(CfvoType::Min), Cfvo(CfvoType::Number, "10"), Cfvo(CfvoType::Max)},
       {0xFFFFFFU, 0x000000U, 0xFFFFFFU},
       {{1, 0xFFFFFFU}, {2, 0xE3E3E3U}, {3, 0xC7C7C7U}, {4, 0xAAAAAAU}, {5, 0x8E8E8EU}, {6, 0x727272U},
        {7, 0x555555U}, {8, 0x393939U}, {9, 0x1D1D1DU}, {10, 0x000000U}, {11, 0x1C1C1CU}, {12, 0x383838U},
        {13, 0x545454U}, {14, 0x717171U}, {15, 0x8D8D8DU}, {16, 0xA9A9A9U}, {17, 0xC6C6C6U}, {18, 0xE2E2E2U},
        {19, 0xFFFFFFU}}},
      {"m7_bgr", 1, 1, 19, {Cfvo(CfvoType::Min), Cfvo(CfvoType::Number, "7"), Cfvo(CfvoType::Max)},
       {0x0000FFU, 0x00FF00U, 0xFF0000U},
       {{1, 0x0000FFU}, {2, 0x002AD5U}, {3, 0x0055AAU}, {4, 0x007F80U}, {5, 0x00AA55U}, {6, 0x00D42BU},
        {7, 0x00FF00U}, {8, 0x15EA00U}, {9, 0x2AD500U}, {10, 0x3FC000U}, {11, 0x54AB00U}, {12, 0x6A9500U},
        {13, 0x7F8000U}, {14, 0x946B00U}, {15, 0xA95600U}, {16, 0xBF4000U}, {17, 0xD42B00U}, {18, 0xE91600U},
        {19, 0xFF0000U}}},
      {"two_bw", 1, 1, 19, {Cfvo(CfvoType::Min), Cfvo(CfvoType::Max)},
       {0x000000U, 0xFFFFFFU},
       {{1, 0x000000U}, {2, 0x0E0E0EU}, {3, 0x1C1C1CU}, {4, 0x2A2A2AU}, {5, 0x383838U}, {6, 0x464646U},
        {7, 0x555555U}, {8, 0x636363U}, {9, 0x717171U}, {10, 0x7F7F7FU}, {11, 0x8D8D8DU}, {12, 0x9B9B9BU},
        {13, 0xAAAAAAU}, {14, 0xB8B8B8U}, {15, 0xC6C6C6U}, {16, 0xD4D4D4U}, {17, 0xE2E2E2U}, {18, 0xF0F0F0U},
        {19, 0xFFFFFFU}}},
      {"two_p_bw", 1, 1, 19, {Cfvo(CfvoType::Number, "1"), Cfvo(CfvoType::Number, "10")},
       {0x000000U, 0xFFFFFFU},
       {{1, 0x000000U}, {2, 0x1C1C1CU}, {3, 0x383838U}, {4, 0x555555U}, {5, 0x717171U}, {6, 0x8D8D8DU},
        {7, 0xAAAAAAU}, {8, 0xC6C6C6U}, {9, 0xE2E2E2U}, {10, 0xFFFFFFU}, {11, 0xFFFFFFU}, {12, 0xFFFFFFU},
        {13, 0xFFFFFFU}, {14, 0xFFFFFFU}, {15, 0xFFFFFFU}, {16, 0xFFFFFFU}, {17, 0xFFFFFFU}, {18, 0xFFFFFFU},
        {19, 0xFFFFFFU}}},
      {"two_wb", 1, 1, 19, {Cfvo(CfvoType::Min), Cfvo(CfvoType::Max)},
       {0xFFFFFFU, 0x000000U},
       {{1, 0xFFFFFFU}, {2, 0xF1F1F1U}, {3, 0xE3E3E3U}, {4, 0xD5D5D5U}, {5, 0xC7C7C7U}, {6, 0xB9B9B9U},
        {7, 0xAAAAAAU}, {8, 0x9C9C9CU}, {9, 0x8E8E8EU}, {10, 0x808080U}, {11, 0x727272U}, {12, 0x646464U},
        {13, 0x555555U}, {14, 0x474747U}, {15, 0x393939U}, {16, 0x2B2B2BU}, {17, 0x1D1D1DU}, {18, 0x0F0F0FU},
        {19, 0x000000U}}},
      {"grid_0_36_72", 0, 36, 37, {Cfvo(CfvoType::Min), Cfvo(CfvoType::Number, "36"), Cfvo(CfvoType::Max)},
       {0x808080U, 0x0064C8U, 0xFF67BFU},
       {{36, 0x0064C8U}, {37, 0x0764C8U}, {38, 0x0E64C8U}, {39, 0x1564C8U}, {40, 0x1C64C7U}, {41, 0x2364C7U},
        {42, 0x2A64C7U}, {43, 0x3164C7U}, {44, 0x3864C6U}, {45, 0x3F64C6U}, {46, 0x4664C6U}, {47, 0x4D64C6U},
        {48, 0x5464C6U}, {49, 0x5C65C5U}, {50, 0x6365C5U}, {51, 0x6A65C5U}, {52, 0x7165C4U}, {53, 0x7865C4U},
        {54, 0x7F65C4U}, {55, 0x8665C4U}, {56, 0x8D65C3U}, {57, 0x9465C3U}, {58, 0x9B65C3U}, {59, 0xA265C3U},
        {60, 0xA965C3U}, {61, 0xB166C2U}, {62, 0xB866C2U}, {63, 0xBF66C2U}, {64, 0xC666C2U}, {65, 0xCD66C1U},
        {66, 0xD466C1U}, {67, 0xDB66C1U}, {68, 0xE266C0U}, {69, 0xE966C0U}, {70, 0xF066C0U}, {71, 0xF766C0U},
        {72, 0xFF67BFU}}},
  };
  // clang-format on
  for (const Case& c : cases) {
    CFEvalHarness harness;
    std::uint32_t row = 0;
    if (c.low != c.first)
      harness.sheet.set_cell_value(row++, 0, Value::number(c.low));
    for (std::uint32_t i = 0; i < c.count; ++i) {
      harness.sheet.set_cell_value(row++, 0, Value::number(static_cast<double>(c.first) + i));
    }
    const std::vector<CFCellRange> sqref{MakeRange(0, 0, row - 1U, 0)};
    CFRule r = MakeRule(RuleType::ColorScale);
    ColorScaleSpec spec;
    spec.thresholds = c.thresholds;
    for (const std::uint32_t rgb : c.colors)
      spec.colors.push_back(HexColor(rgb));
    r.color_scale = std::move(spec);
    const auto ctx = SqrefContext(harness, sqref);
    for (const auto& [value, rgb] : c.cells) {
      const CFMatch match = make_match(r, Value::number(value), ctx);
      ASSERT_TRUE(match.resolved_fill_color.has_value()) << c.name << " value=" << value;
      EXPECT_EQ(*match.resolved_fill_color, HexColor(rgb)) << c.name << " value=" << value;
    }
  }
}

TEST(CFEvaluator, ColorScaleNumberCfvoUsesLiteralThreshold) {
  // Force min=0, max=100 via Number CFVOs irrespective of population.
  CFEvalHarness harness;
  PopulateLinearPopulation(harness);
  const std::vector<CFCellRange> sqref{MakeRange(0, 0, 4, 0)};
  CFRule r = MakeRule(RuleType::ColorScale);
  ColorScaleSpec spec;
  spec.thresholds = {Cfvo(CfvoType::Number, "0"), Cfvo(CfvoType::Number, "100")};
  spec.colors = {RGB(0, 0, 0), RGB(255, 255, 255)};
  r.color_scale = std::move(spec);
  const auto ctx = SqrefContext(harness, sqref);

  CFMatch match = make_match(r, Value::number(50.0), ctx);
  ASSERT_TRUE(match.resolved_fill_color.has_value());
  // Halfway between black and white: a step of 127.5, truncated = (127, 127, 127).
  EXPECT_EQ(*match.resolved_fill_color, RGB(127, 127, 127));
}

TEST(CFEvaluator, ColorScaleAutomaticCfvoUsesThePopulationBounds) {
  // A file may carry autoMin/autoMax on a colour scale; only data bars keep zero in the span.
  CFEvalHarness harness;
  PopulateLinearPopulation(harness);
  const std::vector<CFCellRange> sqref{MakeRange(0, 0, 4, 0)};
  CFRule r = MakeRule(RuleType::ColorScale);
  ColorScaleSpec spec;
  spec.thresholds = {Cfvo(CfvoType::AutoMin), Cfvo(CfvoType::AutoMax)};
  spec.colors = {RGB(0, 0, 0), RGB(255, 255, 255)};
  r.color_scale = std::move(spec);
  const auto ctx = SqrefContext(harness, sqref);

  CFMatch lo = make_match(r, Value::number(10.0), ctx);
  ASSERT_TRUE(lo.resolved_fill_color.has_value());
  EXPECT_EQ(*lo.resolved_fill_color, RGB(0, 0, 0));
}

TEST(CFEvaluator, ColorScalePercentCfvoUsesPopulationRangeFraction) {
  // Population [10, 20, 30, 40, 50]; min=10, max=50 → range=40.
  // Percent 25 → 10 + 0.25*40 = 20. Percent 75 → 10 + 0.75*40 = 40.
  CFEvalHarness harness;
  PopulateLinearPopulation(harness);
  const std::vector<CFCellRange> sqref{MakeRange(0, 0, 4, 0)};
  CFRule r = MakeRule(RuleType::ColorScale);
  ColorScaleSpec spec;
  spec.thresholds = {Cfvo(CfvoType::Percent, "25"), Cfvo(CfvoType::Percent, "75")};
  spec.colors = {RGB(0, 0, 0), RGB(255, 255, 255)};
  r.color_scale = std::move(spec);
  const auto ctx = SqrefContext(harness, sqref);

  // Cell at lower-stop position (20) → black.
  CFMatch lo = make_match(r, Value::number(20.0), ctx);
  ASSERT_TRUE(lo.resolved_fill_color.has_value());
  EXPECT_EQ(*lo.resolved_fill_color, RGB(0, 0, 0));
  // Cell at upper-stop position (40) → white.
  CFMatch hi = make_match(r, Value::number(40.0), ctx);
  ASSERT_TRUE(hi.resolved_fill_color.has_value());
  EXPECT_EQ(*hi.resolved_fill_color, RGB(255, 255, 255));
}

TEST(CFEvaluator, ColorScalePercentCfvoInterpolatesAcrossExtremeFinitePopulation) {
  CFEvalHarness harness;
  harness.sheet.set_cell_value(0, 0, Value::number(-9e307));
  harness.sheet.set_cell_value(1, 0, Value::number(0.0));
  harness.sheet.set_cell_value(2, 0, Value::number(9e307));
  const std::vector<CFCellRange> sqref{MakeRange(0, 0, 2, 0)};
  CFRule r = MakeRule(RuleType::ColorScale);
  ColorScaleSpec spec;
  spec.thresholds = {Cfvo(CfvoType::Percent, "25"), Cfvo(CfvoType::Percent, "75")};
  spec.colors = {RGB(0, 0, 0), RGB(255, 255, 255)};
  r.color_scale = std::move(spec);

  CFMatch midpoint = make_match(r, Value::number(0.0), SqrefContext(harness, sqref));
  ASSERT_TRUE(midpoint.resolved_fill_color.has_value());
  EXPECT_EQ(*midpoint.resolved_fill_color, RGB(127, 127, 127));
}

TEST(CFEvaluator, PercentileInterpolationHandlesExtremeFiniteEndpoints) {
  const std::vector<double> sorted{-9e307, 9e307};
  EXPECT_EQ(helpers::percentile_inc(sorted, 0.0), -9e307);
  EXPECT_EQ(helpers::percentile_inc(sorted, 0.5), 0.0);
  EXPECT_EQ(helpers::percentile_inc(sorted, 1.0), 9e307);
}

TEST(CFEvaluator, ColorScaleNonNumericCellDoesNotResolve) {
  CFEvalHarness harness;
  PopulateLinearPopulation(harness);
  const std::vector<CFCellRange> sqref{MakeRange(0, 0, 4, 0)};
  CFRule r = MakeRule(RuleType::ColorScale);
  r.color_scale = TwoStopMinMax(RGB(255, 0, 0), RGB(0, 255, 0));
  const auto ctx = SqrefContext(harness, sqref);

  EXPECT_FALSE(match_rule(r, Value::text("middle"), ctx));
  EXPECT_FALSE(match_rule(r, Value::error(ErrorCode::NA), ctx));
  EXPECT_FALSE(match_rule(r, Value::blank(), ctx));
  CFMatch match = make_match(r, Value::text("middle"), ctx);
  EXPECT_FALSE(match.resolved_fill_color.has_value());
}

TEST(CFEvaluator, ColorScaleEmptyPopulationDoesNotResolve) {
  CFEvalHarness harness;  // No values populated; sqref is all-blank.
  const std::vector<CFCellRange> sqref{MakeRange(0, 0, 4, 0)};
  CFRule r = MakeRule(RuleType::ColorScale);
  r.color_scale = TwoStopMinMax(RGB(255, 0, 0), RGB(0, 255, 0));
  const auto ctx = SqrefContext(harness, sqref);

  EXPECT_FALSE(match_rule(r, Value::number(0.0), ctx));
  CFMatch match = make_match(r, Value::number(0.0), ctx);
  EXPECT_FALSE(match.resolved_fill_color.has_value());
}

TEST(CFEvaluator, ColorScaleDegeneratePopulationCollapsesToFirstStop) {
  // Population is [7, 7, 7, 7]; min == max. The cell value 7 hits the
  // first stop's clamp branch → returns colors[0].
  CFEvalHarness harness;
  for (std::uint32_t row = 0; row < 4; ++row) {
    harness.sheet.set_cell_value(row, 0, Value::number(7.0));
  }
  const std::vector<CFCellRange> sqref{MakeRange(0, 0, 3, 0)};
  CFRule r = MakeRule(RuleType::ColorScale);
  r.color_scale = TwoStopMinMax(RGB(255, 0, 0), RGB(0, 255, 0));
  const auto ctx = SqrefContext(harness, sqref);

  CFMatch match = make_match(r, Value::number(7.0), ctx);
  ASSERT_TRUE(match.resolved_fill_color.has_value());
  EXPECT_EQ(*match.resolved_fill_color, RGB(255, 0, 0));
}

TEST(CFEvaluator, ColorScaleFormulaCfvoEvaluatesAtAnchor) {
  // CFVO formulas reference cells; value comes from the formula evaluator.
  // A1 = 0 (min anchor), B1 = 100 (max anchor); cell 50 → mid grey.
  CFEvalHarness harness;
  harness.sheet.set_cell_value(0, 0, Value::number(0.0));
  harness.sheet.set_cell_value(0, 1, Value::number(100.0));
  // Population is the union: still 0..100 across [A1, B1].
  const std::vector<CFCellRange> sqref{MakeRange(0, 0, 0, 1)};
  CFRule r = MakeRule(RuleType::ColorScale);
  ColorScaleSpec spec;
  spec.thresholds = {Cfvo(CfvoType::Formula, "A1"), Cfvo(CfvoType::Formula, "B1")};
  spec.colors = {RGB(0, 0, 0), RGB(255, 255, 255)};
  r.color_scale = std::move(spec);
  const auto ctx = SqrefContext(harness, sqref);

  CFMatch match = make_match(r, Value::number(50.0), ctx);
  ASSERT_TRUE(match.resolved_fill_color.has_value());
  EXPECT_EQ(*match.resolved_fill_color, RGB(127, 127, 127));
}

// A scale threshold belongs to the rule, not to the cell being rendered.
// Excel resolves a Formula CFVO once, at the authoring cell, so the whole
// sqref block shares one gradient; resolving it per target turned a
// relative-reference CFVO into a gradient that slid row by row. The
// population is already block-shared, so only the thresholds could drift.
TEST(CFEvaluator, ColorScaleFormulaCfvoResolvesAtAnchorForEveryTargetInTheBlock) {
  CFEvalHarness harness;
  // Threshold sources: only A1 / C1 are the rule's real endpoints. The
  // rows below them hold decoys that a per-target shift would pick up.
  harness.sheet.set_cell_value(0, 0, Value::number(0.0));
  harness.sheet.set_cell_value(1, 0, Value::number(1000.0));
  harness.sheet.set_cell_value(2, 0, Value::number(2000.0));
  harness.sheet.set_cell_value(0, 2, Value::number(100.0));
  harness.sheet.set_cell_value(1, 2, Value::number(3000.0));
  harness.sheet.set_cell_value(2, 2, Value::number(4000.0));
  // The scaled block itself: B1:B3, all holding the same value so any
  // difference in the rendered colour comes from the thresholds alone.
  harness.sheet.set_cell_value(0, 1, Value::number(50.0));
  harness.sheet.set_cell_value(1, 1, Value::number(50.0));
  harness.sheet.set_cell_value(2, 1, Value::number(50.0));

  const std::vector<CFCellRange> sqref{MakeRange(0, 1, 2, 1)};
  CFRule r = MakeRule(RuleType::ColorScale);
  ColorScaleSpec spec;
  spec.thresholds = {Cfvo(CfvoType::Formula, "A1"), Cfvo(CfvoType::Formula, "C1")};
  spec.colors = {RGB(0, 0, 0), RGB(255, 255, 255)};
  r.color_scale = std::move(spec);

  // Thresholds resolve to [A1, C1] = [0, 100] for every row, so a value
  // of 50 renders mid grey throughout.
  for (std::uint32_t row = 0; row <= 2U; ++row) {
    CFEvalContext ctx = harness.context(At(0, 1), At(row, 1));
    ctx.sqref = &sqref;
    CFMatch match = make_match(r, Value::number(50.0), ctx);
    ASSERT_TRUE(match.resolved_fill_color.has_value()) << "row=" << row;
    EXPECT_EQ(*match.resolved_fill_color, RGB(127, 127, 127)) << "row=" << row;
  }
}

// A number, percent or percentile threshold may hold a formula. A number or percent formula supplies the value its
// type transforms, an empty cell reading as 0; a percentile one does only as an unparenthesised cell reference, and
// any other formula puts the threshold at 0. Population A1:A5 = 10..50, B1 = threshold source, C1 empty; black at the
// threshold, white at the maximum (50).
TEST(CFEvaluator, ColorScaleStatedThresholdsReadFormulas) {
  struct Case {
    CfvoType type;
    const char* formula;
    double b1;
    double cell;
    std::uint8_t channel;
  };
  const Case cases[] = {
      {CfvoType::Number, "$B$1", 30.0, 40.0, 127},          // threshold 30
      {CfvoType::Number, "$B$1+10", 20.0, 40.0, 127},       // threshold 30
      {CfvoType::Number, "$C$1", 0.0, 10.0, 51},            // empty cell: threshold 0
      {CfvoType::Percent, "$B$1", 25.0, 20.0, 0},           // threshold 10 + 25% of 40 = 20
      {CfvoType::Percent, "$B$1+0", 25.0, 35.0, 127},       // threshold 20
      {CfvoType::Percentile, "$B$1", 50.0, 40.0, 127},      // threshold = median 30
      {CfvoType::Percentile, "$B$1+0", 50.0, 10.0, 51},     // threshold 0
      {CfvoType::Percentile, "($B$1)", 50.0, 10.0, 51},     // threshold 0
      {CfvoType::Percentile, "SUM($B$1)", 50.0, 10.0, 51},  // threshold 0
  };
  for (const Case& c : cases) {
    SCOPED_TRACE(c.formula);
    CFEvalHarness harness;
    PopulateLinearPopulation(harness);
    harness.sheet.set_cell_value(0, 1, Value::number(c.b1));
    const std::vector<CFCellRange> sqref{MakeRange(0, 0, 4, 0)};
    CFRule r = MakeRule(RuleType::ColorScale);
    ColorScaleSpec spec;
    spec.thresholds = {Cfvo(c.type, c.formula), Cfvo(CfvoType::Max)};
    spec.colors = {RGB(0, 0, 0), RGB(255, 255, 255)};
    r.color_scale = std::move(spec);
    const auto ctx = SqrefContext(harness, sqref);

    CFMatch match = make_match(r, Value::number(c.cell), ctx);
    ASSERT_TRUE(match.resolved_fill_color.has_value());
    EXPECT_EQ(*match.resolved_fill_color, RGB(c.channel, c.channel, c.channel));
  }
}

// A number threshold whose formula does not evaluate to a number leaves the rule unresolved.
TEST(CFEvaluator, ColorScaleStatedThresholdFormulaErrorDoesNotResolve) {
  CFEvalHarness harness;
  PopulateLinearPopulation(harness);
  const std::vector<CFCellRange> sqref{MakeRange(0, 0, 4, 0)};
  CFRule r = MakeRule(RuleType::ColorScale);
  ColorScaleSpec spec;
  spec.thresholds = {Cfvo(CfvoType::Number, "1/0"), Cfvo(CfvoType::Max)};
  spec.colors = {RGB(0, 0, 0), RGB(255, 255, 255)};
  r.color_scale = std::move(spec);
  const auto ctx = SqrefContext(harness, sqref);

  EXPECT_FALSE(make_match(r, Value::number(30.0), ctx).resolved_fill_color.has_value());
}

TEST(CFEvaluator, ColorScaleMatchWithoutAContextCarriesNoRender) {
  CFRule r = MakeRule(RuleType::ColorScale);
  r.color_scale = TwoStopMinMax(RGB(255, 0, 0), RGB(0, 255, 0));
  CFMatch match = make_match(r);
  EXPECT_EQ(match.kind, CFMatchKind::DifferentialFormat);
  EXPECT_FALSE(match.resolved_fill_color.has_value());
}

// ---------------------------------------------------------------------------
// DataBar
// ---------------------------------------------------------------------------

TEST(CFEvaluator, DataBarConstantPopulationIsFullLength) {
  CFRule rule = MakeRule(RuleType::DataBar);
  DataBarSpec bar;
  bar.min.type = CfvoType::Min;
  bar.max.type = CfvoType::Max;
  bar.min_length_pct = 10;
  bar.max_length_pct = 90;
  rule.data_bar = bar;
  ColorScalePopulation population;
  population.sorted = {42.0, 42.0, 42.0};
  population.min = 42.0;
  population.max = 42.0;
  CFEvalHarness harness;
  std::vector<CFCellRange> sqref{{At(0, 0), At(2, 0)}};
  CFEvalContext context = harness.context(At(0, 0), At(0, 0));
  context.sqref = &sqref;
  context.cached_population = &population;

  auto render = scales::resolve_data_bar(rule, Value::number(42.0), context);
  ASSERT_TRUE(render.has_value());
  EXPECT_EQ(render->length_pct, 90.0);
}

DataBarSpec MakeDataBarSpec(CfValueObject min_cfvo, CfValueObject max_cfvo, Color fill = RGB(0, 128, 255),
                            DataBarAxisPosition axis = DataBarAxisPosition::Automatic) {
  DataBarSpec spec;
  spec.min = std::move(min_cfvo);
  spec.max = std::move(max_cfvo);
  spec.fill = fill;
  spec.negative_fill = RGB(255, 0, 0);
  spec.axis_position = axis;
  spec.min_length_pct = 0;
  spec.max_length_pct = 100;
  return spec;
}

TEST(CFEvaluator, DataBarWithoutSqrefDoesNotMatch) {
  CFEvalHarness harness;
  PopulateLinearPopulation(harness);
  CFRule r = MakeRule(RuleType::DataBar);
  r.data_bar = MakeDataBarSpec(Cfvo(CfvoType::Min), Cfvo(CfvoType::Max));
  EXPECT_FALSE(match_rule(r, Value::number(30.0), harness.context(At(0, 0), At(0, 0))));
}

TEST(CFEvaluator, DataBarLengthIsLinearBetweenMinAndMax) {
  // Population [10, 20, 30, 40, 50]; min=10, max=50 → range=40.
  // Cell at min → length 0%. Cell at max → length 100%. Cell at 30 → 50%.
  CFEvalHarness harness;
  PopulateLinearPopulation(harness);
  const std::vector<CFCellRange> sqref{MakeRange(0, 0, 4, 0)};
  CFRule r = MakeRule(RuleType::DataBar);
  r.data_bar = MakeDataBarSpec(Cfvo(CfvoType::Min), Cfvo(CfvoType::Max));
  const auto ctx = SqrefContext(harness, sqref);

  CFMatch lo = make_match(r, Value::number(10.0), ctx);
  ASSERT_TRUE(lo.data_bar_render.has_value());
  EXPECT_EQ(lo.kind, CFMatchKind::DataBar);
  EXPECT_EQ(lo.data_bar_render->length_pct, 0.0);

  CFMatch hi = make_match(r, Value::number(50.0), ctx);
  ASSERT_TRUE(hi.data_bar_render.has_value());
  EXPECT_EQ(hi.data_bar_render->length_pct, 100.0);

  CFMatch mid = make_match(r, Value::number(30.0), ctx);
  ASSERT_TRUE(mid.data_bar_render.has_value());
  EXPECT_EQ(mid.data_bar_render->length_pct, 50.0);
}

TEST(CFEvaluator, DataBarExtremeFiniteThresholdsKeepAFiniteScaleAndAxis) {
  CFEvalHarness harness;
  harness.sheet.set_cell_value(0, 0, Value::number(-9e307));
  harness.sheet.set_cell_value(1, 0, Value::number(0.0));
  harness.sheet.set_cell_value(2, 0, Value::number(9e307));
  const std::vector<CFCellRange> sqref{MakeRange(0, 0, 2, 0)};
  CFRule r = MakeRule(RuleType::DataBar);
  r.data_bar = MakeDataBarSpec(Cfvo(CfvoType::Min), Cfvo(CfvoType::Max));
  const auto ctx = SqrefContext(harness, sqref);

  CFMatch mid = make_match(r, Value::number(0.0), ctx);
  ASSERT_TRUE(mid.data_bar_render.has_value());
  EXPECT_EQ(mid.data_bar_render->length_pct, 0.0);
  EXPECT_EQ(mid.data_bar_render->axis_position_pct, 50.0);

  r.data_bar->axis_position = DataBarAxisPosition::Middle;
  CFMatch middle_axis = make_match(r, Value::number(0.0), ctx);
  ASSERT_TRUE(middle_axis.data_bar_render.has_value());
  EXPECT_EQ(middle_axis.data_bar_render->length_pct, 0.0);
  CFMatch middle_top = make_match(r, Value::number(9e307), ctx);
  ASSERT_TRUE(middle_top.data_bar_render.has_value());
  EXPECT_EQ(middle_top.data_bar_render->length_pct, 100.0);

  r.data_bar->axis_position = DataBarAxisPosition::None;
  CFMatch no_axis = make_match(r, Value::number(0.0), ctx);
  ASSERT_TRUE(no_axis.data_bar_render.has_value());
  EXPECT_EQ(no_axis.data_bar_render->length_pct, 50.0);
}

TEST(CFEvaluator, DataBarPercentCfvosInterpolateAcrossExtremeFinitePopulation) {
  CFEvalHarness harness;
  harness.sheet.set_cell_value(0, 0, Value::number(-9e307));
  harness.sheet.set_cell_value(1, 0, Value::number(0.0));
  harness.sheet.set_cell_value(2, 0, Value::number(9e307));
  const std::vector<CFCellRange> sqref{MakeRange(0, 0, 2, 0)};
  CFRule r = MakeRule(RuleType::DataBar);
  DataBarSpec spec = MakeDataBarSpec(Cfvo(CfvoType::Percent, "25"), Cfvo(CfvoType::Percent, "75"));
  spec.axis_position = DataBarAxisPosition::None;
  r.data_bar = std::move(spec);

  CFMatch mid = make_match(r, Value::number(0.0), SqrefContext(harness, sqref));
  ASSERT_TRUE(mid.data_bar_render.has_value());
  EXPECT_EQ(mid.data_bar_render->length_pct, 50.0);
}

TEST(CFEvaluator, DataBarClampsValuesOutsideThresholdRange) {
  CFEvalHarness harness;
  PopulateLinearPopulation(harness);
  const std::vector<CFCellRange> sqref{MakeRange(0, 0, 4, 0)};
  CFRule r = MakeRule(RuleType::DataBar);
  r.data_bar = MakeDataBarSpec(Cfvo(CfvoType::Min), Cfvo(CfvoType::Max));
  const auto ctx = SqrefContext(harness, sqref);

  CFMatch below = make_match(r, Value::number(-100.0), ctx);
  ASSERT_TRUE(below.data_bar_render.has_value());
  EXPECT_EQ(below.data_bar_render->length_pct, 0.0);

  CFMatch above = make_match(r, Value::number(1000.0), ctx);
  ASSERT_TRUE(above.data_bar_render.has_value());
  EXPECT_EQ(above.data_bar_render->length_pct, 100.0);
}

TEST(CFEvaluator, DataBarMinAndMaxLengthAreApplied) {
  CFEvalHarness harness;
  PopulateLinearPopulation(harness);
  const std::vector<CFCellRange> sqref{MakeRange(0, 0, 4, 0)};
  CFRule r = MakeRule(RuleType::DataBar);
  DataBarSpec spec = MakeDataBarSpec(Cfvo(CfvoType::Min), Cfvo(CfvoType::Max));
  spec.min_length_pct = 10;
  spec.max_length_pct = 90;
  r.data_bar = std::move(spec);
  const auto ctx = SqrefContext(harness, sqref);

  CFMatch lo = make_match(r, Value::number(10.0), ctx);
  ASSERT_TRUE(lo.data_bar_render.has_value());
  EXPECT_EQ(lo.data_bar_render->length_pct, 10.0);

  CFMatch mid = make_match(r, Value::number(30.0), ctx);
  ASSERT_TRUE(mid.data_bar_render.has_value());
  EXPECT_EQ(mid.data_bar_render->length_pct, 50.0);

  CFMatch hi = make_match(r, Value::number(50.0), ctx);
  ASSERT_TRUE(hi.data_bar_render.has_value());
  EXPECT_EQ(hi.data_bar_render->length_pct, 90.0);
}

TEST(CFEvaluator, DataBarAutomaticAxisAtZeroForAllNonNegativePopulation) {
  // Population [10, 20, 30, 40, 50] is all >= 0 → axis at left edge.
  CFEvalHarness harness;
  PopulateLinearPopulation(harness);
  const std::vector<CFCellRange> sqref{MakeRange(0, 0, 4, 0)};
  CFRule r = MakeRule(RuleType::DataBar);
  r.data_bar = MakeDataBarSpec(Cfvo(CfvoType::Min), Cfvo(CfvoType::Max));
  const auto ctx = SqrefContext(harness, sqref);

  CFMatch match = make_match(r, Value::number(30.0), ctx);
  ASSERT_TRUE(match.data_bar_render.has_value());
  EXPECT_EQ(match.data_bar_render->axis_position_pct, 0.0);
  EXPECT_FALSE(match.data_bar_render->is_negative);
}

TEST(CFEvaluator, DataBarAutomaticAxisAtHundredForAllNegativePopulation) {
  CFEvalHarness harness;
  harness.sheet.set_cell_value(0, 0, Value::number(-50.0));
  harness.sheet.set_cell_value(1, 0, Value::number(-30.0));
  harness.sheet.set_cell_value(2, 0, Value::number(-10.0));
  const std::vector<CFCellRange> sqref{MakeRange(0, 0, 2, 0)};
  CFRule r = MakeRule(RuleType::DataBar);
  r.data_bar = MakeDataBarSpec(Cfvo(CfvoType::Min), Cfvo(CfvoType::Max));
  const auto ctx = SqrefContext(harness, sqref);

  CFMatch match = make_match(r, Value::number(-30.0), ctx);
  ASSERT_TRUE(match.data_bar_render.has_value());
  EXPECT_EQ(match.data_bar_render->axis_position_pct, 100.0);
  EXPECT_TRUE(match.data_bar_render->is_negative);
  // The bar grows leftward from the right edge: the value furthest from zero is the longest.
  CFMatch longest = make_match(r, Value::number(-50.0), ctx);
  ASSERT_TRUE(longest.data_bar_render.has_value());
  EXPECT_EQ(longest.data_bar_render->length_pct, 100.0);
  CFMatch shortest = make_match(r, Value::number(-10.0), ctx);
  ASSERT_TRUE(shortest.data_bar_render.has_value());
  EXPECT_EQ(shortest.data_bar_render->length_pct, 0.0);
}

TEST(CFEvaluator, DataBarAutomaticAxisProportionalForMixedSignPopulation) {
  // Population [-30, 10, 70] → min = -30, max = 70. Negative span = 30,
  // total span = 100 → axis at 30%.
  CFEvalHarness harness;
  harness.sheet.set_cell_value(0, 0, Value::number(-30.0));
  harness.sheet.set_cell_value(1, 0, Value::number(10.0));
  harness.sheet.set_cell_value(2, 0, Value::number(70.0));
  const std::vector<CFCellRange> sqref{MakeRange(0, 0, 2, 0)};
  CFRule r = MakeRule(RuleType::DataBar);
  r.data_bar = MakeDataBarSpec(Cfvo(CfvoType::Min), Cfvo(CfvoType::Max));
  const auto ctx = SqrefContext(harness, sqref);

  CFMatch match = make_match(r, Value::number(10.0), ctx);
  ASSERT_TRUE(match.data_bar_render.has_value());
  EXPECT_EQ(match.data_bar_render->axis_position_pct, 30.0);
}

TEST(CFEvaluator, DataBarMixedSignLengthSplitsAtAxisInsteadOfWholeRangeLinear) {
  // Population [-50, -10, 20, 100] → min = -50, max = 100. Axis at
  // |min| / (max - min) = 50 / 150 ≈ 33.33%.
  //
  // Regression: length used to be the whole-range linear map
  // `(cell - min) / (max - min)`, which for e.g. cell=-10 would give
  // `(-10 - -50) / 150 = 26.67%` -- a bar nearly as long as the true
  // min. The correct OOXML semantics split at the axis: positive bars
  // scale by `value / max`, negative bars by `value / min` (both
  // negative, so a positive fraction) -- cell=-10 should be a *short*
  // bar (20% of the negative side), not a long one.
  CFEvalHarness harness;
  harness.sheet.set_cell_value(0, 0, Value::number(-50.0));
  harness.sheet.set_cell_value(1, 0, Value::number(-10.0));
  harness.sheet.set_cell_value(2, 0, Value::number(20.0));
  harness.sheet.set_cell_value(3, 0, Value::number(100.0));
  const std::vector<CFCellRange> sqref{MakeRange(0, 0, 3, 0)};
  CFRule r = MakeRule(RuleType::DataBar);
  r.data_bar = MakeDataBarSpec(Cfvo(CfvoType::Min), Cfvo(CfvoType::Max));
  const auto ctx = SqrefContext(harness, sqref);

  CFMatch axis_probe = make_match(r, Value::number(20.0), ctx);
  ASSERT_TRUE(axis_probe.data_bar_render.has_value());
  // (50 / 150) * 100: the negative span over the whole span, then scaled to percent.
  EXPECT_EQ(axis_probe.data_bar_render->axis_position_pct, 33.333333333333329);

  // Most-negative value: full-length bar on the negative side.
  CFMatch most_negative = make_match(r, Value::number(-50.0), ctx);
  ASSERT_TRUE(most_negative.data_bar_render.has_value());
  EXPECT_EQ(most_negative.data_bar_render->length_pct, 100.0);
  EXPECT_TRUE(most_negative.data_bar_render->is_negative);

  // -10 is 20% of the way from 0 to min (-50): a short negative bar.
  CFMatch small_negative = make_match(r, Value::number(-10.0), ctx);
  ASSERT_TRUE(small_negative.data_bar_render.has_value());
  EXPECT_EQ(small_negative.data_bar_render->length_pct, 20.0);
  EXPECT_TRUE(small_negative.data_bar_render->is_negative);

  // 20 is 20% of the way from 0 to max (100): a short positive bar.
  CFMatch small_positive = make_match(r, Value::number(20.0), ctx);
  ASSERT_TRUE(small_positive.data_bar_render.has_value());
  EXPECT_EQ(small_positive.data_bar_render->length_pct, 20.0);
  EXPECT_FALSE(small_positive.data_bar_render->is_negative);

  // Most-positive value (= max): full-length bar on the positive side.
  CFMatch most_positive = make_match(r, Value::number(100.0), ctx);
  ASSERT_TRUE(most_positive.data_bar_render.has_value());
  EXPECT_EQ(most_positive.data_bar_render->length_pct, 100.0);
  EXPECT_FALSE(most_positive.data_bar_render->is_negative);
}

TEST(CFEvaluator, DataBarAllPositiveDataKeepsWholeRangeLinearLength) {
  // Non-regression: same-sign data must keep the original whole-range
  // linear map even though it also uses Automatic axis mode.
  // Population [10, 20, 30, 40, 50] -- min=10, max=50, mirrors
  // `DataBarLengthIsLinearBetweenMinAndMax` but pinned to the mixed-sign
  // code path's guard condition (all non-negative here).
  CFEvalHarness harness;
  PopulateLinearPopulation(harness);
  const std::vector<CFCellRange> sqref{MakeRange(0, 0, 4, 0)};
  CFRule r = MakeRule(RuleType::DataBar);
  r.data_bar = MakeDataBarSpec(Cfvo(CfvoType::Min), Cfvo(CfvoType::Max));
  const auto ctx = SqrefContext(harness, sqref);

  CFMatch mid = make_match(r, Value::number(30.0), ctx);
  ASSERT_TRUE(mid.data_bar_render.has_value());
  EXPECT_EQ(mid.data_bar_render->length_pct, 50.0);
}

TEST(CFEvaluator, DataBarAutomaticBoundsKeepZeroInTheSpan) {
  // Population [10, 20, 30, 40, 50]: the automatic minimum is 0, so each bar is its value over 50.
  CFEvalHarness harness;
  PopulateLinearPopulation(harness);
  const std::vector<CFCellRange> sqref{MakeRange(0, 0, 4, 0)};
  CFRule r = MakeRule(RuleType::DataBar);
  r.data_bar = MakeDataBarSpec(Cfvo(CfvoType::AutoMin), Cfvo(CfvoType::AutoMax));
  const auto ctx = SqrefContext(harness, sqref);

  CFMatch lo = make_match(r, Value::number(10.0), ctx);
  ASSERT_TRUE(lo.data_bar_render.has_value());
  EXPECT_EQ(lo.data_bar_render->length_pct, 20.0);
  CFMatch hi = make_match(r, Value::number(50.0), ctx);
  ASSERT_TRUE(hi.data_bar_render.has_value());
  EXPECT_EQ(hi.data_bar_render->length_pct, 100.0);

  // All negative [-50, -30, -10]: the automatic maximum is 0; the axis stays at the right edge.
  CFEvalHarness negative;
  negative.sheet.set_cell_value(0, 0, Value::number(-50.0));
  negative.sheet.set_cell_value(1, 0, Value::number(-30.0));
  negative.sheet.set_cell_value(2, 0, Value::number(-10.0));
  const std::vector<CFCellRange> negative_sqref{MakeRange(0, 0, 2, 0)};
  const auto negative_ctx = SqrefContext(negative, negative_sqref);
  CFMatch top = make_match(r, Value::number(-10.0), negative_ctx);
  ASSERT_TRUE(top.data_bar_render.has_value());
  EXPECT_EQ(top.data_bar_render->length_pct, 20.0);
  EXPECT_EQ(top.data_bar_render->axis_position_pct, 100.0);
  CFMatch bottom = make_match(r, Value::number(-50.0), negative_ctx);
  ASSERT_TRUE(bottom.data_bar_render.has_value());
  EXPECT_EQ(bottom.data_bar_render->length_pct, 100.0);
}

// The first bound above the second: an automatic axis puts the two in order, no axis keeps them as stored.
TEST(CFEvaluator, DataBarBoundsInTheWrongOrder) {
  CFEvalHarness harness;
  PopulateLinearPopulation(harness);
  const std::vector<CFCellRange> sqref{MakeRange(0, 0, 4, 0)};
  const auto ctx = SqrefContext(harness, sqref);
  struct Case {
    const char* first;
    const char* second;
    DataBarAxisPosition axis;
    double value;
    double length;
    double axis_pct;
  };
  const Case cases[] = {
      {"50", "-100", DataBarAxisPosition::Automatic, 25.0, 50.0, 100.0 * (100.0 / 150.0)},
      {"50", "-100", DataBarAxisPosition::Automatic, -50.0, 50.0, 100.0 * (100.0 / 150.0)},
      {"100", "0", DataBarAxisPosition::Automatic, 25.0, 25.0, 0.0},
      {"0", "-100", DataBarAxisPosition::Automatic, -25.0, 25.0, 100.0},
      {"100", "0", DataBarAxisPosition::None, 25.0, 75.0, 0.0},
      {"100", "0", DataBarAxisPosition::None, 75.0, 25.0, 0.0},
  };
  for (const Case& c : cases) {
    CFRule r = MakeRule(RuleType::DataBar);
    r.data_bar =
        MakeDataBarSpec(Cfvo(CfvoType::Number, c.first), Cfvo(CfvoType::Number, c.second), RGB(0, 0, 255), c.axis);
    const CFMatch match = make_match(r, Value::number(c.value), ctx);
    ASSERT_TRUE(match.data_bar_render.has_value());
    EXPECT_DOUBLE_EQ(match.data_bar_render->length_pct, c.length) << c.first << " " << c.second << " " << c.value;
    EXPECT_DOUBLE_EQ(match.data_bar_render->axis_position_pct, c.axis_pct) << c.first << " " << c.second;
  }
}

TEST(CFEvaluator, DataBarMiddleAxisIsAlwaysFifty) {
  CFEvalHarness harness;
  PopulateLinearPopulation(harness);
  const std::vector<CFCellRange> sqref{MakeRange(0, 0, 4, 0)};
  CFRule r = MakeRule(RuleType::DataBar);
  r.data_bar = MakeDataBarSpec(Cfvo(CfvoType::Min), Cfvo(CfvoType::Max), RGB(0, 0, 255), DataBarAxisPosition::Middle);
  const auto ctx = SqrefContext(harness, sqref);

  CFMatch match = make_match(r, Value::number(30.0), ctx);
  ASSERT_TRUE(match.data_bar_render.has_value());
  EXPECT_EQ(match.data_bar_render->axis_position_pct, 50.0);
}

// A midpoint axis scales both sides by the larger of |lowest| and |highest|.
TEST(CFEvaluator, DataBarMiddleAxisScalesBothSidesByTheLargerBound) {
  CFEvalHarness harness;
  harness.sheet.set_cell_value(0, 0, Value::number(-50.0));
  harness.sheet.set_cell_value(1, 0, Value::number(0.0));
  harness.sheet.set_cell_value(2, 0, Value::number(10.0));
  harness.sheet.set_cell_value(3, 0, Value::number(100.0));
  const std::vector<CFCellRange> sqref{MakeRange(0, 0, 3, 0)};
  CFRule r = MakeRule(RuleType::DataBar);
  r.data_bar = MakeDataBarSpec(Cfvo(CfvoType::Min), Cfvo(CfvoType::Max), RGB(0, 0, 255), DataBarAxisPosition::Middle);
  const auto ctx = SqrefContext(harness, sqref);

  const std::vector<std::pair<double, double>> cases{{-50.0, 50.0}, {0.0, 0.0}, {10.0, 10.0}, {100.0, 100.0}};
  for (const auto& [value, length] : cases) {
    CFMatch match = make_match(r, Value::number(value), ctx);
    ASSERT_TRUE(match.data_bar_render.has_value()) << value;
    EXPECT_EQ(match.data_bar_render->length_pct, length) << value;
    EXPECT_EQ(match.data_bar_render->axis_position_pct, 50.0) << value;
    EXPECT_EQ(match.data_bar_render->is_negative, value < 0.0) << value;
  }
  // Percent bounds resolve to -50 and 100 here, so the scale is the same.
  r.data_bar->min = Cfvo(CfvoType::Percent, "0");
  r.data_bar->max = Cfvo(CfvoType::Percent, "100");
  for (const auto& [value, length] : cases) {
    CFMatch match = make_match(r, Value::number(value), ctx);
    ASSERT_TRUE(match.data_bar_render.has_value()) << value;
    EXPECT_EQ(match.data_bar_render->length_pct, length) << value;
  }
}

// On a midpoint axis a value past a bound draws that bound's bar, the bound nearest zero included.
TEST(CFEvaluator, DataBarMiddleAxisClampsAtEitherBound) {
  CFEvalHarness harness;
  harness.sheet.set_cell_value(0, 0, Value::number(10.0));
  const std::vector<CFCellRange> sqref{MakeRange(0, 0, 0, 0)};
  const auto ctx = SqrefContext(harness, sqref);
  CFRule r = MakeRule(RuleType::DataBar);
  r.data_bar = MakeDataBarSpec(Cfvo(CfvoType::Number, "10"), Cfvo(CfvoType::Number, "100"), RGB(0, 0, 255),
                               DataBarAxisPosition::Middle);
  const std::vector<std::pair<double, double>> positive{{5.0, 10.0}, {10.0, 10.0}, {55.0, 55.0}, {150.0, 100.0}};
  for (const auto& [value, length] : positive) {
    CFMatch match = make_match(r, Value::number(value), ctx);
    ASSERT_TRUE(match.data_bar_render.has_value()) << value;
    EXPECT_DOUBLE_EQ(match.data_bar_render->length_pct, length) << value;
  }
  r.data_bar->min = Cfvo(CfvoType::Number, "-100");
  r.data_bar->max = Cfvo(CfvoType::Number, "-10");
  const std::vector<std::pair<double, double>> negative{{-5.0, 10.0}, {-55.0, 55.0}, {-150.0, 100.0}};
  for (const auto& [value, length] : negative) {
    CFMatch match = make_match(r, Value::number(value), ctx);
    ASSERT_TRUE(match.data_bar_render.has_value()) << value;
    EXPECT_DOUBLE_EQ(match.data_bar_render->length_pct, length) << value;
  }
}

TEST(CFEvaluator, DataBarNoneAxisIsZero) {
  CFEvalHarness harness;
  PopulateLinearPopulation(harness);
  const std::vector<CFCellRange> sqref{MakeRange(0, 0, 4, 0)};
  CFRule r = MakeRule(RuleType::DataBar);
  r.data_bar = MakeDataBarSpec(Cfvo(CfvoType::Min), Cfvo(CfvoType::Max), RGB(0, 0, 255), DataBarAxisPosition::None);
  const auto ctx = SqrefContext(harness, sqref);

  CFMatch match = make_match(r, Value::number(30.0), ctx);
  ASSERT_TRUE(match.data_bar_render.has_value());
  EXPECT_EQ(match.data_bar_render->axis_position_pct, 0.0);
}

TEST(CFEvaluator, DataBarNoneAxisMapsMixedSignDataAcrossTheWholeSpan) {
  // No axis: every bar grows from the left edge, and the minimum (a
  // negative value) gets the shortest bar rather than one leftward of an axis.
  CFEvalHarness harness;
  const double values[] = {-50.0, -10.0, 0.0, 30.0, 100.0};
  for (std::uint32_t i = 0; i < 5; ++i) {
    harness.sheet.set_cell_value(i, 0, Value::number(values[i]));
  }
  const std::vector<CFCellRange> sqref{MakeRange(0, 0, 4, 0)};
  CFRule r = MakeRule(RuleType::DataBar);
  r.data_bar = MakeDataBarSpec(Cfvo(CfvoType::Min), Cfvo(CfvoType::Max), RGB(0, 0, 255), DataBarAxisPosition::None);
  r.data_bar->min_length_pct = 10;
  r.data_bar->max_length_pct = 90;
  const auto ctx = SqrefContext(harness, sqref);

  const CFMatch lowest = make_match(r, Value::number(-50.0), ctx);
  ASSERT_TRUE(lowest.data_bar_render.has_value());
  EXPECT_EQ(lowest.data_bar_render->axis_position_pct, 0.0);
  EXPECT_EQ(lowest.data_bar_render->length_pct, 10.0);
  const CFMatch zero = make_match(r, Value::number(0.0), ctx);
  ASSERT_TRUE(zero.data_bar_render.has_value());
  EXPECT_EQ(zero.data_bar_render->length_pct, 36.666666666666664);
  const CFMatch highest = make_match(r, Value::number(100.0), ctx);
  ASSERT_TRUE(highest.data_bar_render.has_value());
  EXPECT_EQ(highest.data_bar_render->length_pct, 90.0);
}

TEST(CFEvaluator, DataBarSelectsNegativeFillForNegativeValues) {
  CFEvalHarness harness;
  harness.sheet.set_cell_value(0, 0, Value::number(-30.0));
  harness.sheet.set_cell_value(1, 0, Value::number(70.0));
  const std::vector<CFCellRange> sqref{MakeRange(0, 0, 1, 0)};
  CFRule r = MakeRule(RuleType::DataBar);
  DataBarSpec spec = MakeDataBarSpec(Cfvo(CfvoType::Min), Cfvo(CfvoType::Max));
  spec.fill = RGB(0, 200, 0);
  spec.negative_fill = RGB(200, 0, 0);
  r.data_bar = std::move(spec);
  const auto ctx = SqrefContext(harness, sqref);

  CFMatch positive = make_match(r, Value::number(70.0), ctx);
  ASSERT_TRUE(positive.data_bar_render.has_value());
  EXPECT_EQ(positive.data_bar_render->fill, RGB(0, 200, 0));
  EXPECT_FALSE(positive.data_bar_render->is_negative);

  CFMatch negative = make_match(r, Value::number(-30.0), ctx);
  ASSERT_TRUE(negative.data_bar_render.has_value());
  EXPECT_EQ(negative.data_bar_render->fill, RGB(200, 0, 0));
  EXPECT_TRUE(negative.data_bar_render->is_negative);
}

TEST(CFEvaluator, DataBarNumberCfvosUseLiteralThresholds) {
  CFEvalHarness harness;
  PopulateLinearPopulation(harness);
  const std::vector<CFCellRange> sqref{MakeRange(0, 0, 4, 0)};
  CFRule r = MakeRule(RuleType::DataBar);
  // Force min=0, max=100 regardless of population.
  r.data_bar = MakeDataBarSpec(Cfvo(CfvoType::Number, "0"), Cfvo(CfvoType::Number, "100"));
  const auto ctx = SqrefContext(harness, sqref);

  CFMatch match = make_match(r, Value::number(50.0), ctx);
  ASSERT_TRUE(match.data_bar_render.has_value());
  EXPECT_EQ(match.data_bar_render->length_pct, 50.0);
}

TEST(CFEvaluator, DataBarNonNumericCellDoesNotResolve) {
  CFEvalHarness harness;
  PopulateLinearPopulation(harness);
  const std::vector<CFCellRange> sqref{MakeRange(0, 0, 4, 0)};
  CFRule r = MakeRule(RuleType::DataBar);
  r.data_bar = MakeDataBarSpec(Cfvo(CfvoType::Min), Cfvo(CfvoType::Max));
  const auto ctx = SqrefContext(harness, sqref);

  EXPECT_FALSE(match_rule(r, Value::text("30"), ctx));
  EXPECT_FALSE(match_rule(r, Value::error(ErrorCode::NA), ctx));
  EXPECT_FALSE(match_rule(r, Value::blank(), ctx));
  CFMatch match = make_match(r, Value::text("30"), ctx);
  EXPECT_FALSE(match.data_bar_render.has_value());
}

TEST(CFEvaluator, DataBarDegenerateRangeUsesFullLength) {
  // Population is all 7s → Excel draws a full-length bar for every cell.
  CFEvalHarness harness;
  for (std::uint32_t row = 0; row < 4; ++row) {
    harness.sheet.set_cell_value(row, 0, Value::number(7.0));
  }
  const std::vector<CFCellRange> sqref{MakeRange(0, 0, 3, 0)};
  CFRule r = MakeRule(RuleType::DataBar);
  r.data_bar = MakeDataBarSpec(Cfvo(CfvoType::Min), Cfvo(CfvoType::Max));
  const auto ctx = SqrefContext(harness, sqref);

  EXPECT_TRUE(match_rule(r, Value::number(7.0), ctx));
  CFMatch match = make_match(r, Value::number(7.0), ctx);
  ASSERT_TRUE(match.data_bar_render.has_value());
  EXPECT_EQ(match.data_bar_render->length_pct, 100.0);
}

TEST(CFEvaluator, DataBarMatchWithoutAContextCarriesNoRender) {
  CFRule r = MakeRule(RuleType::DataBar);
  r.data_bar = MakeDataBarSpec(Cfvo(CfvoType::Min), Cfvo(CfvoType::Max));
  CFMatch match = make_match(r);
  EXPECT_EQ(match.kind, CFMatchKind::DifferentialFormat);
  EXPECT_FALSE(match.data_bar_render.has_value());
}

// ---------------------------------------------------------------------------
// IconSet
// ---------------------------------------------------------------------------

CfValueObject IconCfvo(CfvoType type, std::string value, bool gte = true) {
  CfValueObject cfvo = Cfvo(type, std::move(value));
  cfvo.gte = gte;
  return cfvo;
}

IconSetSpec ThreeIconNumberSet(std::string lo, std::string hi, IconSetName name = IconSetName::Three_TrafficLights1) {
  IconSetSpec spec;
  spec.name = name;
  spec.thresholds = {IconCfvo(CfvoType::Number, std::move(lo)), IconCfvo(CfvoType::Number, std::move(hi))};
  return spec;
}

TEST(CFEvaluator, PercentileCfvoClampsOutOfRangeValuesAcrossVisualRules) {
  CFEvalHarness harness;
  PopulateLinearPopulation(harness);
  const std::vector<CFCellRange> sqref{MakeRange(0, 0, 4, 0)};
  const auto ctx = SqrefContext(harness, sqref);
  const auto color_at = [&ctx](const std::string& percentile) {
    CFRule rule = MakeRule(RuleType::ColorScale);
    rule.color_scale = ThreeStopMinMidMax(RGB(0, 0, 0), RGB(128, 128, 128), RGB(255, 255, 255), percentile);
    return resolve_color_scale(rule, Value::number(30.0), ctx);
  };
  const auto bar_at = [&ctx](const std::string& percentile) {
    CFRule rule = MakeRule(RuleType::DataBar);
    rule.data_bar = MakeDataBarSpec(Cfvo(CfvoType::Percentile, percentile), Cfvo(CfvoType::Max));
    return resolve_data_bar(rule, Value::number(30.0), ctx);
  };
  const auto icon_at = [&ctx](const std::string& percentile) {
    CFRule rule = MakeRule(RuleType::IconSet);
    IconSetSpec spec;
    spec.name = IconSetName::Three_TrafficLights1;
    spec.thresholds = {IconCfvo(CfvoType::Percentile, percentile), IconCfvo(CfvoType::Max, "")};
    rule.icon_set = std::move(spec);
    return resolve_icon_set(rule, Value::number(30.0), ctx);
  };
  const std::pair<const char*, const char*> cases[] = {
      {"-10", "0"}, {"-1e308", "0"}, {"100.1", "100"}, {"1e308", "100"}};
  for (const auto& [out_of_range, bound] : cases) {
    const auto color = color_at(out_of_range);
    ASSERT_TRUE(color.has_value()) << out_of_range;
    EXPECT_EQ(*color, *color_at(bound)) << out_of_range;
    const auto bar = bar_at(out_of_range);
    ASSERT_TRUE(bar.has_value()) << out_of_range;
    EXPECT_EQ(bar->length_pct, bar_at(bound)->length_pct) << out_of_range;
    const auto icon = icon_at(out_of_range);
    ASSERT_TRUE(icon.has_value()) << out_of_range;
    EXPECT_EQ(icon->icon_index, icon_at(bound)->icon_index) << out_of_range;
  }
}

TEST(CFEvaluator, PercentileCfvoAcceptsInclusiveZeroAndHundred) {
  CFEvalHarness harness;
  PopulateLinearPopulation(harness);
  const std::vector<CFCellRange> sqref{MakeRange(0, 0, 4, 0)};
  const auto ctx = SqrefContext(harness, sqref);

  CFRule color_rule = MakeRule(RuleType::ColorScale);
  ColorScaleSpec color_spec;
  color_spec.thresholds = {Cfvo(CfvoType::Percentile, "0"), Cfvo(CfvoType::Percentile, "100")};
  color_spec.colors = {RGB(0, 0, 0), RGB(255, 255, 255)};
  color_rule.color_scale = std::move(color_spec);
  EXPECT_TRUE(resolve_color_scale(color_rule, Value::number(30.0), ctx).has_value());

  CFRule bar_rule = MakeRule(RuleType::DataBar);
  bar_rule.data_bar = MakeDataBarSpec(Cfvo(CfvoType::Percentile, "0"), Cfvo(CfvoType::Percentile, "100"));
  EXPECT_TRUE(resolve_data_bar(bar_rule, Value::number(30.0), ctx).has_value());

  CFRule icon_rule = MakeRule(RuleType::IconSet);
  IconSetSpec icon_spec;
  icon_spec.name = IconSetName::Three_TrafficLights1;
  icon_spec.thresholds = {IconCfvo(CfvoType::Percentile, "0"), IconCfvo(CfvoType::Percentile, "100")};
  icon_rule.icon_set = std::move(icon_spec);
  EXPECT_TRUE(resolve_icon_set(icon_rule, Value::number(30.0), ctx).has_value());
}

TEST(CFEvaluator, IconSetWithoutSqrefDoesNotMatch) {
  CFEvalHarness harness;
  PopulateLinearPopulation(harness);
  CFRule r = MakeRule(RuleType::IconSet);
  r.icon_set = ThreeIconNumberSet("20", "40");
  EXPECT_FALSE(match_rule(r, Value::number(30.0), harness.context(At(0, 0), At(0, 0))));
}

TEST(CFEvaluator, IconSetThreeIconAssignsBucketByThreshold) {
  // Thresholds 20 / 40 → bucket 0: cell < 20; bucket 1: 20 <= cell < 40;
  // bucket 2: cell >= 40.
  CFEvalHarness harness;
  PopulateLinearPopulation(harness);
  const std::vector<CFCellRange> sqref{MakeRange(0, 0, 4, 0)};
  CFRule r = MakeRule(RuleType::IconSet);
  r.icon_set = ThreeIconNumberSet("20", "40");
  const auto ctx = SqrefContext(harness, sqref);

  CFMatch low = make_match(r, Value::number(10.0), ctx);
  ASSERT_TRUE(low.icon_render.has_value());
  EXPECT_EQ(low.kind, CFMatchKind::IconSet);
  EXPECT_EQ(low.icon_render->icon_index, 0);
  EXPECT_EQ(low.icon_render->set_name, IconSetName::Three_TrafficLights1);

  CFMatch mid = make_match(r, Value::number(30.0), ctx);
  ASSERT_TRUE(mid.icon_render.has_value());
  EXPECT_EQ(mid.icon_render->icon_index, 1);

  CFMatch high = make_match(r, Value::number(50.0), ctx);
  ASSERT_TRUE(high.icon_render.has_value());
  EXPECT_EQ(high.icon_render->icon_index, 2);
}

TEST(CFEvaluator, IconSetExactlyAtThresholdHonoursGteFlag) {
  CFEvalHarness harness;
  PopulateLinearPopulation(harness);
  const std::vector<CFCellRange> sqref{MakeRange(0, 0, 4, 0)};
  CFRule r = MakeRule(RuleType::IconSet);
  // gte=true on threshold 20: cell == 20 belongs to the upper bucket.
  IconSetSpec spec_gte;
  spec_gte.name = IconSetName::Three_TrafficLights1;
  spec_gte.thresholds = {IconCfvo(CfvoType::Number, "20", true), IconCfvo(CfvoType::Number, "40", true)};
  r.icon_set = spec_gte;
  const auto ctx_gte = SqrefContext(harness, sqref);
  CFMatch at_threshold_gte = make_match(r, Value::number(20.0), ctx_gte);
  ASSERT_TRUE(at_threshold_gte.icon_render.has_value());
  EXPECT_EQ(at_threshold_gte.icon_render->icon_index, 1);

  // gte=false on threshold 20: cell == 20 belongs to the lower bucket.
  IconSetSpec spec_gt;
  spec_gt.name = IconSetName::Three_TrafficLights1;
  spec_gt.thresholds = {IconCfvo(CfvoType::Number, "20", false), IconCfvo(CfvoType::Number, "40", false)};
  r.icon_set = spec_gt;
  const auto ctx_gt = SqrefContext(harness, sqref);
  CFMatch at_threshold_gt = make_match(r, Value::number(20.0), ctx_gt);
  ASSERT_TRUE(at_threshold_gt.icon_render.has_value());
  EXPECT_EQ(at_threshold_gt.icon_render->icon_index, 0);
}

// The x14-only sets bucket like the ECMA sets of their level count; a five-level
// set's top threshold honours its own gte.
TEST(CFEvaluator, X14OnlyIconSetsBucketByTheirLevelCount) {
  CFEvalHarness harness;
  PopulateLinearPopulation(harness);
  const std::vector<CFCellRange> sqref{MakeRange(0, 0, 4, 0)};
  const auto ctx = SqrefContext(harness, sqref);
  const auto index_at = [&ctx](const CFRule& rule, double v) {
    const CFMatch m = make_match(rule, Value::number(v), ctx);
    return m.icon_render ? m.icon_render->icon_index : -1;
  };
  for (IconSetName name : {IconSetName::Three_Stars, IconSetName::Three_Triangles}) {
    CFRule r = MakeRule(RuleType::IconSet);
    r.icon_set = ThreeIconNumberSet("20", "40", name);
    CFMatch high = make_match(r, Value::number(50.0), ctx);
    ASSERT_TRUE(high.icon_render.has_value());
    EXPECT_EQ(high.icon_render->set_name, name);
    EXPECT_EQ(high.icon_render->icon_index, 2);
    r.icon_set->reverse = true;
    EXPECT_EQ(index_at(r, 50.0), 0);
  }
  CFRule boxes = MakeRule(RuleType::IconSet);
  IconSetSpec spec;
  spec.name = IconSetName::Five_Boxes;
  spec.thresholds = {IconCfvo(CfvoType::Number, "10"), IconCfvo(CfvoType::Number, "20"),
                     IconCfvo(CfvoType::Number, "30"), IconCfvo(CfvoType::Number, "40", false)};
  boxes.icon_set = spec;
  EXPECT_EQ(index_at(boxes, 25.0), 2);
  EXPECT_EQ(index_at(boxes, 40.0), 3);
  EXPECT_EQ(index_at(boxes, 41.0), 4);
}

// In Excel, a cell below the floor gets no icon at all, for a
// number floor, and at the floor itself when the floor's gte is off.
TEST(CFEvaluator, IconSetDrawsNoIconBelowTheFloor) {
  CFEvalHarness harness;
  PopulateLinearPopulation(harness);
  const std::vector<CFCellRange> sqref{MakeRange(0, 0, 4, 0)};
  CFRule r = MakeRule(RuleType::IconSet);
  IconSetSpec spec = ThreeIconNumberSet("20", "40");
  spec.floor = IconCfvo(CfvoType::Number, "15", true);
  r.icon_set = spec;
  const auto ctx = SqrefContext(harness, sqref);
  EXPECT_FALSE(make_match(r, Value::number(10.0), ctx).icon_render.has_value());
  CFMatch at_floor = make_match(r, Value::number(15.0), ctx);
  ASSERT_TRUE(at_floor.icon_render.has_value());
  EXPECT_EQ(at_floor.icon_render->icon_index, 0);

  spec.floor.gte = false;
  r.icon_set = spec;
  EXPECT_FALSE(make_match(r, Value::number(15.0), ctx).icon_render.has_value());
  EXPECT_TRUE(make_match(r, Value::number(16.0), ctx).icon_render.has_value());
}

TEST(CFEvaluator, IconSetReverseFlipsBucketIndex) {
  // Without reverse: 10 → 0, 50 → 2. With reverse: 10 → 2, 50 → 0.
  CFEvalHarness harness;
  PopulateLinearPopulation(harness);
  const std::vector<CFCellRange> sqref{MakeRange(0, 0, 4, 0)};
  CFRule r = MakeRule(RuleType::IconSet);
  IconSetSpec spec = ThreeIconNumberSet("20", "40");
  spec.reverse = true;
  r.icon_set = spec;
  const auto ctx = SqrefContext(harness, sqref);

  CFMatch low = make_match(r, Value::number(10.0), ctx);
  ASSERT_TRUE(low.icon_render.has_value());
  EXPECT_EQ(low.icon_render->icon_index, 2);

  CFMatch high = make_match(r, Value::number(50.0), ctx);
  ASSERT_TRUE(high.icon_render.has_value());
  EXPECT_EQ(high.icon_render->icon_index, 0);
}

TEST(CFEvaluator, IconSetIgnoresThresholdsBeyondItsIcons) {
  // A loaded 3-icon set with four thresholds: only 20 / 40 count, so the
  // index never leaves 0..2 (forward or reversed).
  CFEvalHarness harness;
  PopulateLinearPopulation(harness);
  const std::vector<CFCellRange> sqref{MakeRange(0, 0, 4, 0)};
  CFRule r = MakeRule(RuleType::IconSet);
  IconSetSpec spec = ThreeIconNumberSet("20", "40", IconSetName::Three_Arrows);
  spec.thresholds.push_back(IconCfvo(CfvoType::Number, "60"));
  spec.thresholds.push_back(IconCfvo(CfvoType::Number, "80"));
  r.icon_set = spec;
  const auto ctx = SqrefContext(harness, sqref);

  CFMatch high = make_match(r, Value::number(90.0), ctx);
  ASSERT_TRUE(high.icon_render.has_value());
  EXPECT_EQ(high.icon_render->icon_index, 2);

  spec.reverse = true;
  r.icon_set = spec;
  CFMatch reversed_high = make_match(r, Value::number(90.0), ctx);
  ASSERT_TRUE(reversed_high.icon_render.has_value());
  EXPECT_EQ(reversed_high.icon_render->icon_index, 0);
  CFMatch reversed_low = make_match(r, Value::number(10.0), ctx);
  ASSERT_TRUE(reversed_low.icon_render.has_value());
  EXPECT_EQ(reversed_low.icon_render->icon_index, 2);
}

TEST(CFEvaluator, IconSetFiveIconAssignsAcrossFourThresholds) {
  CFEvalHarness harness;
  PopulateLinearPopulation(harness);
  const std::vector<CFCellRange> sqref{MakeRange(0, 0, 4, 0)};
  CFRule r = MakeRule(RuleType::IconSet);
  IconSetSpec spec;
  spec.name = IconSetName::Five_Arrows;
  spec.thresholds = {IconCfvo(CfvoType::Number, "15"), IconCfvo(CfvoType::Number, "25"),
                     IconCfvo(CfvoType::Number, "35"), IconCfvo(CfvoType::Number, "45")};
  r.icon_set = spec;
  const auto ctx = SqrefContext(harness, sqref);

  EXPECT_EQ(make_match(r, Value::number(10.0), ctx).icon_render->icon_index, 0);
  EXPECT_EQ(make_match(r, Value::number(20.0), ctx).icon_render->icon_index, 1);
  EXPECT_EQ(make_match(r, Value::number(30.0), ctx).icon_render->icon_index, 2);
  EXPECT_EQ(make_match(r, Value::number(40.0), ctx).icon_render->icon_index, 3);
  EXPECT_EQ(make_match(r, Value::number(50.0), ctx).icon_render->icon_index, 4);
}

TEST(CFEvaluator, IconSetPercentCfvoUsesPopulationRangeFraction) {
  // Population [10, 20, 30, 40, 50]; min=10, max=50 → range=40.
  // Thresholds at 25% (=20) and 75% (=40).
  CFEvalHarness harness;
  PopulateLinearPopulation(harness);
  const std::vector<CFCellRange> sqref{MakeRange(0, 0, 4, 0)};
  CFRule r = MakeRule(RuleType::IconSet);
  IconSetSpec spec;
  spec.name = IconSetName::Three_TrafficLights1;
  spec.thresholds = {IconCfvo(CfvoType::Percent, "25"), IconCfvo(CfvoType::Percent, "75")};
  r.icon_set = spec;
  const auto ctx = SqrefContext(harness, sqref);

  EXPECT_EQ(make_match(r, Value::number(10.0), ctx).icon_render->icon_index, 0);
  EXPECT_EQ(make_match(r, Value::number(30.0), ctx).icon_render->icon_index, 1);
  EXPECT_EQ(make_match(r, Value::number(50.0), ctx).icon_render->icon_index, 2);
}

TEST(CFEvaluator, IconSetNonNumericCellDoesNotResolve) {
  CFEvalHarness harness;
  PopulateLinearPopulation(harness);
  const std::vector<CFCellRange> sqref{MakeRange(0, 0, 4, 0)};
  CFRule r = MakeRule(RuleType::IconSet);
  r.icon_set = ThreeIconNumberSet("20", "40");
  const auto ctx = SqrefContext(harness, sqref);

  EXPECT_FALSE(match_rule(r, Value::text("30"), ctx));
  EXPECT_FALSE(match_rule(r, Value::error(ErrorCode::NA), ctx));
  EXPECT_FALSE(match_rule(r, Value::blank(), ctx));
  CFMatch match = make_match(r, Value::text("30"), ctx);
  EXPECT_FALSE(match.icon_render.has_value());
}

TEST(CFEvaluator, IconSetEmptyPopulationDoesNotResolve) {
  CFEvalHarness harness;
  const std::vector<CFCellRange> sqref{MakeRange(0, 0, 4, 0)};
  CFRule r = MakeRule(RuleType::IconSet);
  r.icon_set = ThreeIconNumberSet("20", "40");
  const auto ctx = SqrefContext(harness, sqref);

  EXPECT_FALSE(match_rule(r, Value::number(30.0), ctx));
  CFMatch match = make_match(r, Value::number(30.0), ctx);
  EXPECT_FALSE(match.icon_render.has_value());
}

TEST(CFEvaluator, IconSetEmptyThresholdsDoesNotResolve) {
  CFEvalHarness harness;
  PopulateLinearPopulation(harness);
  const std::vector<CFCellRange> sqref{MakeRange(0, 0, 4, 0)};
  CFRule r = MakeRule(RuleType::IconSet);
  IconSetSpec spec;
  spec.name = IconSetName::Three_TrafficLights1;
  // No thresholds.
  r.icon_set = spec;
  const auto ctx = SqrefContext(harness, sqref);

  EXPECT_FALSE(match_rule(r, Value::number(30.0), ctx));
}

TEST(CFEvaluator, IconSetMatchWithoutAContextCarriesNoRender) {
  CFRule r = MakeRule(RuleType::IconSet);
  r.icon_set = ThreeIconNumberSet("20", "40");
  CFMatch match = make_match(r);
  EXPECT_EQ(match.kind, CFMatchKind::DifferentialFormat);
  EXPECT_FALSE(match.icon_render.has_value());
}

}  // namespace
}  // namespace formulon::cf
