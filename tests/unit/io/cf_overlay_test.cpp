//
// Unit tests for the x14 conditional-formatting overlay reconciliation
// (`io/cf_overlay.h`). Each test feeds a raw `<extLst>` capture plus a
// CF model into `reconcile_x14_cf_overlay` and asserts the pruned
// overlay: removed model rules must lose their `<x14:cfRule id>` entry,
// surviving rules must keep theirs, and unrecoverable overlay shapes
// must fold to a full drop rather than leave a dangling GUID.

#include "io/cf_overlay.h"

#include <cstddef>
#include <cstdint>
#include <initializer_list>
#include <string>
#include <utility>
#include <vector>

#include "../small_stack.h"
#include "cf/cf_types.h"
#include "gtest/gtest.h"
#include "io/cf_reader.h"
#include "io/cf_writer.h"
#include "pugixml.hpp"

namespace formulon::io {
namespace {

constexpr const char* kIdA = "{11111111-1111-1111-1111-111111111111}";
constexpr const char* kIdB = "{22222222-2222-2222-2222-222222222222}";

/// One `<ext>` block carrying two dataBar `<x14:cfRule>` entries (ids A
/// and B) in a single `<x14:conditionalFormatting>`, in the shape this
/// engine's writer emits (uri + x14/xm namespace declarations, xm:sqref
/// trailer). No Excel-authored capture of an x14 overlay exists in this
/// repository, so what Excel writes here is unobserved; these tests
/// exercise reconciliation against our own emission.
std::string OverlayWithRules(std::initializer_list<const char*> ids) {
  std::string rules;
  for (const char* id : ids) {
    rules.append("<x14:cfRule type=\"dataBar\" id=\"");
    rules.append(id);
    rules.append(
        "\"><x14:dataBar minLength=\"0\" maxLength=\"100\"><x14:cfvo type=\"autoMin\"/>"
        "<x14:cfvo type=\"autoMax\"/><x14:negativeFillColor rgb=\"FFFF0000\"/></x14:dataBar></x14:cfRule>");
  }
  return "<extLst><ext uri=\"{78C0D931-6437-407d-A8EE-F0AAD7539E65}\" "
         "xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\">"
         "<x14:conditionalFormattings>"
         "<x14:conditionalFormatting xmlns:xm=\"http://schemas.microsoft.com/office/excel/2006/main\">" +
         rules + "<xm:sqref>A1:A10</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>";
}

std::string DeepXml(std::size_t depth, const std::string& body) {
  std::string xml;
  xml.reserve(depth * 20U + body.size());
  for (std::size_t i = 0; i < depth; ++i) {
    xml.append("<x:deep>");
  }
  xml.append(body);
  for (std::size_t i = 0; i < depth; ++i) {
    xml.append("</x:deep>");
  }
  return xml;
}

/// Builds a single-block CF model holding one dataBar rule per id.
std::vector<cf::ConditionalFormat> ModelWithIds(std::initializer_list<const char*> ids) {
  std::vector<cf::ConditionalFormat> out;
  cf::ConditionalFormat block{};
  block.sqref.push_back({{0, 0}, {9, 0}});
  for (const char* id : ids) {
    cf::CFRule rule;
    rule.type = cf::RuleType::DataBar;
    rule.id = id;
    rule.data_bar = cf::DataBarSpec{};
    // As loaded from the overlay's automatic bounds.
    rule.data_bar->min.type = cf::CfvoType::AutoMin;
    rule.data_bar->max.type = cf::CfvoType::AutoMax;
    block.rules.push_back(std::move(rule));
  }
  out.push_back(std::move(block));
  return out;
}

bool Contains(const std::string& haystack, const std::string& needle) {
  return haystack.find(needle) != std::string::npos;
}

TEST(CfOverlay, EmptyOverlayStaysEmpty) {
  EXPECT_TRUE(reconcile_x14_cf_overlay(std::string(), ModelWithIds({kIdA})).empty());
}

TEST(CfOverlay, RemovedRuleIsStrippedSurvivorKept) {
  const std::string overlay = OverlayWithRules({kIdA, kIdB});
  const std::string out = reconcile_x14_cf_overlay(overlay, ModelWithIds({kIdB}));
  EXPECT_FALSE(Contains(out, kIdA));
  EXPECT_TRUE(Contains(out, kIdB));
  // The surviving rule keeps its container chain and payload.
  EXPECT_TRUE(Contains(out, "<extLst>"));
  EXPECT_TRUE(Contains(out, "x14:conditionalFormattings"));
  EXPECT_TRUE(Contains(out, "x14:negativeFillColor"));
}

TEST(CfOverlay, RulesTheModelCannotHoldSurviveAMutationOfOthers) {
  // An icon set of an unknown name and a formula rule live only in the
  // extension and never enter the model, so their absence from it is no removal.
  constexpr const char* kStars = "{33333333-3333-3333-3333-333333333333}";
  constexpr const char* kFormula = "{44444444-4444-4444-4444-444444444444}";
  std::string overlay = OverlayWithRules({kIdA, kIdB});
  const std::string extra = std::string("<x14:cfRule type=\"iconSet\" priority=\"3\" id=\"") + kStars +
                            "\"><x14:iconSet iconSet=\"3Moons\"><x14:cfvo type=\"percent\"><xm:f>0</xm:f></x14:cfvo>"
                            "</x14:iconSet></x14:cfRule><x14:cfRule type=\"expression\" priority=\"4\" id=\"" +
                            kFormula + "\"><xm:f>Sheet2!$A$1&gt;0</xm:f></x14:cfRule>";
  overlay.insert(overlay.find("<xm:sqref>"), extra);
  const std::string out = reconcile_x14_cf_overlay(overlay, ModelWithIds({kIdB}));
  EXPECT_FALSE(Contains(out, kIdA)) << out;
  EXPECT_TRUE(Contains(out, kIdB)) << out;
  EXPECT_TRUE(Contains(out, kStars)) << out;
  EXPECT_TRUE(Contains(out, kFormula)) << out;
  // With every modelled rule cleared they still remain.
  const std::string cleared = reconcile_x14_cf_overlay(overlay, {});
  EXPECT_TRUE(Contains(cleared, kStars)) << cleared;
  EXPECT_TRUE(Contains(cleared, kFormula)) << cleared;
}

TEST(CfOverlay, UntouchedOverlayRoundTripsByteForByte) {
  const std::string overlay = OverlayWithRules({kIdA, kIdB});
  EXPECT_EQ(reconcile_x14_cf_overlay(overlay, ModelWithIds({kIdA, kIdB})), overlay);
}

TEST(CfOverlay, AChangedDataBarThresholdIsRewrittenInTheCapturedBar) {
  const std::string overlay = OverlayWithRules({kIdA});
  std::vector<cf::ConditionalFormat> model = ModelWithIds({kIdA});
  cf::DataBarSpec& bar = *model[0].rules[0].data_bar;
  // The settings the reader decodes from the captured bar.
  pugi::xml_document captured;
  ASSERT_TRUE(captured.load_string(overlay.c_str()));
  apply_x14_data_bar_overlay(captured.child("extLst")
                                 .child("ext")
                                 .child("x14:conditionalFormattings")
                                 .child("x14:conditionalFormatting")
                                 .child("x14:cfRule")
                                 .child("x14:dataBar"),
                             &bar);
  bar.min = cf::CfValueObject{cf::CfvoType::Number, "5", true};
  const std::string out = merge_x14_cf_entries(overlay, model, default_excel_profile().host);
  EXPECT_TRUE(Contains(out, "<x14:cfvo type=\"num\"><xm:f>5</xm:f></x14:cfvo><x14:cfvo type=\"autoMax\"/>")) << out;
  EXPECT_FALSE(Contains(out, "autoMin")) << out;
  EXPECT_TRUE(Contains(out, "x14:negativeFillColor")) << out;
  // A bound still automatic is kept as captured.
  bar.min = cf::CfValueObject{cf::CfvoType::AutoMin, "", true};
  const std::string kept = merge_x14_cf_entries(overlay, model, default_excel_profile().host);
  EXPECT_TRUE(Contains(kept, "<x14:cfvo type=\"autoMin\"/><x14:cfvo type=\"autoMax\"/>")) << kept;
  // A bound changed from automatic to the lowest value is rewritten.
  bar.min = cf::CfValueObject{cf::CfvoType::Min, "", true};
  const std::string lowest = merge_x14_cf_entries(overlay, model, default_excel_profile().host);
  EXPECT_TRUE(Contains(lowest, "<x14:cfvo type=\"min\"/><x14:cfvo type=\"autoMax\"/>")) << lowest;
}

// A captured bar states a gradient or a colour only away from its default, so a setting changed from the default is
// one the captured element does not mention.
TEST(CfOverlay, ADataBarSettingChangedFromItsDefaultIsWrittenIntoTheCapturedBar) {
  std::vector<cf::ConditionalFormat> model = ModelWithIds({kIdA});
  cf::DataBarSpec& bar = *model[0].rules[0].data_bar;
  bar.fill = cf::Color{0x63, 0x8E, 0xC6, 0xFF};
  bar.negative_fill.reset();
  const std::string overlay = merge_x14_cf_entries("", model, default_excel_profile().host);
  ASSERT_TRUE(Contains(overlay, "<x14:dataBar")) << overlay;
  EXPECT_EQ(merge_x14_cf_entries(overlay, model, default_excel_profile().host), overlay);

  const cf::Color red{0xFF, 0x00, 0x00, 0xFF};
  const cf::DataBarSpec original = bar;
  const auto saved_with = [&](void (*edit)(cf::DataBarSpec&, const cf::Color&)) {
    bar = original;
    edit(bar, red);
    return merge_x14_cf_entries(overlay, model, default_excel_profile().host);
  };
  const std::string solid = saved_with([](cf::DataBarSpec& b, const cf::Color&) { b.gradient = false; });
  EXPECT_TRUE(Contains(solid, "gradient=\"0\"")) << solid;
  const std::string border = saved_with([](cf::DataBarSpec& b, const cf::Color& c) { b.border = c; });
  EXPECT_TRUE(Contains(border, "<x14:borderColor")) << border;
  const std::string negative = saved_with([](cf::DataBarSpec& b, const cf::Color& c) { b.negative_fill = c; });
  EXPECT_TRUE(Contains(negative, "<x14:negativeFillColor")) << negative;
  const std::string negative_border = saved_with([](cf::DataBarSpec& b, const cf::Color& c) {
    b.border = c;
    b.negative_border = c;
  });
  EXPECT_TRUE(Contains(negative_border, "<x14:negativeBorderColor")) << negative_border;
  const std::string axis = saved_with([](cf::DataBarSpec& b, const cf::Color& c) { b.axis_color = c; });
  EXPECT_TRUE(Contains(axis, "<x14:axisColor")) << axis;
}

/// One linked custom icon set over 3Arrows (id A): percent 0 / 33 / 67, flag icons.
std::string IconSetOverlay() {
  return "<extLst><ext uri=\"{78C0D931-6437-407d-A8EE-F0AAD7539E65}\" "
         "xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\">"
         "<x14:conditionalFormattings>"
         "<x14:conditionalFormatting xmlns:xm=\"http://schemas.microsoft.com/office/excel/2006/main\">"
         "<x14:cfRule type=\"iconSet\" priority=\"1\" id=\"" +
         std::string(kIdA) +
         "\"><x14:iconSet iconSet=\"3Arrows\" custom=\"1\">"
         "<x14:cfvo type=\"percent\"><xm:f>0</xm:f></x14:cfvo><x14:cfvo type=\"percent\"><xm:f>33</xm:f></x14:cfvo>"
         "<x14:cfvo type=\"percent\"><xm:f>67</xm:f></x14:cfvo><x14:cfIcon iconSet=\"3Flags\" iconId=\"0\"/>"
         "<x14:cfIcon iconSet=\"3Flags\" iconId=\"1\"/><x14:cfIcon iconSet=\"3Flags\" iconId=\"2\"/>"
         "</x14:iconSet></x14:cfRule><xm:sqref>A1:A10</xm:sqref></x14:conditionalFormatting>"
         "</x14:conditionalFormattings></ext></extLst>";
}

/// The model the reader builds from `IconSetOverlay()` and its legacy rule.
std::vector<cf::ConditionalFormat> IconSetModel() {
  cf::ConditionalFormat block{};
  block.sqref.push_back({{0, 0}, {9, 0}});
  cf::CFRule rule;
  rule.type = cf::RuleType::IconSet;
  rule.id = kIdA;
  rule.priority = 1;
  cf::IconSetSpec spec;
  spec.name = cf::IconSetName::Three_Arrows;
  spec.floor = cf::CfValueObject{cf::CfvoType::Percent, "0", true};
  spec.thresholds = {cf::CfValueObject{cf::CfvoType::Percent, "33", true},
                     cf::CfValueObject{cf::CfvoType::Percent, "67", true}};
  spec.custom_icons = {{"3Flags", 0}, {"3Flags", 1}, {"3Flags", 2}};
  rule.icon_set = std::move(spec);
  block.rules.push_back(std::move(rule));
  return {std::move(block)};
}

TEST(CfOverlay, AChangedIconSetThresholdIsRewrittenInTheCapturedSet) {
  const std::string overlay = IconSetOverlay();
  std::vector<cf::ConditionalFormat> model = IconSetModel();
  EXPECT_EQ(merge_x14_cf_entries(overlay, model, default_excel_profile().host), overlay);
  model[0].rules[0].icon_set->thresholds[0].value = "40";
  model[0].rules[0].icon_set->reverse = true;
  const std::string out = merge_x14_cf_entries(overlay, model, default_excel_profile().host);
  EXPECT_TRUE(Contains(out, "<xm:f>40</xm:f>")) << out;
  EXPECT_FALSE(Contains(out, "<xm:f>33</xm:f>")) << out;
  EXPECT_TRUE(Contains(out, "reverse=\"1\"")) << out;
  EXPECT_TRUE(Contains(out, "<x14:cfIcon iconSet=\"3Flags\" iconId=\"2\"/>")) << out;
}

TEST(CfOverlay, DeeplyClaimedRuleDoesNotRecurseOrDuplicate) {
  const std::string overlay =
      "<extLst><ext xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\">" +
      DeepXml(10000U, "<x14:cfRule id=\"" + std::string(kIdA) + "\"/>") + "</ext></extLst>";
  std::string merged;
  testing_support::RunOnSmallStack(
      [&] { merged = merge_x14_cf_entries(overlay, ModelWithIds({kIdA}), default_excel_profile().host); });
  EXPECT_EQ(merged, overlay);
}

TEST(CfOverlay, ClearAllEmptiesOverlay) {
  const std::string overlay = OverlayWithRules({kIdA, kIdB});
  EXPECT_TRUE(reconcile_x14_cf_overlay(overlay, {}).empty());
}

TEST(CfOverlay, MalformedOverlayFallsBackToFullDrop) {
  // Unbalanced element: pugixml rejects it, so the referenced ids are
  // unknowable and the conservative path must drop everything.
  const std::string malformed = "<extLst><ext><x14:conditionalFormattings>";
  EXPECT_TRUE(reconcile_x14_cf_overlay(malformed, ModelWithIds({kIdA})).empty());
}

TEST(CfOverlay, UnexpectedRootFallsBackToFullDrop) {
  EXPECT_TRUE(reconcile_x14_cf_overlay("<notExtLst/>", ModelWithIds({kIdA})).empty());
}

TEST(CfOverlay, ForeignExtensionSurvivesCfPruning) {
  const std::string overlay =
      "<extLst><ext uri=\"{78C0D931-6437-407d-A8EE-F0AAD7539E65}\" "
      "xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\">"
      "<x14:conditionalFormattings><x14:conditionalFormatting>"
      "<x14:cfRule type=\"dataBar\" id=\"" +
      std::string(kIdA) +
      "\"/><xm:sqref>A1</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext>"
      "<ext uri=\"{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}\" "
      "xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\">"
      "<x14:dataValidations count=\"1\"/></ext></extLst>";
  const std::string out = reconcile_x14_cf_overlay(overlay, {});
  EXPECT_FALSE(Contains(out, kIdA));
  EXPECT_FALSE(Contains(out, "x14:conditionalFormattings"));
  EXPECT_TRUE(Contains(out, "x14:dataValidations"));
}

TEST(CfOverlay, RuleWithoutIdIsKept) {
  const std::string overlay =
      "<extLst><ext uri=\"{78C0D931-6437-407d-A8EE-F0AAD7539E65}\">"
      "<x14:conditionalFormattings><x14:conditionalFormatting>"
      "<x14:cfRule type=\"dataBar\" id=\"" +
      std::string(kIdA) +
      "\"/><x14:cfRule type=\"iconSet\"/></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>";
  const std::string out = reconcile_x14_cf_overlay(overlay, {});
  EXPECT_FALSE(Contains(out, kIdA));
  EXPECT_TRUE(Contains(out, "<x14:cfRule type=\"iconSet\"/>"));
}

constexpr const char* kExcelId1 = "{00000000-000E-0000-0100-000001000000}";

/// Excel's Sheet2 extension from structural_ref_m10b: one cross-sheet
/// formula rule and a data-validation extension after it.
std::string ExcelCrossSheetOverlay() {
  return std::string(
             "<extLst><ext uri=\"{78C0D931-6437-407d-A8EE-F0AAD7539E65}\" "
             "xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\"><x14:conditionalFormattings>"
             "<x14:conditionalFormatting xmlns:xm=\"http://schemas.microsoft.com/office/excel/2006/main\">"
             "<x14:cfRule type=\"expression\" priority=\"1\" id=\"") +
         kExcelId1 +
         "\"><xm:f>Sheet1!$A$1&gt;0</xm:f><x14:dxf/></x14:cfRule><xm:sqref>C1:C3</xm:sqref>"
         "</x14:conditionalFormatting></x14:conditionalFormattings></ext>"
         "<ext uri=\"{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}\" "
         "xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\">"
         "<x14:dataValidations count=\"1\" xmlns:xm=\"http://schemas.microsoft.com/office/excel/2006/main\"/>"
         "</ext></extLst>";
}

TEST(CfOverlay, StripRemovesAdoptedRulesAndTheirEmptyContainers) {
  const std::string out = strip_x14_cf_rules(ExcelCrossSheetOverlay(), {0U});
  EXPECT_FALSE(Contains(out, kExcelId1)) << out;
  EXPECT_FALSE(Contains(out, "x14:conditionalFormattings")) << out;
  EXPECT_FALSE(Contains(out, "{78C0D931-6437-407d-A8EE-F0AAD7539E65}")) << out;
  EXPECT_TRUE(Contains(out, "x14:dataValidations")) << out;
}

TEST(CfOverlay, StripLeavesAnOverlayWithoutThePositionsByteIdentical) {
  const std::string overlay = ExcelCrossSheetOverlay();
  EXPECT_EQ(strip_x14_cf_rules(overlay, {1U}), overlay);
  EXPECT_EQ(strip_x14_cf_rules(overlay, {}), overlay);
}

TEST(CfOverlay, RuleIdsAreUpperCased) {
  const std::string out = upper_x14_cf_rule_ids(OverlayWithRules({"{0000000a-0000-0000-0000-00000000000b}", kIdA}));
  EXPECT_EQ(out, OverlayWithRules({"{0000000A-0000-0000-0000-00000000000B}", kIdA}));
}

TEST(CfOverlay, UpperCaseRuleIdsLeaveTheOverlayByteIdentical) {
  const std::string overlay = ExcelCrossSheetOverlay();
  EXPECT_EQ(upper_x14_cf_rule_ids(overlay), overlay);
  EXPECT_EQ(upper_x14_cf_rule_ids(""), "");
}

TEST(CfOverlay, StripRemovesOnlyTheGivenPositionsWhenAnIdRepeats) {
  const std::string out = strip_x14_cf_rules(OverlayWithRules({kIdA, kIdA, kIdB}), {1U});
  std::size_t count = 0;
  for (std::size_t at = out.find(kIdA); at != std::string::npos; at = out.find(kIdA, at + 1U)) {
    ++count;
  }
  EXPECT_EQ(count, 1U) << out;
  EXPECT_TRUE(Contains(out, kIdB)) << out;
}

TEST(CfOverlay, StripOfEveryRuleEmptiesACfOnlyOverlay) {
  EXPECT_TRUE(strip_x14_cf_rules(OverlayWithRules({kIdA, kIdB}), {0U, 1U}).empty());
}

TEST(CfOverlay, CrossSheetRuleJoinsTheOverlayAheadOfOtherExtensions) {
  // The captured CF extension was stripped on load; the rebuilt one goes
  // first, where Excel writes it.
  const std::string captured = strip_x14_cf_rules(ExcelCrossSheetOverlay(), {0U});
  cf::ConditionalFormat block{};
  block.sqref.push_back({{0, 2}, {2, 2}});
  cf::CFRule rule;
  rule.type = cf::RuleType::Expression;
  rule.priority = 1;
  rule.formula1 = "Sheet1!$A$1>0";
  rule.id = kExcelId1;
  block.rules.push_back(rule);
  const std::string merged = merge_x14_cf_entries(captured, {block}, default_excel_profile().host, nullptr,
                                                  CfSheetContext{"Sheet2", 1, nullptr});
  const std::size_t cf_ext = merged.find("{78C0D931-6437-407d-A8EE-F0AAD7539E65}");
  const std::size_t dv_ext = merged.find("{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}");
  ASSERT_NE(cf_ext, std::string::npos) << merged;
  ASSERT_NE(dv_ext, std::string::npos) << merged;
  EXPECT_LT(cf_ext, dv_ext) << merged;
  EXPECT_TRUE(Contains(merged, "<x14:cfRule type=\"expression\" priority=\"1\" id=\"" + std::string(kExcelId1) +
                                   "\"><xm:f>Sheet1!$A$1&gt;0</xm:f><x14:dxf/></x14:cfRule>"))
      << merged;
}

TEST(CfOverlay, TwoRulesSharingAnIdAreBothWritten) {
  std::vector<cf::ConditionalFormat> blocks;
  for (const std::uint32_t col : {2U, 3U}) {
    cf::ConditionalFormat block{};
    block.sqref.push_back({{0, col}, {2, col}});
    cf::CFRule rule;
    rule.type = cf::RuleType::Expression;
    rule.priority = static_cast<std::int32_t>(col);
    rule.formula1 = "Sheet1!$A$1>0";
    rule.id = kExcelId1;
    block.rules.push_back(rule);
    blocks.push_back(std::move(block));
  }
  const std::string merged =
      merge_x14_cf_entries("", blocks, default_excel_profile().host, nullptr, CfSheetContext{"Sheet2", 1, nullptr});
  const std::string entry = "id=\"" + std::string(kExcelId1) + "\"";
  const std::size_t first = merged.find(entry);
  ASSERT_NE(first, std::string::npos) << merged;
  EXPECT_NE(merged.find(entry, first + 1U), std::string::npos) << merged;
}

// A captured extension holding one `<x14:cfRule>` with `rule_attrs` at kExcelId1.
std::string CapturedRuleAtExcelId(const std::string& rule_attrs, const std::string& body) {
  return "<extLst><ext uri=\"{78C0D931-6437-407d-A8EE-F0AAD7539E65}\" "
         "xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\"><x14:conditionalFormattings>"
         "<x14:conditionalFormatting xmlns:xm=\"http://schemas.microsoft.com/office/excel/2006/main\"><x14:cfRule " +
         rule_attrs + " id=\"" + kExcelId1 + "\">" + body +
         "</x14:cfRule><xm:sqref>D1:D3</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext>"
         "</extLst>";
}

TEST(CfOverlay, AWholeRuleSharingAnIdWithACapturedRuleIsWrittenUnlessAPayloadHoldsIt) {
  cf::ConditionalFormat block{};
  block.sqref.push_back({{0, 2}, {2, 2}});
  cf::CFRule rule;
  rule.type = cf::RuleType::Expression;
  rule.priority = 1;
  rule.formula1 = "Sheet1!$A$1>0";
  rule.id = kExcelId1;
  block.rules.push_back(rule);
  const std::string whole = "<xm:f>Sheet1!$A$1&gt;0</xm:f>";
  // An icon set the model does not hold keeps the id beside the rebuilt rule.
  const std::string stars = CapturedRuleAtExcelId(
      "type=\"iconSet\" priority=\"2\"",
      "<x14:iconSet iconSet=\"3Moons\"><x14:cfvo type=\"percent\"><xm:f>0</xm:f></x14:cfvo>"
      "<x14:cfvo type=\"percent\"><xm:f>33</xm:f></x14:cfvo><x14:cfvo type=\"percent\"><xm:f>67</xm:f></x14:cfvo>"
      "</x14:iconSet>");
  std::string merged =
      merge_x14_cf_entries(stars, {block}, default_excel_profile().host, nullptr, CfSheetContext{"Sheet2", 1, nullptr});
  EXPECT_TRUE(Contains(merged, whole)) << merged;
  EXPECT_TRUE(Contains(merged, "3Moons")) << merged;
  // The payload of a legacy rule the model holds at that id still claims it.
  const std::string payload = CapturedRuleAtExcelId(
      "type=\"dataBar\"", "<x14:dataBar><x14:cfvo type=\"min\"/><x14:cfvo type=\"max\"/></x14:dataBar>");
  cf::ConditionalFormat legacy{};
  legacy.sqref.push_back({{0, 3}, {2, 3}});
  cf::CFRule bar_rule;
  bar_rule.type = cf::RuleType::DataBar;
  bar_rule.priority = 2;
  bar_rule.id = kExcelId1;
  bar_rule.data_bar = cf::DataBarSpec{};
  legacy.rules.push_back(bar_rule);
  merged = merge_x14_cf_entries(payload, {block, legacy}, default_excel_profile().host, nullptr,
                                CfSheetContext{"Sheet2", 1, nullptr});
  EXPECT_FALSE(Contains(merged, whole)) << merged;
}

TEST(CfOverlay, ALegacyDataBarNowNamingAnotherSheetReplacesItsPayloadWithTheWholeRule) {
  cf::ConditionalFormat block{};
  block.sqref.push_back({{0, 3}, {2, 3}});
  cf::CFRule rule;
  rule.type = cf::RuleType::DataBar;
  rule.priority = 1;
  rule.id = kExcelId1;
  cf::DataBarSpec bar;
  bar.min = {cf::CfvoType::Min, "", true};
  bar.max = {cf::CfvoType::Formula, "Sheet1!$A$1", true};
  rule.data_bar = bar;
  block.rules.push_back(rule);
  const std::string payload = CapturedRuleAtExcelId(
      "type=\"dataBar\"", "<x14:dataBar><x14:cfvo type=\"min\"/><x14:cfvo type=\"max\"/></x14:dataBar>");
  const std::string merged = merge_x14_cf_entries(payload, {block}, default_excel_profile().host, nullptr,
                                                  CfSheetContext{"Sheet2", 1, nullptr});
  EXPECT_TRUE(Contains(merged, "<x14:cfRule type=\"dataBar\" priority=\"1\" id=\"" + std::string(kExcelId1) + "\">"))
      << merged;
  EXPECT_TRUE(Contains(merged, "<xm:f>Sheet1!$A$1</xm:f>")) << merged;
  EXPECT_FALSE(Contains(merged, "<x14:cfRule type=\"dataBar\" id=")) << merged;
  const std::string entry = "id=\"" + std::string(kExcelId1) + "\"";
  EXPECT_EQ(merged.find(entry, merged.find(entry) + 1U), std::string::npos) << merged;
}

TEST(CfOverlay, ALegacyPayloadIdIsWrittenOnce) {
  std::vector<cf::ConditionalFormat> blocks;
  for (const std::uint32_t col : {2U, 3U}) {
    cf::ConditionalFormat block{};
    block.sqref.push_back({{0, col}, {2, col}});
    cf::CFRule rule;
    rule.type = cf::RuleType::DataBar;
    rule.priority = static_cast<std::int32_t>(col);
    rule.id = kExcelId1;
    cf::DataBarSpec bar;
    bar.min = {cf::CfvoType::Min, "", true};
    bar.max = {cf::CfvoType::Max, "", true};
    bar.gradient = false;
    rule.data_bar = bar;
    block.rules.push_back(rule);
    blocks.push_back(std::move(block));
  }
  const std::string merged =
      merge_x14_cf_entries("", blocks, default_excel_profile().host, nullptr, CfSheetContext{"Sheet2", 1, nullptr});
  const std::string entry = "id=\"" + std::string(kExcelId1) + "\"";
  const std::size_t first = merged.find(entry);
  ASSERT_NE(first, std::string::npos) << merged;
  EXPECT_EQ(merged.find(entry, first + 1U), std::string::npos) << merged;
}

TEST(CfOverlay, MintedIdAvoidsAnIdTheOverlayAlreadyHolds) {
  // A rule left in the extension holds Excel's id for priority 1; a new
  // cross-sheet rule at priority 1 must not take it.
  const std::string captured = ExcelCrossSheetOverlay();
  cf::ConditionalFormat block{};
  block.sqref.push_back({{0, 3}, {2, 3}});
  cf::CFRule rule;
  rule.type = cf::RuleType::Expression;
  rule.priority = 1;
  rule.formula1 = "Sheet3!$A$1>0";
  block.rules.push_back(rule);
  const std::string merged = merge_x14_cf_entries(captured, {block}, default_excel_profile().host, nullptr,
                                                  CfSheetContext{"Sheet2", 1, nullptr});
  EXPECT_TRUE(Contains(merged, "id=\"{00000000-000E-0000-0100-000002000000}\"><xm:f>Sheet3!$A$1&gt;0</xm:f>"))
      << merged;
}

}  // namespace
}  // namespace formulon::io
