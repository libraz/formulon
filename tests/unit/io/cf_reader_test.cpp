//
// Unit tests for the OOXML conditional-formatting reader.

#include "io/cf_reader.h"

#include <cstddef>
#include <cstring>
#include <optional>
#include <string>
#include <vector>

#include "cf/cf_types.h"
#include "gtest/gtest.h"
#include "pugixml.hpp"
#include "utils/error.h"
#include "utils/expected.h"

namespace formulon::io {
namespace {

pugi::xml_document Load(const char* xml) {
  pugi::xml_document doc;
  pugi::xml_parse_result rc = doc.load_string(xml);
  EXPECT_TRUE(rc) << rc.description();
  return doc;
}

TEST(CFReader, EmptyWorksheetReturnsNoBlocks) {
  pugi::xml_document doc = Load(R"(<worksheet><sheetData/></worksheet>)");
  auto cfs = read_conditional_formats(doc.child("worksheet"));
  ASSERT_TRUE(cfs);
  EXPECT_TRUE(cfs.value().empty());
}

TEST(CFReader, SingleCellIsRule) {
  pugi::xml_document doc = Load(R"(
    <worksheet>
      <conditionalFormatting sqref="A1:A10">
        <cfRule type="cellIs" priority="1" operator="greaterThan" dxfId="3" stopIfTrue="1">
          <formula>10</formula>
        </cfRule>
      </conditionalFormatting>
    </worksheet>)");

  auto cfs = read_conditional_formats(doc.child("worksheet"));
  ASSERT_TRUE(cfs);
  ASSERT_EQ(cfs.value().size(), 1u);
  const auto& cf = cfs.value()[0];

  ASSERT_EQ(cf.sqref.size(), 1u);
  EXPECT_EQ(cf.sqref[0].first.row, 0u);
  EXPECT_EQ(cf.sqref[0].first.col, 0u);
  EXPECT_EQ(cf.sqref[0].last.row, 9u);
  EXPECT_EQ(cf.sqref[0].last.col, 0u);
  EXPECT_FALSE(cf.pivot_scope);

  ASSERT_EQ(cf.rules.size(), 1u);
  const auto& r = cf.rules[0];
  EXPECT_EQ(r.type, cf::RuleType::CellIs);
  EXPECT_EQ(r.priority, 1);
  EXPECT_TRUE(r.stop_if_true);
  ASSERT_TRUE(r.dxf_id.has_value());
  EXPECT_EQ(r.dxf_id.value(), 3u);
  ASSERT_TRUE(r.op.has_value());
  EXPECT_EQ(r.op.value(), cf::CellIsOperator::GreaterThan);
  ASSERT_TRUE(r.formula1.has_value());
  EXPECT_EQ(r.formula1.value(), "10");
  EXPECT_FALSE(r.formula2.has_value());
}

TEST(CFReader, CellIsBetweenCarriesTwoFormulas) {
  pugi::xml_document doc = Load(R"(
    <worksheet>
      <conditionalFormatting sqref="B2:B5">
        <cfRule type="cellIs" priority="2" operator="between" dxfId="0">
          <formula>10</formula>
          <formula>20</formula>
        </cfRule>
      </conditionalFormatting>
    </worksheet>)");
  auto cfs = read_conditional_formats(doc.child("worksheet"));
  ASSERT_TRUE(cfs);
  ASSERT_EQ(cfs.value().size(), 1u);
  const auto& r = cfs.value()[0].rules[0];
  EXPECT_EQ(r.op.value(), cf::CellIsOperator::Between);
  ASSERT_TRUE(r.formula1.has_value());
  ASSERT_TRUE(r.formula2.has_value());
  EXPECT_EQ(r.formula1.value(), "10");
  EXPECT_EQ(r.formula2.value(), "20");
}

// Mac Excel 365 loses the leading space of a formula that does not state xml:space="preserve".
TEST(CFReader, LeadingSpaceNeedsXmlSpace) {
  pugi::xml_document doc = Load(R"(
    <worksheet>
      <conditionalFormatting sqref="A1:A3">
        <cfRule type="cellIs" priority="1" operator="between" dxfId="0">
          <formula> SUM(A1,1)</formula>
          <formula xml:space="preserve"> SUM(A1,1)</formula>
        </cfRule>
      </conditionalFormatting>
    </worksheet>)");
  auto cfs = read_conditional_formats(doc.child("worksheet"));
  ASSERT_TRUE(cfs);
  ASSERT_EQ(cfs.value().size(), 1u);
  const auto& r = cfs.value()[0].rules[0];
  EXPECT_EQ(r.formula1.value(), "SUM(A1,1)");
  EXPECT_EQ(r.formula2.value(), " SUM(A1,1)");
}

// Mac Excel 365 reads an empty formula as an absent one and saves it back absent.
TEST(CFReader, EmptyFormulaReadsAsAbsent) {
  pugi::xml_document doc = Load(R"(
    <worksheet>
      <conditionalFormatting sqref="A1:B5">
        <cfRule type="expression" priority="1" dxfId="0"><formula></formula></cfRule>
        <cfRule type="cellIs" priority="2" operator="between" dxfId="0"><formula>2</formula><formula/></cfRule>
        <cfRule type="containsText" priority="3" operator="containsText" text="a" dxfId="0"><formula/></cfRule>
      </conditionalFormatting>
    </worksheet>)");
  auto cfs = read_conditional_formats(doc.child("worksheet"));
  ASSERT_TRUE(cfs);
  ASSERT_EQ(cfs.value().size(), 1u);
  const auto& rules = cfs.value()[0].rules;
  ASSERT_EQ(rules.size(), 3u);
  EXPECT_FALSE(rules[0].formula1.has_value());
  ASSERT_TRUE(rules[1].formula1.has_value());
  EXPECT_EQ(rules[1].formula1.value(), "2");
  EXPECT_FALSE(rules[1].formula2.has_value());
  EXPECT_FALSE(rules[2].formula1.has_value());
  EXPECT_EQ(rules[2].text.value(), "a");
}

// Mac Excel 365 reads an empty first formula before a second one as that one alone, in the first slot.
TEST(CFReader, EmptyFirstFormulaLeavesTheSecondFirst) {
  pugi::xml_document doc = Load(R"(
    <worksheet>
      <conditionalFormatting sqref="A1:A6">
        <cfRule type="cellIs" priority="1" operator="between" dxfId="0"><formula/><formula>4</formula></cfRule>
      </conditionalFormatting>
    </worksheet>)");
  auto cfs = read_conditional_formats(doc.child("worksheet"));
  ASSERT_TRUE(cfs);
  const cf::CFRule& rule = cfs.value().at(0).rules.at(0);
  ASSERT_TRUE(rule.formula1.has_value());
  EXPECT_EQ(rule.formula1.value(), "4");
  EXPECT_FALSE(rule.formula2.has_value());
}

// One x14-only rule of `type` (with `extra` attributes) over A1:A3 holding `formulas` as its `<xm:f>` children.
std::string X14OnlyRule(const char* type, const char* extra, const char* formulas) {
  return std::string(R"(<worksheet><extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" )"
                     R"(xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">)"
                     R"(<x14:conditionalFormattings>)"
                     R"(<x14:conditionalFormatting xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">)"
                     R"(<x14:cfRule type=")") +
         type + R"(" priority="1" )" + extra + R"( id="{6A1C3E50-0B2D-4E7F-9A01-000000000001}">)" + formulas +
         R"(</x14:cfRule><xm:sqref>A1:A3</xm:sqref></x14:conditionalFormatting>)"
         R"(</x14:conditionalFormattings></ext></extLst></worksheet>)";
}

// Mac Excel 365 reads an empty x14 `<xm:f/>` as absent, as it reads an empty legacy `<formula/>`.
TEST(CFReader, EmptyX14FormulaReadsAsAbsent) {
  struct Case {
    const char* type;
    const char* extra;
    const char* formulas;
    const char* formula1;
    const char* formula2;
  };
  for (const Case& c : {Case{"expression", "", "<xm:f/>", nullptr, nullptr},
                        Case{"cellIs", R"(operator="greaterThan")", "<xm:f></xm:f>", nullptr, nullptr},
                        Case{"cellIs", R"(operator="between")", "<xm:f>1</xm:f><xm:f/>", "1", nullptr},
                        Case{"cellIs", R"(operator="between")", "<xm:f/><xm:f>4</xm:f>", "4", nullptr}}) {
    const std::string xml = X14OnlyRule(c.type, c.extra, c.formulas);
    pugi::xml_document doc = Load(xml.c_str());
    auto cfs = read_conditional_formats(doc.child("worksheet"));
    ASSERT_TRUE(cfs) << c.formulas;
    ASSERT_EQ(cfs.value().size(), 1U) << c.formulas;
    const cf::CFRule& rule = cfs.value()[0].rules.at(0);
    EXPECT_EQ(rule.formula1.has_value(), c.formula1 != nullptr) << c.formulas;
    if (c.formula1 != nullptr && rule.formula1.has_value()) {
      EXPECT_EQ(*rule.formula1, c.formula1) << c.formulas;
    }
    EXPECT_EQ(rule.formula2.has_value(), c.formula2 != nullptr) << c.formulas;
  }
}

TEST(CFReader, ExpressionRuleStripsLeadingEquals) {
  pugi::xml_document doc = Load(R"(
    <worksheet>
      <conditionalFormatting sqref="A1">
        <cfRule type="expression" priority="1" dxfId="0">
          <formula>=A1&gt;100</formula>
        </cfRule>
      </conditionalFormatting>
    </worksheet>)");
  auto cfs = read_conditional_formats(doc.child("worksheet"));
  ASSERT_TRUE(cfs);
  const auto& r = cfs.value()[0].rules[0];
  EXPECT_EQ(r.type, cf::RuleType::Expression);
  ASSERT_TRUE(r.formula1.has_value());
  EXPECT_EQ(r.formula1.value(), "A1>100");
}

// `_x0001_` is the OOXML notation for a control character XML 1.0 cannot
// carry literally (cf_writer.cpp's AppendXmlEscaped emits it for such a
// byte inside formula text); the reader must decode it back, matching
// every other element-text slot.
TEST(CFReader, FormulaDecodesTheOoxmlControlCharacterEscape) {
  pugi::xml_document doc = Load(R"(
    <worksheet>
      <conditionalFormatting sqref="A1">
        <cfRule type="expression" priority="1" dxfId="0">
          <formula>=A1&amp;"x_x0001_y"</formula>
        </cfRule>
      </conditionalFormatting>
    </worksheet>)");
  auto cfs = read_conditional_formats(doc.child("worksheet"));
  ASSERT_TRUE(cfs);
  const auto& r = cfs.value()[0].rules[0];
  ASSERT_TRUE(r.formula1.has_value());
  EXPECT_EQ(r.formula1.value(), std::string("A1&\"x\x01"
                                            "y\"",
                                            8));
}

TEST(CFReader, MultipleRangesInSqref) {
  pugi::xml_document doc = Load(R"(
    <worksheet>
      <conditionalFormatting sqref="A1:A10 D5:D15 G1">
        <cfRule type="expression" priority="1" dxfId="0"/>
      </conditionalFormatting>
    </worksheet>)");
  auto cfs = read_conditional_formats(doc.child("worksheet"));
  ASSERT_TRUE(cfs);
  const auto& cf = cfs.value()[0];
  ASSERT_EQ(cf.sqref.size(), 3u);
  EXPECT_EQ(cf.sqref[0].first.row, 0u);
  EXPECT_EQ(cf.sqref[0].last.row, 9u);
  EXPECT_EQ(cf.sqref[1].first.row, 4u);
  EXPECT_EQ(cf.sqref[1].first.col, 3u);
  EXPECT_EQ(cf.sqref[2].first.row, 0u);
  EXPECT_EQ(cf.sqref[2].first.col, 6u);
  EXPECT_EQ(cf.sqref[2].first, cf.sqref[2].last);  // Single-cell.
}

TEST(CFReader, FullColumnSqrefAccepted) {
  // A whole-column sqref must not drop the CF block; it is stored at full
  // row extent and classifies as a whole column.
  pugi::xml_document doc = Load(R"(
    <worksheet>
      <conditionalFormatting sqref="A:A">
        <cfRule type="expression" priority="1" dxfId="0"/>
      </conditionalFormatting>
    </worksheet>)");
  auto cfs = read_conditional_formats(doc.child("worksheet"));
  ASSERT_TRUE(cfs);
  ASSERT_EQ(cfs.value().size(), 1u);
  const auto& cf = cfs.value()[0];
  ASSERT_EQ(cf.sqref.size(), 1u);
  EXPECT_TRUE(cf.sqref[0].is_full_col());
  EXPECT_EQ(cf.sqref[0].first.col, 0u);
  EXPECT_EQ(cf.sqref[0].last.col, 0u);
  EXPECT_EQ(cf.sqref[0].first.row, 0u);
  EXPECT_EQ(cf.sqref[0].last.row, cf::kCfMaxRows - 1U);
}

TEST(CFReader, MultiColumnFullSqrefAccepted) {
  pugi::xml_document doc = Load(R"(
    <worksheet>
      <conditionalFormatting sqref="A:C">
        <cfRule type="expression" priority="1" dxfId="0"/>
      </conditionalFormatting>
    </worksheet>)");
  auto cfs = read_conditional_formats(doc.child("worksheet"));
  ASSERT_TRUE(cfs);
  const auto& cf = cfs.value()[0];
  ASSERT_EQ(cf.sqref.size(), 1u);
  EXPECT_TRUE(cf.sqref[0].is_full_col());
  EXPECT_EQ(cf.sqref[0].first.col, 0u);
  EXPECT_EQ(cf.sqref[0].last.col, 2u);
}

TEST(CFReader, FullRowSqrefAccepted) {
  pugi::xml_document doc = Load(R"(
    <worksheet>
      <conditionalFormatting sqref="2:2">
        <cfRule type="expression" priority="1" dxfId="0"/>
      </conditionalFormatting>
    </worksheet>)");
  auto cfs = read_conditional_formats(doc.child("worksheet"));
  ASSERT_TRUE(cfs);
  const auto& cf = cfs.value()[0];
  ASSERT_EQ(cf.sqref.size(), 1u);
  EXPECT_TRUE(cf.sqref[0].is_full_row());
  EXPECT_EQ(cf.sqref[0].first.row, 1u);
  EXPECT_EQ(cf.sqref[0].last.row, 1u);
  EXPECT_EQ(cf.sqref[0].first.col, 0u);
  EXPECT_EQ(cf.sqref[0].last.col, cf::kCfMaxCols - 1U);
}

TEST(CFReader, ColorScaleThreeStop) {
  pugi::xml_document doc = Load(R"(
    <worksheet>
      <conditionalFormatting sqref="A1:A10">
        <cfRule type="colorScale" priority="1">
          <colorScale>
            <cfvo type="min"/>
            <cfvo type="percentile" val="50"/>
            <cfvo type="max"/>
            <color rgb="FFFF0000"/>
            <color rgb="FFFFFF00"/>
            <color rgb="FF00FF00"/>
          </colorScale>
        </cfRule>
      </conditionalFormatting>
    </worksheet>)");
  auto cfs = read_conditional_formats(doc.child("worksheet"));
  ASSERT_TRUE(cfs);
  const auto& r = cfs.value()[0].rules[0];
  EXPECT_EQ(r.type, cf::RuleType::ColorScale);
  ASSERT_TRUE(r.color_scale.has_value());
  EXPECT_EQ(r.color_scale->thresholds.size(), 3u);
  EXPECT_EQ(r.color_scale->colors.size(), 3u);
  EXPECT_EQ(r.color_scale->thresholds[0].type, cf::CfvoType::Min);
  EXPECT_EQ(r.color_scale->thresholds[1].type, cf::CfvoType::Percentile);
  EXPECT_EQ(r.color_scale->thresholds[1].value, "50");
  EXPECT_EQ(r.color_scale->colors[0], cf::Color({255, 0, 0, 255}));
  EXPECT_EQ(r.color_scale->colors[1], cf::Color({255, 255, 0, 255}));
  EXPECT_EQ(r.color_scale->colors[2], cf::Color({0, 255, 0, 255}));
}

TEST(CFReader, DataBarBasic) {
  pugi::xml_document doc = Load(R"(
    <worksheet>
      <conditionalFormatting sqref="C1:C10">
        <cfRule type="dataBar" priority="1">
          <dataBar minLength="0" maxLength="100" showValue="0">
            <cfvo type="min"/>
            <cfvo type="max"/>
            <color rgb="FF638EC6"/>
          </dataBar>
        </cfRule>
      </conditionalFormatting>
    </worksheet>)");
  auto cfs = read_conditional_formats(doc.child("worksheet"));
  ASSERT_TRUE(cfs);
  const auto& r = cfs.value()[0].rules[0];
  EXPECT_EQ(r.type, cf::RuleType::DataBar);
  ASSERT_TRUE(r.data_bar.has_value());
  EXPECT_EQ(r.data_bar->min.type, cf::CfvoType::Min);
  EXPECT_EQ(r.data_bar->max.type, cf::CfvoType::Max);
  EXPECT_EQ(r.data_bar->fill, cf::Color({0x63, 0x8E, 0xC6, 255}));
  EXPECT_EQ(r.data_bar->min_length_pct, 0u);
  EXPECT_EQ(r.data_bar->max_length_pct, 100u);
  EXPECT_FALSE(r.data_bar->show_value);
}

TEST(CFReader, DataBarX14OverlayAppliesNegativeAxisAndGradient) {
  // Excel 2010+ always writes the legacy `<dataBar>` for backward
  // compatibility alongside the richer `<x14:dataBar>` extension, which
  // is the only place negative fill / axis colour+position / solid fill
  // can be expressed.
  //
  // The link between the two is a nested
  // `<extLst><ext uri="{B025F937-...}"><x14:id>` inside the legacy
  // `<cfRule>` -- NOT an `id` attribute on the `<cfRule>`. The input
  // below is the exact shape Excel 365 wrote when asked to re-save this
  // rule, so the assertions run the path real files take.
  pugi::xml_document doc = Load(R"(
    <worksheet>
      <conditionalFormatting sqref="C1:C10">
        <cfRule type="dataBar" priority="1">
          <dataBar>
            <cfvo type="min"/>
            <cfvo type="max"/>
            <color rgb="FF638EC6"/>
          </dataBar>
          <extLst>
            <ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}">
              <x14:id>{DA7ABA51-AAAA-BBBB-0001-000000000001}</x14:id>
            </ext>
          </extLst>
        </cfRule>
      </conditionalFormatting>
      <extLst>
        <ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}">
          <x14:conditionalFormattings>
            <x14:conditionalFormatting>
              <x14:cfRule type="dataBar" id="{DA7ABA51-AAAA-BBBB-0001-000000000001}">
                <x14:dataBar minLength="0" maxLength="100" gradient="0" axisPosition="middle" border="1"
                    negativeBarBorderColorSameAsPositive="0">
                  <x14:cfvo type="autoMin"/>
                  <x14:cfvo type="autoMax"/>
                  <x14:borderColor rgb="FF000000"/>
                  <x14:negativeFillColor rgb="FFFF0000"/>
                  <x14:negativeBorderColor rgb="FFAA0000"/>
                  <x14:axisColor rgb="FF808080"/>
                </x14:dataBar>
              </x14:cfRule>
            </x14:conditionalFormatting>
          </x14:conditionalFormattings>
        </ext>
      </extLst>
    </worksheet>)");
  auto cfs = read_conditional_formats(doc.child("worksheet"));
  ASSERT_TRUE(cfs);
  const auto& r = cfs.value()[0].rules[0];
  ASSERT_TRUE(r.data_bar.has_value());
  // The legacy positive fill is untouched by the overlay.
  EXPECT_EQ(r.data_bar->fill, cf::Color({0x63, 0x8E, 0xC6, 255}));
  EXPECT_EQ(r.data_bar->negative_fill, cf::Color({0xFF, 0x00, 0x00, 255}));
  ASSERT_TRUE(r.data_bar->negative_border.has_value());
  EXPECT_EQ(*r.data_bar->negative_border, cf::Color({0xAA, 0x00, 0x00, 255}));
  EXPECT_EQ(r.data_bar->axis_color, cf::Color({0x80, 0x80, 0x80, 255}));
  EXPECT_EQ(r.data_bar->axis_position, cf::DataBarAxisPosition::Middle);
  EXPECT_FALSE(r.data_bar->gradient);
  ASSERT_TRUE(r.data_bar->border.has_value());
  EXPECT_EQ(*r.data_bar->border, cf::Color({0x00, 0x00, 0x00, 255}));
  // The legacy element carries no minLength/maxLength here -- exactly as
  // Excel writes it -- so the pre-2010 defaults 10/90 would apply. The
  // extension restates 0/100 and Excel draws 0/100, so the overlay wins.
  EXPECT_EQ(r.data_bar->min_length_pct, 0);
  EXPECT_EQ(r.data_bar->max_length_pct, 100);
  // The legacy min / max stand in for the automatic bounds only the extension states.
  EXPECT_EQ(r.data_bar->min.type, cf::CfvoType::AutoMin);
  EXPECT_EQ(r.data_bar->max.type, cf::CfvoType::AutoMax);
}

TEST(CFReader, DataBarX14OverlayKeepsLegacyBoundsItStatesTheSame) {
  pugi::xml_document doc = Load(R"(
    <worksheet>
      <conditionalFormatting sqref="C1:C10">
        <cfRule type="dataBar" priority="1">
          <dataBar>
            <cfvo type="num" val="5"/>
            <cfvo type="max"/>
            <color rgb="FF638EC6"/>
          </dataBar>
          <extLst>
            <ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}">
              <x14:id>{DA7ABA51-AAAA-BBBB-0001-000000000002}</x14:id>
            </ext>
          </extLst>
        </cfRule>
      </conditionalFormatting>
      <extLst>
        <ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}">
          <x14:conditionalFormattings>
            <x14:conditionalFormatting>
              <x14:cfRule type="dataBar" id="{DA7ABA51-AAAA-BBBB-0001-000000000002}">
                <x14:dataBar>
                  <x14:cfvo type="num"><xm:f>5</xm:f></x14:cfvo>
                  <x14:cfvo type="max"/>
                </x14:dataBar>
              </x14:cfRule>
            </x14:conditionalFormatting>
          </x14:conditionalFormattings>
        </ext>
      </extLst>
    </worksheet>)");
  auto cfs = read_conditional_formats(doc.child("worksheet"));
  ASSERT_TRUE(cfs);
  const auto& r = cfs.value()[0].rules[0];
  ASSERT_TRUE(r.data_bar.has_value());
  EXPECT_EQ(r.data_bar->min.type, cf::CfvoType::Number);
  EXPECT_EQ(r.data_bar->min.value, "5");
  EXPECT_EQ(r.data_bar->max.type, cf::CfvoType::Max);
}

TEST(CFReader, X14RuleIdDecodesOoxmlTextEscapesBeforeOverlayLookup) {
  pugi::xml_document doc = Load(R"(
    <worksheet>
      <conditionalFormatting sqref="A1">
        <cfRule type="dataBar" priority="1">
          <dataBar>
            <cfvo type="min"/>
            <cfvo type="max"/>
            <color rgb="FF638EC6"/>
          </dataBar>
          <extLst><ext><x14:id>_x005F_x0041_</x14:id></ext></extLst>
        </cfRule>
      </conditionalFormatting>
      <extLst>
        <ext>
          <x14:conditionalFormattings>
            <x14:conditionalFormatting>
              <x14:cfRule type="dataBar" id="_x0041_">
                <x14:dataBar><x14:negativeFillColor rgb="FFFF0000"/></x14:dataBar>
              </x14:cfRule>
            </x14:conditionalFormatting>
          </x14:conditionalFormattings>
        </ext>
      </extLst>
    </worksheet>)");

  auto cfs = read_conditional_formats(doc.child("worksheet"));
  ASSERT_TRUE(cfs);
  ASSERT_EQ(cfs.value().size(), 1U);
  ASSERT_EQ(cfs.value()[0].rules.size(), 1U);
  const cf::CFRule& rule = cfs.value()[0].rules[0];
  EXPECT_EQ(rule.id, "_X0041_");
  ASSERT_TRUE(rule.data_bar.has_value());
  EXPECT_EQ(rule.data_bar->negative_fill, cf::Color({0xFF, 0x00, 0x00, 255}));
}

// The `id` attribute on the legacy `<cfRule>` is accepted as a lenient
// fallback for hand-written files. Excel neither writes it nor keeps it
// (re-saving strips the attribute and drops the orphaned overlay), so
// this is a compatibility path, not the one real input takes -- which is
// why the test above deliberately uses the nested form instead.
TEST(CFReader, DataBarX14OverlayWithoutAxisAttributeIsAutomatic) {
  // The legacy element alone means no axis; an x14 counterpart that omits
  // `axisPosition` states the schema default instead.
  pugi::xml_document doc = Load(R"(
    <worksheet>
      <conditionalFormatting sqref="C1:C10">
        <cfRule type="dataBar" priority="1">
          <dataBar>
            <cfvo type="min"/>
            <cfvo type="max"/>
            <color rgb="FF638EC6"/>
          </dataBar>
          <extLst>
            <ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}"><x14:id>{DA7ABA51-AAAA-BBBB-0001-00000000000A}</x14:id></ext>
          </extLst>
        </cfRule>
      </conditionalFormatting>
      <extLst>
        <ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}">
          <x14:conditionalFormattings>
            <x14:conditionalFormatting>
              <x14:cfRule type="dataBar" id="{DA7ABA51-AAAA-BBBB-0001-00000000000A}">
                <x14:dataBar minLength="0" maxLength="100">
                  <x14:cfvo type="autoMin"/>
                  <x14:cfvo type="autoMax"/>
                </x14:dataBar>
              </x14:cfRule>
            </x14:conditionalFormatting>
          </x14:conditionalFormattings>
        </ext>
      </extLst>
    </worksheet>)");
  auto cfs = read_conditional_formats(doc.child("worksheet"));
  ASSERT_TRUE(cfs);
  const auto& r = cfs.value()[0].rules[0];
  ASSERT_TRUE(r.data_bar.has_value());
  EXPECT_EQ(r.data_bar->axis_position, cf::DataBarAxisPosition::Automatic);
}

TEST(CFReader, DataBarX14OverlayAcceptsLegacyIdAttributeAsFallback) {
  pugi::xml_document doc = Load(R"(
    <worksheet>
      <conditionalFormatting sqref="C1:C10">
        <cfRule type="dataBar" priority="1" id="{DA7ABA51-AAAA-BBBB-0001-000000000009}">
          <dataBar minLength="0" maxLength="100">
            <cfvo type="min"/>
            <cfvo type="max"/>
            <color rgb="FF638EC6"/>
          </dataBar>
        </cfRule>
      </conditionalFormatting>
      <extLst>
        <ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}">
          <x14:conditionalFormattings>
            <x14:conditionalFormatting>
              <x14:cfRule type="dataBar" id="{DA7ABA51-AAAA-BBBB-0001-000000000009}">
                <x14:dataBar axisPosition="none">
                  <x14:cfvo type="autoMin"/>
                  <x14:cfvo type="autoMax"/>
                  <x14:negativeFillColor rgb="FF00FF00"/>
                </x14:dataBar>
              </x14:cfRule>
            </x14:conditionalFormatting>
          </x14:conditionalFormattings>
        </ext>
      </extLst>
    </worksheet>)");
  auto cfs = read_conditional_formats(doc.child("worksheet"));
  ASSERT_TRUE(cfs);
  const auto& r = cfs.value()[0].rules[0];
  ASSERT_TRUE(r.data_bar.has_value());
  EXPECT_EQ(r.data_bar->axis_position, cf::DataBarAxisPosition::None);
  EXPECT_EQ(r.data_bar->negative_fill, cf::Color({0x00, 0xFF, 0x00, 255}));
}

// The nested form wins when a file carries both spellings and they
// disagree. Excel only ever emits the nested one, so a conflicting
// attribute is stale data from another producer.
TEST(CFReader, DataBarX14OverlayPrefersNestedIdOverLegacyAttribute) {
  pugi::xml_document doc = Load(R"(
    <worksheet>
      <conditionalFormatting sqref="C1:C10">
        <cfRule type="dataBar" priority="1" id="{DA7ABA51-AAAA-BBBB-0001-00000000000A}">
          <dataBar>
            <cfvo type="min"/>
            <cfvo type="max"/>
            <color rgb="FF638EC6"/>
          </dataBar>
          <extLst>
            <ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}">
              <x14:id>{DA7ABA51-AAAA-BBBB-0001-00000000000B}</x14:id>
            </ext>
          </extLst>
        </cfRule>
      </conditionalFormatting>
      <extLst>
        <ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}">
          <x14:conditionalFormattings>
            <x14:conditionalFormatting>
              <x14:cfRule type="dataBar" id="{DA7ABA51-AAAA-BBBB-0001-00000000000A}">
                <x14:dataBar><x14:negativeFillColor rgb="FFFF0000"/></x14:dataBar>
              </x14:cfRule>
              <x14:cfRule type="dataBar" id="{DA7ABA51-AAAA-BBBB-0001-00000000000B}">
                <x14:dataBar><x14:negativeFillColor rgb="FF0000FF"/></x14:dataBar>
              </x14:cfRule>
            </x14:conditionalFormatting>
          </x14:conditionalFormattings>
        </ext>
      </extLst>
    </worksheet>)");
  auto cfs = read_conditional_formats(doc.child("worksheet"));
  ASSERT_TRUE(cfs);
  const auto& r = cfs.value()[0].rules[0];
  ASSERT_TRUE(r.data_bar.has_value());
  EXPECT_EQ(r.data_bar->negative_fill, cf::Color({0x00, 0x00, 0xFF, 255}))
      << "the legacy attribute won over the nested id";
}

TEST(CFReader, DataBarX14OverlayNegativeSameAsPositiveOverridesExplicitColor) {
  pugi::xml_document doc = Load(R"(
    <worksheet>
      <conditionalFormatting sqref="C1:C10">
        <cfRule type="dataBar" priority="1" id="{DA7ABA51-AAAA-BBBB-0001-000000000002}">
          <dataBar minLength="0" maxLength="100">
            <cfvo type="min"/>
            <cfvo type="max"/>
            <color rgb="FF00B050"/>
          </dataBar>
        </cfRule>
      </conditionalFormatting>
      <extLst>
        <ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}">
          <x14:conditionalFormattings>
            <x14:conditionalFormatting>
              <x14:cfRule type="dataBar" id="{DA7ABA51-AAAA-BBBB-0001-000000000002}">
                <x14:dataBar minLength="0" maxLength="100" negativeBarColorSameAsPositive="1">
                  <x14:cfvo type="autoMin"/>
                  <x14:cfvo type="autoMax"/>
                  <x14:negativeFillColor rgb="FFFF0000"/>
                </x14:dataBar>
              </x14:cfRule>
            </x14:conditionalFormatting>
          </x14:conditionalFormattings>
        </ext>
      </extLst>
    </worksheet>)");
  auto cfs = read_conditional_formats(doc.child("worksheet"));
  ASSERT_TRUE(cfs);
  const auto& r = cfs.value()[0].rules[0];
  ASSERT_TRUE(r.data_bar.has_value());
  // The flag leaves no negative fill to state.
  EXPECT_FALSE(r.data_bar->negative_fill.has_value());
}

// Excel gives the colours out in file order to the slots the flags open, and fills the rest with the automatic colour.
TEST(CFReader, ADataBarsColoursFillTheSlotsItsFlagsOpen) {
  cf::Color automatic{};
  automatic.spec.kind = ColorSpec::Kind::kAuto;
  const cf::Color green{0x00, 0xB0, 0x50, 255};
  const cf::Color red{0xFF, 0x00, 0x00, 255};
  const cf::Color black{0x00, 0x00, 0x00, 255};
  const std::string flag = " negativeBarColorSameAsPositive=\"1\"";
  const std::string own_border = " border=\"1\" negativeBarBorderColorSameAsPositive=\"0\"";
  const auto color = [](const char* name, const char* rgb) {
    return "<x14:" + std::string(name) + " rgb=\"" + rgb + "\"/>";
  };
  const std::string negative = color("negativeFillColor", "FF00B050");
  const std::string axis = color("axisColor", "FFFF0000");
  const std::string border = color("borderColor", "FF00B050");
  struct Case {
    const char* what;
    std::string attributes;
    std::string colors;
    std::optional<cf::Color> negative_fill;
    std::optional<cf::Color> negative_border;
    cf::Color axis;
  };
  const Case cases[] = {
      {"both stated", "", negative + axis, green, std::nullopt, red},
      {"no axis colour", "", negative, green, std::nullopt, automatic},
      {"no negative colour", "", axis, red, std::nullopt, automatic},
      {"no colour", "", "", automatic, std::nullopt, automatic},
      {"the flag and a negative colour", flag, negative + axis, std::nullopt, std::nullopt, green},
      {"an axis position of none", flag + " axisPosition=\"none\"", "", std::nullopt, std::nullopt, black},
      {"a negative border colour", flag + own_border, border + color("negativeBorderColor", "FF00B050") + axis,
       std::nullopt, green, red},
      {"no negative border colour", flag + own_border, border + axis, std::nullopt, red, automatic},
  };
  for (const Case& c : cases) {
    SCOPED_TRACE(c.what);
    const std::string xml =
        std::string(R"(<worksheet><conditionalFormatting sqref="A1:A5"><cfRule type="dataBar" priority="1"><dataBar>)"
                    R"(<cfvo type="min"/><cfvo type="max"/><color rgb="FF638EC6"/></dataBar><extLst>)"
                    R"(<ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}">)"
                    R"(<x14:id>{DA7ABA51-AAAA-BBBB-0001-000000000005}</x14:id></ext></extLst></cfRule>)"
                    R"(</conditionalFormatting><extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}">)"
                    R"(<x14:conditionalFormattings><x14:conditionalFormatting>)"
                    R"(<x14:cfRule type="dataBar" id="{DA7ABA51-AAAA-BBBB-0001-000000000005}"><x14:dataBar)") +
        c.attributes + R"(><x14:cfvo type="autoMin"/><x14:cfvo type="autoMax"/>)" + c.colors +
        "</x14:dataBar></x14:cfRule></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>"
        "</worksheet>";
    pugi::xml_document doc = Load(xml.c_str());
    auto cfs = read_conditional_formats(doc.child("worksheet"));
    ASSERT_TRUE(cfs);
    const cf::DataBarSpec& bar = *cfs.value()[0].rules[0].data_bar;
    EXPECT_EQ(bar.fill, cf::Color({0x63, 0x8E, 0xC6, 255}));
    EXPECT_EQ(bar.negative_fill, c.negative_fill);
    EXPECT_EQ(bar.negative_border, c.negative_border);
    EXPECT_EQ(bar.axis_color, c.axis);
  }
}

TEST(CFReader, DataBarWithoutX14OverlayKeepsLegacyDefaults) {
  // A pre-2010 (or overlay-less) `<dataBar>` renders the way Excel 2007
  // drew it: one fill colour and no axis.
  pugi::xml_document doc = Load(R"(
    <worksheet>
      <conditionalFormatting sqref="C1:C10">
        <cfRule type="dataBar" priority="1" id="{DA7ABA51-AAAA-BBBB-0001-000000000003}">
          <dataBar minLength="0" maxLength="100">
            <cfvo type="min"/>
            <cfvo type="max"/>
            <color rgb="FF638EC6"/>
          </dataBar>
        </cfRule>
      </conditionalFormatting>
    </worksheet>)");
  auto cfs = read_conditional_formats(doc.child("worksheet"));
  ASSERT_TRUE(cfs);
  const auto& r = cfs.value()[0].rules[0];
  ASSERT_TRUE(r.data_bar.has_value());
  EXPECT_FALSE(r.data_bar->negative_fill.has_value());
  EXPECT_EQ(r.data_bar->axis_position, cf::DataBarAxisPosition::None);
  EXPECT_TRUE(r.data_bar->gradient);
}

TEST(CFReader, IconSetWithReverseAndPercent) {
  // A 3-icon set carries 3 `<cfvo>` elements in the XML: the floor of the
  // lowest bucket (`IconSetSpec::floor`) and 2 boundaries.
  pugi::xml_document doc = Load(R"(
    <worksheet>
      <conditionalFormatting sqref="D1:D10">
        <cfRule type="iconSet" priority="1">
          <iconSet iconSet="3TrafficLights2" reverse="1" percent="0">
            <cfvo type="num" val="0" gte="1"/>
            <cfvo type="num" val="50" gte="1"/>
            <cfvo type="num" val="100" gte="0"/>
          </iconSet>
        </cfRule>
      </conditionalFormatting>
    </worksheet>)");
  auto cfs = read_conditional_formats(doc.child("worksheet"));
  ASSERT_TRUE(cfs);
  const auto& r = cfs.value()[0].rules[0];
  EXPECT_EQ(r.type, cf::RuleType::IconSet);
  ASSERT_TRUE(r.icon_set.has_value());
  EXPECT_EQ(r.icon_set->name, cf::IconSetName::Three_TrafficLights2);
  EXPECT_TRUE(r.icon_set->reverse);
  EXPECT_FALSE(r.icon_set->percent);
  EXPECT_EQ(r.icon_set->floor.type, cf::CfvoType::Number);
  EXPECT_EQ(r.icon_set->floor.value, "0");
  ASSERT_EQ(r.icon_set->thresholds.size(), 2u);
  EXPECT_EQ(r.icon_set->thresholds[0].value, "50");
  EXPECT_TRUE(r.icon_set->thresholds[0].gte);
  EXPECT_EQ(r.icon_set->thresholds[1].value, "100");
  EXPECT_FALSE(r.icon_set->thresholds[1].gte);
}

TEST(CFReader, IconSetFourIconDropsOnlyFloorCfvo) {
  // 4-icon set: 4 `<cfvo>` in XML → 3 real thresholds after the floor is
  // dropped. Regression for the off-by-one that previously kept all N
  // cfvo entries, pushing every bucket boundary index up by one and
  // making the top icon unreachable (index N would exceed [0, N-1]).
  pugi::xml_document doc = Load(R"(
    <worksheet>
      <conditionalFormatting sqref="E1:E10">
        <cfRule type="iconSet" priority="1">
          <iconSet iconSet="4TrafficLights">
            <cfvo type="percent" val="0"/>
            <cfvo type="percent" val="25"/>
            <cfvo type="percent" val="50"/>
            <cfvo type="percent" val="75"/>
          </iconSet>
        </cfRule>
      </conditionalFormatting>
    </worksheet>)");
  auto cfs = read_conditional_formats(doc.child("worksheet"));
  ASSERT_TRUE(cfs);
  const auto& r = cfs.value()[0].rules[0];
  ASSERT_TRUE(r.icon_set.has_value());
  ASSERT_EQ(r.icon_set->thresholds.size(), 3u);
  EXPECT_EQ(r.icon_set->thresholds[0].value, "25");
  EXPECT_EQ(r.icon_set->thresholds[1].value, "50");
  EXPECT_EQ(r.icon_set->thresholds[2].value, "75");
}

TEST(CFReader, AutomaticThresholdOutsideADataBarIsKeptAsRead) {
  pugi::xml_document doc = Load(R"(
    <worksheet>
      <conditionalFormatting sqref="A1:A10">
        <cfRule type="iconSet" priority="1">
          <iconSet iconSet="3Arrows">
            <cfvo type="autoMin"/>
            <cfvo type="percent" val="33"/>
            <cfvo type="autoMax"/>
          </iconSet>
        </cfRule>
        <cfRule type="colorScale" priority="2">
          <colorScale>
            <cfvo type="autoMin"/>
            <cfvo type="max"/>
            <color rgb="FFFF0000"/>
            <color rgb="FF00FF00"/>
          </colorScale>
        </cfRule>
      </conditionalFormatting>
    </worksheet>)");
  auto cfs = read_conditional_formats(doc.child("worksheet"));
  ASSERT_TRUE(cfs);
  ASSERT_EQ(cfs.value()[0].rules.size(), 2u);
  const auto& icons = cfs.value()[0].rules[0];
  ASSERT_TRUE(icons.icon_set.has_value());
  EXPECT_EQ(icons.icon_set->floor.type, cf::CfvoType::AutoMin);
  ASSERT_EQ(icons.icon_set->thresholds.size(), 2u);
  EXPECT_EQ(icons.icon_set->thresholds[1].type, cf::CfvoType::AutoMax);
  const auto& scale = cfs.value()[0].rules[1];
  ASSERT_TRUE(scale.color_scale.has_value());
  ASSERT_EQ(scale.color_scale->thresholds.size(), 2u);
  EXPECT_EQ(scale.color_scale->thresholds[0].type, cf::CfvoType::AutoMin);
}

TEST(CFReader, Top10AttributesRoundTrip) {
  pugi::xml_document doc = Load(R"(
    <worksheet>
      <conditionalFormatting sqref="A1:A100">
        <cfRule type="top10" priority="1" rank="5" percent="1" bottom="1" dxfId="0"/>
      </conditionalFormatting>
    </worksheet>)");
  auto cfs = read_conditional_formats(doc.child("worksheet"));
  ASSERT_TRUE(cfs);
  const auto& r = cfs.value()[0].rules[0];
  EXPECT_EQ(r.type, cf::RuleType::Top10);
  ASSERT_TRUE(r.rank.has_value());
  EXPECT_EQ(r.rank.value(), 5);
  EXPECT_TRUE(r.percent);
  EXPECT_TRUE(r.bottom);
}

TEST(CFReader, AboveAverageStdDev) {
  pugi::xml_document doc = Load(R"(
    <worksheet>
      <conditionalFormatting sqref="B1:B50">
        <cfRule type="aboveAverage" priority="1" aboveAverage="0" equalAverage="1" stdDev="2" dxfId="0"/>
      </conditionalFormatting>
    </worksheet>)");
  auto cfs = read_conditional_formats(doc.child("worksheet"));
  ASSERT_TRUE(cfs);
  const auto& r = cfs.value()[0].rules[0];
  EXPECT_EQ(r.type, cf::RuleType::AboveAverage);
  EXPECT_FALSE(r.above_average);
  EXPECT_TRUE(r.equal_average);
  ASSERT_TRUE(r.std_dev.has_value());
  EXPECT_EQ(r.std_dev.value(), 2.0);
}

TEST(CFReader, ContainsTextCarriesText) {
  pugi::xml_document doc = Load(R"(
    <worksheet>
      <conditionalFormatting sqref="A1:A10">
        <cfRule type="containsText" priority="1" operator="containsText" text="error" dxfId="0"/>
      </conditionalFormatting>
    </worksheet>)");
  auto cfs = read_conditional_formats(doc.child("worksheet"));
  ASSERT_TRUE(cfs);
  const auto& r = cfs.value()[0].rules[0];
  EXPECT_EQ(r.type, cf::RuleType::ContainsText);
  ASSERT_TRUE(r.text.has_value());
  EXPECT_EQ(r.text.value(), "error");
}

TEST(CFReader, TimePeriodEnumDecoded) {
  pugi::xml_document doc = Load(R"(
    <worksheet>
      <conditionalFormatting sqref="A1">
        <cfRule type="timePeriod" priority="1" timePeriod="lastWeek" dxfId="0"/>
      </conditionalFormatting>
    </worksheet>)");
  auto cfs = read_conditional_formats(doc.child("worksheet"));
  ASSERT_TRUE(cfs);
  const auto& r = cfs.value()[0].rules[0];
  EXPECT_EQ(r.type, cf::RuleType::TimePeriod);
  ASSERT_TRUE(r.time_period.has_value());
  EXPECT_EQ(r.time_period.value(), cf::TimePeriod::LastWeek);
}

TEST(CFReader, MultipleBlocksAndRulesPreserveOrder) {
  pugi::xml_document doc = Load(R"(
    <worksheet>
      <conditionalFormatting sqref="A1:A10">
        <cfRule type="cellIs" priority="1" operator="greaterThan" dxfId="0">
          <formula>50</formula>
        </cfRule>
        <cfRule type="cellIs" priority="2" operator="lessThan" dxfId="1">
          <formula>10</formula>
        </cfRule>
      </conditionalFormatting>
      <conditionalFormatting sqref="B1:B10" pivot="1">
        <cfRule type="expression" priority="3" dxfId="2">
          <formula>$A1=0</formula>
        </cfRule>
      </conditionalFormatting>
    </worksheet>)");
  auto cfs = read_conditional_formats(doc.child("worksheet"));
  ASSERT_TRUE(cfs);
  ASSERT_EQ(cfs.value().size(), 2u);
  EXPECT_EQ(cfs.value()[0].rules.size(), 2u);
  EXPECT_EQ(cfs.value()[0].rules[0].priority, 1);
  EXPECT_EQ(cfs.value()[0].rules[1].priority, 2);
  EXPECT_FALSE(cfs.value()[0].pivot_scope);

  EXPECT_TRUE(cfs.value()[1].pivot_scope);
  ASSERT_EQ(cfs.value()[1].rules.size(), 1u);
  EXPECT_EQ(cfs.value()[1].rules[0].priority, 3);
  ASSERT_TRUE(cfs.value()[1].rules[0].formula1.has_value());
  EXPECT_EQ(cfs.value()[1].rules[0].formula1.value(), "$A1=0");
}

TEST(CFReader, ExtLstChildIsCapturedVerbatim) {
  // The rule's own <extLst> (typically an `<x14:id>` cross-reference to a
  // richer `<x14:cfRule>` counterpart) does not stop the rest of the rule
  // from parsing, and is captured verbatim rather than silently dropped
  // (see `CFRule::ext_lst_raw`).
  pugi::xml_document doc = Load(R"(
    <worksheet>
      <conditionalFormatting sqref="A1:A10">
        <cfRule type="cellIs" priority="1" operator="equal" dxfId="0">
          <formula>0</formula>
          <extLst>
            <ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}">
              <x14:id>{ABCDEF}</x14:id>
            </ext>
          </extLst>
        </cfRule>
      </conditionalFormatting>
    </worksheet>)");
  auto cfs = read_conditional_formats(doc.child("worksheet"));
  ASSERT_TRUE(cfs);
  const auto& r = cfs.value()[0].rules[0];
  ASSERT_TRUE(r.formula1.has_value());
  EXPECT_EQ(r.formula1.value(), "0");
  ASSERT_TRUE(r.ext_lst_raw.has_value());
  EXPECT_NE(r.ext_lst_raw->find("x14:id"), std::string::npos) << *r.ext_lst_raw;
  EXPECT_NE(r.ext_lst_raw->find("{ABCDEF}"), std::string::npos) << *r.ext_lst_raw;
}

TEST(CFReader, RuleWithoutExtLstLeavesRawFieldEmpty) {
  pugi::xml_document doc = Load(R"(
    <worksheet>
      <conditionalFormatting sqref="A1:A10">
        <cfRule type="cellIs" priority="1" operator="equal" dxfId="0">
          <formula>0</formula>
        </cfRule>
      </conditionalFormatting>
    </worksheet>)");
  auto cfs = read_conditional_formats(doc.child("worksheet"));
  ASSERT_TRUE(cfs);
  EXPECT_FALSE(cfs.value()[0].rules[0].ext_lst_raw.has_value());
  EXPECT_FALSE(cfs.value()[0].ext_lst_raw.has_value());
}

TEST(CFReader, DataBarWithX14ExtensionExtLstIsCapturedVerbatim) {
  // A real Excel 2010+ DataBar rule's own `<extLst>` typically carries
  // only the `<x14:id>` cross-reference (the extended negative-fill /
  // axis / gradient properties live in a separate `<x14:cfRule>` at the
  // worksheet level, referenced by this same id -- out of scope for this
  // per-rule capture). The cross-reference itself must still round-trip.
  pugi::xml_document doc = Load(R"(
    <worksheet>
      <conditionalFormatting sqref="A1:A10">
        <cfRule type="dataBar" priority="1" id="{5A9D8B1C-3E4F-4A2B-9C1D-1234567890AB}">
          <dataBar>
            <cfvo type="min"/>
            <cfvo type="max"/>
            <color rgb="FF638EC6"/>
          </dataBar>
          <extLst>
            <ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}"
                 xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">
              <x14:id>{5A9D8B1C-3E4F-4A2B-9C1D-1234567890AB}</x14:id>
            </ext>
          </extLst>
        </cfRule>
      </conditionalFormatting>
    </worksheet>)");
  auto cfs = read_conditional_formats(doc.child("worksheet"));
  ASSERT_TRUE(cfs);
  const auto& r = cfs.value()[0].rules[0];
  ASSERT_TRUE(r.data_bar.has_value());
  ASSERT_TRUE(r.ext_lst_raw.has_value());
  EXPECT_NE(r.ext_lst_raw->find("5A9D8B1C-3E4F-4A2B-9C1D-1234567890AB"), std::string::npos) << *r.ext_lst_raw;
}

TEST(CFReader, ConditionalFormattingBlockExtLstIsCapturedVerbatim) {
  // `<conditionalFormatting>`'s own schema-trailing `extLst?` (a sibling
  // of the block's `<cfRule>` children, distinct from any individual
  // rule's own `<extLst>`) is also captured verbatim.
  pugi::xml_document doc = Load(R"(
    <worksheet>
      <conditionalFormatting sqref="A1:A10">
        <cfRule type="cellIs" priority="1" operator="equal" dxfId="0">
          <formula>0</formula>
        </cfRule>
        <extLst>
          <ext uri="{some-future-extension}">
            <futureThing/>
          </ext>
        </extLst>
      </conditionalFormatting>
    </worksheet>)");
  auto cfs = read_conditional_formats(doc.child("worksheet"));
  ASSERT_TRUE(cfs);
  ASSERT_TRUE(cfs.value()[0].ext_lst_raw.has_value());
  EXPECT_NE(cfs.value()[0].ext_lst_raw->find("futureThing"), std::string::npos) << *cfs.value()[0].ext_lst_raw;
}

TEST(CFReader, AbsoluteMarkersInSqrefAreAccepted) {
  // `$A$1:$A$10` is valid OOXML; the absolute markers must be stripped,
  // not rejected. Previously a single `$` token failed the whole load.
  pugi::xml_document doc = Load(R"(
    <worksheet>
      <conditionalFormatting sqref="$A$1:$A$10 $C$5">
        <cfRule type="cellIs" priority="1" operator="greaterThan" dxfId="0">
          <formula>10</formula>
        </cfRule>
      </conditionalFormatting>
    </worksheet>)");
  auto cfs = read_conditional_formats(doc.child("worksheet"));
  ASSERT_TRUE(cfs);
  ASSERT_EQ(cfs.value().size(), 1u);
  const auto& cf = cfs.value()[0];
  ASSERT_EQ(cf.sqref.size(), 2u);
  EXPECT_EQ(cf.sqref[0].first.row, 0u);
  EXPECT_EQ(cf.sqref[0].first.col, 0u);
  EXPECT_EQ(cf.sqref[0].last.row, 9u);
  EXPECT_EQ(cf.sqref[0].last.col, 0u);
  EXPECT_EQ(cf.sqref[1].first.row, 4u);
  EXPECT_EQ(cf.sqref[1].first.col, 2u);
  EXPECT_EQ(cf.sqref[1].first, cf.sqref[1].last);  // Single-cell.
  ASSERT_EQ(cf.rules.size(), 1u);
}

TEST(CFReader, MissingSqrefAttributeSkipsBlock) {
  // A CF block is a presentation overlay; a missing sqref skips just that
  // block, leaving the load successful rather than aborting the workbook.
  pugi::xml_document doc = Load(R"(
    <worksheet>
      <conditionalFormatting>
        <cfRule type="cellIs" priority="1" operator="equal" dxfId="0">
          <formula>0</formula>
        </cfRule>
      </conditionalFormatting>
    </worksheet>)");
  auto cfs = read_conditional_formats(doc.child("worksheet"));
  ASSERT_TRUE(cfs);
  EXPECT_TRUE(cfs.value().empty());
}

TEST(CFReader, EmptySqrefAttributeSkipsBlock) {
  pugi::xml_document doc = Load(R"(
    <worksheet>
      <conditionalFormatting sqref="">
        <cfRule type="cellIs" priority="1"/>
      </conditionalFormatting>
    </worksheet>)");
  auto cfs = read_conditional_formats(doc.child("worksheet"));
  ASSERT_TRUE(cfs);
  EXPECT_TRUE(cfs.value().empty());
}

TEST(CFReader, UnparseableSqrefTokenSkipsBlock) {
  pugi::xml_document doc = Load(R"(
    <worksheet>
      <conditionalFormatting sqref="not_a_range">
        <cfRule type="cellIs" priority="1"/>
      </conditionalFormatting>
    </worksheet>)");
  auto cfs = read_conditional_formats(doc.child("worksheet"));
  ASSERT_TRUE(cfs);
  EXPECT_TRUE(cfs.value().empty());
}

TEST(CFReader, MalformedBlockSkippedButValidBlockKept) {
  // One malformed block must not take down the sibling valid block; the
  // load continues and only the good block survives.
  pugi::xml_document doc = Load(R"(
    <worksheet>
      <conditionalFormatting sqref="not_a_range">
        <cfRule type="cellIs" priority="1"/>
      </conditionalFormatting>
      <conditionalFormatting sqref="$B$2:$B$5">
        <cfRule type="cellIs" priority="2" operator="lessThan" dxfId="0">
          <formula>3</formula>
        </cfRule>
      </conditionalFormatting>
    </worksheet>)");
  auto cfs = read_conditional_formats(doc.child("worksheet"));
  ASSERT_TRUE(cfs);
  ASSERT_EQ(cfs.value().size(), 1u);
  const auto& cf = cfs.value()[0];
  ASSERT_EQ(cf.sqref.size(), 1u);
  EXPECT_EQ(cf.sqref[0].first.row, 1u);
  EXPECT_EQ(cf.sqref[0].first.col, 1u);
  EXPECT_EQ(cf.sqref[0].last.row, 4u);
  ASSERT_EQ(cf.rules.size(), 1u);
  EXPECT_EQ(cf.rules[0].priority, 2);
}

TEST(CFReader, UnknownRuleTypeFoldsToExpression) {
  pugi::xml_document doc = Load(R"(
    <worksheet>
      <conditionalFormatting sqref="A1">
        <cfRule type="someFutureExcelType" priority="1" dxfId="0">
          <formula>A1=0</formula>
        </cfRule>
      </conditionalFormatting>
    </worksheet>)");
  auto cfs = read_conditional_formats(doc.child("worksheet"));
  ASSERT_TRUE(cfs);
  const auto& r = cfs.value()[0].rules[0];
  EXPECT_EQ(r.type, cf::RuleType::Expression);
  ASSERT_TRUE(r.formula1.has_value());
  EXPECT_EQ(r.formula1.value(), "A1=0");
}

TEST(CFReader, RgbWithoutAlphaIsAccepted) {
  // Some Excel exports drop the alpha byte for fully-opaque colours.
  pugi::xml_document doc = Load(R"(
    <worksheet>
      <conditionalFormatting sqref="A1">
        <cfRule type="colorScale" priority="1">
          <colorScale>
            <cfvo type="min"/>
            <cfvo type="max"/>
            <color rgb="FF0000"/>
            <color rgb="00FF00"/>
          </colorScale>
        </cfRule>
      </conditionalFormatting>
    </worksheet>)");
  auto cfs = read_conditional_formats(doc.child("worksheet"));
  ASSERT_TRUE(cfs);
  const auto& r = cfs.value()[0].rules[0];
  ASSERT_TRUE(r.color_scale.has_value());
  EXPECT_EQ(r.color_scale->colors[0], cf::Color({255, 0, 0, 255}));
  EXPECT_EQ(r.color_scale->colors[1], cf::Color({0, 255, 0, 255}));
}

TEST(CFReader, IdAttributeRoundTrips) {
  pugi::xml_document doc = Load(R"(
    <worksheet>
      <conditionalFormatting sqref="A1">
        <cfRule type="cellIs" priority="1" operator="equal" dxfId="0" id="{12345678-90AB-CDEF-1234-567890ABCDEF}">
          <formula>0</formula>
        </cfRule>
      </conditionalFormatting>
    </worksheet>)");
  auto cfs = read_conditional_formats(doc.child("worksheet"));
  ASSERT_TRUE(cfs);
  EXPECT_EQ(cfs.value()[0].rules[0].id, "{12345678-90AB-CDEF-1234-567890ABCDEF}");
}

TEST(CFReader, OutOfRangePriorityFallsBackToDefault) {
  // Regression: priority="9999999999" (> INT32_MAX) used to slip through
  // ParseI32Attr because errno was implementation-defined; now the value
  // is bounds-checked against INT32_MIN..INT32_MAX explicitly.
  pugi::xml_document doc = Load(R"(
    <worksheet>
      <conditionalFormatting sqref="A1">
        <cfRule type="expression" priority="9999999999" dxfId="0">
          <formula>1</formula>
        </cfRule>
      </conditionalFormatting>
    </worksheet>)");
  auto cfs = read_conditional_formats(doc.child("worksheet"));
  ASSERT_TRUE(cfs);
  ASSERT_EQ(cfs.value().size(), 1u);
  ASSERT_EQ(cfs.value()[0].rules.size(), 1u);
  // priority default is 1; the value must NOT be clamped to INT32_MAX
  // and must NOT be wrapped to a negative.
  EXPECT_EQ(cfs.value()[0].rules[0].priority, 1);
}

// One sqref grammar, one case rule. The whole-column decoder used to
// upper-case its input while the cell decoder did not, so `a:a` parsed
// and `a1:a10` dropped the block — the same file shape deciding two ways
// depending on which half of the token parser saw it.
// Excel opens a lower-case or mixed-case sqref and re-saves it upper-case.
TEST(CFReader, ColumnLettersOfEitherCaseAreAcceptedInEveryTokenShape) {
  for (const char* sqref : {"A:A", "A1:A10", "A1", "a:a", "a1:a10", "a1", "A1:a10"}) {
    std::string xml("<worksheet><conditionalFormatting sqref=\"");
    xml.append(sqref);
    xml.append("\"><cfRule type=\"expression\" priority=\"1\"/></conditionalFormatting></worksheet>");
    pugi::xml_document doc = Load(xml.c_str());
    auto cfs = read_conditional_formats(doc.child("worksheet"));
    ASSERT_TRUE(cfs) << sqref;
    ASSERT_EQ(cfs.value().size(), 1u) << sqref;
    EXPECT_EQ(cfs.value()[0].sqref[0].first.col, 0u) << sqref;
  }
}

TEST(CFReader, RuleWithSeveralVisualChildrenEngagesOnlyTheOneItsTypeNames) {
  // `cf::CFRule` declares colorScale / dataBar / iconSet mutually
  // exclusive, and every consumer reads it that way. A third-party file
  // spelling more than one in a single `<cfRule>` must not produce a
  // rule that engages two.
  pugi::xml_document doc = Load(R"(
    <worksheet>
      <conditionalFormatting sqref="A1:A10">
        <cfRule type="iconSet" priority="1">
          <colorScale>
            <cfvo type="min"/>
            <cfvo type="max"/>
            <color rgb="FFFF0000"/>
            <color rgb="FF00FF00"/>
          </colorScale>
          <iconSet iconSet="3Arrows">
            <cfvo type="percent" val="0"/>
            <cfvo type="percent" val="33"/>
            <cfvo type="percent" val="67"/>
          </iconSet>
        </cfRule>
      </conditionalFormatting>
    </worksheet>)");
  auto cfs = read_conditional_formats(doc.child("worksheet"));
  ASSERT_TRUE(cfs);
  ASSERT_EQ(cfs.value().size(), 1u);
  const auto& r = cfs.value()[0].rules[0];
  EXPECT_FALSE(r.color_scale.has_value());
  EXPECT_FALSE(r.data_bar.has_value());
  ASSERT_TRUE(r.icon_set.has_value());
  // The floor `<cfvo>` is not a threshold, so three of them describe two.
  EXPECT_EQ(r.icon_set->thresholds.size(), 2u);
}

TEST(CFReader, RuleWhoseTypeNamesNoVisualChildKeepsTheFirstOnePresent) {
  pugi::xml_document doc = Load(R"(
    <worksheet>
      <conditionalFormatting sqref="A1:A10">
        <cfRule type="expression" priority="1">
          <colorScale>
            <cfvo type="min"/>
            <cfvo type="max"/>
            <color rgb="FFFF0000"/>
            <color rgb="FF00FF00"/>
          </colorScale>
          <dataBar>
            <cfvo type="min"/>
            <cfvo type="max"/>
            <color rgb="FF638EC6"/>
          </dataBar>
        </cfRule>
      </conditionalFormatting>
    </worksheet>)");
  auto cfs = read_conditional_formats(doc.child("worksheet"));
  ASSERT_TRUE(cfs);
  const auto& r = cfs.value()[0].rules[0];
  ASSERT_TRUE(r.color_scale.has_value());
  EXPECT_FALSE(r.data_bar.has_value());
  EXPECT_FALSE(r.icon_set.has_value());
}

TEST(CFReader, TextRuleKeepsAbsentAndEmptyTextApart) {
  pugi::xml_document doc = Load(R"(
    <worksheet>
      <conditionalFormatting sqref="A1:A4">
        <cfRule type="containsText" priority="1" operator="containsText">
          <formula>NOT(ISERROR(SEARCH("y",A1)))</formula>
        </cfRule>
        <cfRule type="containsText" priority="2" operator="containsText" text="">
          <formula>NOT(ISERROR(SEARCH("y",A1)))</formula>
        </cfRule>
        <cfRule type="endsWith" priority="3" operator="endsWith" text="x">
          <formula>RIGHT(A1,LEN("y"))="y"</formula>
        </cfRule>
      </conditionalFormatting>
    </worksheet>)");

  auto cfs = read_conditional_formats(doc.child("worksheet"));
  ASSERT_TRUE(cfs);
  ASSERT_EQ(cfs.value().size(), 1u);
  const auto& rules = cfs.value()[0].rules;
  ASSERT_EQ(rules.size(), 3u);
  EXPECT_FALSE(rules[0].text.has_value());
  ASSERT_TRUE(rules[1].text.has_value());
  EXPECT_EQ(*rules[1].text, "");
  ASSERT_TRUE(rules[2].text.has_value());
  EXPECT_EQ(*rules[2].text, "x");
  EXPECT_EQ(rules[2].formula1, "RIGHT(A1,LEN(\"y\"))=\"y\"");
}

// One x14-only data-bar block in Excel's shape.
std::string Bar(const char* id, int priority, const char* sqref) {
  return std::string(R"(<x14:conditionalFormatting xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">)"
                     R"(<x14:cfRule type="dataBar" priority=")") +
         std::to_string(priority) + "\" id=\"" + id +
         R"("><x14:dataBar negativeBarColorSameAsPositive="1" axisPosition="none"><x14:cfvo type="min"/>)"
         R"(<x14:cfvo type="max"/><x14:fillColor rgb="FF638EC6"/></x14:dataBar></x14:cfRule><xm:sqref>)" +
         sqref + "</xm:sqref></x14:conditionalFormatting>";
}

// Two x14-only data bars, the second at `second_id`, after an x14 entry without a priority at position 0.
std::string X14OnlyBars(const char* first_id, const char* second_id) {
  return std::string(R"(<worksheet><extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" )"
                     R"(xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">)"
                     R"(<x14:conditionalFormattings>)"
                     R"(<x14:conditionalFormatting xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">)"
                     R"(<x14:cfRule type="dataBar" id="{99999999-0000-0000-0000-000000000000}"/>)"
                     R"(<xm:sqref>D1:D10</xm:sqref></x14:conditionalFormatting>)") +
         Bar(first_id, 1, "A1:A10") + Bar(second_id, 2, "B1:B10") +
         "</x14:conditionalFormattings></ext></extLst></worksheet>";
}

TEST(CFReader, X14OnlyRuleIdIsReadUpperCase) {
  const std::string xml =
      X14OnlyBars("{00000000-000e-0000-0000-000001000000}", "{0000000a-0000-0000-0000-00000000000b}");
  pugi::xml_document doc = Load(xml.c_str());
  std::vector<std::size_t> adopted;
  auto cfs = read_conditional_formats(doc.child("worksheet"), nullptr, nullptr, &adopted);
  ASSERT_TRUE(cfs);
  ASSERT_EQ(cfs.value().size(), 2U);
  EXPECT_EQ(cfs.value()[0].rules[0].id, "{00000000-000E-0000-0000-000001000000}");
  EXPECT_EQ(cfs.value()[1].rules[0].id, "{0000000A-0000-0000-0000-00000000000B}");
  EXPECT_EQ(adopted, (std::vector<std::size_t>{1U, 2U}));
}

TEST(CFReader, X14OnlyRulesSharingAnIdAreBothRead) {
  for (const char* second : {"{00000000-000E-0000-0000-000001000000}", "{00000000-000e-0000-0000-000001000000}"}) {
    const std::string xml = X14OnlyBars("{00000000-000E-0000-0000-000001000000}", second);
    pugi::xml_document doc = Load(xml.c_str());
    std::vector<std::size_t> adopted;
    auto cfs = read_conditional_formats(doc.child("worksheet"), nullptr, nullptr, &adopted);
    ASSERT_TRUE(cfs);
    ASSERT_EQ(cfs.value().size(), 2U) << second;
    EXPECT_EQ(cfs.value()[0].rules[0].id, "{00000000-000E-0000-0000-000001000000}");
    EXPECT_EQ(cfs.value()[1].rules[0].id, "{00000000-000E-0000-0000-000001000000}");
    EXPECT_EQ(cfs.value()[1].sqref[0].first.col, 1U);
    EXPECT_EQ(adopted, (std::vector<std::size_t>{1U, 2U}));
  }
}

TEST(CFReader, ALowerCaseX14LinkIsReadUpperCase) {
  const std::string xml =
      std::string(R"(<worksheet><conditionalFormatting sqref="A1:A10">)"
                  R"(<cfRule type="dataBar" priority="1"><dataBar>)"
                  R"(<cfvo type="min"/><cfvo type="max"/><color rgb="FF638EC6"/></dataBar><extLst>)"
                  R"(<ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}" )"
                  R"(xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">)"
                  R"(<x14:id>{5a9d8b1c-3e4f-4a2b-9c1d-1234567890ab}</x14:id></ext></extLst></cfRule>)"
                  R"(</conditionalFormatting><extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" )"
                  R"(xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">)"
                  R"(<x14:conditionalFormattings>)") +
      R"(<x14:conditionalFormatting xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">)"
      R"(<x14:cfRule type="dataBar" id="{5a9d8b1c-3e4f-4a2b-9c1d-1234567890ab}"><x14:dataBar gradient="0">)"
      R"(<x14:cfvo type="autoMin"/><x14:cfvo type="autoMax"/></x14:dataBar></x14:cfRule>)"
      R"(<xm:sqref>A1:A10</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst></worksheet>)";
  pugi::xml_document doc = Load(xml.c_str());
  std::vector<std::size_t> adopted;
  auto cfs = read_conditional_formats(doc.child("worksheet"), nullptr, nullptr, &adopted);
  ASSERT_TRUE(cfs);
  ASSERT_EQ(cfs.value().size(), 1U);
  const cf::CFRule& rule = cfs.value()[0].rules[0];
  EXPECT_EQ(rule.id, "{5A9D8B1C-3E4F-4A2B-9C1D-1234567890AB}");
  ASSERT_TRUE(rule.ext_lst_raw.has_value());
  EXPECT_NE(rule.ext_lst_raw->find("<x14:id>{5A9D8B1C-3E4F-4A2B-9C1D-1234567890AB}</x14:id>"), std::string::npos)
      << *rule.ext_lst_raw;
  // The payload reached the legacy rule through the link.
  ASSERT_TRUE(rule.data_bar.has_value());
  EXPECT_FALSE(rule.data_bar->gradient);
  EXPECT_TRUE(adopted.empty());
}

TEST(CFReader, AdoptedPositionsCountSkippedBlocksAndLinkedEntries) {
  // A legacy data bar linked to {..AB}; an x14 bar with a priority whose id differs from that link only in case is
  // the link's payload, not an x14-only rule.
  const std::string xml =
      std::string(R"(<worksheet><conditionalFormatting sqref="D1:D10">)"
                  R"(<cfRule type="dataBar" priority="3" id="{5A9D8B1C-3E4F-4A2B-9C1D-1234567890AB}"><dataBar>)"
                  R"(<cfvo type="min"/><cfvo type="max"/><color rgb="FF638EC6"/></dataBar><extLst>)"
                  R"(<ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}" )"
                  R"(xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">)"
                  R"(<x14:id>{5A9D8B1C-3E4F-4A2B-9C1D-1234567890AB}</x14:id></ext></extLst></cfRule>)"
                  R"(</conditionalFormatting><extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" )"
                  R"(xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">)"
                  R"(<x14:conditionalFormattings>)") +
      Bar("{00000000-0000-0000-0000-000000000001}", 1, "not_a_range") +
      R"(<x14:conditionalFormatting xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">)"
      R"(<x14:cfRule type="dataBar" id="{5A9D8B1C-3E4F-4A2B-9C1D-1234567890AB}"/>)"
      R"(<xm:sqref>D1:D10</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings>)"
      R"(<x14:conditionalFormattings>)" +
      Bar("{5a9d8b1c-3e4f-4a2b-9c1d-1234567890ab}", 2, "A1:A10") +
      Bar("{0000000a-0000-0000-0000-00000000000b}", 4, "B1:B10") +
      "</x14:conditionalFormattings></ext></extLst></worksheet>";
  pugi::xml_document doc = Load(xml.c_str());
  std::vector<std::size_t> adopted;
  auto cfs = read_conditional_formats(doc.child("worksheet"), nullptr, nullptr, &adopted);
  ASSERT_TRUE(cfs);
  ASSERT_EQ(cfs.value().size(), 2U);
  EXPECT_EQ(cfs.value()[0].rules[0].id, "{5A9D8B1C-3E4F-4A2B-9C1D-1234567890AB}");
  EXPECT_EQ(cfs.value()[1].rules[0].id, "{0000000A-0000-0000-0000-00000000000B}");
  EXPECT_EQ(adopted, (std::vector<std::size_t>{3U}));
}

TEST(CFReader, AColorScaleKeepsTheFirstStopsItsColoursPairUpToThree) {
  pugi::xml_document doc = Load(R"(
    <worksheet>
      <conditionalFormatting sqref="A1:A10">
        <cfRule type="colorScale" priority="1">
          <colorScale>
            <cfvo type="min"/><cfvo type="percentile" val="33"/><cfvo type="percentile" val="66"/><cfvo type="max"/>
            <color rgb="FFF8696B"/><color rgb="FFFFEB84"/><color rgb="FF63BE7B"/><color rgb="FF5A8AC6"/>
          </colorScale>
        </cfRule>
        <cfRule type="colorScale" priority="2">
          <colorScale>
            <cfvo type="min"/><cfvo type="percentile" val="50"/><cfvo type="max"/>
            <color rgb="FFF8696B"/><color rgb="FFFFEB84"/>
          </colorScale>
        </cfRule>
      </conditionalFormatting>
    </worksheet>)");
  auto cfs = read_conditional_formats(doc.child("worksheet"));
  ASSERT_TRUE(cfs);
  ASSERT_EQ(cfs.value()[0].rules.size(), 2u);
  const cf::ColorScaleSpec& four = *cfs.value()[0].rules[0].color_scale;
  ASSERT_EQ(four.thresholds.size(), 3u);
  ASSERT_EQ(four.colors.size(), 3u);
  EXPECT_EQ(four.thresholds[2].type, cf::CfvoType::Percentile);
  EXPECT_EQ(four.thresholds[2].value, "66");
  EXPECT_EQ(four.colors[2], cf::Color({0x63, 0xBE, 0x7B, 255}));
  const cf::ColorScaleSpec& two_colours = *cfs.value()[0].rules[1].color_scale;
  ASSERT_EQ(two_colours.thresholds.size(), 2u);
  ASSERT_EQ(two_colours.colors.size(), 2u);
  EXPECT_EQ(two_colours.thresholds[1].type, cf::CfvoType::Percentile);
  EXPECT_EQ(two_colours.thresholds[1].value, "50");
}

TEST(CFReader, AColorScaleKeepsItsColoursUpToThreeWhenItHasTheThresholds) {
  // Thresholds and colours per rule: 2/3 (too few thresholds, as read), 4/5, 5/5, 4/3, 4/2 and 6/3 (as read).
  pugi::xml_document doc = Load(R"(
    <worksheet>
      <conditionalFormatting sqref="A1:A10">
        <cfRule type="colorScale" priority="1">
          <colorScale>
            <cfvo type="min"/><cfvo type="max"/>
            <color rgb="FFF8696B"/><color rgb="FFFFEB84"/><color rgb="FF63BE7B"/>
          </colorScale>
        </cfRule>
        <cfRule type="colorScale" priority="2">
          <colorScale>
            <cfvo type="min"/><cfvo type="percentile" val="33"/><cfvo type="percentile" val="66"/><cfvo type="max"/>
            <color rgb="FFF8696B"/><color rgb="FFFFEB84"/><color rgb="FF63BE7B"/><color rgb="FF5A8AC6"/>
            <color rgb="FF000000"/>
          </colorScale>
        </cfRule>
        <cfRule type="colorScale" priority="3">
          <colorScale>
            <cfvo type="min"/><cfvo type="percentile" val="25"/><cfvo type="percentile" val="50"/>
            <cfvo type="percentile" val="75"/><cfvo type="max"/>
            <color rgb="FFF8696B"/><color rgb="FFFFEB84"/><color rgb="FF63BE7B"/><color rgb="FF5A8AC6"/>
            <color rgb="FF000000"/>
          </colorScale>
        </cfRule>
        <cfRule type="colorScale" priority="4">
          <colorScale>
            <cfvo type="min"/><cfvo type="percentile" val="33"/><cfvo type="percentile" val="66"/><cfvo type="max"/>
            <color rgb="FFF8696B"/><color rgb="FFFFEB84"/><color rgb="FF63BE7B"/>
          </colorScale>
        </cfRule>
        <cfRule type="colorScale" priority="5">
          <colorScale>
            <cfvo type="min"/><cfvo type="percentile" val="33"/><cfvo type="percentile" val="66"/><cfvo type="max"/>
            <color rgb="FFF8696B"/><color rgb="FFFFEB84"/>
          </colorScale>
        </cfRule>
        <cfRule type="colorScale" priority="6">
          <colorScale>
            <cfvo type="min"/><cfvo type="percentile" val="20"/><cfvo type="percentile" val="40"/>
            <cfvo type="percentile" val="60"/><cfvo type="percentile" val="80"/><cfvo type="max"/>
            <color rgb="FFF8696B"/><color rgb="FFFFEB84"/><color rgb="FF63BE7B"/>
          </colorScale>
        </cfRule>
      </conditionalFormatting>
    </worksheet>)");
  auto cfs = read_conditional_formats(doc.child("worksheet"));
  ASSERT_TRUE(cfs);
  const auto& rules = cfs.value()[0].rules;
  ASSERT_EQ(rules.size(), 6u);
  const std::size_t expected[6][2] = {{2, 3}, {3, 3}, {3, 3}, {3, 3}, {2, 2}, {6, 3}};
  for (std::size_t i = 0; i < rules.size(); ++i) {
    EXPECT_EQ(rules[i].color_scale->thresholds.size(), expected[i][0]) << i;
    EXPECT_EQ(rules[i].color_scale->colors.size(), expected[i][1]) << i;
  }
}

TEST(CFReader, AnIconSetWithAnyOtherSurplusStaysAsRead) {
  pugi::xml_document doc = Load(R"(
    <worksheet>
      <conditionalFormatting sqref="A1:A10">
        <cfRule type="iconSet" priority="1">
          <iconSet iconSet="5Arrows">
            <cfvo type="percent" val="0"/><cfvo type="percent" val="20"/><cfvo type="percent" val="40"/>
            <cfvo type="percent" val="60"/><cfvo type="percent" val="80"/><cfvo type="percent" val="90"/>
          </iconSet>
        </cfRule>
        <cfRule type="iconSet" priority="2">
          <iconSet iconSet="5Arrows">
            <cfvo type="percent" val="0"/><cfvo type="percent" val="15"/><cfvo type="percent" val="30"/>
            <cfvo type="percent" val="45"/><cfvo type="percent" val="60"/><cfvo type="percent" val="75"/>
            <cfvo type="percent" val="90"/>
          </iconSet>
        </cfRule>
      </conditionalFormatting>
    </worksheet>)");
  auto cfs = read_conditional_formats(doc.child("worksheet"));
  ASSERT_TRUE(cfs);
  ASSERT_EQ(cfs.value()[0].rules.size(), 2u);
  EXPECT_EQ(cfs.value()[0].rules[0].icon_set->thresholds.size(), 5u);
  EXPECT_EQ(cfs.value()[0].rules[1].icon_set->thresholds.size(), 6u);
}

// The colour count of `scale`, then its threshold values.
std::string Stops(const cf::ColorScaleSpec& scale) {
  std::string out = std::to_string(scale.colors.size()) + ":";
  for (const cf::CfValueObject& stop : scale.thresholds) {
    out += " " + stop.value;
  }
  return out;
}

TEST(CFReader, AColorScaleWithAFourthColourKeepsThreeStops) {
  pugi::xml_document doc = Load(R"(
    <worksheet>
      <conditionalFormatting sqref="A1:A10">
        <cfRule type="colorScale" priority="1">
          <colorScale>
            <cfvo type="num" val="1"/><cfvo type="percentile" val="50"/><cfvo type="num" val="9"/>
            <color rgb="FFF8696B"/><color rgb="FFFFEB84"/><color rgb="FF63BE7B"/><color rgb="FF5A8AC6"/>
          </colorScale>
        </cfRule>
      </conditionalFormatting>
    </worksheet>)");
  auto cfs = read_conditional_formats(doc.child("worksheet"));
  ASSERT_TRUE(cfs);
  const cf::ColorScaleSpec& scale = *cfs.value()[0].rules[0].color_scale;
  EXPECT_EQ(Stops(scale), "3: 1 50 9");
  EXPECT_EQ(scale.colors[2].r, 0x63);
}

TEST(CFReader, AnX14ColorScaleKeepsTheStopsOfALegacyOne) {
  const auto rule = [](const char* id, int priority, const std::string& stops, const char* sqref) {
    return std::string(
               R"(<x14:conditionalFormatting xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">)") +
           R"(<x14:cfRule type="colorScale" priority=")" + std::to_string(priority) + R"(" id=")" + id +
           R"("><x14:colorScale>)" + stops + "</x14:colorScale></x14:cfRule><xm:sqref>" + sqref +
           "</xm:sqref></x14:conditionalFormatting>";
  };
  const auto cfvo = [](const char* value) {
    return std::string(R"(<x14:cfvo type="percentile"><xm:f>)") + value + "</xm:f></x14:cfvo>";
  };
  const std::string two = R"(<x14:color rgb="FFF8696B"/><x14:color rgb="FFFFEB84"/>)";
  const std::string xml =
      std::string(R"(<worksheet><extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" )") +
      R"(xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:conditionalFormattings>)" +
      rule("{00000000-0000-0000-0000-000000000001}", 1,
           cfvo("10") + cfvo("50") + cfvo("75") + cfvo("90") + two +
               R"(<x14:color rgb="FF63BE7B"/><x14:color rgb="FF5A8AC6"/>)",
           "A1:A10") +
      rule("{00000000-0000-0000-0000-000000000002}", 2, cfvo("10") + cfvo("50") + cfvo("90") + two, "B1:B10") +
      "</x14:conditionalFormattings></ext></extLst></worksheet>";
  pugi::xml_document doc = Load(xml.c_str());
  auto cfs = read_conditional_formats(doc.child("worksheet"));
  ASSERT_TRUE(cfs);
  ASSERT_EQ(cfs.value().size(), 2U);
  EXPECT_EQ(Stops(*cfs.value()[0].rules[0].color_scale), "3: 10 50 75");
  EXPECT_EQ(Stops(*cfs.value()[1].rules[0].color_scale), "2: 10 50");
}

TEST(CFReader, AnX14IconSetKeepsOneThresholdPerIcon) {
  const auto rule = [](const char* id, int priority, const char* attrs, int count, const char* icons,
                       const char* sqref) {
    std::string out =
        std::string(R"(<x14:conditionalFormatting xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">)") +
        R"(<x14:cfRule type="iconSet" priority=")" + std::to_string(priority) + R"(" id=")" + id +
        R"("><x14:iconSet )" + attrs + ">";
    for (int i = 0; i < count; ++i) {
      out += R"(<x14:cfvo type="percent"><xm:f>)" + std::to_string(i * 20) + "</xm:f></x14:cfvo>";
    }
    return out + icons + "</x14:iconSet></x14:cfRule><xm:sqref>" + sqref + "</xm:sqref></x14:conditionalFormatting>";
  };
  const char* const icons = R"(<x14:cfIcon iconSet="3Arrows" iconId="0"/><x14:cfIcon iconSet="3Arrows" iconId="1"/>)"
                            R"(<x14:cfIcon iconSet="3Arrows" iconId="2"/>)";
  const std::string xml =
      std::string(R"(<worksheet><extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" )") +
      R"(xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:conditionalFormattings>)" +
      rule("{00000000-0000-0000-0000-000000000001}", 1, R"(iconSet="3Triangles")", 4, "", "A1:A10") +
      rule("{00000000-0000-0000-0000-000000000002}", 2, R"(iconSet="3Triangles")", 5, "", "B1:B10") +
      rule("{00000000-0000-0000-0000-000000000003}", 3, R"(iconSet="3Arrows" custom="1")", 4, icons, "C1:C10") +
      "</x14:conditionalFormattings></ext></extLst></worksheet>";
  pugi::xml_document doc = Load(xml.c_str());
  auto cfs = read_conditional_formats(doc.child("worksheet"));
  ASSERT_TRUE(cfs);
  ASSERT_EQ(cfs.value().size(), 3U);
  for (std::size_t i = 0; i < 2U; ++i) {
    const cf::IconSetSpec& set = *cfs.value()[i].rules[0].icon_set;
    ASSERT_EQ(set.thresholds.size(), 2U) << i;
    EXPECT_EQ(set.thresholds[1].value, "40") << i;
  }
  // Unmeasured in Excel: a set of custom icons stays as read.
  EXPECT_EQ(cfs.value()[2].rules[0].icon_set->thresholds.size(), 3U);
}

TEST(CFReader, AnIconSetOfFiveThresholdsKeepsOnePerIcon) {
  pugi::xml_document doc = Load(R"(
    <worksheet>
      <conditionalFormatting sqref="A1:A10">
        <cfRule type="iconSet" priority="1">
          <iconSet iconSet="3Arrows">
            <cfvo type="percent" val="0"/><cfvo type="percent" val="20"/><cfvo type="percent" val="40"/>
            <cfvo type="percent" val="60"/><cfvo type="percent" val="80"/>
          </iconSet>
        </cfRule>
        <cfRule type="iconSet" priority="2">
          <iconSet iconSet="4Arrows">
            <cfvo type="percent" val="0"/><cfvo type="percent" val="25"/><cfvo type="percent" val="50"/>
            <cfvo type="percent" val="75"/><cfvo type="percent" val="90"/>
          </iconSet>
        </cfRule>
      </conditionalFormatting>
    </worksheet>)");
  auto cfs = read_conditional_formats(doc.child("worksheet"));
  ASSERT_TRUE(cfs);
  const cf::IconSetSpec& three = *cfs.value()[0].rules[0].icon_set;
  ASSERT_EQ(three.thresholds.size(), 2U);
  EXPECT_EQ(three.thresholds[1].value, "40");
  const cf::IconSetSpec& four = *cfs.value()[0].rules[1].icon_set;
  ASSERT_EQ(four.thresholds.size(), 3U);
  EXPECT_EQ(four.thresholds[2].value, "75");
}

TEST(CFReader, AnIconSetKeepsOnlyTheBoundariesItHasIconsFor) {
  pugi::xml_document doc = Load(R"(
    <worksheet>
      <conditionalFormatting sqref="A1:A10">
        <cfRule type="iconSet" priority="1">
          <iconSet iconSet="3Arrows">
            <cfvo type="percent" val="0"/><cfvo type="percent" val="25"/><cfvo type="percent" val="50"/>
            <cfvo type="percent" val="75"/>
          </iconSet>
        </cfRule>
      </conditionalFormatting>
    </worksheet>)");
  auto cfs = read_conditional_formats(doc.child("worksheet"));
  ASSERT_TRUE(cfs);
  const cf::IconSetSpec& icons = *cfs.value()[0].rules[0].icon_set;
  EXPECT_EQ(icons.floor.value, "0");
  ASSERT_EQ(icons.thresholds.size(), 2u);
  EXPECT_EQ(icons.thresholds[0].value, "25");
  EXPECT_EQ(icons.thresholds[1].value, "50");
}

}  // namespace
}  // namespace formulon::io
