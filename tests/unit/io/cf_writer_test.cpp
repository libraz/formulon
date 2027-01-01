//
// Round-trip unit tests for the OOXML conditional-formatting writer.
// Each test builds a `cf::ConditionalFormat` model in memory, emits the
// XML via `write_conditional_formattings`, wraps the result in a
// `<worksheet>` shell, parses it via `read_conditional_formats`, and
// asserts the parsed list matches the input bit-for-bit.

#include "io/cf_writer.h"

#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <utility>
#include <vector>

#include "cf/cf_types.h"
#include "gtest/gtest.h"
#include "io/cf_overlay.h"
#include "io/cf_reader.h"
#include "io/ooxml_reader.h"
#include "io/ooxml_writer.h"
#include "io/styles_writer.h"
#include "io/xlsb/reader.h"
#include "io/xlsb/writer.h"
#include "pugixml.hpp"
#include "styles.h"
#include "utils/error.h"
#include "workbook.h"

namespace formulon::io {
namespace {

/// Stands in for the package's `<dxfs>` record count. Large enough that
/// every `dxf_id` these tests set resolves, so only the test that targets
/// the bound sees it engage.
constexpr std::size_t kDxfCount = 8;

std::vector<cf::ConditionalFormat> RoundTrip(const std::vector<cf::ConditionalFormat>& input) {
  std::string xml = "<worksheet>";
  xml.append(write_conditional_formattings(input, kDxfCount, default_excel_profile().host));
  xml.append("</worksheet>");
  pugi::xml_document doc;
  pugi::xml_parse_result rc = doc.load_string(xml.c_str());
  EXPECT_TRUE(rc) << rc.description();
  auto out_or = read_conditional_formats(doc.child("worksheet"));
  EXPECT_TRUE(static_cast<bool>(out_or));
  return std::move(out_or.value());
}

TEST(CFWriter, EmptyListProducesEmptyString) {
  std::vector<cf::ConditionalFormat> input;
  EXPECT_TRUE(write_conditional_formattings(input, kDxfCount, default_excel_profile().host).empty());
}

TEST(CFWriter, CellIsRuleRoundTrips) {
  cf::ConditionalFormat cf{};
  cf.sqref.push_back({{0, 0}, {9, 0}});
  cf::CFRule r;
  r.type = cf::RuleType::CellIs;
  r.priority = 1;
  r.stop_if_true = true;
  r.dxf_id = 3u;
  r.op = cf::CellIsOperator::GreaterThan;
  r.formula1 = "10";
  cf.rules.push_back(std::move(r));

  auto out = RoundTrip({cf});
  ASSERT_EQ(out.size(), 1u);
  ASSERT_EQ(out[0].sqref.size(), 1u);
  EXPECT_EQ(out[0].sqref[0], cf::CFCellRange({{0, 0}, {9, 0}}));
  ASSERT_EQ(out[0].rules.size(), 1u);
  EXPECT_EQ(out[0].rules[0].type, cf::RuleType::CellIs);
  EXPECT_EQ(out[0].rules[0].priority, 1);
  EXPECT_TRUE(out[0].rules[0].stop_if_true);
  EXPECT_EQ(out[0].rules[0].dxf_id.value(), 3u);
  EXPECT_EQ(out[0].rules[0].op.value(), cf::CellIsOperator::GreaterThan);
  EXPECT_EQ(out[0].rules[0].formula1.value(), "10");
}

TEST(CFWriter, CellIsBetweenTwoFormulasRoundTrips) {
  cf::ConditionalFormat cf{};
  cf.sqref.push_back({{1, 1}, {4, 1}});
  cf::CFRule r;
  r.type = cf::RuleType::CellIs;
  r.op = cf::CellIsOperator::Between;
  r.formula1 = "10";
  r.formula2 = "20";
  r.dxf_id = 0u;
  cf.rules.push_back(std::move(r));

  auto out = RoundTrip({cf});
  EXPECT_EQ(out[0].rules[0].formula1.value(), "10");
  EXPECT_EQ(out[0].rules[0].formula2.value(), "20");
  EXPECT_EQ(out[0].rules[0].op.value(), cf::CellIsOperator::Between);
}

// Mac Excel 365 saves a rule holding only a second formula with no formula element.
TEST(CFWriter, SecondFormulaWithoutAFirstIsNotWritten) {
  cf::ConditionalFormat cf{};
  cf.sqref.push_back({{0, 0}, {5, 0}});
  cf::CFRule r;
  r.type = cf::RuleType::CellIs;
  r.op = cf::CellIsOperator::Between;
  r.formula2 = "4";
  r.dxf_id = 0u;
  cf.rules.push_back(std::move(r));

  const std::string xml = write_conditional_formattings({cf}, kDxfCount, default_excel_profile().host);
  EXPECT_EQ(xml.find("<formula"), std::string::npos) << xml;
  auto out = RoundTrip({cf});
  EXPECT_FALSE(out[0].rules[0].formula1.has_value());
  EXPECT_FALSE(out[0].rules[0].formula2.has_value());
}

// Mac Excel 365 states xml:space on a rule's formula that starts with a space, and drops the space without it.
TEST(CFWriter, LeadingSpaceOfAFormulaIsKept) {
  cf::ConditionalFormat cf{};
  cf.sqref.push_back({{0, 0}, {5, 0}});
  cf::CFRule r;
  r.type = cf::RuleType::CellIs;
  r.op = cf::CellIsOperator::Between;
  r.formula1 = " SUM(A1,1)";
  r.formula2 = "10+ SUM(A1,1)";
  r.dxf_id = 0u;
  cf.rules.push_back(std::move(r));

  const std::string xml = write_conditional_formattings({cf}, kDxfCount, default_excel_profile().host);
  EXPECT_NE(xml.find("<formula xml:space=\"preserve\"> SUM(A1,1)</formula><formula>10+ SUM(A1,1)</formula>"),
            std::string::npos)
      << xml;
  auto out = RoundTrip({cf});
  EXPECT_EQ(out[0].rules[0].formula1.value(), " SUM(A1,1)");
  EXPECT_EQ(out[0].rules[0].formula2.value(), "10+ SUM(A1,1)");
}

TEST(CFWriter, FirstFormulaWithoutASecondIsWritten) {
  cf::ConditionalFormat cf{};
  cf.sqref.push_back({{0, 0}, {5, 0}});
  cf::CFRule r;
  r.type = cf::RuleType::CellIs;
  r.op = cf::CellIsOperator::Between;
  r.formula1 = "2";
  r.dxf_id = 0u;
  cf.rules.push_back(std::move(r));

  const std::string xml = write_conditional_formattings({cf}, kDxfCount, default_excel_profile().host);
  EXPECT_NE(xml.find("<formula>2</formula>"), std::string::npos) << xml;
  auto out = RoundTrip({cf});
  EXPECT_EQ(out[0].rules[0].formula1.value(), "2");
  EXPECT_FALSE(out[0].rules[0].formula2.has_value());
}

TEST(CFWriter, ExpressionFormulaIsXmlEscaped) {
  cf::ConditionalFormat cf{};
  cf.sqref.push_back({{0, 0}, {0, 0}});
  cf::CFRule r;
  r.type = cf::RuleType::Expression;
  r.formula1 = "A1>5 & B1<10";  // literal `&` must escape
  r.dxf_id = 0u;
  cf.rules.push_back(std::move(r));

  auto out = RoundTrip({cf});
  EXPECT_EQ(out[0].rules[0].formula1.value(), "A1>5 & B1<10");
}

TEST(CFWriter, SqrefSingleCellEmitsShortForm) {
  cf::ConditionalFormat cf{};
  cf.sqref.push_back({{0, 0}, {0, 0}});
  cf.sqref.push_back({{4, 3}, {14, 3}});
  cf::CFRule r;
  r.type = cf::RuleType::Expression;
  r.formula1 = "A1=0";
  r.dxf_id = 0u;
  cf.rules.push_back(std::move(r));

  std::string xml = write_conditional_formattings({cf}, kDxfCount, default_excel_profile().host);
  // Single-cell range emits as plain "A1", not "A1:A1".
  EXPECT_NE(xml.find("sqref=\"A1 D5:D15\""), std::string::npos) << xml;

  auto out = RoundTrip({cf});
  ASSERT_EQ(out[0].sqref.size(), 2u);
  EXPECT_EQ(out[0].sqref[0], cf::CFCellRange({{0, 0}, {0, 0}}));
  EXPECT_EQ(out[0].sqref[1], cf::CFCellRange({{4, 3}, {14, 3}}));
}

TEST(CFWriter, FullColumnSqrefIsSpelledByItsCornersAndRoundTrips) {
  cf::ConditionalFormat cf{};
  // Whole column A (full row extent), and whole columns B:C.
  cf.sqref.push_back({{0, 0}, {cf::kCfMaxRows - 1U, 0}});
  cf.sqref.push_back({{0, 1}, {cf::kCfMaxRows - 1U, 2}});
  cf::CFRule r;
  r.type = cf::RuleType::Expression;
  r.formula1 = "A1=0";
  r.dxf_id = 0u;
  cf.rules.push_back(std::move(r));

  std::string xml = write_conditional_formattings({cf}, kDxfCount, default_excel_profile().host);
  EXPECT_NE(xml.find("sqref=\"A1:A1048576 B1:C1048576\""), std::string::npos) << xml;

  auto out = RoundTrip({cf});
  ASSERT_EQ(out[0].sqref.size(), 2u);
  EXPECT_TRUE(out[0].sqref[0].is_full_col());
  EXPECT_EQ(out[0].sqref[0], cf.sqref[0]);
  EXPECT_EQ(out[0].sqref[1], cf.sqref[1]);
}

TEST(CFWriter, FullRowSqrefIsSpelledByItsCornersAndRoundTrips) {
  cf::ConditionalFormat cf{};
  // Whole row 3 (full column extent).
  cf.sqref.push_back({{2, 0}, {2, cf::kCfMaxCols - 1U}});
  cf::CFRule r;
  r.type = cf::RuleType::Expression;
  r.formula1 = "A1=0";
  r.dxf_id = 0u;
  cf.rules.push_back(std::move(r));

  std::string xml = write_conditional_formattings({cf}, kDxfCount, default_excel_profile().host);
  EXPECT_NE(xml.find("sqref=\"A3:XFD3\""), std::string::npos) << xml;

  auto out = RoundTrip({cf});
  ASSERT_EQ(out[0].sqref.size(), 1u);
  EXPECT_TRUE(out[0].sqref[0].is_full_row());
  EXPECT_EQ(out[0].sqref[0], cf.sqref[0]);
}

TEST(CFWriter, ColorScaleAutoThresholdIsRefused) {
  for (const cf::CfvoType auto_type : {cf::CfvoType::AutoMin, cf::CfvoType::AutoMax}) {
    cf::CFRule r;
    r.type = cf::RuleType::ColorScale;
    r.priority = 1;
    cf::ColorScaleSpec s;
    s.thresholds = {{auto_type, "", true}, {cf::CfvoType::Max, "", true}};
    s.colors = {{255, 0, 0, 255}, {0, 255, 0, 255}};
    r.color_scale = std::move(s);
    cf::ConditionalFormat format;
    format.sqref = {cf::CFCellRange{{0, 0}, {9, 0}}};
    format.rules.push_back(std::move(r));
    Workbook wb = Workbook::create_empty();
    wb.add_sheet("Sheet1");
    wb.sheet(0).mutable_conditional_formats().push_back(std::move(format));
    auto written = write_ooxml(wb);
    ASSERT_FALSE(static_cast<bool>(written));
    EXPECT_EQ(written.error().code, FormulonErrorCode::kInvalidArgument) << written.error().message();
  }
}

TEST(CFWriter, IconSetAutoThresholdIsRefused) {
  for (const bool on_floor : {true, false}) {
    for (const cf::CfvoType auto_type : {cf::CfvoType::AutoMin, cf::CfvoType::AutoMax}) {
      cf::CFRule r;
      r.type = cf::RuleType::IconSet;
      r.priority = 1;
      cf::IconSetSpec s;
      s.floor = {cf::CfvoType::Percent, "0", true};
      s.thresholds = {{cf::CfvoType::Percent, "33", true}, {cf::CfvoType::Percent, "67", true}};
      (on_floor ? s.floor : s.thresholds[0]).type = auto_type;
      r.icon_set = std::move(s);
      cf::ConditionalFormat format;
      format.sqref = {cf::CFCellRange{{0, 0}, {9, 0}}};
      format.rules.push_back(std::move(r));
      Workbook wb = Workbook::create_empty();
      wb.add_sheet("Sheet1");
      wb.sheet(0).mutable_conditional_formats().push_back(std::move(format));
      auto written = write_ooxml(wb);
      ASSERT_FALSE(static_cast<bool>(written));
      EXPECT_EQ(written.error().code, FormulonErrorCode::kInvalidArgument) << written.error().message();
      EXPECT_EQ(written.error().message(),
                "XLSX icon set threshold must be a number, percent, percentile, minimum, maximum or formula");
    }
  }
}

TEST(CFWriter, ColorScaleThreeStopRoundTrips) {
  cf::ConditionalFormat cf{};
  cf.sqref.push_back({{0, 0}, {9, 0}});
  cf::CFRule r;
  r.type = cf::RuleType::ColorScale;
  cf::ColorScaleSpec s;
  s.thresholds.push_back({cf::CfvoType::Min, "", true});
  s.thresholds.push_back({cf::CfvoType::Percentile, "50", true});
  s.thresholds.push_back({cf::CfvoType::Max, "", true});
  s.colors.push_back({255, 0, 0, 255});
  s.colors.push_back({255, 255, 0, 255});
  s.colors.push_back({0, 255, 0, 255});
  r.color_scale = std::move(s);
  cf.rules.push_back(std::move(r));

  auto out = RoundTrip({cf});
  ASSERT_TRUE(out[0].rules[0].color_scale.has_value());
  EXPECT_EQ(out[0].rules[0].color_scale->thresholds.size(), 3u);
  EXPECT_EQ(out[0].rules[0].color_scale->thresholds[1].type, cf::CfvoType::Percentile);
  EXPECT_EQ(out[0].rules[0].color_scale->thresholds[1].value, "50");
  EXPECT_EQ(out[0].rules[0].color_scale->colors[0], cf::Color({255, 0, 0, 255}));
  EXPECT_EQ(out[0].rules[0].color_scale->colors[1], cf::Color({255, 255, 0, 255}));
  EXPECT_EQ(out[0].rules[0].color_scale->colors[2], cf::Color({0, 255, 0, 255}));
}

TEST(CFWriter, DataBarRoundTrips) {
  cf::ConditionalFormat cf{};
  cf.sqref.push_back({{0, 2}, {9, 2}});
  cf::CFRule r;
  r.type = cf::RuleType::DataBar;
  cf::DataBarSpec d;
  d.min = {cf::CfvoType::Min, "", true};
  d.max = {cf::CfvoType::Max, "", true};
  d.fill = {0x63, 0x8E, 0xC6, 255};
  d.min_length_pct = 20;
  d.max_length_pct = 80;
  d.show_value = false;
  r.data_bar = std::move(d);
  cf.rules.push_back(std::move(r));

  auto out = RoundTrip({cf});
  ASSERT_TRUE(out[0].rules[0].data_bar.has_value());
  EXPECT_EQ(out[0].rules[0].data_bar->fill, cf::Color({0x63, 0x8E, 0xC6, 255}));
  EXPECT_EQ(out[0].rules[0].data_bar->min_length_pct, 20u);
  EXPECT_EQ(out[0].rules[0].data_bar->max_length_pct, 80u);
  EXPECT_FALSE(out[0].rules[0].data_bar->show_value);
}

TEST(CFWriter, IconSetReverseAndPercentRoundTrip) {
  // Three_TrafficLights2 is a 3-icon set: the floor plus N-1 = 2
  // boundaries, emitted as N = 3 `<cfvo>` elements as Excel writes them.
  cf::ConditionalFormat cf{};
  cf.sqref.push_back({{0, 3}, {9, 3}});
  cf::CFRule r;
  r.type = cf::RuleType::IconSet;
  cf::IconSetSpec i;
  i.name = cf::IconSetName::Three_TrafficLights2;
  i.reverse = true;
  i.percent = false;
  i.thresholds.push_back({cf::CfvoType::Number, "50", true});
  i.thresholds.push_back({cf::CfvoType::Number, "100", false});  // gte=0
  r.icon_set = std::move(i);
  cf.rules.push_back(std::move(r));

  std::string xml = write_conditional_formattings({cf}, kDxfCount, default_excel_profile().host);
  // The default floor (percent 0) plus the 2 boundaries: 3 `<cfvo>`
  // elements for the 3-icon set. `gte` is omitted when true (the default)
  // and emitted as `gte="0"` only when false.
  EXPECT_NE(xml.find(R"(<cfvo type="percent" val="0"/>)"), std::string::npos) << xml;
  EXPECT_NE(xml.find(R"(<cfvo type="num" val="50"/>)"), std::string::npos) << xml;
  EXPECT_NE(xml.find(R"(<cfvo type="num" val="100" gte="0"/>)"), std::string::npos) << xml;

  auto out = RoundTrip({cf});
  ASSERT_TRUE(out[0].rules[0].icon_set.has_value());
  EXPECT_EQ(out[0].rules[0].icon_set->name, cf::IconSetName::Three_TrafficLights2);
  EXPECT_TRUE(out[0].rules[0].icon_set->reverse);
  EXPECT_FALSE(out[0].rules[0].icon_set->percent);
  EXPECT_EQ(out[0].rules[0].icon_set->floor.type, cf::CfvoType::Percent);
  EXPECT_EQ(out[0].rules[0].icon_set->floor.value, "0");
  ASSERT_EQ(out[0].rules[0].icon_set->thresholds.size(), 2u);
  EXPECT_EQ(out[0].rules[0].icon_set->thresholds[0].value, "50");
  EXPECT_TRUE(out[0].rules[0].icon_set->thresholds[0].gte);
  EXPECT_EQ(out[0].rules[0].icon_set->thresholds[1].value, "100");
  EXPECT_FALSE(out[0].rules[0].icon_set->thresholds[1].gte);
}

TEST(CFWriter, IconSetFloorRoundTrips) {
  cf::ConditionalFormat cf{};
  cf.sqref.push_back({{0, 0}, {9, 0}});
  cf::CFRule r;
  r.type = cf::RuleType::IconSet;
  cf::IconSetSpec i;
  i.name = cf::IconSetName::Three_Flags;
  i.floor = {cf::CfvoType::Formula, "$F$1", false};
  i.thresholds.push_back({cf::CfvoType::Number, "7", true});
  i.thresholds.push_back({cf::CfvoType::Number, "9", true});
  r.icon_set = std::move(i);
  cf.rules.push_back(std::move(r));

  const std::string xml = write_conditional_formattings({cf}, kDxfCount, default_excel_profile().host);
  EXPECT_NE(xml.find(R"(<cfvo type="formula" val="$F$1" gte="0"/>)"), std::string::npos) << xml;
  auto out = RoundTrip({cf});
  ASSERT_TRUE(out[0].rules[0].icon_set.has_value());
  EXPECT_EQ(out[0].rules[0].icon_set->floor.type, cf::CfvoType::Formula);
  EXPECT_EQ(out[0].rules[0].icon_set->floor.value, "$F$1");
  EXPECT_FALSE(out[0].rules[0].icon_set->floor.gte);
}

TEST(CFWriter, Top10RoundTrip) {
  cf::ConditionalFormat cf{};
  cf.sqref.push_back({{0, 0}, {99, 0}});
  cf::CFRule r;
  r.type = cf::RuleType::Top10;
  r.rank = 5;
  r.percent = true;
  r.bottom = true;
  r.dxf_id = 0u;
  cf.rules.push_back(std::move(r));

  auto out = RoundTrip({cf});
  EXPECT_EQ(out[0].rules[0].type, cf::RuleType::Top10);
  EXPECT_EQ(out[0].rules[0].rank.value(), 5);
  EXPECT_TRUE(out[0].rules[0].percent);
  EXPECT_TRUE(out[0].rules[0].bottom);
}

TEST(CFWriter, AboveAverageRoundTrip) {
  cf::ConditionalFormat cf{};
  cf.sqref.push_back({{0, 1}, {49, 1}});
  cf::CFRule r;
  r.type = cf::RuleType::AboveAverage;
  r.above_average = false;
  r.equal_average = true;
  r.std_dev = 2.0;
  r.dxf_id = 0u;
  cf.rules.push_back(std::move(r));

  auto out = RoundTrip({cf});
  EXPECT_FALSE(out[0].rules[0].above_average);
  EXPECT_TRUE(out[0].rules[0].equal_average);
  ASSERT_TRUE(out[0].rules[0].std_dev.has_value());
  EXPECT_EQ(out[0].rules[0].std_dev.value(), 2.0);
}

TEST(CFWriter, AboveAverageStdDevKeepsEveryDigit) {
  for (const double std_dev : {1.23456789, 1234567.0}) {
    SCOPED_TRACE(std_dev);
    cf::ConditionalFormat cf{};
    cf.sqref.push_back({{0, 1}, {49, 1}});
    cf::CFRule r;
    r.type = cf::RuleType::AboveAverage;
    r.std_dev = std_dev;
    r.dxf_id = 0u;
    cf.rules.push_back(std::move(r));
    auto out = RoundTrip({cf});
    ASSERT_TRUE(out[0].rules[0].std_dev.has_value());
    EXPECT_EQ(out[0].rules[0].std_dev.value(), std_dev);
  }
}

TEST(CFWriter, ContainsTextRoundTrip) {
  cf::ConditionalFormat cf{};
  cf.sqref.push_back({{0, 0}, {9, 0}});
  cf::CFRule r;
  r.type = cf::RuleType::ContainsText;
  r.text = "error";
  r.dxf_id = 0u;
  cf.rules.push_back(std::move(r));

  auto out = RoundTrip({cf});
  EXPECT_EQ(out[0].rules[0].type, cf::RuleType::ContainsText);
  EXPECT_EQ(out[0].rules[0].text.value(), "error");
}

TEST(CFWriter, ContainsTextWithNewlineIsAttributeEscaped) {
  // `text=` is an attribute value; a literal embedded newline would be
  // normalised away by any conforming XML parser on reload. The writer
  // must emit a character reference instead of the raw byte, and the
  // round trip through the reader must still recover the exact string.
  cf::ConditionalFormat cf{};
  cf.sqref.push_back({{0, 0}, {9, 0}});
  cf::CFRule r;
  r.type = cf::RuleType::ContainsText;
  r.text = "line one\nline two";
  r.dxf_id = 0u;
  cf.rules.push_back(std::move(r));

  const std::string xml = write_conditional_formattings({cf}, kDxfCount, default_excel_profile().host);
  EXPECT_NE(xml.find("text=\"line one&#10;line two\""), std::string::npos) << xml;

  auto out = RoundTrip({cf});
  EXPECT_EQ(out[0].rules[0].text.value(), "line one\nline two");
}

TEST(CFWriter, TimePeriodRoundTrip) {
  cf::ConditionalFormat cf{};
  cf.sqref.push_back({{0, 0}, {0, 0}});
  cf::CFRule r;
  r.type = cf::RuleType::TimePeriod;
  r.time_period = cf::TimePeriod::LastWeek;
  r.dxf_id = 0u;
  cf.rules.push_back(std::move(r));

  auto out = RoundTrip({cf});
  EXPECT_EQ(out[0].rules[0].type, cf::RuleType::TimePeriod);
  EXPECT_EQ(out[0].rules[0].time_period.value(), cf::TimePeriod::LastWeek);
}

TEST(CFWriter, IdOnARuleWithNoExtensionPayloadIsNotEmitted) {
  // `CT_CfRule` has no `id` attribute and a rule with nothing in the x14
  // extension has nothing to link to, so the id stays an in-memory
  // handle. Emitting it would put a non-schema attribute in the file
  // that Excel strips on its next save anyway.
  cf::ConditionalFormat cf{};
  cf.sqref.push_back({{0, 0}, {0, 0}});
  cf::CFRule r;
  r.type = cf::RuleType::CellIs;
  r.op = cf::CellIsOperator::Equal;
  r.formula1 = "0";
  r.id = "{12345678-90AB-CDEF-1234-567890ABCDEF}";
  r.dxf_id = 0u;
  cf.rules.push_back(std::move(r));

  const std::string xml = write_conditional_formattings({cf}, kDxfCount, default_excel_profile().host);
  EXPECT_EQ(xml.find("12345678-90AB-CDEF-1234-567890ABCDEF"), std::string::npos) << xml;
  EXPECT_TRUE(RoundTrip({cf})[0].rules[0].id.empty());
}

TEST(CFWriter, RuleExtLstRoundTrips) {
  cf::ConditionalFormat cf{};
  cf.sqref.push_back({{0, 0}, {9, 0}});
  cf::CFRule r;
  r.type = cf::RuleType::DataBar;
  cf::DataBarSpec d;
  d.min = {cf::CfvoType::Min, "", true};
  d.max = {cf::CfvoType::Max, "", true};
  d.fill = {0x63, 0x8E, 0xC6, 255};
  r.data_bar = std::move(d);
  r.id = "{5A9D8B1C-3E4F-4A2B-9C1D-1234567890AB}";
  r.ext_lst_raw =
      "<extLst><ext uri=\"{B025F937-C7B1-47D3-B67F-A62EFF666E3E}\" "
      "xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\">"
      "<x14:id>{5A9D8B1C-3E4F-4A2B-9C1D-1234567890AB}</x14:id></ext></extLst>";
  cf.rules.push_back(std::move(r));

  std::string xml = write_conditional_formattings({cf}, kDxfCount, default_excel_profile().host);
  EXPECT_NE(xml.find("<x14:id>{5A9D8B1C-3E4F-4A2B-9C1D-1234567890AB}</x14:id>"), std::string::npos) << xml;

  auto out = RoundTrip({cf});
  ASSERT_EQ(out.size(), 1u);
  ASSERT_EQ(out[0].rules.size(), 1u);
  ASSERT_TRUE(out[0].rules[0].ext_lst_raw.has_value());
  EXPECT_NE(out[0].rules[0].ext_lst_raw->find("5A9D8B1C-3E4F-4A2B-9C1D-1234567890AB"), std::string::npos)
      << *out[0].rules[0].ext_lst_raw;
}

TEST(CFWriter, ConditionalFormattingBlockExtLstRoundTrips) {
  cf::ConditionalFormat cf{};
  cf.sqref.push_back({{0, 0}, {9, 0}});
  cf::CFRule r;
  r.type = cf::RuleType::Expression;
  r.formula1 = "A1=0";
  r.dxf_id = 0u;
  cf.rules.push_back(std::move(r));
  cf.ext_lst_raw = "<extLst><ext uri=\"{some-future-extension}\"><futureThing/></ext></extLst>";

  std::string xml = write_conditional_formattings({cf}, kDxfCount, default_excel_profile().host);
  EXPECT_NE(xml.find("<futureThing/>"), std::string::npos) << xml;

  auto out = RoundTrip({cf});
  ASSERT_EQ(out.size(), 1u);
  ASSERT_TRUE(out[0].ext_lst_raw.has_value());
  EXPECT_NE(out[0].ext_lst_raw->find("futureThing"), std::string::npos) << *out[0].ext_lst_raw;
}

TEST(CFWriter, PivotScopeRoundTrips) {
  cf::ConditionalFormat cf{};
  cf.sqref.push_back({{0, 0}, {9, 0}});
  cf.pivot_scope = true;
  cf::CFRule r;
  r.type = cf::RuleType::Expression;
  r.formula1 = "A1=0";
  r.dxf_id = 0u;
  cf.rules.push_back(std::move(r));

  auto out = RoundTrip({cf});
  EXPECT_TRUE(out[0].pivot_scope);
}

TEST(CFWriter, MultipleBlocksAndRulesPreserveOrder) {
  cf::ConditionalFormat a{};
  a.sqref.push_back({{0, 0}, {9, 0}});
  cf::CFRule r1;
  r1.type = cf::RuleType::CellIs;
  r1.op = cf::CellIsOperator::GreaterThan;
  r1.formula1 = "50";
  r1.priority = 1;
  r1.dxf_id = 0u;
  cf::CFRule r2;
  r2.type = cf::RuleType::CellIs;
  r2.op = cf::CellIsOperator::LessThan;
  r2.formula1 = "10";
  r2.priority = 2;
  r2.dxf_id = 1u;
  a.rules.push_back(std::move(r1));
  a.rules.push_back(std::move(r2));

  cf::ConditionalFormat b{};
  b.sqref.push_back({{0, 1}, {9, 1}});
  cf::CFRule r3;
  r3.type = cf::RuleType::Expression;
  r3.formula1 = "$A1=0";
  r3.priority = 3;
  r3.dxf_id = 2u;
  b.rules.push_back(std::move(r3));

  auto out = RoundTrip({a, b});
  ASSERT_EQ(out.size(), 2u);
  ASSERT_EQ(out[0].rules.size(), 2u);
  EXPECT_EQ(out[0].rules[0].priority, 1);
  EXPECT_EQ(out[0].rules[1].priority, 2);
  ASSERT_EQ(out[1].rules.size(), 1u);
  EXPECT_EQ(out[1].rules[0].priority, 3);
  EXPECT_EQ(out[1].rules[0].formula1.value(), "$A1=0");
}

TEST(CFWriter, AllRuleTypesRoundTrip) {
  // One block per rule type; ensures the type-string mapping is
  // correct for every member of the RuleType enum. Some types cannot
  // be tested with `read_conditional_formats` round-trip because they
  // have no payload (containsBlanks / notContainsBlanks /
  // containsErrors / notContainsErrors / duplicateValues /
  // uniqueValues); for those we only verify the substring is present.
  cf::ConditionalFormat cf{};
  cf.sqref.push_back({{0, 0}, {0, 0}});

  // Run one type at a time.
  for (auto type :
       {cf::RuleType::Expression, cf::RuleType::CellIs, cf::RuleType::ColorScale, cf::RuleType::DataBar,
        cf::RuleType::IconSet, cf::RuleType::Top10, cf::RuleType::AboveAverage, cf::RuleType::ContainsText,
        cf::RuleType::NotContainsText, cf::RuleType::BeginsWith, cf::RuleType::EndsWith, cf::RuleType::ContainsBlanks,
        cf::RuleType::NotContainsBlanks, cf::RuleType::ContainsErrors, cf::RuleType::NotContainsErrors,
        cf::RuleType::TimePeriod, cf::RuleType::DuplicateValues, cf::RuleType::UniqueValues}) {
    cf.rules.clear();
    cf::CFRule r;
    r.type = type;
    r.dxf_id = 0u;
    if (type == cf::RuleType::CellIs) {
      r.op = cf::CellIsOperator::Equal;
      r.formula1 = "0";
    } else if (type == cf::RuleType::TimePeriod) {
      r.time_period = cf::TimePeriod::Today;
    } else if (type == cf::RuleType::ContainsText || type == cf::RuleType::NotContainsText ||
               type == cf::RuleType::BeginsWith || type == cf::RuleType::EndsWith) {
      r.text = "x";
    }
    cf.rules.push_back(std::move(r));

    auto out = RoundTrip({cf});
    ASSERT_EQ(out.size(), 1u) << "type=" << static_cast<int>(type);
    ASSERT_EQ(out[0].rules.size(), 1u) << "type=" << static_cast<int>(type);
    EXPECT_EQ(out[0].rules[0].type, type) << "type=" << static_cast<int>(type);
  }
}

// Excel treats a `dxfId` its `<dxfs>` table cannot resolve as package
// corruption and repairs the sheet by discarding *all* of its conditional
// formatting. Emitting the attribute is therefore strictly worse than
// dropping it: the rule survives, only its differential format is lost.
TEST(CFWriter, DxfIdBeyondTheDxfsTableIsNotEmitted) {
  cf::ConditionalFormat cf{};
  cf.sqref.push_back({{0, 0}, {9, 0}});
  cf::CFRule in_range{};
  in_range.type = cf::RuleType::CellIs;
  in_range.priority = 1;
  in_range.op = cf::CellIsOperator::GreaterThan;
  in_range.formula1 = "5";
  in_range.dxf_id = 1u;
  cf::CFRule dangling{};
  dangling.type = cf::RuleType::CellIs;
  dangling.priority = 2;
  dangling.op = cf::CellIsOperator::LessThan;
  dangling.formula1 = "0";
  dangling.dxf_id = 2u;
  cf.rules.push_back(in_range);
  cf.rules.push_back(dangling);

  const std::string xml = write_conditional_formattings({cf}, /*dxf_count=*/2u, default_excel_profile().host);
  EXPECT_NE(xml.find("dxfId=\"1\""), std::string::npos) << xml;
  EXPECT_EQ(xml.find("dxfId=\"2\""), std::string::npos) << xml;
  // The rule itself is still written; only its unresolvable format
  // reference is dropped.
  EXPECT_NE(xml.find("operator=\"lessThan\""), std::string::npos) << xml;
}

TEST(CFWriter, EveryEmittedDxfIdResolvesAgainstAnEmptyDxfsTable) {
  cf::ConditionalFormat cf{};
  cf.sqref.push_back({{0, 0}, {0, 0}});
  cf::CFRule r{};
  r.type = cf::RuleType::CellIs;
  r.priority = 1;
  r.op = cf::CellIsOperator::Equal;
  r.formula1 = "1";
  r.dxf_id = 0u;
  cf.rules.push_back(r);

  EXPECT_EQ(write_conditional_formattings({cf}, /*dxf_count=*/0u, default_excel_profile().host).find("dxfId="),
            std::string::npos);
  EXPECT_NE(write_conditional_formattings({cf}, /*dxf_count=*/1u, default_excel_profile().host).find("dxfId=\"0\""),
            std::string::npos);
}

// --- x14 data-bar extension ------------------------------------------
//
// The settings below have no legacy `<dataBar>` attribute, so they only
// survive a save if the writer builds the x14 counterpart. `RoundTrip`
// above deliberately omits the worksheet `<extLst>`, which is where that
// counterpart lives; these tests use `RoundTripWithOverlay` so a failure
// to emit either half shows up as a lost setting rather than as XML that
// merely looks right.

/// A data bar carrying every x14-only setting, so one round trip covers
/// all of them.
cf::ConditionalFormat DataBarWithExtensionSettings(std::string id) {
  cf::ConditionalFormat cf{};
  cf.sqref.push_back({{0, 0}, {4, 0}});
  cf::CFRule r;
  r.type = cf::RuleType::DataBar;
  r.id = std::move(id);
  cf::DataBarSpec d;
  // The automatic bounds an extended bar carries as Excel creates it.
  d.min = {cf::CfvoType::AutoMin, "", true};
  d.max = {cf::CfvoType::AutoMax, "", true};
  d.fill = {0x63, 0x8E, 0xC6, 255};
  d.border = cf::Color{0x00, 0x33, 0x66, 255};
  d.negative_fill = cf::Color{0xFF, 0x00, 0x00, 255};
  d.negative_border = cf::Color{0x99, 0x00, 0x00, 255};
  d.axis_position = cf::DataBarAxisPosition::Middle;
  d.axis_color = cf::Color{0x11, 0x22, 0x33, 255};
  d.gradient = false;
  d.min_length_pct = 0;
  d.max_length_pct = 100;
  r.data_bar = std::move(d);
  cf.rules.push_back(std::move(r));
  return cf;
}

/// Round trip through both halves of the save path: the legacy blocks
/// and the worksheet-level `<extLst>` the extension entries are merged
/// into. `existing_ext_lst` stands in for an overlay the source file
/// already had.
std::vector<cf::ConditionalFormat> RoundTripWithOverlay(const std::vector<cf::ConditionalFormat>& input,
                                                        const std::string& existing_ext_lst = std::string()) {
  std::string xml = "<worksheet>";
  xml.append(write_conditional_formattings(input, kDxfCount, default_excel_profile().host));
  xml.append(merge_x14_cf_entries(existing_ext_lst, input, default_excel_profile().host));
  xml.append("</worksheet>");
  pugi::xml_document doc;
  pugi::xml_parse_result rc = doc.load_string(xml.c_str());
  EXPECT_TRUE(rc) << rc.description() << "\n" << xml;
  auto out_or = read_conditional_formats(doc.child("worksheet"));
  EXPECT_TRUE(static_cast<bool>(out_or));
  return std::move(out_or.value());
}

TEST(CFWriter, ProgrammaticDataBarExtensionSettingsSurviveASaveCycle) {
  const auto input = DataBarWithExtensionSettings("{FC000000-0000-0000-0000-000000000001}");
  auto out = RoundTripWithOverlay({input});

  ASSERT_EQ(out.size(), 1u);
  ASSERT_EQ(out[0].rules.size(), 1u);
  const cf::CFRule& r = out[0].rules[0];
  EXPECT_EQ(r.id, "{FC000000-0000-0000-0000-000000000001}");
  ASSERT_TRUE(r.data_bar.has_value());
  const cf::DataBarSpec& d = r.data_bar.value();
  EXPECT_EQ(d.fill, (cf::Color{0x63, 0x8E, 0xC6, 255}));
  ASSERT_TRUE(d.border.has_value());
  EXPECT_EQ(d.border.value(), (cf::Color{0x00, 0x33, 0x66, 255}));
  EXPECT_EQ(d.negative_fill, (cf::Color{0xFF, 0x00, 0x00, 255}));
  ASSERT_TRUE(d.negative_border.has_value());
  EXPECT_EQ(d.negative_border.value(), (cf::Color{0x99, 0x00, 0x00, 255}));
  EXPECT_EQ(d.axis_position, cf::DataBarAxisPosition::Middle);
  EXPECT_EQ(d.axis_color, (cf::Color{0x11, 0x22, 0x33, 255}));
  EXPECT_FALSE(d.gradient);
  EXPECT_EQ(d.min_length_pct, 0);
  EXPECT_EQ(d.max_length_pct, 100);
}

TEST(CFWriter, DataBarExtensionIsReachedThroughTheNestedIdNotAnAttribute) {
  const auto input = DataBarWithExtensionSettings("{FC000000-0000-0000-0000-000000000001}");
  const std::string legacy = write_conditional_formattings({input}, kDxfCount, default_excel_profile().host);

  EXPECT_NE(legacy.find("<x14:id>{FC000000-0000-0000-0000-000000000001}</x14:id>"), std::string::npos) << legacy;
  EXPECT_NE(legacy.find("uri=\"{B025F937-C7B1-47D3-B67F-A62EFF666E3E}\""), std::string::npos) << legacy;
  // Excel drops both the attribute and the block it points at when it
  // re-saves a file spelled that way.
  EXPECT_EQ(legacy.find("<cfRule type=\"dataBar\" priority=\"1\" id="), std::string::npos) << legacy;
}

/// One-rule data-bar block with an id, in the shape the legacy element can
/// hold (no axis, one fill colour) until the caller changes it.
cf::ConditionalFormat LegacyShapedDataBar() {
  cf::ConditionalFormat cf{};
  cf.sqref.push_back({{0, 0}, {9, 0}});
  cf::CFRule r;
  r.type = cf::RuleType::DataBar;
  r.id = "{FC000000-0000-0000-0000-000000000007}";
  cf::DataBarSpec d;
  d.min = {cf::CfvoType::Min, "", true};
  d.max = {cf::CfvoType::Max, "", true};
  d.fill = {0x63, 0x8E, 0xC6, 255};
  d.axis_position = cf::DataBarAxisPosition::None;
  r.data_bar = std::move(d);
  cf.rules.push_back(std::move(r));
  return cf;
}

TEST(CFWriter, PlainDataBarProducesNoExtensionContent) {
  // A bar expressible in the legacy element alone must not grow an x14
  // overlay: a file that never had one would gain extension bytes on
  // every save.
  const cf::ConditionalFormat cf = LegacyShapedDataBar();
  EXPECT_TRUE(build_x14_cf_overlay_entries({cf}, default_excel_profile().host).empty());
  EXPECT_EQ(write_conditional_formattings({cf}, kDxfCount, default_excel_profile().host).find("x14:id"),
            std::string::npos);
  EXPECT_EQ(RoundTrip({cf})[0].rules[0].data_bar->axis_position, cf::DataBarAxisPosition::None);
}

TEST(CFWriter, DataBarAtTheDefaultLengthsWritesNoLengths) {
  const cf::ConditionalFormat cf = LegacyShapedDataBar();
  ASSERT_EQ(cf.rules[0].data_bar->min_length_pct, cf::kDefaultDataBarMinLengthPct);
  ASSERT_EQ(cf.rules[0].data_bar->max_length_pct, cf::kDefaultDataBarMaxLengthPct);
  const std::string xml = write_conditional_formattings({cf}, kDxfCount, default_excel_profile().host);
  EXPECT_NE(xml.find("<dataBar>"), std::string::npos) << xml;
  EXPECT_EQ(xml.find("Length="), std::string::npos) << xml;
  const auto out = RoundTrip({cf});
  EXPECT_EQ(out[0].rules[0].data_bar->min_length_pct, cf::kDefaultDataBarMinLengthPct);
  EXPECT_EQ(out[0].rules[0].data_bar->max_length_pct, cf::kDefaultDataBarMaxLengthPct);
}

TEST(CFWriter, DataBarWritesEachLengthOffItsDefault) {
  cf::ConditionalFormat cf = LegacyShapedDataBar();
  cf.rules[0].data_bar->min_length_pct = 0;
  std::string xml = write_conditional_formattings({cf}, kDxfCount, default_excel_profile().host);
  EXPECT_NE(xml.find("<dataBar minLength=\"0\">"), std::string::npos) << xml;
  // The pair 0/100 lives only in the x14 counterpart; the legacy element stays bare.
  cf.rules[0].data_bar->max_length_pct = 100;
  xml = write_conditional_formattings({cf}, kDxfCount, default_excel_profile().host);
  EXPECT_NE(xml.find("<dataBar>"), std::string::npos) << xml;
  EXPECT_EQ(xml.find("Length="), std::string::npos) << xml;
}

// A colour stated for negative bars stays one of their own, even when it is the fill.
TEST(CFWriter, AStatedNegativeFillEqualToTheFillStaysStated) {
  cf::ConditionalFormat cf = LegacyShapedDataBar();
  EXPECT_FALSE(RoundTrip({cf})[0].rules[0].data_bar->negative_fill.has_value());
  cf.rules[0].data_bar->negative_fill = cf.rules[0].data_bar->fill;
  const std::string entries = build_x14_cf_overlay_entries({cf}, default_excel_profile().host);
  EXPECT_EQ(entries.find("negativeBarColorSameAsPositive"), std::string::npos) << entries;
  EXPECT_NE(entries.find("<x14:negativeFillColor rgb=\"FF638EC6\"/>"), std::string::npos) << entries;
}

TEST(CFWriter, AutomaticAxisDataBarNeedsTheExtension) {
  // The legacy element draws no axis, so an automatic axis survives a save
  // only through the x14 counterpart, which states it by omitting the attribute.
  cf::ConditionalFormat cf = LegacyShapedDataBar();
  cf.rules[0].data_bar->axis_position = cf::DataBarAxisPosition::Automatic;
  const std::string entries = build_x14_cf_overlay_entries({cf}, default_excel_profile().host);
  ASSERT_NE(entries.find("<x14:dataBar"), std::string::npos) << entries;
  EXPECT_EQ(entries.find("axisPosition"), std::string::npos) << entries;
  EXPECT_NE(write_conditional_formattings({cf}, kDxfCount, default_excel_profile().host).find("x14:id"),
            std::string::npos);
}

// As Excel spells the element: a negative fill of the positive colour is the flag alone, another one the colour alone,
// and the colour of an axis is always stated.
TEST(CFWriter, DataBarExtensionStatesNegativeFillAndAxisAsExcelDoes) {
  cf::ConditionalFormat cf = LegacyShapedDataBar();
  cf::DataBarSpec& bar = *cf.rules[0].data_bar;
  bar.axis_position = cf::DataBarAxisPosition::Automatic;
  std::string entries = build_x14_cf_overlay_entries({cf}, default_excel_profile().host);
  EXPECT_NE(entries.find("<x14:dataBar negativeBarColorSameAsPositive=\"1\">"), std::string::npos) << entries;
  EXPECT_EQ(entries.find("negativeFillColor"), std::string::npos) << entries;
  EXPECT_NE(entries.find("<x14:axisColor rgb=\"FF000000\"/>"), std::string::npos) << entries;

  bar.negative_fill = cf::Color{0xFF, 0x00, 0x00, 255};
  entries = build_x14_cf_overlay_entries({cf}, default_excel_profile().host);
  EXPECT_NE(entries.find("<x14:dataBar>"), std::string::npos) << entries;
  EXPECT_NE(entries.find("<x14:negativeFillColor rgb=\"FFFF0000\"/><x14:axisColor rgb=\"FF000000\"/>"),
            std::string::npos)
      << entries;

  bar.axis_position = cf::DataBarAxisPosition::None;
  entries = build_x14_cf_overlay_entries({cf}, default_excel_profile().host);
  EXPECT_EQ(entries.find("axisColor"), std::string::npos) << entries;
}

// The legacy element has no automatic bound, so it carries min / max and the x14 counterpart the bound itself.
TEST(CFWriter, AutomaticBoundsAreWrittenAsLegacyMinMaxWithTheirExtension) {
  cf::ConditionalFormat format = LegacyShapedDataBar();
  format.rules[0].priority = 1;
  format.rules[0].data_bar->min = {cf::CfvoType::AutoMin, "", true};
  format.rules[0].data_bar->max = {cf::CfvoType::AutoMax, "", true};
  const std::string xml = write_conditional_formattings({format}, kDxfCount, default_excel_profile().host);
  EXPECT_NE(xml.find("<cfvo type=\"min\"/><cfvo type=\"max\"/>"), std::string::npos) << xml;
  EXPECT_EQ(xml.find("autoM"), std::string::npos) << xml;
  const std::string entries = build_x14_cf_overlay_entries({format}, default_excel_profile().host);
  EXPECT_NE(entries.find("<x14:cfvo type=\"autoMin\"/><x14:cfvo type=\"autoMax\"/>"), std::string::npos) << entries;
  for (const bool xlsb : {false, true}) {
    SCOPED_TRACE(xlsb ? "xlsb" : "xlsx");
    Workbook wb = Workbook::create();
    wb.sheet(0).mutable_conditional_formats().push_back(format);
    Workbook back = Workbook::create();
    if (xlsb) {
      const auto bytes = xlsb::write_xlsb(wb);
      ASSERT_TRUE(bytes.has_value()) << bytes.error().message();
      auto read = xlsb::read_xlsb(ByteSpan{bytes.value().data(), bytes.value().size()});
      ASSERT_TRUE(read.has_value()) << read.error().message();
      back = std::move(read.value().workbook);
    } else {
      const auto bytes = write_ooxml(wb);
      ASSERT_TRUE(bytes.has_value()) << bytes.error().message();
      auto read = read_ooxml(ByteSpan{bytes.value().data(), bytes.value().size()});
      ASSERT_TRUE(read.has_value()) << read.error().message();
      back = std::move(read.value().workbook);
    }
    const std::vector<cf::ConditionalFormat>& formats = back.sheet(0).conditional_formats();
    ASSERT_EQ(formats.size(), 1U);
    ASSERT_EQ(formats[0].rules.size(), 1U);
    ASSERT_TRUE(formats[0].rules[0].data_bar.has_value());
    EXPECT_EQ(formats[0].rules[0].data_bar->min.type, cf::CfvoType::AutoMin);
    EXPECT_EQ(formats[0].rules[0].data_bar->max.type, cf::CfvoType::AutoMax);
  }
}

TEST(CFWriter, ExtensionSqrefSpellsWholeColumnsAndRowsByTheirCorners) {
  cf::ConditionalFormat cf = LegacyShapedDataBar();
  cf.rules[0].data_bar->axis_position = cf::DataBarAxisPosition::Automatic;
  cf.sqref = {{{0, 1}, {cf::kCfMaxRows - 1U, 2}}, {{1, 3}, {1, 3}}};
  std::string entries = build_x14_cf_overlay_entries({cf}, default_excel_profile().host);
  EXPECT_NE(entries.find("<xm:sqref>B1:C1048576 D2</xm:sqref>"), std::string::npos) << entries;

  cf.sqref = {{{1, 0}, {2, cf::kCfMaxCols - 1U}}};
  entries = build_x14_cf_overlay_entries({cf}, default_excel_profile().host);
  EXPECT_NE(entries.find("<xm:sqref>A2:XFD3</xm:sqref>"), std::string::npos) << entries;
}

TEST(CFWriter, EditedModelRewritesTheLoadedOverlayAndKeepsWhatItDoesNotModel) {
  // The captured payload no longer matches the model (whose settings
  // differ from it), so the model-owned attributes and colours are
  // rewritten; thresholds and the unmodelled child stay.
  auto input = DataBarWithExtensionSettings("{5A9D8B1C-3E4F-4A2B-9C1D-1234567890AB}");
  input.rules[0].data_bar->direction = cf::DataBarDirection::LeftToRight;
  const std::string loaded =
      "<extLst><ext uri=\"{78C0D931-6437-407d-A8EE-F0AAD7539E65}\" "
      "xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\">"
      "<x14:conditionalFormattings><x14:conditionalFormatting>"
      "<x14:cfRule type=\"dataBar\" id=\"{5A9D8B1C-3E4F-4A2B-9C1D-1234567890AB}\">"
      "<x14:dataBar minLength=\"0\" maxLength=\"100\" direction=\"rightToLeft\"><x14:cfvo type=\"autoMin\"/>"
      "<x14:cfvo type=\"autoMax\"/><x14:someUnmodelledThing/></x14:dataBar></x14:cfRule>"
      "<xm:sqref>A1:A5</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>";

  const std::string merged = merge_x14_cf_entries(loaded, {input}, default_excel_profile().host);
  EXPECT_NE(merged.find("direction=\"leftToRight\""), std::string::npos) << merged;
  EXPECT_EQ(merged.find("rightToLeft"), std::string::npos) << merged;
  EXPECT_NE(merged.find("<x14:cfvo type=\"autoMin\"/>"), std::string::npos) << merged;
  EXPECT_NE(merged.find("<x14:someUnmodelledThing/>"), std::string::npos) << merged;
  EXPECT_NE(merged.find("axisPosition=\"middle\""), std::string::npos) << merged;
  EXPECT_NE(merged.find("<x14:negativeFillColor rgb=\"FFFF0000\"/>"), std::string::npos) << merged;
  EXPECT_EQ(merged.find("{5A9D8B1C-3E4F-4A2B-9C1D-1234567890AB}"),
            merged.rfind("{5A9D8B1C-3E4F-4A2B-9C1D-1234567890AB}"))
      << merged;

  // Merging again against the same model changes nothing further.
  EXPECT_EQ(merge_x14_cf_entries(merged, {input}, default_excel_profile().host), merged);
}

TEST(CFWriter, LoadedOverlayMatchingTheModelStaysByteIdentical) {
  auto input = DataBarWithExtensionSettings("{5A9D8B1C-3E4F-4A2B-9C1D-1234567890AB}");
  cf::DataBarSpec& d = *input.rules[0].data_bar;
  d.border.reset();
  d.negative_border.reset();
  d.negative_fill.reset();
  d.axis_position = cf::DataBarAxisPosition::Automatic;
  d.axis_color = cf::Color{0, 0, 0, 255};
  d.gradient = true;
  const std::string loaded =
      "<extLst><ext uri=\"{78C0D931-6437-407d-A8EE-F0AAD7539E65}\" "
      "xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\">"
      "<x14:conditionalFormattings><x14:conditionalFormatting>"
      "<x14:cfRule type=\"dataBar\" id=\"{5A9D8B1C-3E4F-4A2B-9C1D-1234567890AB}\">"
      "<x14:dataBar minLength=\"0\" maxLength=\"100\" negativeBarColorSameAsPositive=\"1\"><x14:cfvo type=\"autoMin\"/>"
      "<x14:cfvo type=\"autoMax\"/><x14:axisColor rgb=\"FF000000\"/></x14:dataBar></x14:cfRule>"
      "<xm:sqref>A1:A5</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>";
  EXPECT_EQ(merge_x14_cf_entries(loaded, {input}, default_excel_profile().host), loaded);
}

TEST(CFWriter, ALoadedExtensionIconSetSavesOneThresholdPerIcon) {
  const std::string loaded =
      "<extLst><ext uri=\"{78C0D931-6437-407d-A8EE-F0AAD7539E65}\" "
      "xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\">"
      "<x14:conditionalFormattings><x14:conditionalFormatting "
      "xmlns:xm=\"http://schemas.microsoft.com/office/excel/2006/main\">"
      "<x14:cfRule type=\"iconSet\" priority=\"1\" id=\"{5A9D8B1C-3E4F-4A2B-9C1D-1234567890AB}\">"
      "<x14:iconSet iconSet=\"3Triangles\"><x14:cfvo type=\"percent\"><xm:f>0</xm:f></x14:cfvo>"
      "<x14:cfvo type=\"percent\"><xm:f>25</xm:f></x14:cfvo><x14:cfvo type=\"percent\"><xm:f>50</xm:f></x14:cfvo>"
      "<x14:cfvo type=\"percent\"><xm:f>75</xm:f></x14:cfvo></x14:iconSet></x14:cfRule>"
      "<xm:sqref>A1:A10</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>";
  pugi::xml_document doc;
  ASSERT_TRUE(doc.load_string(("<worksheet>" + loaded + "</worksheet>").c_str()));
  auto formats = read_conditional_formats(doc.child("worksheet"));
  ASSERT_TRUE(static_cast<bool>(formats));
  ASSERT_EQ(formats.value().size(), 1U);
  // The rule is in the model alone now: loading a sheet strips it from the captured element.
  const std::string saved = merge_x14_cf_entries(std::string(), formats.value(), default_excel_profile().host);
  std::size_t thresholds = 0;
  for (std::size_t at = saved.find("<x14:cfvo "); at != std::string::npos; at = saved.find("<x14:cfvo ", at + 1U)) {
    ++thresholds;
  }
  EXPECT_EQ(thresholds, 3U) << saved;
  EXPECT_EQ(saved.find("<xm:f>75</xm:f>"), std::string::npos) << saved;
}

TEST(CFWriter, LoadedOverlaySpellsWholeColumnsAndRowsByTheirCorners) {
  auto input = DataBarWithExtensionSettings("{5A9D8B1C-3E4F-4A2B-9C1D-1234567890AB}");
  cf::DataBarSpec& d = *input.rules[0].data_bar;
  d.border.reset();
  d.negative_border.reset();
  d.negative_fill.reset();
  d.axis_position = cf::DataBarAxisPosition::Automatic;
  d.axis_color = cf::Color{0, 0, 0, 255};
  d.gradient = true;
  const std::string loaded =
      "<extLst><ext uri=\"{78C0D931-6437-407d-A8EE-F0AAD7539E65}\" "
      "xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\">"
      "<x14:conditionalFormattings><x14:conditionalFormatting>"
      "<x14:cfRule type=\"dataBar\" id=\"{5A9D8B1C-3E4F-4A2B-9C1D-1234567890AB}\">"
      "<x14:dataBar minLength=\"0\" maxLength=\"100\"><x14:cfvo type=\"autoMin\"/>"
      "<x14:cfvo type=\"autoMax\"/></x14:dataBar></x14:cfRule>"
      "<xm:sqref>B:B 2:3</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>";
  const std::string merged = merge_x14_cf_entries(loaded, {input}, default_excel_profile().host);
  EXPECT_NE(merged.find("<xm:sqref>B1:B1048576 A2:XFD3</xm:sqref>"), std::string::npos) << merged;
  EXPECT_EQ(merge_x14_cf_entries(merged, {input}, default_excel_profile().host), merged);
}

TEST(CFWriter, RebuiltEntryJoinsAnOverlayThatBelongsToAnotherRule) {
  const auto input = DataBarWithExtensionSettings("{FC000000-0000-0000-0000-000000000001}");
  const std::string loaded =
      "<extLst><ext uri=\"{78C0D931-6437-407d-A8EE-F0AAD7539E65}\" "
      "xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\">"
      "<x14:conditionalFormattings><x14:conditionalFormatting>"
      "<x14:cfRule type=\"dataBar\" id=\"{5A9D8B1C-3E4F-4A2B-9C1D-1234567890AB}\">"
      "<x14:dataBar><x14:cfvo type=\"autoMin\"/><x14:cfvo type=\"autoMax\"/></x14:dataBar>"
      "</x14:cfRule><xm:sqref>B1:B5</xm:sqref>"
      "</x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>";

  const std::string merged = merge_x14_cf_entries(loaded, {input}, default_excel_profile().host);
  EXPECT_NE(merged.find("{5A9D8B1C-3E4F-4A2B-9C1D-1234567890AB}"), std::string::npos) << merged;
  EXPECT_NE(merged.find("{FC000000-0000-0000-0000-000000000001}"), std::string::npos) << merged;
  // One `<ext>`, not a second one alongside the existing block.
  EXPECT_EQ(merged.find("{78C0D931-6437-407d-A8EE-F0AAD7539E65}"),
            merged.rfind("{78C0D931-6437-407d-A8EE-F0AAD7539E65}"))
      << merged;
}

TEST(CFWriter, EmptyEntryListLeavesTheOverlayByteIdentical) {
  const std::string loaded = "<extLst><ext uri=\"{some-future-extension}\"><futureThing/></ext></extLst>";
  EXPECT_EQ(merge_x14_cf_entries(loaded, {}, default_excel_profile().host), loaded);
  EXPECT_TRUE(merge_x14_cf_entries(std::string(), {}, default_excel_profile().host).empty());
}

TEST(CFWriter, ExtensionEntryReusesTheRuleExtLstWhenTheRuleAlreadyHasOne) {
  // A rule can arrive with an `<extLst>` holding some other extension.
  // `CT_CfRule` allows one, so the x14 link has to join it rather than
  // be emitted as a second element.
  auto input = DataBarWithExtensionSettings("{FC000000-0000-0000-0000-000000000001}");
  input.rules[0].ext_lst_raw = "<extLst><ext uri=\"{some-future-extension}\"><futureThing/></ext></extLst>";

  const std::string legacy = write_conditional_formattings({input}, kDxfCount, default_excel_profile().host);
  EXPECT_EQ(legacy.find("<extLst>"), legacy.rfind("<extLst>")) << legacy;
  EXPECT_NE(legacy.find("<futureThing/>"), std::string::npos) << legacy;
  EXPECT_NE(legacy.find("<x14:id>{FC000000-0000-0000-0000-000000000001}</x14:id>"), std::string::npos) << legacy;
}

TEST(CFWriter, RangeWithNoA1SpellingIsDroppedFromTheSqref) {
  // The mutation API rejects an out-of-grid rectangle at set time. This
  // is the defensive half: `write_conditional_formattings` is reached
  // from the public save entry point, so a model assembled in-process
  // that still carries one must produce a well-formed reference for the
  // ranges that do have a spelling rather than halting the host process
  // or emitting an empty token.
  cf::ConditionalFormat input;
  input.sqref.push_back(cf::CFCellRange({{0, cf::kCfMaxCols}, {9, cf::kCfMaxCols}}));
  input.sqref.push_back(cf::CFCellRange({{0, 0}, {9, 0}}));
  input.sqref.push_back(cf::CFCellRange({{0, 0}, {cf::kCfMaxRows, 0}}));
  input.sqref.push_back(cf::CFCellRange({{9, 0}, {0, 0}}));
  cf::CFRule rule;
  rule.type = cf::RuleType::Expression;
  rule.priority = 1;
  rule.formula1 = "TRUE";
  input.rules.push_back(std::move(rule));

  const std::string xml = write_conditional_formattings({input}, kDxfCount, default_excel_profile().host);
  EXPECT_NE(xml.find("sqref=\"A1:A10\""), std::string::npos) << xml;

  const auto out = RoundTrip({input});
  ASSERT_EQ(out.size(), 1u);
  ASSERT_EQ(out[0].sqref.size(), 1u);
  EXPECT_EQ(out[0].sqref[0], cf::CFCellRange({{0, 0}, {9, 0}}));
}

// ---------------------------------------------------------------------------
// Rules naming another sheet live in the x14 extension alone. Expected XML is
// what Excel wrote for the same rules (structural_ref_m6 / m6b / m10b).
// ---------------------------------------------------------------------------

constexpr const char* kXmNs = "http://schemas.microsoft.com/office/excel/2006/main";

cf::CFRule ExpressionRule(std::int32_t priority, std::string formula) {
  cf::CFRule r;
  r.type = cf::RuleType::Expression;
  r.priority = priority;
  r.formula1 = std::move(formula);
  return r;
}

/// M6's C1:C3 block on Sheet2: one rule naming Sheet1, one local rule.
cf::ConditionalFormat MixedBlock() {
  cf::ConditionalFormat cf{};
  cf.sqref.push_back({{0, 2}, {2, 2}});
  cf.rules.push_back(ExpressionRule(1, "Sheet1!$A$1>0"));
  cf.rules.push_back(ExpressionRule(2, "$A$1>0"));
  return cf;
}

const CfSheetContext kSheet2{"Sheet2", 1, nullptr};

TEST(CFWriter, CrossSheetRuleLeavesTheMainElement) {
  const std::string legacy =
      write_conditional_formattings({MixedBlock()}, kDxfCount, default_excel_profile().host, nullptr, kSheet2);
  EXPECT_NE(legacy.find("<conditionalFormatting sqref=\"C1:C3\"><cfRule type=\"expression\" priority=\"2\">"
                        "<formula>$A$1&gt;0</formula></cfRule></conditionalFormatting>"),
            std::string::npos)
      << legacy;
  EXPECT_EQ(legacy.find("Sheet1!"), std::string::npos) << legacy;
  // Without a sheet name nothing is placed by reference.
  EXPECT_NE(write_conditional_formattings({MixedBlock()}, kDxfCount, default_excel_profile().host).find("Sheet1!"),
            std::string::npos);
}

TEST(CFWriter, CrossSheetRuleIsWrittenInExcelsX14Shape) {
  const std::string entries =
      build_x14_cf_overlay_entries({MixedBlock()}, default_excel_profile().host, nullptr, kSheet2);
  EXPECT_EQ(entries, std::string("<x14:conditionalFormatting xmlns:xm=\"") + kXmNs +
                         "\"><x14:cfRule type=\"expression\" priority=\"1\" "
                         "id=\"{00000000-000E-0000-0100-000001000000}\"><xm:f>Sheet1!$A$1&gt;0</xm:f><x14:dxf/>"
                         "</x14:cfRule><xm:sqref>C1:C3</xm:sqref></x14:conditionalFormatting>");
}

TEST(CFWriter, CrossSheetSecondFormulaWithoutAFirstIsNotWritten) {
  cf::ConditionalFormat cf{};
  cf.sqref.push_back({{0, 4}, {2, 4}});
  cf::CFRule r = ExpressionRule(4, "");
  r.formula1.reset();
  r.type = cf::RuleType::CellIs;
  r.op = cf::CellIsOperator::Between;
  r.formula2 = "Sheet1!$A$1";
  cf.rules.push_back(r);
  const std::string entries = build_x14_cf_overlay_entries({cf}, default_excel_profile().host, nullptr, kSheet2);
  EXPECT_NE(entries.find("<x14:cfRule type=\"cellIs\" priority=\"4\""), std::string::npos) << entries;
  EXPECT_EQ(entries.find("<xm:f>"), std::string::npos) << entries;
}

TEST(CFWriter, CrossSheetCellIsRuleKeepsExcelsAttributeOrder) {
  cf::ConditionalFormat cf{};
  cf.sqref.push_back({{0, 4}, {2, 4}});
  cf::CFRule r = ExpressionRule(4, "Sheet1!$A$1");
  r.type = cf::RuleType::CellIs;
  r.op = cf::CellIsOperator::GreaterThan;
  cf.rules.push_back(r);
  const std::string entries = build_x14_cf_overlay_entries({cf}, default_excel_profile().host, nullptr, kSheet2);
  EXPECT_NE(entries.find("<x14:cfRule type=\"cellIs\" priority=\"4\" operator=\"greaterThan\" "
                         "id=\"{00000000-000E-0000-0100-000004000000}\"><xm:f>Sheet1!$A$1</xm:f><x14:dxf/>"
                         "</x14:cfRule><xm:sqref>E1:E3</xm:sqref>"),
            std::string::npos)
      << entries;
}

TEST(CFWriter, CrossSheetRuleInlinesItsDxf) {
  DifferentialFormat dxf;
  dxf.has_font = true;
  dxf.font.has_bold = true;
  dxf.font.bold = true;
  const std::vector<DifferentialFormat> dxfs = {DifferentialFormat{}, dxf};
  cf::ConditionalFormat cf = MixedBlock();
  cf.rules[0].stop_if_true = true;
  cf.rules[0].dxf_id = 1U;
  const std::string entries =
      build_x14_cf_overlay_entries({cf}, default_excel_profile().host, nullptr, CfSheetContext{"Sheet2", 1, &dxfs});
  EXPECT_NE(entries.find("<x14:cfRule type=\"expression\" priority=\"1\" stopIfTrue=\"1\" "
                         "id=\"{00000000-000E-0000-0100-000001000000}\"><xm:f>Sheet1!$A$1&gt;0</xm:f><x14:dxf>" +
                         dxf_body_fragment(dxf) + "</x14:dxf></x14:cfRule>"),
            std::string::npos)
      << entries;
  EXPECT_NE(entries.find("<x14:dxf><font><b/>"), std::string::npos) << entries;
}

TEST(CFWriter, CrossSheetCfvoPutsAColourScaleInX14) {
  cf::ConditionalFormat cf{};
  cf.sqref.push_back({{0, 4}, {9, 4}});
  cf::CFRule r;
  r.type = cf::RuleType::ColorScale;
  r.priority = 3;
  cf::ColorScaleSpec scale;
  scale.thresholds = {{cf::CfvoType::Formula, "Sheet3!$A$1", true}, {cf::CfvoType::Max, "", true}};
  scale.colors = {cf::Color{0xFF, 0x00, 0x00, 0xFF}, cf::Color{0x00, 0xFF, 0x00, 0xFF}};
  r.color_scale = scale;
  cf.rules.push_back(r);
  EXPECT_TRUE(write_conditional_formattings({cf}, kDxfCount, default_excel_profile().host, nullptr, kSheet2).empty());
  const std::string entries = build_x14_cf_overlay_entries({cf}, default_excel_profile().host, nullptr, kSheet2);
  EXPECT_EQ(entries, std::string("<x14:conditionalFormatting xmlns:xm=\"") + kXmNs +
                         "\"><x14:cfRule type=\"colorScale\" priority=\"3\" "
                         "id=\"{00000000-000E-0000-0100-000003000000}\"><x14:colorScale><x14:cfvo type=\"formula\">"
                         "<xm:f>Sheet3!$A$1</xm:f></x14:cfvo><x14:cfvo type=\"max\"/><x14:color rgb=\"FFFF0000\"/>"
                         "<x14:color rgb=\"FF00FF00\"/></x14:colorScale></x14:cfRule><xm:sqref>E1:E10</xm:sqref>"
                         "</x14:conditionalFormatting>");
}

TEST(CFWriter, X14RuleKeepsItsOwnSheetReferencesBare) {
  // As Excel writes them (x14_formula_edit_0_base.xlsx: `Sheet2!$A$1&lt;A1`).
  cf::ConditionalFormat cf{};
  cf.sqref.push_back({{0, 0}, {0, 0}});
  cf.rules.push_back(ExpressionRule(1, "Sheet1!$A$1>SUM($B$1:$B$3)+C1"));
  const std::string entries =
      build_x14_cf_overlay_entries({cf}, default_excel_profile().host, nullptr, CfSheetContext{"My Sheet", 0, nullptr});
  EXPECT_NE(entries.find("<xm:f>Sheet1!$A$1&gt;SUM($B$1:$B$3)+C1</xm:f>"), std::string::npos) << entries;
}

TEST(CFWriter, BareRefErrorRuleIsWrittenToTheBaseElement) {
  cf::ConditionalFormat cf = MixedBlock();
  cf.rules[0].formula1 = "#REF!>0";
  cf.rules[0].id = "{00000000-000E-0000-0100-000001000000}";
  EXPECT_NE(
      write_conditional_formattings({cf}, kDxfCount, default_excel_profile().host, nullptr, kSheet2).find("#REF!"),
      std::string::npos);
  EXPECT_EQ(build_x14_cf_overlay_entries({cf}, default_excel_profile().host, nullptr, kSheet2).find("#REF!"),
            std::string::npos);
}

TEST(CFWriter, MintedIdAvoidsIdsInUse) {
  const std::string entries = build_x14_cf_overlay_entries({MixedBlock()}, default_excel_profile().host, nullptr,
                                                           kSheet2, {"{00000000-000E-0000-0100-000001000000}"});
  EXPECT_NE(entries.find("id=\"{00000000-000E-0000-0100-000002000000}\""), std::string::npos) << entries;
}

TEST(CFWriter, PivotScopedCrossSheetRuleCarriesPivot) {
  cf::ConditionalFormat cf = MixedBlock();
  cf.pivot_scope = true;
  EXPECT_NE(build_x14_cf_overlay_entries({cf}, default_excel_profile().host, nullptr, kSheet2)
                .find(std::string("<x14:conditionalFormatting xmlns:xm=\"") + kXmNs + "\" pivot=\"1\">"),
            std::string::npos);
}

// The extension half of a linked rule states the pivot scope of its block too.
TEST(CFWriter, PivotScopedLinkedDataBarCarriesPivot) {
  cf::ConditionalFormat cf = LegacyShapedDataBar();
  cf.rules[0].id = "{00000000-000E-0000-0100-000001000000}";
  cf.rules[0].data_bar->axis_position = cf::DataBarAxisPosition::Automatic;
  cf.pivot_scope = true;
  const std::string entries = build_x14_cf_overlay_entries({cf}, default_excel_profile().host);
  EXPECT_NE(entries.find(std::string("<x14:conditionalFormatting xmlns:xm=\"") + kXmNs +
                         "\" pivot=\"1\"><x14:cfRule type=\"dataBar\""),
            std::string::npos)
      << entries;
}

TEST(CFWriter, X14OnlyRulesReadBackIntoTheModel) {
  DifferentialFormat dxf;
  dxf.has_font = true;
  dxf.font.has_bold = true;
  dxf.font.bold = true;
  std::vector<DifferentialFormat> dxfs = {dxf};
  cf::ConditionalFormat cf = MixedBlock();
  cf.rules[0].dxf_id = 0U;
  const CfSheetContext sheet{"Sheet2", 1, &dxfs};
  std::string xml = "<worksheet>";
  xml.append(write_conditional_formattings({cf}, dxfs.size(), default_excel_profile().host, nullptr, sheet));
  xml.append(merge_x14_cf_entries(std::string(), {cf}, default_excel_profile().host, nullptr, sheet));
  xml.append("</worksheet>");
  pugi::xml_document doc;
  ASSERT_TRUE(doc.load_string(xml.c_str())) << xml;
  auto out_or = read_conditional_formats(doc.child("worksheet"), nullptr, &dxfs);
  ASSERT_TRUE(static_cast<bool>(out_or));
  const auto& out = out_or.value();
  ASSERT_EQ(out.size(), 2u);
  ASSERT_EQ(out[1].rules.size(), 1u);
  const cf::CFRule& adopted = out[1].rules[0];
  EXPECT_EQ(adopted.priority, 1);
  EXPECT_EQ(adopted.id, "{00000000-000E-0000-0100-000001000000}");
  EXPECT_EQ(adopted.formula1.value_or(""), "Sheet1!$A$1>0");
  EXPECT_EQ(adopted.dxf_id, std::optional<std::uint32_t>(0U));
  EXPECT_EQ(dxfs.size(), 1u);
  EXPECT_EQ(out[1].sqref, cf.sqref);
}

TEST(CFWriter, X14OnlyRuleOverAWholeColumnIsSpelledByCornersAndReadsBack) {
  DifferentialFormat dxf;
  dxf.has_font = true;
  dxf.font.has_bold = true;
  dxf.font.bold = true;
  std::vector<DifferentialFormat> dxfs = {dxf};
  cf::ConditionalFormat cf = MixedBlock();
  cf.rules[0].dxf_id = 0U;
  cf.sqref = {{{0, 1}, {cf::kCfMaxRows - 1U, 1}}};
  const CfSheetContext sheet{"Sheet2", 1, &dxfs};
  const std::string entries = merge_x14_cf_entries(std::string(), {cf}, default_excel_profile().host, nullptr, sheet);
  EXPECT_NE(entries.find("<xm:sqref>B1:B1048576</xm:sqref>"), std::string::npos) << entries;
  std::string xml = "<worksheet>";
  xml.append(write_conditional_formattings({cf}, dxfs.size(), default_excel_profile().host, nullptr, sheet));
  xml.append(entries);
  xml.append("</worksheet>");
  pugi::xml_document doc;
  ASSERT_TRUE(doc.load_string(xml.c_str())) << xml;
  auto out_or = read_conditional_formats(doc.child("worksheet"), nullptr, &dxfs);
  ASSERT_TRUE(static_cast<bool>(out_or));
  ASSERT_EQ(out_or.value().size(), 2u);
  ASSERT_EQ(out_or.value()[1].sqref.size(), 1u);
  EXPECT_TRUE(out_or.value()[1].sqref[0].is_full_col());
  EXPECT_EQ(out_or.value()[1].sqref, cf.sqref);
}

// A loaded threshold formula is spelled as a loaded rule formula is: each area top-left corner first.
TEST(CFWriter, LoadedThresholdFormulaIsSpelledLikeARuleFormula) {
  Workbook wb = Workbook::create();
  cf::ConditionalFormat format;
  format.sqref.push_back(cf::CFCellRange{CellAddress{0, 2}, CellAddress{2, 2}});
  cf::CFRule scale;
  scale.type = cf::RuleType::ColorScale;
  scale.priority = 1;
  scale.color_scale = cf::ColorScaleSpec{{cf::CfValueObject{cf::CfvoType::Min, "", true},
                                          cf::CfValueObject{cf::CfvoType::Formula, "SUM($B$2:$A$1)", true}},
                                         {cf::Color{0, 0, 0, 255}, cf::Color{255, 255, 255, 255}}};
  format.rules.push_back(scale);
  cf::CFRule expression;
  expression.type = cf::RuleType::Expression;
  expression.priority = 2;
  expression.formula1 = "SUM($B$2:$A$1)>0";
  format.rules.push_back(expression);
  wb.sheet(0).mutable_conditional_formats().push_back(std::move(format));
  const auto bytes = write_ooxml(wb);
  ASSERT_TRUE(bytes.has_value());
  auto read = read_ooxml(ByteSpan{bytes.value().data(), bytes.value().size()});
  ASSERT_TRUE(read.has_value()) << read.error().message();
  const std::vector<cf::ConditionalFormat>& formats = read.value().workbook.sheet(0).conditional_formats();
  ASSERT_EQ(formats.size(), 1U);
  ASSERT_EQ(formats[0].rules.size(), 2U);
  ASSERT_TRUE(formats[0].rules[0].color_scale.has_value());
  EXPECT_EQ(formats[0].rules[1].formula1.value_or(""), "SUM($A$1:$B$2)>0");
  EXPECT_EQ(formats[0].rules[0].color_scale->thresholds[1].value, "SUM($A$1:$B$2)");
}

// A data bar without an id whose settings only the x14 element holds is linked on save, as one at length 0 or 100 is.
TEST(CFWriter, ADataBarWithoutAnIdKeepsItsExtensionSettingsAcrossASave) {
  cf::ConditionalFormat format = DataBarWithExtensionSettings("");
  format.rules[0].priority = 1;
  format.rules[0].data_bar->min_length_pct = cf::kDefaultDataBarMinLengthPct;
  format.rules[0].data_bar->max_length_pct = cf::kDefaultDataBarMaxLengthPct;
  for (const bool xlsb : {false, true}) {
    SCOPED_TRACE(xlsb ? "xlsb" : "xlsx");
    Workbook wb = Workbook::create();
    wb.sheet(0).mutable_conditional_formats().push_back(format);
    Workbook back = Workbook::create();
    if (xlsb) {
      const auto bytes = xlsb::write_xlsb(wb);
      ASSERT_TRUE(bytes.has_value()) << bytes.error().message();
      auto read = xlsb::read_xlsb(ByteSpan{bytes.value().data(), bytes.value().size()});
      ASSERT_TRUE(read.has_value()) << read.error().message();
      back = std::move(read.value().workbook);
    } else {
      const auto bytes = write_ooxml(wb);
      ASSERT_TRUE(bytes.has_value()) << bytes.error().message();
      auto read = read_ooxml(ByteSpan{bytes.value().data(), bytes.value().size()});
      ASSERT_TRUE(read.has_value()) << read.error().message();
      back = std::move(read.value().workbook);
    }
    const std::vector<cf::ConditionalFormat>& formats = back.sheet(0).conditional_formats();
    ASSERT_EQ(formats.size(), 1U);
    ASSERT_EQ(formats[0].rules.size(), 1U);
    ASSERT_TRUE(formats[0].rules[0].data_bar.has_value());
    const cf::DataBarSpec& bar = *formats[0].rules[0].data_bar;
    EXPECT_FALSE(bar.gradient);
    EXPECT_EQ(bar.axis_position, cf::DataBarAxisPosition::Middle);
    EXPECT_EQ(bar.negative_fill, (cf::Color{0xFF, 0x00, 0x00, 255}));
    EXPECT_EQ(bar.border, (cf::Color{0x00, 0x33, 0x66, 255}));
  }
}

}  // namespace
}  // namespace formulon::io
