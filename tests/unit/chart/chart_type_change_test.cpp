#include <algorithm>
#include <cmath>
#include <cstdint>
#include <cstdio>
#include <regex>
#include <string>
#include <tuple>
#include <utility>
#include <vector>

#include "chart/chart_cache.h"
#include "chart/chart_edit.h"
#include "chart/chart_model.h"
#include "chart/chart_ns.h"
#include "chart/chart_template.h"
#include "chart_edit_test_helpers.h"
#include "drawing/drawing_edit.h"
#include "drawing/drawing_xml.h"
#include "excel_profile.h"
#include "gtest/gtest.h"
#include "io/ooxml/part_dom.h"
#include "io/ooxml_defs.h"
#include "io/ooxml_reader.h"
#include "io/ooxml_writer.h"
#include "io/xlsb/reader.h"
#include "io/xlsb/writer.h"
#include "io/xml_utils.h"
#include "passthrough_part.h"
#include "pugixml.hpp"
#include "sheet.h"
#include "styles.h"
#include "unknown_relationship.h"
#include "value.h"
#include "workbook.h"

#ifndef FORMULON_FIXTURES_DIR
#error "FORMULON_FIXTURES_DIR must be defined by the build"
#endif

namespace formulon {
namespace {
using namespace chart_edit_test;

// Points survive a type change in Excel's forms: a line or scatter point takes the series' marker and line,
// a bar or area point keeps its fill, and one coming back from a line plot takes the series fill.
TEST(ChartEdit, TypeChangeCarriesPoints) {
  ChartPointPatch pt;
  pt.fill.color = ChartPatchField<DrawingColor>::Set(Dc(RgbColor(0xFF7030A0U)));
  const auto point = [](const Workbook& wb, const Located& c) {
    return Must(get_chart(wb, c.sheet, c.id)).plots[0].series[0];
  };
  for (const K kind : {K::kBar, K::kArea}) {
    Workbook wb = LoadFixture("chart_column.xlsx");
    const Located c = Find(wb, "xl/charts/chart1.xml");
    MustOk(set_chart_point(wb, c.sheet, c.id, 0, 0, 1, pt));
    MustOk(set_chart_type(wb, c.sheet, c.id, 0, kind, ChartGrouping::kClustered));
    const ChartSeries s = point(wb, c);
    ASSERT_EQ(s.points.size(), 1U);
    EXPECT_EQ(Argb(s.points[0].fill.color), std::optional<std::uint32_t>(0xFF7030A0U));
    EXPECT_TRUE(s.points[0].line.none);
    EXPECT_EQ(PartText(wb, c.path).find("<c:invertIfNegative") == std::string::npos, kind == K::kArea);
  }
  for (const K kind : {K::kLine, K::kScatter}) {
    Workbook wb = LoadFixture("chart_column.xlsx");
    const Located c = Find(wb, "xl/charts/chart1.xml");
    MustOk(set_chart_point(wb, c.sheet, c.id, 0, 0, 1, pt));
    MustOk(set_chart_type(wb, c.sheet, c.id, 0, kind, ChartGrouping::kClustered));
    ChartSeries s = point(wb, c);
    ASSERT_EQ(s.points.size(), 1U);
    EXPECT_FALSE(s.points[0].fill.color.has_value());
    EXPECT_EQ(s.points[0].line.width_emu, s.line.width_emu);
    ASSERT_TRUE(s.points[0].marker.has_value() && s.marker.has_value());
    EXPECT_EQ(s.points[0].marker->symbol, s.marker->symbol);
    const ChartLine line = s.points[0].line;
    MustOk(set_chart_type(wb, c.sheet, c.id, 0, K::kColumn, ChartGrouping::kClustered));
    s = point(wb, c);
    ASSERT_EQ(s.points.size(), 1U);
    EXPECT_EQ(Argb(s.points[0].fill.color), Argb(s.fill.color));
    EXPECT_EQ(s.points[0].line.width_emu, line.width_emu);
    EXPECT_FALSE(s.points[0].marker.has_value());
  }
}

// A bar or area series keeps the width of a hidden source line and has none otherwise; a line series from a
// scatter plot takes 1.5 pt, and one from an area plot is smoothed.
TEST(ChartEdit, TypeChangeSetsSeriesLineWidth) {
  struct Row {
    const char* file;
    const char* part;
    K to;
    std::uint32_t series;
    std::optional<std::int64_t> width;
  };
  const Row rows[] = {
      {"chart_scatter.xlsx", "xl/charts/chart1.xml", K::kColumn, 0, 25400},
      {"chart_scatter.xlsx", "xl/charts/chart1.xml", K::kArea, 0, 25400},
      {"chart_scatter.xlsx", "xl/charts/chart2.xml", K::kColumn, 0, std::nullopt},
      {"chart_scatter.xlsx", "xl/charts/chart1.xml", K::kLine, 0, 19050},
      {"chart_scatter.xlsx", "xl/charts/chart2.xml", K::kLine, 1, 19050},
      {"chart_area.xlsx", "xl/charts/chart1.xml", K::kColumn, 1, 25400},
      {"chart_column.xlsx", "xl/charts/chart1.xml", K::kArea, 1, std::nullopt},
      {"chart_column.xlsx", "xl/charts/chart1.xml", K::kLine, 0, 28575},
  };
  for (const Row& r : rows) {
    SCOPED_TRACE(std::string(r.file) + " " + r.part + " -> " + std::to_string(static_cast<int>(r.to)));
    Workbook wb = LoadFixture(r.file);
    const Located c = Find(wb, r.part);
    MustOk(set_chart_type(wb, c.sheet, c.id, 0, r.to, ChartGrouping::kClustered));
    EXPECT_EQ(Must(get_chart(wb, c.sheet, c.id)).plots[0].series[r.series].line.width_emu, r.width);
  }
  Workbook wb = LoadFixture("chart_area.xlsx");
  const Located area = Find(wb, "xl/charts/chart1.xml");
  MustOk(set_chart_type(wb, area.sheet, area.id, 0, K::kLine, ChartGrouping::kStandard));
  const ChartModel m = Must(get_chart(wb, area.sheet, area.id));
  for (const ChartSeries& s : m.plots[0].series) {
    EXPECT_EQ(s.smooth, Tri::kTrue);
  }
}

// Between line and bar/area types the series colour is re-derived, an explicit outline
// becomes the line and an explicit line the outline, minus what the automatic one would set.
TEST(ChartEdit, TypeChangeTradesExplicitLinesAndOutlines) {
  const auto ser = [](const std::string& xml, std::size_t n) {
    std::size_t at = 0;
    for (std::size_t i = 0; i <= n; ++i) {
      at = xml.find("<c:ser>", at + 1);
    }
    return xml.substr(at, xml.find("</c:ser>", at) - at);
  };
  Workbook wb = LoadFixture("chart_format.xlsx");
  const Located line = Find(wb, "xl/charts/chart1.xml");
  MustOk(set_chart_type(wb, line.sheet, line.id, 0, K::kColumn, ChartGrouping::kClustered));
  std::string s = ser(PartText(wb, line.path), 0);
  EXPECT_NE(s.find("<c:spPr><a:solidFill><a:schemeClr val=\"accent1\"/></a:solidFill><a:ln w=\"44450\" cmpd=\"sng\" "
                   "algn=\"ctr\"><a:solidFill><a:srgbClr val=\"FF0000\"><a:alpha val=\"70000\"/></a:srgbClr>"
                   "</a:solidFill><a:prstDash val=\"dash\"/><a:headEnd"),
            std::string::npos)
      << s;
  // A point that only carried a marker keeps no shape of its own.
  const std::size_t dpt = s.find("<c:dPt>");
  ASSERT_NE(dpt, std::string::npos);
  EXPECT_EQ(s.substr(dpt, s.find("</c:dPt>", dpt) - dpt).find("<c:spPr>"), std::string::npos) << s;

  const Located col = Find(wb, "xl/charts/chart2.xml");
  MustOk(set_chart_type(wb, col.sheet, col.id, 0, K::kLine, ChartGrouping::kStandard));
  s = ser(PartText(wb, col.path), 0);
  EXPECT_NE(s.find("<c:spPr><a:ln w=\"25400\" cap=\"rnd\"><a:solidFill><a:srgbClr val=\"000000\"/></a:solidFill>"
                   "<a:prstDash val=\"sysDash\"/><a:round/></a:ln>"),
            std::string::npos)
      << s;

  // An automatic line leaves a hidden outline; an explicit colour or width survives on its own.
  Workbook lw = LoadFixture("chart_line.xlsx");
  const Located plain = Find(lw, "xl/charts/chart1.xml");
  ChartSeriesPatch red;
  red.line.color = ChartPatchField<DrawingColor>::Set(Dc(RgbColor(0xFFFF0000U)));
  MustOk(set_chart_series(lw, plain.sheet, plain.id, 0, 0, red));
  MustOk(set_chart_type(lw, plain.sheet, plain.id, 0, K::kColumn, ChartGrouping::kClustered));
  const std::string xml = PartText(lw, plain.path);
  EXPECT_NE(ser(xml, 0).find("<a:solidFill><a:schemeClr val=\"accent1\"/></a:solidFill><a:ln><a:solidFill><a:srgbClr "
                             "val=\"FF0000\"/></a:solidFill></a:ln>"),
            std::string::npos)
      << ser(xml, 0);
  EXPECT_NE(ser(xml, 1).find("<a:solidFill><a:schemeClr val=\"accent2\"/></a:solidFill><a:ln><a:noFill/></a:ln>"),
            std::string::npos)
      << ser(xml, 1);
}

// Between bar and area types the series fill carries as it is, theme transforms and non-solid fills included;
// every change to or from a line or scatter type re-derives the series colour.
TEST(ChartEdit, TypeChangeCarriesSeriesFillBetweenBarAndAreaOnly) {
  const auto ser = [](const std::string& xml, std::size_t n) {
    std::size_t at = 0;
    for (std::size_t i = 0; i <= n; ++i) {
      at = xml.find("<c:ser>", at + 1);
    }
    return xml.substr(at, xml.find("</c:ser>", at) - at);
  };
  ColorSpec theme;
  theme.kind = ColorSpec::Kind::kTheme;
  theme.theme = 7;
  theme.tint = 0.4;
  ChartSeriesPatch tinted;
  tinted.fill.color = ChartPatchField<DrawingColor>::Set(Dc(theme));
  ChartSeriesPatch red;
  red.fill.color = ChartPatchField<DrawingColor>::Set(Dc(RgbColor(0xFFFF0000U)));
  const std::string accent4 =
      "<a:solidFill><a:schemeClr val=\"accent4\"><a:lumMod val=\"60000\"/><a:lumOff val=\"40000\"/></a:schemeClr>"
      "</a:solidFill>";

  for (const K kind : {K::kBar, K::kArea, K::kScatter}) {
    Workbook wb = LoadFixture("chart_column.xlsx");
    const Located c = Find(wb, "xl/charts/chart1.xml");
    MustOk(set_chart_series(wb, c.sheet, c.id, 0, 0, tinted));
    MustOk(set_chart_series(wb, c.sheet, c.id, 0, 1, red));
    MustOk(set_chart_type(wb, c.sheet, c.id, 0, kind, ChartGrouping::kClustered));
    const std::string xml = PartText(wb, c.path);
    if (kind == K::kScatter) {
      EXPECT_EQ(ser(xml, 0).find("accent4"), std::string::npos) << ser(xml, 0);
      EXPECT_NE(ser(xml, 0).find("<a:schemeClr val=\"accent1\"/>"), std::string::npos) << ser(xml, 0);
      EXPECT_EQ(xml.find("FF0000"), std::string::npos) << ser(xml, 1);
      EXPECT_NE(ser(xml, 1).find("<a:schemeClr val=\"accent2\"/>"), std::string::npos) << ser(xml, 1);
    } else {
      EXPECT_NE(ser(xml, 0).find("<c:spPr>" + accent4 + "<a:ln>"), std::string::npos) << ser(xml, 0);
      EXPECT_NE(ser(xml, 1).find("<c:spPr><a:solidFill><a:srgbClr val=\"FF0000\"/></a:solidFill><a:ln>"),
                std::string::npos)
          << ser(xml, 1);
    }
  }

  Workbook lw = LoadFixture("chart_line.xlsx");
  const Located line = Find(lw, "xl/charts/chart1.xml");
  ChartSeriesPatch red_line;
  red_line.line.color = ChartPatchField<DrawingColor>::Set(Dc(RgbColor(0xFFFF0000U)));
  MustOk(set_chart_series(lw, line.sheet, line.id, 0, 1, red_line));
  MustOk(set_chart_type(lw, line.sheet, line.id, 0, K::kScatter, ChartGrouping::kStandard));
  EXPECT_EQ(PartText(lw, line.path).find("FF0000"), std::string::npos);
}

// A chart without style parts keeps its own series formatting through a type change, as Excel does: a line plot
// drops hidden lines, a scatter plot hides every line and keeps only shown markers.
TEST(ChartEdit, TypeChangeKeepsFormattingInAChartWithoutStyleParts) {
  const std::string fill_red = "<a:solidFill><a:srgbClr val=\"FF0000\"/></a:solidFill>";
  const std::string fill_cyan = "<a:solidFill><a:srgbClr val=\"00FFFF\"/></a:solidFill>";
  const std::string fill_accent = "<a:solidFill><a:schemeClr val=\"accent3\"/></a:solidFill>";
  const std::string blue_ln = "<a:ln w=\"3175\"><a:solidFill><a:srgbClr val=\"0000FF\"/></a:solidFill></a:ln>";
  const std::string point_green = "<c:spPr><a:solidFill><a:srgbClr val=\"00FF00\"/></a:solidFill></c:spPr></c:dPt>";
  const auto hidden = [](const char* w) { return std::string("<a:ln w=\"") + w + "\"><a:noFill/></a:ln>"; };
  // Series `n` of `xml` without its references and extensions.
  const auto ser = [](const std::string& xml, int n) {
    std::string out = Between(xml, "<c:ser>", "</c:ser>", n);
    out = std::regex_replace(out, std::regex("<c:(tx|cat|val|xVal|yVal|extLst)>.*?</c:\\1>"), "");
    return out;
  };
  // Rewrites the series of an inserted chart with the given shape properties, markers and points.
  const auto restyle = [](Workbook& wb, const Located& c, const std::vector<std::string>& sp,
                          const std::vector<std::string>& marker, const std::vector<std::string>& points) {
    std::string xml = PartText(wb, c.path);
    std::size_t at = 0;
    for (std::size_t i = 0; i < sp.size(); ++i) {
      at = xml.find("<c:ser>", at + 1);
      const std::size_t end = xml.find("</c:ser>", at);
      std::string s = xml.substr(at, end - at);
      s = std::regex_replace(s, std::regex("<c:spPr>.*?</c:spPr>"), "", std::regex_constants::format_first_only);
      s = std::regex_replace(s, std::regex("<c:marker>.*?</c:marker>"), "");
      s = std::regex_replace(s, std::regex("<c:invertIfNegative val=\"0\"/>"), "");
      const bool bar = xml.find("<c:barChart>") != std::string::npos;
      const std::size_t tx = s.find("</c:tx>") + 7;
      s.insert(tx, sp[i] + (i < marker.size() ? marker[i] : "") + (bar ? "<c:invertIfNegative val=\"0\"/>" : "") +
                       (i < points.size() ? points[i] : ""));
      xml.replace(at, end - at, s);
    }
    MustOk(wb.replace_passthrough_part(c.path, std::vector<std::uint8_t>(xml.begin(), xml.end())));
  };
  const std::vector<std::string> bar_sp = {
      "<c:spPr>" + fill_red + blue_ln + "</c:spPr>", "<c:spPr>" + fill_cyan + hidden("50800") + "</c:spPr>",
      "<c:spPr>" + fill_accent + "<a:ln><a:noFill/></a:ln><a:effectLst/></c:spPr>"};
  const std::vector<std::string> bar_points = {
      "<c:dPt><c:idx val=\"1\"/><c:invertIfNegative val=\"0\"/><c:bubble3D val=\"0\"/>" + point_green};
  const auto idx = [](int i) {
    return "<c:idx val=\"" + std::to_string(i) + "\"/><c:order val=\"" + std::to_string(i) + "\"/>";
  };
  const std::string none = "<c:marker><c:symbol val=\"none\"/></c:marker>";
  const std::string green_point = "<c:dPt><c:idx val=\"1\"/><c:bubble3D val=\"0\"/>";

  struct Case {
    K kind;
    std::vector<std::string> want;
  };
  const std::vector<Case> from_bar = {
      {K::kLine,
       {idx(0) + bar_sp[0] + none + green_point + point_green + "<c:smooth val=\"0\"/>",
        idx(1) + none + "<c:smooth val=\"0\"/>",
        idx(2) + "<c:spPr>" + fill_accent + "<a:effectLst/></c:spPr>" + none + "<c:smooth val=\"0\"/>"}},
      {K::kScatter,
       {idx(0) + "<c:spPr>" + fill_red + hidden("25400") + "</c:spPr>" + green_point + "<c:spPr>" +
            "<a:solidFill><a:srgbClr val=\"00FF00\"/></a:solidFill>" + hidden("38100") + "</c:spPr></c:dPt>" +
            "<c:smooth val=\"0\"/>",
        idx(1) + "<c:spPr>" + fill_cyan + hidden("38100") + "</c:spPr><c:smooth val=\"0\"/>",
        idx(2) + "<c:spPr>" + fill_accent + hidden("38100") + "<a:effectLst/></c:spPr><c:smooth val=\"0\"/>"}},
      {K::kArea, {idx(0) + bar_sp[0] + green_point + point_green, idx(1) + bar_sp[1], idx(2) + bar_sp[2]}},
  };
  for (const Case& t : from_bar) {
    Workbook wb = GridBook();
    Insert(wb, K::kColumn);
    const Located c = Find(wb);
    restyle(wb, c, bar_sp, {}, bar_points);
    MustOk(set_chart_type(wb, c.sheet, c.id, 0, t.kind, ChartGrouping::kStandard));
    const std::string xml = PartText(wb, c.path);
    for (int i = 0; i < 3; ++i) {
      EXPECT_EQ(ser(xml, i), "<c:ser>" + t.want[static_cast<std::size_t>(i)] + "</c:ser>")
          << static_cast<int>(t.kind) << " series " << i;
    }
  }

  const std::string green_ln = "<a:ln w=\"50800\"><a:solidFill><a:srgbClr val=\"00AA00\"/></a:solidFill></a:ln>";
  const std::string purple_ln = "<a:ln w=\"28575\"><a:solidFill><a:srgbClr val=\"AA00AA\"/></a:solidFill></a:ln>";
  const std::vector<std::string> line_sp = {"<c:spPr>" + green_ln + "</c:spPr>",
                                            "<c:spPr>" + hidden("6350") + "</c:spPr>",
                                            "<c:spPr>" + purple_ln + "</c:spPr>"};
  const std::vector<std::string> line_markers = {none, "", "<c:marker><c:symbol val=\"diamond\"/></c:marker>"};
  const std::vector<Case> from_line = {
      {K::kScatter,
       {idx(0) + "<c:spPr>" + hidden("25400") + "</c:spPr><c:smooth val=\"0\"/>",
        idx(1) + "<c:spPr>" + hidden("38100") + "</c:spPr><c:smooth val=\"0\"/>",
        idx(2) + "<c:spPr>" + hidden("25400") +
            "</c:spPr><c:marker><c:symbol val=\"diamond\"/><c:size val=\"5\"/></c:marker><c:smooth val=\"0\"/>"}},
      {K::kColumn,
       {idx(0) + line_sp[0] + "<c:invertIfNegative val=\"0\"/>",
        idx(1) + line_sp[1] + "<c:invertIfNegative val=\"0\"/>",
        idx(2) + line_sp[2] + "<c:invertIfNegative val=\"0\"/>"}},
  };
  for (const Case& t : from_line) {
    Workbook wb = GridBook();
    Insert(wb, K::kLine);
    const Located c = Find(wb);
    restyle(wb, c, line_sp, line_markers, {});
    MustOk(set_chart_type(wb, c.sheet, c.id, 0, t.kind, ChartGrouping::kClustered));
    const std::string xml = PartText(wb, c.path);
    for (int i = 0; i < 3; ++i) {
      EXPECT_EQ(ser(xml, i), "<c:ser>" + t.want[static_cast<std::size_t>(i)] + "</c:ser>")
          << static_cast<int>(t.kind) << " series " << i;
    }
  }
}

// A type change between category and value axes converts the axes in place, as Excel does: identity, direction,
// gridlines and bounds of a kept value axis survive, label intervals become units and come back as defaults.
TEST(ChartEdit, TypeChangeConvertsAxesInPlace) {
  const auto edit = [](Workbook& wb, const Located& c, const std::string& from, const std::string& to) {
    std::string xml = PartText(wb, c.path);
    const std::size_t at = xml.find(from);
    ASSERT_NE(at, std::string::npos) << from;
    xml.replace(at, from.size(), to);
    MustOk(wb.replace_passthrough_part(c.path, std::vector<std::uint8_t>(xml.begin(), xml.end())));
  };
  const std::string grid =
      "<c:minorGridlines><c:spPr><a:ln w=\"3175\"><a:solidFill><a:srgbClr val=\"FF0000\"/></a:solidFill></a:ln>"
      "</c:spPr></c:minorGridlines>";
  const auto has = [](const std::string& ax, const std::string& part) { return ax.find(part) != std::string::npos; };

  for (const K kind : {K::kScatter, K::kBar}) {
    Workbook wb = GridBook();
    Insert(wb, K::kColumn);
    const Located c = Find(wb);
    edit(wb, c, "<c:orientation val=\"minMax\"/></c:scaling><c:delete val=\"0\"/><c:axPos val=\"b\"/>",
         "<c:orientation val=\"maxMin\"/></c:scaling><c:delete val=\"0\"/><c:axPos val=\"b\"/>" + grid);
    edit(wb, c, "<c:lblOffset val=\"100\"/>",
         "<c:lblOffset val=\"200\"/><c:tickLblSkip val=\"3\"/><c:tickMarkSkip val=\"2\"/>");
    edit(wb, c, "<c:orientation val=\"minMax\"/></c:scaling><c:delete val=\"0\"/><c:axPos val=\"l\"/>",
         "<c:orientation val=\"minMax\"/><c:max val=\"30\"/><c:min val=\"5\"/></c:scaling><c:delete val=\"0\"/>"
         "<c:axPos val=\"l\"/>");
    MustOk(set_chart_type(wb, c.sheet, c.id, 0, kind, ChartGrouping::kClustered));
    const std::string xml = PartText(wb, c.path);
    if (kind == K::kBar) {
      const std::string cat = Between(xml, "<c:catAx>", "</c:catAx>");
      EXPECT_TRUE(has(cat, "<c:lblOffset val=\"200\"/><c:noMultiLvlLbl")) << cat;
      EXPECT_FALSE(has(cat, "tickMarkSkip")) << cat;
      continue;
    }
    EXPECT_EQ(xml.find("<c:catAx>"), std::string::npos);
    const std::string x = Between(xml, "<c:valAx>", "</c:valAx>", 0);
    const std::string y = Between(xml, "<c:valAx>", "</c:valAx>", 1);
    EXPECT_TRUE(has(x, "<c:axId val=\"507100001\"/><c:scaling><c:orientation val=\"maxMin\"/>")) << x;
    EXPECT_TRUE(has(x, grid)) << x;
    EXPECT_TRUE(has(x, "<c:numFmt formatCode=\"General\" sourceLinked=\"1\"/>")) << x;
    EXPECT_TRUE(has(x, "<c:crossBetween val=\"midCat\"/><c:majorUnit val=\"3\"/><c:minorUnit val=\"2\"/></c:valAx>"))
        << x;
    for (const char* gone : {"lblOffset", "lblAlgn", "noMultiLvlLbl", "tickLblSkip", "<c:auto "}) {
      EXPECT_FALSE(has(x, gone)) << gone;
    }
    EXPECT_TRUE(has(y, "<c:max val=\"30\"/><c:min val=\"5\"/>")) << y;
    EXPECT_TRUE(has(y, "<c:axPos val=\"r\"/>")) << y;
    EXPECT_TRUE(has(y, "<c:crossBetween val=\"midCat\"/>")) << y;
  }

  for (const K kind : {K::kColumn, K::kLine}) {
    Workbook wb = GridBook();
    Insert(wb, K::kScatter);
    const Located c = Find(wb);
    edit(wb, c,
         "<c:orientation val=\"minMax\"/></c:scaling><c:delete val=\"0\"/><c:axPos val=\"b\"/><c:majorGridlines>",
         "<c:logBase val=\"10\"/><c:orientation val=\"minMax\"/><c:max val=\"100\"/><c:min val=\"1\"/></c:scaling>"
         "<c:delete val=\"0\"/><c:axPos val=\"b\"/><c:majorGridlines>");
    edit(wb, c, "<c:numFmt ", grid + "<c:numFmt ");
    edit(wb, c, "<c:crossBetween val=\"midCat\"/>",
         "<c:crossBetween val=\"midCat\"/><c:majorUnit val=\"2\"/><c:dispUnits><c:builtInUnit val=\"thousands\"/>"
         "</c:dispUnits>");
    MustOk(set_chart_type(wb, c.sheet, c.id, 0, kind, ChartGrouping::kClustered));
    const std::string xml = PartText(wb, c.path);
    const std::string cat = Between(xml, "<c:catAx>", "</c:catAx>");
    EXPECT_TRUE(has(cat, "<c:axId val=\"507100001\"/>")) << cat;
    EXPECT_EQ(has(cat, "<c:logBase val=\"10\"/>"), kind == K::kLine) << cat;
    EXPECT_FALSE(has(cat, "<c:max ") || has(cat, "<c:min ")) << cat;
    EXPECT_TRUE(has(cat, grid)) << cat;
    EXPECT_TRUE(has(cat,
                    "<c:auto val=\"1\"/><c:lblAlgn val=\"ctr\"/><c:lblOffset val=\"100\"/>"
                    "<c:noMultiLvlLbl val=\"1\"/></c:catAx>"))
        << cat;
    for (const char* gone : {"majorUnit", "dispUnits", "crossBetween"}) {
      EXPECT_FALSE(has(cat, gone)) << gone;
    }
    EXPECT_TRUE(has(Between(xml, "<c:valAx>", "</c:valAx>"), "<c:crossBetween val=\"between\"/>"));
  }
}

// Type changes to and from pie in charts with style parts, as Excel makes them on charts opened from a file: pie
// points become points in the series colour that keep their outline, new axes take outside ticks and no
// crossing, and a series line reaches the slices less what its old type's style draws by itself.
TEST(ChartEdit, TypeChangeWithPieFollowsExcel) {
  const auto change = [](const char* file, K kind) {
    Workbook wb = LoadFixture(file);
    const Located c = Find(wb, "xl/charts/chart1.xml");
    MustOk(set_chart_type(wb, c.sheet, c.id, 0, kind, ChartGrouping::kClustered));
    return PartText(wb, c.path);
  };
  const std::string column = change("chart_pie.xlsx", K::kColumn);
  EXPECT_NE(column.find("<c:gapWidth val=\"100\"/>"), std::string::npos) << column;
  EXPECT_EQ(CountOf(column,
                    "<c:invertIfNegative val=\"0\"/><c:bubble3D val=\"0\"/><c:spPr><a:solidFill><a:schemeClr "
                    "val=\"accent1\"/></a:solidFill><a:ln w=\"19050\"><a:solidFill><a:schemeClr val=\"lt1\"/>"),
            4U)
      << column;
  EXPECT_EQ(CountOf(column, "<c:majorTickMark val=\"out\"/>"), 2U) << column;
  EXPECT_EQ(CountOf(column, "<c:crosses "), 0U) << column;

  const std::string scatter = change("chart_pie.xlsx", K::kScatter);
  const std::string x_axis = Between(scatter, "<c:valAx>", "</c:valAx>");
  EXPECT_EQ(CountOf(x_axis, "<c:majorGridlines>") + CountOf(x_axis, "<c:numFmt "), 0U) << x_axis;
  EXPECT_EQ(CountOf(scatter, "<c:tickLblPos val=\"nextTo\"/><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln>"), 2U)
      << scatter;

  const std::string from_line = change("chart_line.xlsx", K::kPie);
  EXPECT_EQ(CountOf(from_line, "</c:tx><c:spPr>"), 0U) << from_line;
  EXPECT_EQ(CountOf(from_line, "<a:ln><a:noFill/></a:ln><a:effectLst/></c:spPr></c:dPt>"), 8U) << from_line;
  const std::string from_scatter = change("chart_scatter.xlsx", K::kPie);
  EXPECT_EQ(CountOf(from_scatter, "</c:tx><c:spPr><a:ln w=\"25400\"><a:noFill/></a:ln></c:spPr>"), 2U) << from_scatter;
  EXPECT_EQ(CountOf(from_scatter, "<a:ln w=\"25400\"><a:noFill/></a:ln><a:effectLst/></c:spPr></c:dPt>"), 8U)
      << from_scatter;
  const std::string from_area = change("chart_area.xlsx", K::kPie);
  EXPECT_EQ(CountOf(from_area, "</c:tx><c:spPr><a:ln w=\"25400\"/></c:spPr>"), 1U) << from_area;
}

// A type change keeps a date axis over a category plot and turns it into a value axis for a scatter plot, and a
// scatter plot over dates gets a date axis; a converted axis links to the category data's number format.
TEST(ChartEdit, TypeChangeKeepsOrConvertsDateAxes) {
  {
    Workbook wb = LoadFixture("chart_cache.xlsx");
    const Located c = Find(wb, "xl/charts/chart8.xml");
    const std::string before = Between(PartText(wb, c.path), "<c:dateAx>", "</c:dateAx>");
    MustOk(set_chart_type(wb, c.sheet, c.id, 0, K::kColumn, ChartGrouping::kClustered));
    EXPECT_EQ(Between(PartText(wb, c.path), "<c:dateAx>", "</c:dateAx>"), before);
    MustOk(set_chart_type(wb, c.sheet, c.id, 0, K::kScatter, ChartGrouping::kClustered));
    const std::string xml = PartText(wb, c.path);
    EXPECT_EQ(CountOf(xml, "<c:dateAx>"), 0U) << xml;
    const std::string x_axis = Between(xml, "<c:valAx>", "</c:valAx>");
    EXPECT_NE(x_axis.find("<c:numFmt formatCode=\"m/d/yy\" sourceLinked=\"1\"/>"), std::string::npos) << x_axis;
    EXPECT_EQ(CountOf(x_axis, "<c:baseTimeUnit ") + CountOf(x_axis, "<c:auto "), 0U) << x_axis;
  }
  const auto from_scatter = [](const std::string& format, const char* x0) {
    Workbook wb = LoadFixture("chart_scatter.xlsx");
    const Located c = Find(wb, "xl/charts/chart1.xml");
    std::string xml = PartText(wb, c.path);
    const std::string cache =
        "<c:formatCode>General</c:formatCode><c:ptCount val=\"4\"/><c:pt idx=\"0\"><c:v>1</c:v>"
        "</c:pt><c:pt idx=\"1\"><c:v>2</c:v></c:pt><c:pt idx=\"2\"><c:v>3</c:v></c:pt>"
        "<c:pt idx=\"3\"><c:v>5</c:v></c:pt>";
    const std::size_t at = xml.find(cache);
    EXPECT_NE(at, std::string::npos);
    xml.replace(at, cache.size(),
                "<c:formatCode>" + format + "</c:formatCode><c:ptCount val=\"4\"/><c:pt idx=\"0\"><c:v>" + x0 +
                    "</c:v></c:pt><c:pt idx=\"1\"><c:v>45323</c:v></c:pt><c:pt idx=\"2\"><c:v>45352</c:v></c:pt>"
                    "<c:pt idx=\"3\"><c:v>45413</c:v></c:pt>");
    MustOk(wb.replace_passthrough_part(c.path, std::vector<std::uint8_t>(xml.begin(), xml.end())));
    MustOk(set_chart_type(wb, c.sheet, c.id, 0, K::kLine, ChartGrouping::kStandard));
    return PartText(wb, c.path);
  };
  const std::string months = from_scatter("m/d/yy", "45292");
  const std::string axis = Between(months, "<c:dateAx>", "</c:dateAx>");
  EXPECT_NE(axis.find("<c:numFmt formatCode=\"m/d/yy\" sourceLinked=\"1\"/>"), std::string::npos) << months;
  EXPECT_NE(axis.find("<c:auto val=\"1\"/><c:lblOffset val=\"100\"/><c:baseTimeUnit val=\"months\"/>"),
            std::string::npos)
      << axis;
  // The smallest gap between sorted dates sets the unit: 27 days stays days, 28 is months.
  EXPECT_NE(Between(from_scatter("m/d/yy", "45296"), "<c:dateAx>", "</c:dateAx>").find("\"days\""), std::string::npos);
  EXPECT_NE(Between(from_scatter("m/d/yy", "45295"), "<c:dateAx>", "</c:dateAx>").find("\"months\""),
            std::string::npos);
  const std::string numbers = from_scatter("0.00", "45292");
  EXPECT_EQ(CountOf(numbers, "<c:dateAx>"), 0U) << numbers;
  EXPECT_NE(Between(numbers, "<c:catAx>", "</c:catAx>").find("<c:numFmt formatCode=\"0.00\" sourceLinked=\"1\"/>"),
            std::string::npos)
      << numbers;
}

// A chart's automatic colours, re-derived by a type change, come from its own colour style.
TEST(ChartEdit, TypeChangeColoursFromTheChartsColourStyle) {
  Workbook wb = LoadFixture("chart_column.xlsx");
  const Located c = Find(wb, "xl/charts/chart1.xml");
  const std::string rels = PartText(wb, "xl/charts/_rels/chart1.xml.rels");
  const std::size_t at = rels.find("colors");
  ASSERT_NE(at, std::string::npos);
  const std::string colors = "xl/charts/" + rels.substr(at, rels.find('"', at) - at);
  const std::string style =
      "<cs:colorStyle xmlns:cs=\"http://schemas.microsoft.com/office/drawing/2012/chartStyle\" "
      "xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" meth=\"cycle\" id=\"14\">"
      "<a:schemeClr val=\"accent3\"/><a:schemeClr val=\"accent5\"/><cs:variation/></cs:colorStyle>";
  ASSERT_TRUE(
      static_cast<bool>(wb.replace_passthrough_part(colors, std::vector<std::uint8_t>(style.begin(), style.end()))));
  MustOk(set_chart_type(wb, c.sheet, c.id, 0, K::kLine, ChartGrouping::kStandard));
  const std::string xml = PartText(wb, c.path);
  const std::size_t first = xml.find("<c:ser>");
  const std::size_t second = xml.find("<c:ser>", first + 1);
  EXPECT_NE(xml.substr(first, second - first).find("<a:schemeClr val=\"accent3\"/>"), std::string::npos);
  EXPECT_NE(xml.substr(second).find("<a:schemeClr val=\"accent5\"/>"), std::string::npos);
}

// A percent-stacked change re-derives a linked value-axis format as Excel does, and a change to pie gives an
// undeleted absent title the automatic one.
TEST(ChartEdit, TypeChangeDerivesAxisFormatAndPieTitle) {
  Workbook wb = LoadFixture("chart_line.xlsx");
  const Located line = Find(wb, "xl/charts/chart4.xml");
  const auto val_fmt = [&] {
    const ChartModel m = Must(get_chart(wb, line.sheet, line.id));
    return m.axes[1].num_fmt.has_value() ? m.axes[1].num_fmt->code : std::string();
  };
  MustOk(set_chart_type(wb, line.sheet, line.id, 0, K::kArea, ChartGrouping::kPercentStacked));
  EXPECT_EQ(val_fmt(), "0%");
  MustOk(set_chart_type(wb, line.sheet, line.id, 0, K::kColumn, ChartGrouping::kPercentStacked));
  EXPECT_EQ(val_fmt(), "0%");
  MustOk(set_chart_type(wb, line.sheet, line.id, 0, K::kColumn, ChartGrouping::kStacked));
  EXPECT_EQ(val_fmt(), "General");
  ChartAxisPatch fixed;
  fixed.number_format = ChartPatchField<std::string>::Set("0.0");
  MustOk(set_chart_axis(wb, line.sheet, line.id, Must(get_chart(wb, line.sheet, line.id)).axes[1].id, fixed));
  MustOk(set_chart_type(wb, line.sheet, line.id, 0, K::kLine, ChartGrouping::kPercentStacked));
  EXPECT_EQ(val_fmt(), "0.0");

  Workbook cw = LoadFixture("chart_column.xlsx");
  const Located col = Find(cw, "xl/charts/chart1.xml");
  ASSERT_EQ(Must(get_chart(cw, col.sheet, col.id)).title.kind, ChartTitleKind::kNone);
  MustOk(set_chart_type(cw, col.sheet, col.id, 0, K::kPie, ChartGrouping::kClustered));
  EXPECT_EQ(Must(get_chart(cw, col.sheet, col.id)).title.kind, ChartTitleKind::kAuto);
  const Located other = Find(cw, "xl/charts/chart2.xml");
  MustOk(set_chart_type(cw, other.sheet, other.id, 0, K::kLine, ChartGrouping::kStacked));
  EXPECT_EQ(Must(get_chart(cw, other.sheet, other.id)).title.kind, ChartTitleKind::kNone);
  ChartTitle none;
  none.kind = ChartTitleKind::kNone;
  MustOk(set_chart_title(cw, other.sheet, other.id, none));
  MustOk(set_chart_type(cw, other.sheet, other.id, 0, K::kPie, ChartGrouping::kClustered));
  EXPECT_EQ(Must(get_chart(cw, other.sheet, other.id)).title.kind, ChartTitleKind::kNone);
}

// A bare CT_Boolean element is true, so a bare `autoTitleDeleted` keeps a pie from taking a title.
TEST(ChartEdit, BareAutoTitleDeletedKeepsPieTitleless) {
  Workbook wb = GridBook();
  const std::uint32_t id = Insert(wb, K::kColumn);
  const Located c = Find(wb);
  std::string xml = PartText(wb, c.path);
  const std::string from = "<c:autoTitleDeleted val=\"0\"/>";
  const std::size_t at = xml.find(from);
  ASSERT_NE(at, std::string::npos);
  xml.replace(at, from.size(), "<c:autoTitleDeleted/>");
  const std::size_t title = xml.find("<c:title>");
  if (title != std::string::npos) {
    const std::string close = "</c:title>";
    xml.erase(title, xml.find(close, title) + close.size() - title);
  }
  ASSERT_EQ(xml.find("<c:title>"), std::string::npos);
  ASSERT_TRUE(
      static_cast<bool>(wb.replace_passthrough_part(c.path, std::vector<std::uint8_t>(xml.begin(), xml.end()))));

  MustOk(set_chart_type(wb, c.sheet, id, 0, K::kPie, ChartGrouping::kClustered));
  EXPECT_EQ(PartText(wb, c.path).find("<c:title>"), std::string::npos);
}

// A bare `invertIfNegative` on a source point reads as true and is written to the new bar point as `val="1"`.
TEST(ChartEdit, TypeChangeCopiesBareInvertIfNegativeAsOne) {
  Workbook wb = GridBook();
  const std::uint32_t id = Insert(wb, K::kLine);
  const Located c = Find(wb);
  std::string xml = PartText(wb, c.path);
  const std::size_t cat = xml.find("<c:cat>");
  ASSERT_NE(cat, std::string::npos);
  xml.insert(cat, "<c:dPt><c:idx val=\"1\"/><c:invertIfNegative/></c:dPt>");
  ASSERT_TRUE(
      static_cast<bool>(wb.replace_passthrough_part(c.path, std::vector<std::uint8_t>(xml.begin(), xml.end()))));

  MustOk(set_chart_type(wb, c.sheet, id, 0, K::kColumn, ChartGrouping::kClustered));
  EXPECT_NE(PartText(wb, c.path).find("<c:dPt><c:idx val=\"1\"/><c:invertIfNegative val=\"1\"/>"), std::string::npos);
}

}  // namespace
}  // namespace formulon
