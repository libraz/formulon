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

// Points take the forms Excel re-saves: a bar or area point repeats the series line, a line point its line
// and marker, and a line or scatter point drops a fill of its own.
TEST(ChartEdit, PointFormsFollowSeries) {
  Workbook wb = LoadFixture("chart_bar.xlsx");
  const Located bar = Find(wb, "xl/charts/chart2.xml");
  ChartPointPatch fill;
  fill.fill.color = ChartPatchField<DrawingColor>::Set(Dc(RgbColor(0xFF7030A0U)));
  MustOk(set_chart_point(wb, bar.sheet, bar.id, 0, 0, 1, fill));
  EXPECT_EQ(Between(PartText(wb, bar.path), "<c:dPt>", "</c:dPt>"),
            "<c:dPt><c:idx val=\"1\"/><c:invertIfNegative val=\"0\"/><c:bubble3D val=\"0\"/><c:spPr><a:solidFill>"
            "<a:srgbClr val=\"7030A0\"/></a:solidFill><a:ln><a:noFill/></a:ln><a:effectLst/></c:spPr></c:dPt>");
  ChartPointPatch outline;
  outline.line.color = ChartPatchField<DrawingColor>::Set(Dc(RgbColor(0xFFFF0000U)));
  MustOk(set_chart_point(wb, bar.sheet, bar.id, 0, 0, 2, outline));
  const ChartModel bar_model = Must(get_chart(wb, bar.sheet, bar.id));
  const ChartSeries& b = bar_model.plots[0].series[0];
  ASSERT_EQ(b.points.size(), 2U);
  EXPECT_EQ(Argb(b.points[1].fill.color), Argb(b.fill.color));
  EXPECT_EQ(Argb(b.points[1].line.color), std::optional<std::uint32_t>(0xFFFF0000U));

  Workbook sw = LoadFixture("chart_scatter.xlsx");
  const Located xy = Find(sw, "xl/charts/chart2.xml");
  MustOk(set_chart_point(sw, xy.sheet, xy.id, 0, 0, 1, fill));
  EXPECT_EQ(Between(PartText(sw, xy.path), "<c:dPt>", "</c:dPt>"),
            "<c:dPt><c:idx val=\"1\"/><c:bubble3D val=\"0\"/><c:spPr><a:effectLst/></c:spPr></c:dPt>");
  MustOk(set_chart_point(sw, xy.sheet, xy.id, 0, 0, 2, outline));
  const ChartModel xy_model = Must(get_chart(sw, xy.sheet, xy.id));
  const ChartSeries& x = xy_model.plots[0].series[0];
  ASSERT_EQ(x.points.size(), 2U);
  EXPECT_EQ(Argb(x.points[1].line.color), std::optional<std::uint32_t>(0xFFFF0000U));
  EXPECT_EQ(x.points[1].line.width_emu, x.line.width_emu);
  ASSERT_TRUE(x.points[1].marker.has_value() && x.marker.has_value());
  EXPECT_EQ(Argb(x.points[1].marker->fill.color), Argb(x.marker->fill.color));

  Workbook lw = LoadFixture("chart_line.xlsx");
  const Located line = Find(lw, "xl/charts/chart4.xml");
  MustOk(set_chart_point(lw, line.sheet, line.id, 0, 0, 1, fill));
  const ChartModel m = Must(get_chart(lw, line.sheet, line.id));
  const ChartSeries& s = m.plots[0].series[0];
  ASSERT_EQ(s.points.size(), 1U);
  EXPECT_FALSE(s.points[0].fill.color.has_value());
  EXPECT_EQ(Argb(s.points[0].line.color), Argb(s.line.color));
  EXPECT_EQ(s.points[0].line.width_emu, s.line.width_emu);
  ASSERT_TRUE(s.points[0].marker.has_value() && s.marker.has_value());
  EXPECT_EQ(s.points[0].marker->symbol, s.marker->symbol);
  EXPECT_EQ(Argb(s.points[0].marker->fill.color), Argb(s.marker->fill.color));
}

// Patch members the plot's schema has no slot for: varyColors on a stock or surface plot, smooth on a radar series,
// points and labels on a surface series. Each is refused and writes nothing.
TEST(ChartEdit, PatchMembersOutsideThePlotSchemaWriteNothing) {
  const auto inserted_as = [](Workbook& wb, const std::string& tag) {
    const std::uint32_t id = Insert(wb, K::kLine);
    const Located c = Find(wb);
    std::string xml = PartText(wb, c.path);
    for (const auto& [from, to] : {std::pair<std::string, std::string>{"<c:lineChart>", "<c:" + tag + ">"},
                                   std::pair<std::string, std::string>{"</c:lineChart>", "</c:" + tag + ">"},
                                   std::pair<std::string, std::string>{"<c:varyColors val=\"0\"/>", ""}}) {
      const std::size_t at = xml.find(from);
      EXPECT_NE(at, std::string::npos) << from;
      if (at != std::string::npos) {
        xml.replace(at, from.size(), to);
      }
    }
    MustOk(wb.replace_passthrough_part(c.path, std::vector<std::uint8_t>(xml.begin(), xml.end())));
    return std::pair<std::uint32_t, Located>{id, c};
  };
  ChartPlotPatch vary_on;
  vary_on.vary_colors = true;
  ChartPlotPatch vary_off;
  vary_off.vary_colors = false;
  ChartSeriesPatch labels;
  ChartLabelsPatch shown;
  shown.show_val = true;
  labels.labels = ChartPatchField<ChartLabelsPatch>::Set(shown);
  ChartPointPatch fill;
  fill.fill.color = ChartPatchField<DrawingColor>::Set(Dc(RgbColor(0xFF7030A0U)));
  for (const std::string tag : {"stockChart", "surfaceChart", "surface3DChart"}) {
    SCOPED_TRACE(tag);
    Workbook wb = GridBook();
    const auto [id, c] = inserted_as(wb, tag);
    const std::string before = PartText(wb, c.path);
    ExpectCode(set_chart_plot(wb, c.sheet, id, 0, vary_on), Code::kInvalidArgument);
    ExpectCode(set_chart_plot(wb, c.sheet, id, 0, vary_off), Code::kInvalidArgument);
    if (tag != "stockChart") {
      ExpectCode(set_chart_point(wb, c.sheet, id, 0, 0, 1, fill), Code::kInvalidArgument);
      ExpectCode(set_chart_series(wb, c.sheet, id, 0, 0, labels), Code::kInvalidArgument);
    }
    EXPECT_EQ(PartText(wb, c.path), before);
  }

  Workbook wb = GridBook();
  const auto [id, c] = inserted_as(wb, "radarChart");
  const std::string before = PartText(wb, c.path);
  for (const bool on : {true, false}) {
    ChartSeriesPatch smooth;
    smooth.smooth = on;
    ExpectCode(set_chart_series(wb, c.sheet, id, 0, 0, smooth), Code::kInvalidArgument);
  }
  EXPECT_EQ(PartText(wb, c.path), before);
}

// A member the plot lacks is inserted at its schema position, ahead of plot-specific
// elements such as a 3-D bar's gapDepth and shape.
TEST(ChartEdit, PlotMemberLandsBeforeLaterSchemaElements) {
  Workbook wb = GridBook();
  const std::uint32_t id = Insert(wb, K::kBar);
  const Located c = Find(wb);
  std::string xml = PartText(wb, c.path);
  xml = std::regex_replace(xml, std::regex("<c:(gapWidth|overlap) val=\"-?[0-9]+\"/>"), "");
  xml = std::regex_replace(xml, std::regex("(</?c:)barChart>"), "$1bar3DChart>");
  const std::size_t axis = xml.find("<c:axId", xml.find("<c:bar3DChart>"));
  ASSERT_NE(axis, std::string::npos);
  xml.insert(axis, "<c:gapDepth val=\"150\"/><c:shape val=\"box\"/>");
  MustOk(wb.replace_passthrough_part(c.path, std::vector<std::uint8_t>(xml.begin(), xml.end())));

  ChartPlotPatch gap;
  gap.gap_width = 80U;
  MustOk(set_chart_plot(wb, c.sheet, id, 0, gap));
  EXPECT_NE(PartText(wb, c.path).find("<c:gapWidth val=\"80\"/><c:gapDepth val=\"150\"/><c:shape val=\"box\"/>"),
            std::string::npos);
}

// Excel drops a line or scatter series' own fill on re-save, transparent or not; line and marker
// transparency stay.
TEST(ChartEdit, LineAndScatterSeriesTakeNoFill) {
  ChartSeriesPatch p;
  p.fill.color = ChartPatchField<DrawingColor>::Set(Dc(RgbColor(0xFF1F77B4U)));
  p.fill.transparency_pct = ChartPatchField<double>::Set(20.0);
  p.line.color = ChartPatchField<DrawingColor>::Set(Dc(RgbColor(0xFF333333U)));
  p.line.transparency_pct = ChartPatchField<double>::Set(20.0);
  ChartMarkerPatch mk;
  mk.fill.color = ChartPatchField<DrawingColor>::Set(Dc(RgbColor(0xFFAA0000U)));
  mk.fill.transparency_pct = ChartPatchField<double>::Set(20.0);
  p.marker = ChartPatchField<ChartMarkerPatch>::Set(mk);
  const std::pair<const char*, const char*> charts[] = {{"chart_line.xlsx", "xl/charts/chart4.xml"},
                                                        {"chart_scatter.xlsx", "xl/charts/chart2.xml"}};
  for (const auto& [file, part] : charts) {
    SCOPED_TRACE(file);
    Workbook wb = LoadFixture(file);
    const Located c = Find(wb, part);
    MustOk(set_chart_series(wb, c.sheet, c.id, 0, 0, p));
    const ChartSeries s = Must(get_chart(wb, c.sheet, c.id)).plots[0].series[0];
    EXPECT_FALSE(s.fill.color.has_value());
    EXPECT_FALSE(s.fill.alpha.has_value());
    EXPECT_EQ(Argb(s.line.color), std::optional<std::uint32_t>(0xFF333333U));
    EXPECT_EQ(s.line.alpha, std::optional<std::uint32_t>(80000U));
    ASSERT_TRUE(s.marker.has_value());
    EXPECT_EQ(Argb(s.marker->fill.color), std::optional<std::uint32_t>(0xFFAA0000U));
    EXPECT_EQ(s.marker->fill.alpha, std::optional<std::uint32_t>(80000U));
  }

  Workbook wb = LoadFixture("chart_column.xlsx");
  const Located col = Find(wb, "xl/charts/chart1.xml");
  ChartSeriesPatch fill;
  fill.fill = p.fill;
  MustOk(set_chart_series(wb, col.sheet, col.id, 0, 0, fill));
  const ChartSeries s = Must(get_chart(wb, col.sheet, col.id)).plots[0].series[0];
  EXPECT_EQ(Argb(s.fill.color), std::optional<std::uint32_t>(0xFF1F77B4U));
  EXPECT_EQ(s.fill.alpha, std::optional<std::uint32_t>(80000U));
}

// A patched marker takes the form Excel re-saves unchanged: an automatic symbol becomes a concrete one, a
// hidden marker keeps only its symbol, a shown one gets size 5 and, in a styled chart, a fill and a 9525 EMU
// outline in the series colour where unset.
TEST(ChartEdit, MarkerSettlesAsExcel) {
  const auto marker = [](const Workbook& wb, const Located& c) {
    const std::string text = PartText(wb, c.path);
    return Between(text, "<c:marker>", "</c:marker>");
  };
  const auto patch = [](ChartMarkerSymbol symbol, double size, bool fill, bool line_color, bool dash) {
    ChartMarkerPatch mk;
    mk.symbol = symbol;
    if (size > 0.0) {
      mk.size = ChartPatchField<double>::Set(size);
    }
    if (fill) {
      mk.fill.color = ChartPatchField<DrawingColor>::Set(Dc(RgbColor(0xFFAA0000U)));
    }
    if (line_color) {
      mk.line.color = ChartPatchField<DrawingColor>::Set(Dc(RgbColor(0xFF000000U)));
    }
    if (dash) {
      mk.line.dash = ChartPatchField<ChartLineDash>::Set(ChartLineDash::kDash);
    }
    ChartSeriesPatch p;
    p.marker = ChartPatchField<ChartMarkerPatch>::Set(mk);
    return p;
  };
  using S = ChartMarkerSymbol;
  struct Row {
    S symbol;
    double size;
    bool fill;
    bool line_color;
    bool dash;
    const char* want;
  };
  const Row rows[] = {
      {S::kDiamond, 0, true, true, false,
       "<c:marker><c:symbol val=\"diamond\"/><c:size val=\"5\"/><c:spPr><a:solidFill><a:srgbClr val=\"AA0000\"/>"
       "</a:solidFill><a:ln w=\"9525\"><a:solidFill><a:srgbClr "
       "val=\"000000\"/></a:solidFill></a:ln><a:effectLst/></c:spPr>"
       "</c:marker>"},
      {S::kDiamond, 7, true, true, false,
       "<c:marker><c:symbol val=\"diamond\"/><c:size val=\"7\"/><c:spPr><a:solidFill><a:srgbClr val=\"AA0000\"/>"
       "</a:solidFill><a:ln w=\"9525\"><a:solidFill><a:srgbClr val=\"000000\"/></a:solidFill></a:ln><a:effectLst/>"
       "</c:spPr></c:marker>"},
      {S::kDiamond, 7, true, false, true,
       "<c:marker><c:symbol val=\"diamond\"/><c:size val=\"7\"/><c:spPr><a:solidFill><a:srgbClr val=\"AA0000\"/>"
       "</a:solidFill><a:ln w=\"9525\"><a:solidFill><a:schemeClr val=\"accent1\"/></a:solidFill>"
       "<a:prstDash val=\"dash\"/></a:ln><a:effectLst/></c:spPr></c:marker>"},
      {S::kDiamond, 7, false, true, false,
       "<c:marker><c:symbol val=\"diamond\"/><c:size val=\"7\"/><c:spPr><a:solidFill><a:schemeClr "
       "val=\"accent1\"/></a:solidFill><a:ln w=\"9525\"><a:solidFill><a:srgbClr val=\"000000\"/></a:solidFill>"
       "</a:ln><a:effectLst/></c:spPr></c:marker>"},
      {S::kAuto, 7, true, true, false,
       "<c:marker><c:symbol val=\"diamond\"/><c:size val=\"7\"/><c:spPr><a:solidFill><a:srgbClr val=\"AA0000\"/>"
       "</a:solidFill><a:ln w=\"9525\"><a:solidFill><a:srgbClr val=\"000000\"/></a:solidFill></a:ln><a:effectLst/>"
       "</c:spPr></c:marker>"},
      {S::kNone, 7, true, true, false, "<c:marker><c:symbol val=\"none\"/></c:marker>"},
  };
  for (const Row& r : rows) {
    SCOPED_TRACE(r.want);
    Workbook wb = LoadFixture("chart_line.xlsx");
    const Located c = Find(wb, "xl/charts/chart1.xml");
    MustOk(set_chart_series(wb, c.sheet, c.id, 0, 0, patch(r.symbol, r.size, r.fill, r.line_color, r.dash)));
    EXPECT_EQ(marker(wb, c), r.want);
  }
  // Unstyled charts get no outline; a series past the sixth takes the colour style's next variation.
  Workbook plain = GridBook();
  const std::uint32_t line = Insert(plain, K::kLine);
  MustOk(set_chart_series(plain, 0, line, 0, 0, patch(S::kDiamond, 7, true, false, true)));
  ExpectSameForm(
      Between(PartText(plain, Must(all_chart_parts(plain))[0].ref.part_path), "<c:marker><c:symbol val=\"diamond",
              "</c:marker>"),
      "<c:marker><c:symbol val=\"diamond\"/><c:size val=\"7\"/><c:spPr><a:solidFill><a:srgbClr "
      "val=\"AA0000\"/></a:solidFill><a:ln><a:prstDash val=\"dash\"/></a:ln><a:effectLst/></c:spPr></c:marker>");
  Workbook wb = LoadFixture("chart_line.xlsx");
  const Located c = Find(wb, "xl/charts/chart1.xml");
  ChartSeriesPatch extra;
  extra.val = ChartSeriesSource::Ref("Sheet1!$B$2:$B$5");
  std::uint32_t idx = 0;
  while (idx < 7U) {
    idx = Must(add_chart_series(wb, c.sheet, c.id, 0, extra));
  }
  MustOk(set_chart_series(wb, c.sheet, c.id, 0, 7, patch(S::kAuto, 7, true, false, true)));
  const ChartSeries seventh = Must(get_chart(wb, c.sheet, c.id)).plots[0].series[7];
  ASSERT_TRUE(seventh.marker.has_value());
  EXPECT_EQ(seventh.marker->symbol, S::kDot);
  EXPECT_NE(PartText(wb, c.path)
                .find("<a:ln w=\"9525\"><a:solidFill><a:schemeClr val=\"accent2\"><a:lumMod "
                      "val=\"60000\"/></a:schemeClr></a:solidFill><a:prstDash"),
            std::string::npos);

  // Points: a shown marker settles as a series one; an automatic one takes the series symbol.
  ChartPointPatch pt;
  ChartMarkerPatch mk;
  mk.symbol = S::kSquare;
  mk.fill.color = ChartPatchField<DrawingColor>::Set(Dc(RgbColor(0xFFAA0000U)));
  mk.line.color = ChartPatchField<DrawingColor>::Set(Dc(RgbColor(0xFF000000U)));
  pt.marker = ChartPatchField<ChartMarkerPatch>::Set(mk);
  MustOk(set_chart_point(wb, c.sheet, c.id, 0, 1, 1, pt));
  mk.symbol = S::kAuto;
  mk.size = ChartPatchField<double>::Set(9.0);
  pt.marker = ChartPatchField<ChartMarkerPatch>::Set(mk);
  MustOk(set_chart_point(wb, c.sheet, c.id, 0, 0, 1, pt));
  const ChartModel m = Must(get_chart(wb, c.sheet, c.id));
  const ChartMarker& shown = *m.plots[0].series[1].points[0].marker;
  EXPECT_EQ(shown.size, std::optional<std::uint32_t>(5U));
  EXPECT_EQ(shown.line.width_emu, std::optional<std::int64_t>(9525));
  const ChartMarker& hidden = *m.plots[0].series[0].points[0].marker;
  EXPECT_EQ(hidden.symbol, S::kNone);
  EXPECT_FALSE(hidden.size.has_value());

  Workbook mw = LoadFixture("chart_line.xlsx");
  const Located circles = Find(mw, "xl/charts/chart4.xml");
  MustOk(set_chart_point(mw, circles.sheet, circles.id, 0, 0, 1, pt));
  EXPECT_EQ(Must(get_chart(mw, circles.sheet, circles.id)).plots[0].series[0].points[0].marker->symbol, S::kCircle);
}

// Every named marker shape writes and reads back; a picture marker needs a blip and is refused.
TEST(ChartEdit, MarkerSymbolsRoundTrip) {
  using S = ChartMarkerSymbol;
  Workbook wb = LoadFixture("chart_line.xlsx");
  const Located c = Find(wb, "xl/charts/chart4.xml");
  const std::pair<S, const char*> shapes[] = {
      {S::kX, "x"}, {S::kStar, "star"}, {S::kPlus, "plus"}, {S::kDot, "dot"}, {S::kDash, "dash"}};
  for (const auto& [symbol, name] : shapes) {
    SCOPED_TRACE(name);
    ChartMarkerPatch mk;
    mk.symbol = symbol;
    ChartSeriesPatch p;
    p.marker = ChartPatchField<ChartMarkerPatch>::Set(mk);
    MustOk(set_chart_series(wb, c.sheet, c.id, 0, 0, p));
    const ChartSeries s = Must(get_chart(wb, c.sheet, c.id)).plots[0].series[0];
    ASSERT_TRUE(s.marker.has_value());
    EXPECT_EQ(s.marker->symbol, symbol);
    EXPECT_EQ(s.marker->symbol_name, name);
  }
  ChartMarkerPatch picture;
  picture.symbol = S::kPicture;
  ChartSeriesPatch p;
  p.marker = ChartPatchField<ChartMarkerPatch>::Set(picture);
  ExpectCode(set_chart_series(wb, c.sheet, c.id, 0, 0, p), Code::kInvalidArgument);
}

// Pairwise: plot kind x fill x transparency x line x width x dash x labels x marker.
TEST(ChartEdit, SeriesFormatPairwise) {
  struct Row {
    int kind;
    const char* fill;
    const char* alpha;
    const char* line;
    const char* width;
    const char* dash;
    const char* labels;
    const char* marker;
  };
  static const Row kRows[] = {
      {0, "clear", "clear", "keep", "set", "dot", "keep", "clear"},
      {5, "set", "clear", "color", "clear", "keep", "set", "keep"},
      {2, "set", "set", "color", "keep", "dashDot", "keep", "set"},
      {4, "keep", "clear", "keep", "clear", "dashDot", "clear", "set"},
      {2, "set", "keep", "none", "set", "keep", "clear", "clear"},
      {2, "keep", "keep", "keep", "keep", "dash", "keep", "keep"},
      {4, "clear", "keep", "color", "set", "solid", "set", "set"},
      {0, "keep", "keep", "color", "keep", "dot", "set", "clear"},
      {4, "set", "set", "none", "clear", "keep", "keep", "keep"},
      {5, "keep", "keep", "keep", "clear", "solid", "keep", "clear"},
      {0, "set", "set", "keep", "clear", "dash", "clear", "keep"},
      {5, "set", "set", "color", "set", "dash", "set", "clear"},
      {2, "set", "clear", "color", "keep", "solid", "clear", "keep"},
      {0, "keep", "keep", "keep", "keep", "keep", "set", "set"},
      {2, "clear", "clear", "none", "clear", "keep", "set", "set"},
      {5, "set", "set", "keep", "keep", "dot", "clear", "set"},
      {0, "clear", "keep", "none", "keep", "keep", "clear", "set"},
      {4, "clear", "keep", "keep", "keep", "dashDot", "keep", "clear"},
      {4, "set", "clear", "keep", "set", "dash", "set", "set"},
      {0, "keep", "clear", "keep", "keep", "solid", "keep", "clear"},
      {0, "set", "set", "color", "keep", "dashDot", "set", "clear"},
      {5, "keep", "clear", "color", "set", "dashDot", "set", "keep"},
      {5, "keep", "clear", "none", "keep", "keep", "set", "clear"},
      {5, "clear", "clear", "color", "keep", "dash", "clear", "set"},
      {2, "set", "clear", "color", "set", "dot", "keep", "clear"},
      {0, "clear", "clear", "keep", "set", "keep", "keep", "keep"},
      {4, "clear", "clear", "color", "set", "dot", "set", "keep"},
      {2, "clear", "clear", "color", "clear", "dot", "clear", "set"},
      {5, "set", "set", "color", "set", "solid", "set", "clear"},
  };
  const auto is = [](const char* a, const char* b) { return std::string(a) == b; };
  for (const Row& r : kRows) {
    SCOPED_TRACE(testing::Message() << r.kind << r.fill << r.alpha << r.line << r.width << r.dash << r.labels
                                    << r.marker);
    Workbook wb = GridBook();
    const K kind = static_cast<K>(r.kind);
    const std::uint32_t id = Insert(wb, kind);
    const ChartSeries before = Must(get_chart(wb, 0, id)).plots[0].series[0];
    ChartSeriesPatch p;
    if (is(r.fill, "set"))
      p.fill.color = ChartPatchField<DrawingColor>::Set(Dc(RgbColor(0xFF112233U)));
    if (is(r.fill, "clear"))
      p.fill.color = ChartPatchField<DrawingColor>::Clear();
    if (is(r.alpha, "set"))
      p.fill.transparency_pct = ChartPatchField<double>::Set(30.0);
    if (is(r.alpha, "clear"))
      p.fill.transparency_pct = ChartPatchField<double>::Clear();
    if (is(r.line, "color"))
      p.line.color = ChartPatchField<DrawingColor>::Set(Dc(RgbColor(0xFF445566U)));
    if (is(r.line, "none"))
      p.line.none = true;
    if (is(r.width, "set"))
      p.line.width_pt = ChartPatchField<double>::Set(2.0);
    if (is(r.width, "clear"))
      p.line.width_pt = ChartPatchField<double>::Clear();
    static const char* const kDash[] = {"solid", "dash", "dot", "dashDot"};
    for (int d = 0; d < 4; ++d) {
      if (is(r.dash, kDash[d]))
        p.line.dash = ChartPatchField<ChartLineDash>::Set(static_cast<ChartLineDash>(d));
    }
    if (is(r.labels, "set")) {
      ChartLabelsPatch l;
      l.show_val = true;
      l.show_cat = true;
      l.separator = ChartPatchField<std::string>::Set("; ");
      l.number_format = ChartPatchField<std::string>::Set("0.0");
      l.font_color = ChartPatchField<ColorSpec>::Set(RgbColor(0xFF0000FFU));
      l.font_size_pt = ChartPatchField<double>::Set(12.0);
      p.labels = ChartPatchField<ChartLabelsPatch>::Set(l);
    }
    if (is(r.labels, "clear"))
      p.labels = ChartPatchField<ChartLabelsPatch>::Clear();
    if (is(r.marker, "set")) {
      ChartMarkerPatch mk;
      mk.symbol = ChartMarkerSymbol::kDiamond;
      mk.size = ChartPatchField<double>::Set(7.0);
      mk.fill.color = ChartPatchField<DrawingColor>::Set(Dc(RgbColor(0xFFAABBCCU)));
      p.marker = ChartPatchField<ChartMarkerPatch>::Set(mk);
      p.smooth = true;
    }
    if (is(r.marker, "clear"))
      p.marker = ChartPatchField<ChartMarkerPatch>::Clear();
    const bool markers = kind == K::kLine || kind == K::kScatter;
    const auto result = set_chart_series(wb, 0, id, 0, 0, p);
    // Clearing a marker the plot cannot draw is a no-op; only setting one is refused.
    if (is(r.marker, "set") && !markers) {
      ExpectCode(result, Code::kInvalidArgument);
      continue;
    }
    MustOk(result);
    const ChartSeries s = Must(get_chart(wb, 0, id)).plots[0].series[0];
    // A line or scatter series takes no fill of its own.
    EXPECT_EQ(Argb(s.fill.color), markers               ? Argb(before.fill.color)
                                  : is(r.fill, "set")   ? std::optional<std::uint32_t>(0xFF112233U)
                                  : is(r.fill, "clear") ? std::nullopt
                                                        : Argb(before.fill.color));
    if (markers) {
      EXPECT_EQ(s.fill.alpha, before.fill.alpha);
    } else if (is(r.fill, "set") || is(r.alpha, "clear")) {
      EXPECT_EQ(s.fill.alpha, is(r.alpha, "set") ? std::optional<std::uint32_t>(70000U) : std::nullopt);
    }
    if (is(r.line, "color")) {
      EXPECT_EQ(Argb(s.line.color), std::optional<std::uint32_t>(0xFF445566U));
      EXPECT_FALSE(s.line.none);
    } else if (is(r.line, "none")) {
      EXPECT_TRUE(s.line.none);
      EXPECT_FALSE(s.line.color.has_value());
    } else {
      EXPECT_EQ(Argb(s.line.color), Argb(before.line.color));
    }
    EXPECT_EQ(s.line.width_emu, is(r.width, "set")     ? std::optional<std::int64_t>(25400)
                                : is(r.width, "clear") ? std::nullopt
                                                       : before.line.width_emu);
    if (!is(r.dash, "keep")) {
      EXPECT_EQ(s.line.dash_name, r.dash);
    }
    if (is(r.labels, "set")) {
      ASSERT_TRUE(s.labels.has_value());
      EXPECT_TRUE(s.labels->show_val);
      EXPECT_TRUE(s.labels->show_cat);
      EXPECT_FALSE(s.labels->show_pct);
      EXPECT_EQ(s.labels->separator, std::optional<std::string>("; "));
      ASSERT_TRUE(s.labels->num_fmt.has_value());
      EXPECT_EQ(s.labels->num_fmt->code, "0.0");
      EXPECT_EQ(Argb(s.labels->font_color), std::optional<std::uint32_t>(0xFF0000FFU));
      EXPECT_EQ(s.labels->font_size_hundredths_pt, std::optional<std::uint32_t>(1200U));
    } else if (is(r.labels, "clear")) {
      EXPECT_FALSE(s.labels.has_value());
    }
    if (is(r.marker, "set")) {
      ASSERT_TRUE(s.marker.has_value());
      EXPECT_EQ(s.marker->symbol, ChartMarkerSymbol::kDiamond);
      EXPECT_EQ(s.marker->size, std::optional<std::uint32_t>(7U));
      EXPECT_EQ(Argb(s.marker->fill.color), std::optional<std::uint32_t>(0xFFAABBCCU));
      EXPECT_EQ(s.smooth, Tri::kTrue);
    } else if (is(r.marker, "clear")) {
      EXPECT_FALSE(s.marker.has_value());
    }
  }
}

// ---------------------------------------------------------------------------
// Excel's XML forms
// ---------------------------------------------------------------------------

// Series fill / line / labels, point and vary-colours forms.
TEST(ChartEdit, FormatFormsMatchExcel) {
  const Workbook fmt = LoadFixture("chart_format.xlsx");
  const std::string col_form = PartText(fmt, "xl/charts/chart2.xml");
  const std::string vary_form = PartText(fmt, "xl/charts/chart4.xml");
  Workbook wb = LoadFixture("chart_filter.xlsx");
  const Located c = Find(wb, "xl/charts/chart3.xml");

  ChartSeriesPatch p;
  p.fill.color = ChartPatchField<DrawingColor>::Set(Dc(RgbColor(0xFF008000U)));
  p.fill.transparency_pct = ChartPatchField<double>::Set(50.0);
  p.line.color = ChartPatchField<DrawingColor>::Set(Dc(RgbColor(0xFF000000U)));
  p.line.width_pt = ChartPatchField<double>::Set(2.0);
  ChartLabelsPatch l;
  l.show_val = true;
  p.labels = ChartPatchField<ChartLabelsPatch>::Set(l);
  MustOk(set_chart_series(wb, c.sheet, c.id, 0, 0, p));
  const std::string text = PartText(wb, c.path);
  EXPECT_EQ(Between(text, "<c:spPr><a:solidFill><a:srgbClr", "</c:spPr>"),
            "<c:spPr><a:solidFill><a:srgbClr val=\"008000\"><a:alpha val=\"50000\"/></a:srgbClr></a:solidFill>"
            "<a:ln w=\"25400\"><a:solidFill><a:srgbClr val=\"000000\"/></a:solidFill></a:ln><a:effectLst/>"
            "</c:spPr>");
  ExpectSameForm(Between(text, "<c:dLbls>", "</c:dLbls>"), Between(col_form, "<c:dLbls>", "</c:dLbls>"));

  ChartPointPatch pt;
  pt.fill.color = ChartPatchField<DrawingColor>::Set(Dc(RgbColor(0xFF0000FFU)));
  pt.line.none = true;
  MustOk(set_chart_point(wb, c.sheet, c.id, 0, 1, 2, pt));
  std::string want = Between(col_form, "<c:dPt>", "</c:dPt>");
  want = std::regex_replace(want, std::regex("<c:extLst>.*</c:extLst>"), "");
  ExpectSameForm(Between(PartText(wb, c.path), "<c:dPt>", "</c:dPt>"), want);

  const Located single = Find(wb, "xl/charts/chart4.xml");
  ChartPlotPatch vary;
  vary.vary_colors = true;
  MustOk(set_chart_plot(wb, single.sheet, single.id, 0, vary));
  const std::string varied = PartText(wb, single.path);
  const auto points = [](const std::string& t) {
    return t.substr(t.find("<c:dPt>"), t.rfind("</c:dPt>") + 8 - t.find("<c:dPt>"));
  };
  ExpectSameForm(points(varied), points(vary_form));
  ExpectSameForm(Between(varied, "<c:ser>", "<c:invertIfNegative"),
                 Between(vary_form, "<c:ser>", "<c:invertIfNegative"));
}

// Varying a column plot writes one point per cached slot, so a series past the row limit is
// refused before any series is touched.
TEST(ChartEdit, VaryColorsRefusesASeriesPastTheRowLimit) {
  Workbook wb = GridBook();
  const std::uint32_t id = Insert(wb, K::kBar);
  const Located c = Find(wb);
  std::string xml = PartText(wb, c.path);
  const std::size_t second = xml.find("<c:ser>", xml.find("<c:ser>") + 1U);
  ASSERT_NE(second, std::string::npos);
  const std::size_t count = xml.find("<c:ptCount val=\"", xml.find("<c:val>", second));
  ASSERT_NE(count, std::string::npos);
  const std::size_t value = count + std::string("<c:ptCount val=\"").size();
  xml.replace(value, xml.find('"', value) - value, "1048577");
  MustOk(wb.replace_passthrough_part(c.path, std::vector<std::uint8_t>(xml.begin(), xml.end())));
  const std::string before = PartText(wb, c.path);

  ChartPlotPatch vary;
  vary.vary_colors = true;
  ExpectCode(set_chart_plot(wb, c.sheet, id, 0, vary), Code::kInvalidArgument);
  EXPECT_EQ(PartText(wb, c.path), before);
}

TEST(ChartEdit, VaryColorsPreservesPointOrderAndSchemaPosition) {
  Workbook wb = GridBook();
  const std::uint32_t id = Insert(wb, K::kBar);
  const Located chart = Find(wb);
  ASSERT_EQ(chart.id, id);
  std::string xml = PartText(wb, chart.path);

  const auto original_point = [](std::uint32_t index, const char* marker) {
    return "<c:dPt><c:idx val=\"" + std::to_string(index) +
           "\"/><c:extLst><c:ext uri=\"urn:test\"><x:payload xmlns:x=\"urn:test\">" + marker +
           "</x:payload></c:ext></c:extLst></c:dPt>";
  };
  const auto inject_points = [&](std::size_t series_index, const std::string& points) {
    std::size_t series = 0;
    for (std::size_t i = 0; i <= series_index; ++i) {
      series = xml.find("<c:ser>", i == 0U ? 0U : series + std::string("<c:ser>").size());
      ASSERT_NE(series, std::string::npos);
    }
    const std::size_t category = xml.find("<c:cat>", series);
    ASSERT_NE(category, std::string::npos);
    xml.insert(category, points);
  };
  inject_points(0U, original_point(5U, "keep-5") + original_point(1U, "keep-1a") + original_point(3U, "keep-3") +
                        original_point(1U, "keep-1b") + original_point(9U, "keep-9"));
  inject_points(1U, original_point(2U, "keep-2a") + original_point(0U, "keep-0") + original_point(2U, "keep-2b"));
  ASSERT_TRUE(
      static_cast<bool>(wb.replace_passthrough_part(chart.path, std::vector<std::uint8_t>(xml.begin(), xml.end()))));

  ChartPlotPatch vary;
  vary.vary_colors = true;
  MustOk(set_chart_plot(wb, chart.sheet, chart.id, 0U, vary));
  const std::string edited = PartText(wb, chart.path);

  const auto point_indices = [&](std::size_t series_index) {
    std::vector<std::uint32_t> indices;
    std::size_t series = 0;
    for (std::size_t i = 0; i <= series_index; ++i) {
      series = edited.find("<c:ser>", i == 0U ? 0U : series + std::string("<c:ser>").size());
      EXPECT_NE(series, std::string::npos);
      if (series == std::string::npos) {
        return indices;
      }
    }
    const std::size_t series_end = edited.find("</c:ser>", series);
    EXPECT_NE(series_end, std::string::npos);
    if (series_end == std::string::npos) {
      return indices;
    }
    std::size_t point = edited.find("<c:dPt>", series);
    while (point != std::string::npos && point < series_end) {
      const std::size_t index = edited.find("<c:idx val=\"", point);
      EXPECT_NE(index, std::string::npos);
      if (index == std::string::npos) {
        return indices;
      }
      const std::size_t value = index + std::string("<c:idx val=\"").size();
      const std::size_t end = edited.find('"', value);
      EXPECT_NE(end, std::string::npos);
      if (end == std::string::npos) {
        return indices;
      }
      indices.push_back(static_cast<std::uint32_t>(std::stoul(edited.substr(value, end - value))));
      const std::size_t close = edited.find("</c:dPt>", point);
      EXPECT_NE(close, std::string::npos);
      if (close == std::string::npos) {
        return indices;
      }
      point = edited.find("<c:dPt>", close + std::string("</c:dPt>").size());
    }
    return indices;
  };

  EXPECT_EQ(point_indices(0U), (std::vector<std::uint32_t>{0U, 2U, 5U, 1U, 3U, 1U, 9U}));
  EXPECT_EQ(point_indices(1U), (std::vector<std::uint32_t>{1U, 2U, 0U, 2U, 3U}));
  EXPECT_EQ(point_indices(2U), (std::vector<std::uint32_t>{0U, 1U, 2U, 3U}));

  const char* const retained_markers[] = {"keep-5", "keep-1a", "keep-3", "keep-1b",
                                          "keep-9", "keep-2a", "keep-0", "keep-2b"};
  std::size_t previous_marker = 0;
  for (const char* marker : retained_markers) {
    const std::size_t position = edited.find(marker);
    ASSERT_NE(position, std::string::npos) << marker;
    EXPECT_LT(previous_marker, position) << marker;
    previous_marker = position;
  }

  std::size_t third_series = 0;
  for (std::size_t i = 0; i < 3U; ++i) {
    third_series = edited.find("<c:ser>", i == 0U ? 0U : third_series + std::string("<c:ser>").size());
    ASSERT_NE(third_series, std::string::npos);
  }
  const std::size_t last_point = edited.find("<c:dPt><c:idx val=\"3\"", third_series);
  const std::size_t category = edited.find("<c:cat>", third_series);
  ASSERT_NE(last_point, std::string::npos);
  ASSERT_NE(category, std::string::npos);
  EXPECT_LT(last_point, category);

  MustOk(set_chart_plot(wb, chart.sheet, chart.id, 0U, vary));
  EXPECT_EQ(PartText(wb, chart.path), edited);
}

ColorSpec ThemeColor(std::uint32_t theme, double tint) {
  ColorSpec spec;
  spec.kind = ColorSpec::Kind::kTheme;
  spec.theme = theme;
  spec.tint = tint;
  return spec;
}

// A Theme colour writes the palette form Excel saves, keeps `a:alpha`, and reads back at 1e-5.
TEST(ChartEdit, ThemeColourWritesPaletteFormAndRoundTrips) {
  Workbook wb = LoadFixture("chart_column.xlsx");
  const Located c = Find(wb);
  const auto series_xml = [&] { return Between(PartText(wb, c.path), "<c:ser>", "</c:ser>"); };

  ChartSeriesPatch p;
  p.fill.color = ChartPatchField<DrawingColor>::Set(Dc(ThemeColor(4, 0.4)));
  p.fill.transparency_pct = ChartPatchField<double>::Set(25.0);
  p.line.color = ChartPatchField<DrawingColor>::Set(Dc(ThemeColor(1, -0.25)));
  MustOk(set_chart_series(wb, c.sheet, c.id, 0, 0, p));
  std::string xml = series_xml();
  EXPECT_NE(xml.find("<a:schemeClr val=\"accent1\"><a:lumMod val=\"60000\"/><a:lumOff val=\"40000\"/>"
                     "<a:alpha val=\"75000\"/></a:schemeClr>"),
            std::string::npos)
      << xml;
  EXPECT_NE(xml.find("<a:schemeClr val=\"tx1\"><a:lumMod val=\"75000\"/></a:schemeClr>"), std::string::npos) << xml;

  // Replacing the colour keeps the alpha.
  ChartSeriesPatch swap;
  swap.fill.color = ChartPatchField<DrawingColor>::Set(Dc(ThemeColor(0, 0.0)));
  MustOk(set_chart_series(wb, c.sheet, c.id, 0, 0, swap));
  xml = series_xml();
  EXPECT_NE(xml.find("<a:schemeClr val=\"bg1\"><a:alpha val=\"75000\"/></a:schemeClr>"), std::string::npos) << xml;

  // A tint expands to lumMod / lumOff in 1/100000 units, the half rounded away from zero.
  struct Expansion {
    double tint;
    double lum_mod;
    double lum_off;
  };
  const Expansion expansions[] = {
      {0.4, 60000.0, 40000.0}, {-0.25, 75000.0, 0.0}, {0.123456, 87654.0, 12346.0}, {0.123455, 87654.0, 12346.0}};
  for (const auto& [tint, want_mod, want_off] : expansions) {
    ChartSeriesPatch round;
    round.fill.color = ChartPatchField<DrawingColor>::Set(Dc(ThemeColor(7, tint)));
    MustOk(set_chart_series(wb, c.sheet, c.id, 0, 0, round));
    const ChartSeries s = Must(get_chart(wb, c.sheet, c.id)).plots[0].series[0];
    ASSERT_TRUE(s.fill.color.has_value());
    EXPECT_EQ(s.fill.color->base.kind, ColorSpec::Kind::kTheme);
    EXPECT_EQ(s.fill.color->base.theme, 7U);
    // A read never carries a tint: it is the lumMod / lumOff pair the tint expands to.
    double lum_mod = 100000.0;
    double lum_off = 0.0;
    for (const ColorTransform& t : s.fill.color->transforms) {
      if (t.name == "lumMod") {
        lum_mod = static_cast<double>(t.value.value_or(0));
      } else if (t.name == "lumOff") {
        lum_off = static_cast<double>(t.value.value_or(0));
      }
    }
    EXPECT_EQ(lum_mod, want_mod) << tint;
    EXPECT_EQ(lum_off, want_off) << tint;
  }
}

TEST(ChartFillNoneOther, NoFillRoundTrip) {
  Workbook wb = LoadFixture("chart_column.xlsx");
  const Located col = Find(wb, "xl/charts/chart1.xml");
  ChartSeriesPatch hide;
  hide.fill.none = true;
  MustOk(set_chart_series(wb, col.sheet, col.id, 0, 0, hide));
  EXPECT_NE(PartText(wb, col.path).find("<a:noFill/>"), std::string::npos);
  ChartSeries s = Must(get_chart(wb, col.sheet, col.id)).plots[0].series[0];
  EXPECT_TRUE(s.fill.none);
  EXPECT_FALSE(s.fill.other);
  EXPECT_FALSE(s.fill.color.has_value());

  const Workbook reloaded = OoxmlRoundTrip(wb);
  const Located again = Find(reloaded, "xl/charts/chart1.xml");
  s = Must(get_chart(reloaded, again.sheet, again.id)).plots[0].series[0];
  EXPECT_TRUE(s.fill.none);

  ChartSeriesPatch show;
  show.fill.none = false;
  show.fill.color = ChartPatchField<DrawingColor>::Set(Dc(RgbColor(0xFF1F77B4U)));
  MustOk(set_chart_series(wb, col.sheet, col.id, 0, 0, show));
  s = Must(get_chart(wb, col.sheet, col.id)).plots[0].series[0];
  EXPECT_FALSE(s.fill.none);
  EXPECT_EQ(Argb(s.fill.color), std::optional<std::uint32_t>(0xFF1F77B4U));
}

}  // namespace
}  // namespace formulon
