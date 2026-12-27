#include "chart/chart_edit.h"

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

ChartPlotType PlotType(K kind) {
  static const ChartPlotType kTypes[] = {ChartPlotType::kBar,     ChartPlotType::kBar, ChartPlotType::kLine,
                                         ChartPlotType::kArea,    ChartPlotType::kPie, ChartPlotType::kScatter,
                                         ChartPlotType::kDoughnut};
  return kTypes[static_cast<int>(kind)];
}

void ExpectKind(const ChartPlot& plot, K kind, ChartGrouping grouping) {
  EXPECT_EQ(plot.type, PlotType(kind));
  if (kind == K::kColumn || kind == K::kBar) {
    EXPECT_EQ(plot.bar_dir, kind == K::kBar ? ChartBarDirection::kBar : ChartBarDirection::kCol);
    EXPECT_EQ(plot.grouping, grouping == ChartGrouping::kStandard ? ChartGrouping::kClustered : grouping);
  } else if (kind == K::kLine || kind == K::kArea) {
    EXPECT_EQ(plot.grouping, grouping == ChartGrouping::kClustered ? ChartGrouping::kStandard : grouping);
  } else {
    EXPECT_FALSE(plot.grouping.has_value());
  }
}

std::vector<std::string> ValueRefs(const ChartModel& m) {
  std::vector<std::string> out;
  for (const ChartSeries& s : m.plots[0].series) {
    out.push_back(m.plots[0].type == ChartPlotType::kScatter ? s.y.formula : s.val.formula);
  }
  return out;
}

// ---------------------------------------------------------------------------
// Insert and type change (pairwise: kind x grouping x direction x headers x target kind)
// ---------------------------------------------------------------------------

TEST(ChartEdit, InsertAndChangeTypePairwise) {
  static const int kRows[][6] = {
      {4, 2, 2, 2, 2, 3}, {1, 2, 0, 1, 1, 0}, {0, 0, 2, 1, 0, 2}, {0, 1, 1, 0, 1, 3}, {0, 0, 0, 2, 1, 4},
      {0, 2, 1, 0, 2, 1}, {5, 1, 0, 0, 0, 2}, {5, 1, 2, 1, 2, 5}, {1, 0, 1, 2, 0, 5}, {2, 2, 1, 1, 0, 4},
      {3, 1, 2, 2, 1, 4}, {3, 0, 1, 0, 2, 0}, {0, 1, 2, 0, 0, 0}, {0, 0, 1, 1, 0, 1}, {2, 0, 0, 0, 2, 3},
      {5, 0, 1, 2, 1, 0}, {4, 1, 2, 1, 0, 1}, {0, 0, 0, 0, 1, 5}, {3, 2, 0, 1, 2, 3}, {1, 1, 2, 0, 2, 4},
      {4, 0, 1, 2, 2, 2}, {2, 1, 0, 2, 1, 1}, {2, 2, 2, 0, 1, 2}, {5, 2, 1, 2, 0, 3}, {2, 1, 0, 1, 0, 0},
      {2, 2, 2, 0, 0, 5}, {4, 1, 2, 1, 0, 0}, {4, 0, 0, 0, 1, 4}, {4, 2, 1, 1, 2, 5}, {3, 0, 0, 1, 0, 2},
      {1, 1, 2, 1, 2, 2}, {3, 0, 1, 1, 0, 1}, {5, 2, 1, 1, 2, 4}, {5, 0, 1, 1, 0, 1}, {1, 2, 0, 0, 1, 1},
      {3, 2, 2, 0, 0, 5}, {1, 0, 2, 1, 2, 3}};
  for (const auto& row : kRows) {
    SCOPED_TRACE(testing::Message() << row[0] << row[1] << row[2] << row[3] << row[4] << row[5]);
    Workbook wb = GridBook();
    ChartInsertOptions o;
    o.kind = static_cast<K>(row[0]);
    o.grouping = static_cast<ChartGrouping>(row[1]);
    o.direction = static_cast<D>(row[2]);
    o.header_row = static_cast<H>(row[3]);
    o.header_column = static_cast<H>(row[4]);
    o.source = "Sheet1!$A$1:$D$5";
    const auto split = split_chart_source(wb, 0, o.source, o.kind, o.direction, o.header_row, o.header_column);
    ASSERT_TRUE(static_cast<bool>(split));
    const std::uint32_t id = Must(insert_chart(wb, 0, o));
    EXPECT_TRUE(NoRefresh(wb));

    const ChartModel m = Must(get_chart(wb, 0, id));
    ASSERT_EQ(m.plots.size(), 1U);
    ExpectKind(m.plots[0], o.kind, o.grouping);
    EXPECT_EQ(m.plots[0].series.size(), split.value().series.size());
    EXPECT_EQ(m.anchor_kind, AnchorKind::kTwoCell);
    EXPECT_EQ(m.cx, 4572000);
    EXPECT_EQ(m.cy, 2743200);
    EXPECT_EQ(m.title.kind, ChartTitleKind::kAuto);
    ASSERT_TRUE(m.source.has_value());
    EXPECT_EQ(m.source->range, "Sheet1!$A$1:$D$5");
    EXPECT_EQ(m.source->direction, split.value().direction);
    EXPECT_EQ(Must(get_chart_data(wb, 0, id)).series.size(), split.value().series.size());

    const K to = static_cast<K>(row[5]);
    MustOk(set_chart_type(wb, 0, id, 0, to, o.grouping));
    const ChartModel after = Must(get_chart(wb, 0, id));
    ASSERT_EQ(after.plots.size(), 1U);
    ExpectKind(after.plots[0], to, o.grouping);
    EXPECT_EQ(ValueRefs(after), ValueRefs(m));
    EXPECT_EQ(after.axes.size(), to == K::kPie ? 0U : 2U);
    for (const ChartAxis& a : after.axes) {
      EXPECT_EQ(a.kind, to == K::kScatter || a.id != after.plots[0].axis_ids[0] ? ChartAxisKind::kValue
                                                                                : ChartAxisKind::kCategory);
    }
    EXPECT_TRUE(NoRefresh(wb));
  }
}

// A scatter source of one column has no X range: its series holds yVal only, never an xVal with an empty c:f.
TEST(ChartEdit, ScatterWithoutAnXRangeWritesNoXVal) {
  Workbook wb = GridBook();
  const std::uint32_t id = Insert(wb, K::kScatter, ChartGrouping::kClustered, "Sheet1!$G$1:$G$5");
  const std::string xml = PartText(wb, Find(wb).path);
  EXPECT_EQ(xml.find("<c:xVal>"), std::string::npos) << xml;
  EXPECT_EQ(xml.find("<c:f></c:f>"), std::string::npos) << xml;
  EXPECT_NE(xml.find("<c:yVal><c:numRef><c:f>Sheet1!$G$2:$G$5</c:f>"), std::string::npos) << xml;
  const ChartModel m = Must(get_chart(wb, 0, id));
  ASSERT_EQ(m.plots[0].series.size(), 1U);

  ChartSeriesPatch added;
  added.y = ChartSeriesSource::Ref("Sheet1!$F$2:$F$5");
  Must(add_chart_series(wb, 0, id, 0, added));
  EXPECT_EQ(PartText(wb, Find(wb).path).find("<c:xVal>"), std::string::npos);
}

TEST(ChartEdit, InsertTitleLegendAndRefusals) {
  Workbook wb = GridBook();
  ChartInsertOptions o;
  o.source = "Sheet1!$A$1:$C$5";
  o.title = std::string();
  o.legend = ChartLegendPosition::kNone;
  o.placement.width_emu = 1000000;
  o.placement.height_emu = 500000;
  o.name = "mine";
  const std::uint32_t id = Must(insert_chart(wb, 0, o));
  const ChartModel m = Must(get_chart(wb, 0, id));
  EXPECT_EQ(m.title.kind, ChartTitleKind::kNone);
  EXPECT_EQ(m.auto_title_deleted, Tri::kTrue);
  EXPECT_FALSE(m.legend.present);
  EXPECT_EQ(m.cx, 1000000);
  EXPECT_EQ(m.name, "mine");
  o.title = std::string("Sales");
  const std::uint32_t second = Must(insert_chart(wb, 0, o));
  EXPECT_NE(second, id);
  EXPECT_EQ(Must(get_chart(wb, 0, second)).title.text, "Sales");

  o.source = "Sheet1!#REF!";
  ExpectCode(insert_chart(wb, 0, o), Code::kIoChartInvalidReference);
  ExpectCode(insert_chart(wb, 9, o), Code::kSheetIndexOutOfRange);
  ExpectCode(get_chart(wb, 0, 999), Code::kNotFound);

  Workbook xlsb = LoadFixture("chart_xlsb.xlsb");
  const Located x = Find(xlsb);
  EXPECT_TRUE(static_cast<bool>(get_chart(xlsb, x.sheet, x.id)));
  o.source = "Sheet1!$A$1:$C$5";
  EXPECT_NE(Must(insert_chart(xlsb, x.sheet, o)), x.id);
  ChartTitle title;
  title.kind = ChartTitleKind::kText;
  title.text = "Lifted";
  MustOk(set_chart_title(xlsb, x.sheet, x.id, title));
  EXPECT_EQ(Must(get_chart(xlsb, x.sheet, x.id)).title.text, "Lifted");

  // A drawing reachable only through an unknown drawing relationship is the
  // state an unliftable `.xlsb` drawing is left in.
  Workbook retained = LoadFixture("chart_xlsb.xlsb");
  Sheet& sheet = retained.sheet(x.sheet);
  ASSERT_FALSE(sheet.drawing_rel_target().empty());
  std::vector<UnknownRelationship> rels = sheet.unknown_relationships();
  rels.push_back(UnknownRelationship{"rId9", std::string(io::kRelDrawing), sheet.drawing_rel_target(), false});
  sheet.set_unknown_relationships(std::move(rels));
  sheet.set_drawing_rel_target(std::string());
  EXPECT_TRUE(static_cast<bool>(get_chart(retained, x.sheet, x.id)));
  ExpectCode(insert_chart(retained, x.sheet, o), Code::kIoDrawingUnparseable);
  ExpectCode(set_chart_title(retained, x.sheet, x.id, title), Code::kIoDrawingUnparseable);
}

TEST(ChartEdit, ChartexAndPivotRefusals) {
  Workbook cx = LoadFixture("chart_chartex.xlsx");
  const Located c = Find(cx);
  EXPECT_TRUE(Must(get_chart(cx, c.sheet, c.id)).is_chartex);
  ExpectCode(set_chart_title(cx, c.sheet, c.id, ChartTitle{}), Code::kIoChartUnsupportedKind);
  ExpectCode(set_chart_display(cx, c.sheet, c.id, DisplayOf(ChartBlanksAs::kGap, Tri::kTrue)),
             Code::kIoChartUnsupportedKind);
  ExpectCode(preview_chart_data(cx, c.sheet, c.id, ChartPreviewOverrides{}), Code::kIoChartUnsupportedKind);

  Workbook pv = LoadFixture("chart_pivot.xlsx");
  const Located p = Find(pv);
  ASSERT_TRUE(Must(get_chart(pv, p.sheet, p.id)).is_pivot_chart);
  ChartSeriesPatch rename;
  rename.name = ChartSeriesSource::Ref("Sheet1!$A$1");
  ExpectCode(set_chart_series(pv, p.sheet, p.id, 0, 0, rename), Code::kIoChartUnsupportedKind);
  ExpectCode(add_chart_series(pv, p.sheet, p.id, 0, rename), Code::kIoChartUnsupportedKind);
  ExpectCode(remove_chart_series(pv, p.sheet, p.id, 0, 0), Code::kIoChartUnsupportedKind);
  ExpectCode(set_chart_filter(pv, p.sheet, p.id, {0}, {}), Code::kIoChartUnsupportedKind);
  ExpectCode(set_chart_source(pv, p.sheet, p.id, "Sheet1!$A$1:$B$3", D::kAuto, H::kAuto, H::kAuto),
             Code::kIoChartUnsupportedKind);
  ExpectCode(set_chart_type(pv, p.sheet, p.id, 0, K::kScatter, ChartGrouping::kClustered),
             Code::kIoChartUnsupportedKind);
  ChartTitle title;
  title.kind = ChartTitleKind::kText;
  title.text = "Pivot";
  MustOk(set_chart_title(pv, p.sheet, p.id, title));
  EXPECT_EQ(Must(get_chart(pv, p.sheet, p.id)).title.text, "Pivot");
  ChartSeriesPatch color;
  color.fill.color = ChartPatchField<DrawingColor>::Set(Dc(RgbColor(0xFF102030U)));
  MustOk(set_chart_series(pv, p.sheet, p.id, 0, 0, color));
}

// ---------------------------------------------------------------------------
// No-op edits write nothing; a bad reference writes nothing
// ---------------------------------------------------------------------------

TEST(ChartEdit, NoOpAndFailedEditsWriteNothing) {
  Workbook wb = LoadFixture("chart_column.xlsx");
  const Located c = Find(wb);
  const ChartModel m = Must(get_chart(wb, c.sheet, c.id));
  const auto before = Parts(wb);
  MustOk(set_chart_display(wb, c.sheet, c.id, DisplayOf(m.disp_blanks_as, m.plot_vis_only)));
  ChartPlotPatch plot;
  plot.gap_width = m.plots[0].gap_width;
  plot.vary_colors = m.plots[0].vary_colors == Tri::kTrue;
  MustOk(set_chart_plot(wb, c.sheet, c.id, 0, plot));
  MustOk(set_chart_type(wb, c.sheet, c.id, 0, K::kColumn, *m.plots[0].grouping));
  ChartLegendPatch legend;
  legend.position = m.legend.position;
  legend.overlay = m.legend.overlay;
  MustOk(set_chart_legend(wb, c.sheet, c.id, legend));
  MustOk(set_chart_point(wb, c.sheet, c.id, 0, m.plots[0].series[0].idx, 3, ChartPointPatch{}));
  MustOk(set_chart_series(wb, c.sheet, c.id, 0, m.plots[0].series[0].idx, ChartSeriesPatch{}));
  MustOk(set_chart_filter(wb, c.sheet, c.id, {}, {}));
  MustOk(set_chart_axis(wb, c.sheet, c.id, m.axes[0].id, ChartAxisPatch{}));
  ChartTitle same = m.title;
  if (same.kind == ChartTitleKind::kAuto) {
    MustOk(set_chart_title(wb, c.sheet, c.id, same));
  }
  ChartSeriesPatch bad;
  bad.val = ChartSeriesSource::Ref("Nope!$A$1:$A$4");
  bad.fill.color = ChartPatchField<DrawingColor>::Set(Dc(RgbColor(0xFF000000U)));
  ExpectCode(set_chart_series(wb, c.sheet, c.id, 0, m.plots[0].series[0].idx, bad), Code::kIoChartInvalidReference);
  bad.val = ChartSeriesSource::None();
  ExpectCode(set_chart_series(wb, c.sheet, c.id, 0, m.plots[0].series[0].idx, bad), Code::kInvalidArgument);
  ChartSeriesPatch marker;
  marker.marker = ChartPatchField<ChartMarkerPatch>::Set(ChartMarkerPatch{});
  ExpectCode(set_chart_series(wb, c.sheet, c.id, 0, m.plots[0].series[0].idx, marker), Code::kInvalidArgument);
  ChartAxisPatch unit;
  unit.major_unit = ChartPatchField<double>::Set(2.0);
  ExpectCode(
      set_chart_axis(wb, c.sheet, c.id, m.axes[0].kind == ChartAxisKind::kCategory ? m.axes[0].id : m.axes[1].id, unit),
      Code::kInvalidArgument);
  ExpectCode(set_chart_axis(wb, c.sheet, c.id, 12345U, unit), Code::kNotFound);
  // A refusal found after the earlier fields were applied still leaves the stored chart as it was.
  const std::uint32_t value_axis = m.axes[0].kind == ChartAxisKind::kCategory ? m.axes[1].id : m.axes[0].id;
  ChartAxisPatch late;
  late.title = ChartPatchField<ChartTitle>::Set({ChartTitleKind::kText, "Late", ""});
  late.min = ChartPatchField<double>::Set(1.0);
  late.major_unit = ChartPatchField<double>::Set(5.0);
  late.major_gridlines = false;
  late.position = static_cast<ChartAxisPosition>(99);
  ExpectCode(set_chart_axis(wb, c.sheet, c.id, value_axis, late), Code::kInvalidArgument);
  late.position.reset();
  late.tick_label_pos = ChartPatchField<std::string>::Set("middle");
  ExpectCode(set_chart_axis(wb, c.sheet, c.id, value_axis, late), Code::kInvalidArgument);
  ExpectCode(set_chart_filter(wb, c.sheet, c.id, {99}, {}), Code::kNotFound);
  ExpectCode(set_chart_filter(wb, c.sheet, c.id, {}, {0, 1, 2, 3}), Code::kInvalidArgument);
  ChartPlotPatch angle;
  angle.first_slice_angle = 10;
  ExpectCode(set_chart_plot(wb, c.sheet, c.id, 0, angle), Code::kInvalidArgument);
  ExpectCode(set_chart_plot(wb, c.sheet, c.id, m.plots.size(), angle), Code::kIndexOutOfRange);
  ExpectCode(set_chart_plot(wb, c.sheet, 999U, 0, angle), Code::kNotFound);
  ExpectCode(set_chart_series(wb, c.sheet, c.id, 0, 99U, marker), Code::kNotFound);
  // A colour to set needs an Rgb or Theme base; only Clear removes one.
  ChartSeriesPatch baseless;
  baseless.fill.color = ChartPatchField<DrawingColor>::Set(DrawingColor{});
  ExpectCode(set_chart_series(wb, c.sheet, c.id, 0, m.plots[0].series[0].idx, baseless), Code::kInvalidArgument);
  baseless = ChartSeriesPatch{};
  baseless.line.color = ChartPatchField<DrawingColor>::Set(DrawingColor{});
  ExpectCode(set_chart_series(wb, c.sheet, c.id, 0, m.plots[0].series[0].idx, baseless), Code::kInvalidArgument);
  ChartLabelsPatch labels;
  labels.show_val = true;
  labels.font_color = ChartPatchField<ColorSpec>::Set(ColorSpec{});
  baseless = ChartSeriesPatch{};
  baseless.labels = ChartPatchField<ChartLabelsPatch>::Set(labels);
  ExpectCode(set_chart_series(wb, c.sheet, c.id, 0, m.plots[0].series[0].idx, baseless), Code::kInvalidArgument);
  EXPECT_EQ(Parts(wb), before);
}

// ---------------------------------------------------------------------------
// Set -> get round trips of every editable field
// ---------------------------------------------------------------------------

TEST(ChartEdit, TitleLegendDisplayPlotRoundTrip) {
  Workbook wb = GridBook();
  const std::uint32_t id = Insert(wb, K::kColumn);
  ChartTitle t;
  t.kind = ChartTitleKind::kText;
  t.text = "Two\nlines";
  MustOk(set_chart_title(wb, 0, id, t));
  EXPECT_EQ(Must(get_chart(wb, 0, id)).title.text, "Two\nlines");
  t.kind = ChartTitleKind::kRef;
  t.ref_formula = "Sheet1!$B$1";
  MustOk(set_chart_title(wb, 0, id, t));
  ChartModel m = Must(get_chart(wb, 0, id));
  EXPECT_EQ(m.title.kind, ChartTitleKind::kRef);
  EXPECT_EQ(m.title.ref_formula, "Sheet1!$B$1");
  EXPECT_EQ(Must(get_chart_data(wb, 0, id)).title_text, std::optional<std::string>("S1"));
  t.kind = ChartTitleKind::kNone;
  MustOk(set_chart_title(wb, 0, id, t));
  m = Must(get_chart(wb, 0, id));
  EXPECT_EQ(m.title.kind, ChartTitleKind::kNone);
  EXPECT_EQ(m.auto_title_deleted, Tri::kTrue);
  t.kind = ChartTitleKind::kAuto;
  MustOk(set_chart_title(wb, 0, id, t));
  m = Must(get_chart(wb, 0, id));
  EXPECT_EQ(m.title.kind, ChartTitleKind::kAuto);
  EXPECT_EQ(m.auto_title_deleted, Tri::kFalse);

  // Setting a text title reproduces the insert template's text title exactly.
  Workbook other = GridBook();
  ChartInsertOptions o;
  o.source = "Sheet1!$A$1:$D$5";
  o.title = std::string("Sales");
  const std::uint32_t titled = Must(insert_chart(other, 0, o));
  const std::uint32_t plain = Insert(other, K::kColumn);
  t.kind = ChartTitleKind::kText;
  t.text = "Sales";
  MustOk(set_chart_title(other, 0, plain, t));
  const Located a = Find(other, "xl/charts/chart1.xml");
  const Located b = Find(other, "xl/charts/chart2.xml");
  EXPECT_EQ(a.id, titled);
  ExpectSameForm(Between(PartText(other, a.path), "<c:title>", "</c:title>"),
                 Between(PartText(other, b.path), "<c:title>", "</c:title>"));

  for (const ChartLegendPosition pos : {ChartLegendPosition::kTop, ChartLegendPosition::kLeft,
                                        ChartLegendPosition::kTopRight, ChartLegendPosition::kBottom}) {
    ChartLegendPatch lp;
    lp.position = pos;
    lp.overlay = pos == ChartLegendPosition::kLeft;
    lp.hidden_series_idx = std::vector<std::uint32_t>{1};
    MustOk(set_chart_legend(wb, 0, id, lp));
    m = Must(get_chart(wb, 0, id));
    EXPECT_EQ(m.legend.position, pos);
    EXPECT_EQ(m.legend.overlay, lp.overlay);
    EXPECT_EQ(m.legend.hidden_series_idx, std::vector<std::uint32_t>{1});
  }
  ChartLegendPatch none;
  none.position = ChartLegendPosition::kNone;
  MustOk(set_chart_legend(wb, 0, id, none));
  EXPECT_FALSE(Must(get_chart(wb, 0, id)).legend.present);
  ChartLegendPatch back;
  back.position = ChartLegendPosition::kRight;
  MustOk(set_chart_legend(wb, 0, id, back));
  EXPECT_EQ(Must(get_chart(wb, 0, id)).legend.position, ChartLegendPosition::kRight);

  for (const ChartBlanksAs b2 : {ChartBlanksAs::kZero, ChartBlanksAs::kSpan, ChartBlanksAs::kAbsent}) {
    for (const Tri vis : {Tri::kFalse, Tri::kAbsent, Tri::kTrue}) {
      MustOk(set_chart_display(wb, 0, id, DisplayOf(b2, vis)));
      m = Must(get_chart(wb, 0, id));
      EXPECT_EQ(m.disp_blanks_as, b2);
      EXPECT_EQ(m.plot_vis_only, vis);
    }
  }

  ChartPlotPatch pp;
  pp.gap_width = 80;
  pp.overlap = -20;
  MustOk(set_chart_plot(wb, 0, id, 0, pp));
  m = Must(get_chart(wb, 0, id));
  EXPECT_EQ(m.plots[0].gap_width, 80U);
  EXPECT_EQ(m.plots[0].overlap, -20);
  pp = ChartPlotPatch{};
  pp.vary_colors = true;
  MustOk(set_chart_plot(wb, 0, id, 0, pp));
  m = Must(get_chart(wb, 0, id));
  EXPECT_EQ(m.plots[0].vary_colors, Tri::kTrue);
  EXPECT_EQ(m.plots[0].series[0].points.size(), 4U);
  EXPECT_FALSE(m.plots[0].series[0].fill.color.has_value());
  pp.vary_colors = false;
  MustOk(set_chart_plot(wb, 0, id, 0, pp));
  m = Must(get_chart(wb, 0, id));
  EXPECT_TRUE(m.plots[0].series[0].points.empty());
  EXPECT_TRUE(m.plots[0].series[0].fill.color.has_value());

  const std::uint32_t pie = Insert(wb, K::kPie);
  pp = ChartPlotPatch{};
  pp.first_slice_angle = 45;
  MustOk(set_chart_plot(wb, 0, pie, 0, pp));
  EXPECT_EQ(Must(get_chart(wb, 0, pie)).plots[0].first_slice_angle, 45U);
  pp = ChartPlotPatch{};
  pp.gap_width = 10;
  ExpectCode(set_chart_plot(wb, 0, pie, 0, pp), Code::kInvalidArgument);
}

TEST(ChartEdit, PlainTitleAndReferencesSurviveTwoOoxmlCyclesAndMutation) {
  Workbook wb = GridBook();
  constexpr char kSheetName[] = "_x0041_";
  ASSERT_TRUE(static_cast<bool>(wb.rename_sheet(0, kSheetName)));

  ChartInsertOptions options;
  options.kind = K::kColumn;
  options.source = std::string(kSheetName) + "!$A$1:$D$5";
  const std::uint32_t id = Must(insert_chart(wb, 0, options));

  ChartTitle ref_title;
  ref_title.kind = ChartTitleKind::kRef;
  ref_title.ref_formula = std::string(kSheetName) + "!$A$1";
  MustOk(set_chart_title(wb, 0, id, ref_title));

  const auto expect_reference_model = [&](const Workbook& current, const std::string& value_formula) {
    const ChartModel model = Must(get_chart(current, 0, id));
    EXPECT_EQ(model.title.kind, ChartTitleKind::kRef);
    EXPECT_EQ(model.title.ref_formula, std::string(kSheetName) + "!$A$1");
    ASSERT_EQ(model.plots.size(), 1U);
    ASSERT_EQ(model.plots[0].series.size(), 3U);
    EXPECT_EQ(model.plots[0].series[0].val.formula, value_formula);
  };
  expect_reference_model(wb, std::string(kSheetName) + "!$B$2:$B$5");

  wb = OoxmlRoundTrip(wb);
  expect_reference_model(wb, std::string(kSheetName) + "!$B$2:$B$5");

  ChartTitle text_title;
  text_title.kind = ChartTitleKind::kText;
  text_title.text = "literal _x0041_ _x005F_x0041_ & <猫>\r";
  MustOk(set_chart_title(wb, 0, id, text_title));
  const std::string changed_formula = std::string(kSheetName) + "!$B$2:$B$4";
  MustOk(set_chart_source(wb, 0, id, std::string(kSheetName) + "!$A$1:$B$4", D::kAuto, H::kAuto, H::kAuto));

  wb = OoxmlRoundTrip(wb);
  const ChartModel after_mutation = Must(get_chart(wb, 0, id));
  EXPECT_EQ(after_mutation.title.kind, ChartTitleKind::kText);
  EXPECT_EQ(after_mutation.title.text, text_title.text);
  ASSERT_EQ(after_mutation.plots.size(), 1U);
  ASSERT_EQ(after_mutation.plots[0].series.size(), 1U);
  EXPECT_EQ(after_mutation.plots[0].series[0].val.formula, changed_formula);
}

/// The chart's title text runs and its `autoTitleDeleted` value, as a file saves them.
std::string TitleState(const Workbook& wb) {
  const Located c = Find(wb);
  const std::string part = PartText(wb, c.path);
  const std::string title = Between(part, "<c:title>", "</c:title>");
  const std::string runs = title.empty() ? "no title" : "title [" + Between(title, "<a:t>", "</a:t>") + "]";
  return runs + " " + Between(part, "<c:autoTitleDeleted", "/>");
}

Workbook XlsbRoundTrip(const Workbook& wb) {
  auto saved = io::xlsb::write_xlsb(wb);
  EXPECT_TRUE(static_cast<bool>(saved)) << (saved ? "" : saved.error().message);
  if (!saved) {
    return Workbook::create_empty();
  }
  auto read = io::xlsb::read_xlsb(io::ByteSpan{saved.value().data(), saved.value().size()});
  EXPECT_TRUE(static_cast<bool>(read)) << (read ? "" : read.error().message);
  return read ? std::move(read.value().workbook) : Workbook::create_empty();
}

// Excel's caption set to "" deletes the title and sets autoTitleDeleted, the state a removal writes; " " keeps a
// one-space title. An empty text title is no stored state, so it is refused.
TEST(ChartEdit, TitleRemovalAndSpaceMatchExcel) {
  const std::string removed = TitleState(LoadFixture("chart_title_blank/caption_empty.xlsx"));
  const std::string space = TitleState(LoadFixture("chart_title_blank/caption_space.xlsx"));
  ASSERT_EQ(removed, "no title <c:autoTitleDeleted val=\"1\"/>");
  ASSERT_EQ(space, "title [<a:t> </a:t>] <c:autoTitleDeleted val=\"0\"/>");
  for (const auto& [kind, text, expected] :
       {std::tuple{ChartTitleKind::kNone, "", removed}, std::tuple{ChartTitleKind::kText, " ", space}}) {
    Workbook wb = LoadFixture("chart_title_blank/titled.xlsx");
    const Located c = Find(wb);
    MustOk(set_chart_title(wb, c.sheet, c.id, ChartTitle{kind, text, ""}));
    EXPECT_EQ(TitleState(OoxmlRoundTrip(wb)), expected) << "xlsx";
    EXPECT_EQ(TitleState(XlsbRoundTrip(wb)), expected) << "xlsb";
  }
  Workbook wb = LoadFixture("chart_title_blank/titled.xlsx");
  const Located c = Find(wb);
  EXPECT_FALSE(set_chart_title(wb, c.sheet, c.id, ChartTitle{ChartTitleKind::kText, "", ""}));
  EXPECT_EQ(TitleState(wb), "title [<a:t>T</a:t>] <c:autoTitleDeleted val=\"0\"/>");
}

TEST(ChartEdit, AxisRoundTrip) {
  Workbook wb = GridBook();
  const std::uint32_t id = Insert(wb, K::kColumn);
  ChartModel m = Must(get_chart(wb, 0, id));
  const std::uint32_t cat = m.axes[0].id;
  const std::uint32_t val = m.axes[1].id;
  ChartAxisPatch p;
  p.visible = false;
  p.title = ChartPatchField<ChartTitle>::Set({ChartTitleKind::kText, "Amount", ""});
  p.min = ChartPatchField<double>::Set(-2.5);
  p.max = ChartPatchField<double>::Set(40.0);
  p.major_unit = ChartPatchField<double>::Set(0.5);
  p.number_format = ChartPatchField<std::string>::Set("0.0");
  p.major_gridlines = false;
  p.reversed = true;
  p.log_base = ChartPatchField<double>::Set(10.0);
  p.crosses = ChartAxisCrosses::kAt;
  p.crosses_at = 3.0;
  p.tick_label_pos = ChartPatchField<std::string>::Set("low");
  MustOk(set_chart_axis(wb, 0, id, val, p));
  m = Must(get_chart(wb, 0, id));
  const ChartAxis& a = m.axes[1];
  EXPECT_TRUE(a.deleted);
  EXPECT_EQ(a.title.text, "Amount");
  EXPECT_EQ(a.min, -2.5);
  EXPECT_EQ(a.max, 40.0);
  EXPECT_EQ(a.major_unit, 0.5);
  ASSERT_TRUE(a.num_fmt.has_value());
  EXPECT_EQ(a.num_fmt->code, "0.0");
  EXPECT_FALSE(a.num_fmt->source_linked);
  EXPECT_FALSE(a.major_gridlines);
  EXPECT_TRUE(a.reversed);
  EXPECT_EQ(a.log_base, 10.0);
  EXPECT_EQ(a.crosses, ChartAxisCrosses::kAt);
  EXPECT_EQ(a.crosses_at, 3.0);
  EXPECT_EQ(a.tick_label_pos, "low");
  EXPECT_EQ(Must(get_chart_data(wb, 0, id)).axis_title_texts.size(), 1U);

  ChartAxisPatch undo;
  undo.visible = true;
  undo.title = ChartPatchField<ChartTitle>::Clear();
  undo.min = ChartPatchField<double>::Clear();
  undo.max = ChartPatchField<double>::Clear();
  undo.major_unit = ChartPatchField<double>::Clear();
  undo.number_format = ChartPatchField<std::string>::Clear();
  undo.major_gridlines = true;
  undo.reversed = false;
  undo.log_base = ChartPatchField<double>::Clear();
  undo.crosses = ChartAxisCrosses::kMax;
  undo.tick_label_pos = ChartPatchField<std::string>::Clear();
  MustOk(set_chart_axis(wb, 0, id, val, undo));
  m = Must(get_chart(wb, 0, id));
  EXPECT_FALSE(m.axes[1].deleted);
  EXPECT_EQ(m.axes[1].title.kind, ChartTitleKind::kNone);
  EXPECT_TRUE(std::isnan(m.axes[1].min));
  EXPECT_TRUE(std::isnan(m.axes[1].major_unit));
  EXPECT_FALSE(m.axes[1].num_fmt.has_value());
  EXPECT_TRUE(m.axes[1].major_gridlines);
  EXPECT_FALSE(m.axes[1].reversed);
  EXPECT_EQ(m.axes[1].crosses, ChartAxisCrosses::kMax);
  EXPECT_EQ(m.axes[1].tick_label_pos, "nextTo");

  ChartAxisPatch cp;
  cp.title = ChartPatchField<ChartTitle>::Set({ChartTitleKind::kText, "Item", ""});
  cp.major_gridlines = true;
  MustOk(set_chart_axis(wb, 0, id, cat, cp));
  m = Must(get_chart(wb, 0, id));
  EXPECT_EQ(m.axes[0].title.text, "Item");
  EXPECT_TRUE(m.axes[0].major_gridlines);
}

// An automatic axis title is the one Excel 16.113 writes when it adds an axis title: no `c:tx`, 10 pt text,
// turned on a vertical axis. A reference title keeps that formatting.
TEST(ChartEdit, AxisTitleKindsMatchExcel) {
  Workbook wb = LoadFixture("chart_bar.xlsx");
  const Located c = Find(wb, "xl/charts/chart1.xml");
  const ChartModel m = Must(get_chart(wb, c.sheet, c.id));
  ChartAxisPatch p;
  p.title = ChartPatchField<ChartTitle>::Set({ChartTitleKind::kAuto, "", ""});
  for (const ChartAxis& a : m.axes) {
    MustOk(set_chart_axis(wb, c.sheet, c.id, a.id, p));
  }
  std::string part = PartText(wb, c.path);
  ExpectSameForm(
      Between(Between(part, "<c:catAx>", "</c:catAx>"), "<c:title>", "</c:title>"),
      "<c:title><c:overlay "
      "val=\"0\"/><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln><a:effectLst/></c:spPr><c:txPr><a:bodyPr rot=\"-5400000\" "
      "spcFirstLastPara=\"1\" vertOverflow=\"ellipsis\" vert=\"horz\" wrap=\"square\" anchor=\"ctr\" "
      "anchorCtr=\"1\"/><a:lstStyle/><a:p><a:pPr><a:defRPr sz=\"1000\" b=\"0\" i=\"0\" u=\"none\" strike=\"noStrike\" "
      "kern=\"1200\" baseline=\"0\"><a:solidFill><a:schemeClr val=\"tx1\"><a:lumMod val=\"65000\"/><a:lumOff "
      "val=\"35000\"/></a:schemeClr></a:solidFill><a:latin typeface=\"+mn-lt\"/><a:ea typeface=\"+mn-ea\"/><a:cs "
      "typeface=\"+mn-cs\"/></a:defRPr></a:pPr><a:endParaRPr lang=\"ja-JP\"/></a:p></c:txPr></c:title>");
  ExpectSameForm(
      Between(Between(part, "<c:valAx>", "</c:valAx>"), "<c:title>", "</c:title>"),
      "<c:title><c:overlay "
      "val=\"0\"/><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln><a:effectLst/></c:spPr><c:txPr><a:bodyPr rot=\"0\" "
      "spcFirstLastPara=\"1\" vertOverflow=\"ellipsis\" vert=\"horz\" wrap=\"square\" anchor=\"ctr\" "
      "anchorCtr=\"1\"/><a:lstStyle/><a:p><a:pPr><a:defRPr sz=\"1000\" b=\"0\" i=\"0\" u=\"none\" strike=\"noStrike\" "
      "kern=\"1200\" baseline=\"0\"><a:solidFill><a:schemeClr val=\"tx1\"><a:lumMod val=\"65000\"/><a:lumOff "
      "val=\"35000\"/></a:schemeClr></a:solidFill><a:latin typeface=\"+mn-lt\"/><a:ea typeface=\"+mn-ea\"/><a:cs "
      "typeface=\"+mn-cs\"/></a:defRPr></a:pPr><a:endParaRPr lang=\"ja-JP\"/></a:p></c:txPr></c:title>");
  for (const ChartAxis& a : Must(get_chart(wb, c.sheet, c.id)).axes) {
    EXPECT_EQ(a.title.kind, ChartTitleKind::kAuto);
  }

  const std::uint32_t val = m.axes[1].id;
  const std::string tx_pr = Between(Between(part, "<c:valAx>", "</c:valAx>"), "<c:txPr>", "</c:txPr>");
  p.title = ChartPatchField<ChartTitle>::Set({ChartTitleKind::kRef, "", "Sheet1!$A$1"});
  MustOk(set_chart_axis(wb, c.sheet, c.id, val, p));
  ChartModel got = Must(get_chart(wb, c.sheet, c.id));
  EXPECT_EQ(got.axes[1].title.kind, ChartTitleKind::kRef);
  EXPECT_EQ(got.axes[1].title.ref_formula, "Sheet1!$A$1");
  part = PartText(wb, c.path);
  ExpectSameForm(Between(Between(part, "<c:valAx>", "</c:valAx>"), "<c:txPr>", "</c:txPr>"), tx_pr);

  p.title = ChartPatchField<ChartTitle>::Set({ChartTitleKind::kNone, "", ""});
  MustOk(set_chart_axis(wb, c.sheet, c.id, val, p));
  EXPECT_EQ(Must(get_chart(wb, c.sheet, c.id)).axes[1].title.kind, ChartTitleKind::kNone);
  p.title = ChartPatchField<ChartTitle>::Set({ChartTitleKind::kRef, "", ""});
  ExpectCode(set_chart_axis(wb, c.sheet, c.id, val, p), Code::kInvalidArgument);
  p.title = ChartPatchField<ChartTitle>::Set({ChartTitleKind::kText, "", ""});
  ExpectCode(set_chart_axis(wb, c.sheet, c.id, val, p), Code::kInvalidArgument);
}

// Excel re-saves an axis on the far side when it crosses at the maximum, swapped while the crossing axis is
// reversed; undoing either moves it back.
TEST(ChartEdit, AxisSideFollowsReversalAndCrossing) {
  using P = ChartAxisPosition;
  const auto reverse = [](bool on) {
    ChartAxisPatch p;
    p.reversed = on;
    return p;
  };
  const auto crosses = [](ChartAxisCrosses cr) {
    ChartAxisPatch p;
    p.crosses = cr;
    return p;
  };
  const auto sides = [](const Workbook& wb, std::uint32_t id) {
    const ChartModel m = Must(get_chart(wb, 0, id));
    return std::make_pair(m.axes[0].position, m.axes[1].position);
  };
  Workbook wb = GridBook();
  const std::uint32_t col = Insert(wb, K::kColumn);
  ChartModel m = Must(get_chart(wb, 0, col));
  const std::uint32_t cat = m.axes[0].id;
  const std::uint32_t val = m.axes[1].id;
  MustOk(set_chart_axis(wb, 0, col, val, reverse(true)));
  EXPECT_EQ(sides(wb, col), std::make_pair(P::kTop, P::kLeft));
  MustOk(set_chart_axis(wb, 0, col, cat, crosses(ChartAxisCrosses::kMax)));
  EXPECT_EQ(sides(wb, col), std::make_pair(P::kBottom, P::kLeft));
  MustOk(set_chart_axis(wb, 0, col, cat, crosses(ChartAxisCrosses::kMin)));
  EXPECT_EQ(sides(wb, col), std::make_pair(P::kTop, P::kLeft));
  MustOk(set_chart_axis(wb, 0, col, val, reverse(false)));
  EXPECT_EQ(sides(wb, col), std::make_pair(P::kBottom, P::kLeft));
  MustOk(set_chart_axis(wb, 0, col, cat, crosses(ChartAxisCrosses::kMax)));
  EXPECT_EQ(sides(wb, col), std::make_pair(P::kTop, P::kLeft));
  MustOk(set_chart_axis(wb, 0, col, cat, crosses(ChartAxisCrosses::kAutoZero)));
  EXPECT_EQ(sides(wb, col), std::make_pair(P::kBottom, P::kLeft));
  MustOk(set_chart_axis(wb, 0, col, cat, reverse(true)));
  EXPECT_EQ(sides(wb, col), std::make_pair(P::kBottom, P::kRight));
  MustOk(set_chart_axis(wb, 0, col, val, crosses(ChartAxisCrosses::kMax)));
  EXPECT_EQ(sides(wb, col), std::make_pair(P::kBottom, P::kLeft));

  const std::uint32_t bar = Insert(wb, K::kBar, ChartGrouping::kStacked);
  m = Must(get_chart(wb, 0, bar));
  MustOk(set_chart_axis(wb, 0, bar, m.axes[1].id, reverse(true)));
  EXPECT_EQ(sides(wb, bar), std::make_pair(P::kRight, P::kBottom));
  MustOk(set_chart_axis(wb, 0, bar, m.axes[0].id, crosses(ChartAxisCrosses::kMax)));
  EXPECT_EQ(sides(wb, bar), std::make_pair(P::kLeft, P::kBottom));
  MustOk(set_chart_axis(wb, 0, bar, m.axes[1].id, crosses(ChartAxisCrosses::kMax)));
  EXPECT_EQ(sides(wb, bar), std::make_pair(P::kLeft, P::kTop));

  const std::uint32_t xy = Insert(wb, K::kScatter);
  m = Must(get_chart(wb, 0, xy));
  MustOk(set_chart_axis(wb, 0, xy, m.axes[0].id, reverse(true)));
  EXPECT_EQ(sides(wb, xy), std::make_pair(P::kBottom, P::kRight));
  MustOk(set_chart_axis(wb, 0, xy, m.axes[0].id, crosses(ChartAxisCrosses::kMax)));
  EXPECT_EQ(sides(wb, xy), std::make_pair(P::kTop, P::kRight));

  // A type change keeps the derived sides.
  MustOk(set_chart_axis(wb, 0, col, val, crosses(ChartAxisCrosses::kAutoZero)));
  EXPECT_EQ(sides(wb, col), std::make_pair(P::kBottom, P::kRight));
  MustOk(set_chart_type(wb, 0, col, 0, K::kBar, ChartGrouping::kClustered));
  EXPECT_EQ(sides(wb, col), std::make_pair(P::kLeft, P::kTop));
}

TEST(ChartEdit, DoughnutHoleSizeAndRefusals) {
  Workbook wb = LoadFixture("chart_combo.xlsx");
  Located d;
  auto all = all_chart_parts(wb);
  ASSERT_TRUE(static_cast<bool>(all));
  for (const SheetChartPartRef& e : all.value()) {
    if (PartText(wb, e.ref.part_path).find("<c:doughnutChart>") != std::string::npos) {
      d = Located{e.sheet, e.ref.object_id, e.ref.part_path};
    }
  }
  ASSERT_FALSE(d.path.empty());
  ChartPlotPatch p;
  p.hole_size = 35;
  MustOk(set_chart_plot(wb, d.sheet, d.id, 0, p));
  EXPECT_EQ(Must(get_chart(wb, d.sheet, d.id)).plots[0].hole_size, 35U);
  const auto before = Parts(wb);
  MustOk(set_chart_plot(wb, d.sheet, d.id, 0, p));
  EXPECT_EQ(Parts(wb), before);
  for (const std::uint32_t bad : {9U, 91U}) {
    p.hole_size = bad;
    ExpectCode(set_chart_plot(wb, d.sheet, d.id, 0, p), Code::kInvalidArgument);
  }

  Workbook grid = GridBook();
  const std::uint32_t id = Insert(grid, K::kColumn);
  p.hole_size = 50;
  ExpectCode(set_chart_plot(grid, 0, id, 0, p), Code::kInvalidArgument);
}

/// The plot area with caches, unique ids and axis ids replaced by placeholders.
std::string PlotForm(const std::string& part) {
  std::string out = Between(part, "<c:plotArea>", "</c:plotArea>");
  out = std::regex_replace(out, std::regex("<c:(str|num|multiLvlStr)Cache>[\\s\\S]*?</c:\\1Cache>"), "");
  out = NoUid(out);
  std::vector<std::string> ids;
  std::string mapped;
  const std::regex axis("<c:(axId|crossAx) val=\"(\\d+)\"/>");
  auto last = out.cbegin();
  for (std::sregex_iterator it(out.cbegin(), out.cend(), axis), end; it != end; ++it) {
    const std::string id = (*it)[2];
    if (std::find(ids.begin(), ids.end(), id) == ids.end()) {
      ids.push_back(id);
    }
    mapped.append(last, (*it)[0].first);
    mapped += "<c:" + (*it)[1].str() + " val=\"" + std::to_string(std::find(ids.begin(), ids.end(), id) - ids.begin()) +
              "\"/>";
    last = (*it)[0].second;
  }
  mapped.append(last, out.cend());
  return mapped;
}

// Doughnut insert and pie to doughnut against the Excel-saved results. The inserted charts have no style parts,
// so a change between doughnut and column keeps their formatting, as Excel does on such a chart opened from a file:
// the points stay, a new bar plot takes a gap of 100 and plain axes, and series shape properties stay.
TEST(ChartEdit, DoughnutFormsMatchExcel) {
  Workbook wb = LoadFixture("chart_doughnut.xlsx");
  EXPECT_TRUE(NoRefresh(wb));  // Excel's caches already match the cells.
  const auto excel = [&](int n) { return PlotForm(PartText(wb, "xl/charts/chart" + std::to_string(n) + ".xml")); };
  const auto made = [&](std::uint32_t id) {
    for (const SheetChartPartRef& e : Must(all_chart_parts(wb))) {
      if (e.ref.object_id == id) {
        return PlotForm(PartText(wb, e.ref.part_path));
      }
    }
    return std::string();
  };
  const auto insert = [&](K kind, const char* source) {
    ChartInsertOptions o;
    o.kind = kind;
    o.source = source;
    return Must(insert_chart(wb, 0, o));
  };
  ExpectSameForm(made(insert(K::kDoughnut, "Sheet1!$A$1:$B$5")), excel(1));
  const std::uint32_t two = insert(K::kDoughnut, "Sheet1!$A$1:$C$5");
  ExpectSameForm(made(two), excel(2));
  EXPECT_TRUE(NoRefresh(wb));

  const std::uint32_t pie = insert(K::kPie, "Sheet1!$A$1:$C$5");
  MustOk(set_chart_type(wb, 0, pie, 0, K::kDoughnut, ChartGrouping::kClustered));
  ExpectSameForm(made(pie), excel(4));
  MustOk(set_chart_type(wb, 0, two, 0, K::kColumn, ChartGrouping::kClustered));
  const std::string bars = made(two);
  EXPECT_NE(bars.find("<c:gapWidth val=\"100\"/>"), std::string::npos) << bars;
  EXPECT_EQ(CountOf(bars,
                    "<c:dPt><c:idx val=\"3\"/><c:invertIfNegative val=\"0\"/><c:bubble3D val=\"0\"/><c:spPr>"
                    "<a:solidFill><a:schemeClr val=\"accent4\"/>"),
            2U)
      << bars;
  EXPECT_EQ(CountOf(bars, "<c:majorTickMark val=\"out\"/>"), 2U) << bars;
  EXPECT_EQ(CountOf(bars, "<c:crosses ") + CountOf(bars, "<c:txPr>"), 0U) << bars;
  const std::uint32_t column = insert(K::kColumn, "Sheet1!$A$1:$C$5");
  MustOk(set_chart_type(wb, 0, column, 0, K::kDoughnut, ChartGrouping::kClustered));
  const std::string ring = made(column);
  EXPECT_EQ(CountOf(ring, "<c:dPt>"), 0U) << ring;
  EXPECT_EQ(CountOf(ring, "</c:tx><c:spPr><a:solidFill><a:schemeClr val=\"accent2\"/>"), 1U) << ring;
  EXPECT_TRUE(NoRefresh(wb));

  const ChartModel m = Must(get_chart(wb, 0, column));
  ExpectKind(m.plots[0], K::kDoughnut, ChartGrouping::kClustered);
  EXPECT_TRUE(m.axes.empty());
  EXPECT_EQ(m.plots[0].hole_size, 50U);

  ChartSeriesPatch add;
  add.val = ChartSeriesSource::Ref("Sheet1!$B$2:$B$5");
  EXPECT_EQ(Must(add_chart_series(wb, 0, column, 0, add)), 2U);
  EXPECT_EQ(Must(get_chart(wb, 0, column)).plots[0].series[2].points.size(), 4U);
  MustOk(set_chart_source(wb, 0, column, "Sheet1!$A$1:$B$5", D::kAuto, H::kAuto, H::kAuto));
  EXPECT_EQ(Must(get_chart(wb, 0, column)).plots[0].series.size(), 1U);
  EXPECT_TRUE(NoRefresh(wb));
}

// ---------------------------------------------------------------------------
// Inserted names follow the prefixes the part binds
// ---------------------------------------------------------------------------

void ReplaceAll(std::string& text, const std::string& from, const std::string& to) {
  for (std::size_t at = text.find(from); at != std::string::npos; at = text.find(from, at + to.size())) {
    text.replace(at, from.size(), to);
  }
}

/// Rewrites the chart part: the chart namespace under `ch:` (unprefixed when `default_chart_ns`), and, unless
/// the chart namespace is the default one, `c:` bound to a foreign URI; DrawingML moves from `a:` to `dm:`.
void RespellChart(Workbook& wb, const std::string& path, bool default_chart_ns) {
  std::string xml = PartText(wb, path);
  const std::string chart_prefix = default_chart_ns ? "" : "ch:";
  ReplaceAll(xml, "<c:", "<" + chart_prefix);
  ReplaceAll(xml, "</c:", "</" + chart_prefix);
  ReplaceAll(xml, "xmlns:c=", default_chart_ns ? "xmlns=" : "xmlns:ch=");
  ReplaceAll(xml, "<a:", "<dm:");
  ReplaceAll(xml, "</a:", "</dm:");
  ReplaceAll(xml, "xmlns:a=", "xmlns:dm=");
  if (!default_chart_ns) {
    ReplaceAll(xml, "<ch:chartSpace ", "<ch:chartSpace xmlns:c=\"urn:foreign\" xmlns:a=\"urn:foreign-a\" ");
  }
  MustOk(wb.replace_passthrough_part(path, std::vector<std::uint8_t>(xml.begin(), xml.end())));
}

/// Edits that insert chart and DrawingML elements into series, title and plot properties.
void EditChartInPlace(Workbook& wb, const Located& c) {
  ChartSeriesPatch series;
  series.fill.color = ChartPatchField<DrawingColor>::Set(Dc(RgbColor(0xFF1F77B4U)));
  ChartLabelsPatch labels;
  labels.show_val = true;
  series.labels = ChartPatchField<ChartLabelsPatch>::Set(labels);
  MustOk(set_chart_series(wb, c.sheet, c.id, 0, 0, series));
  ChartTitle title;
  title.kind = ChartTitleKind::kText;
  title.text = "Sales";
  MustOk(set_chart_title(wb, c.sheet, c.id, title));
  MustOk(set_chart_display(wb, c.sheet, c.id, DisplayOf(ChartBlanksAs::kGap, Tri::kTrue)));
  MustOk(set_chart_type(wb, c.sheet, c.id, 0, K::kLine, ChartGrouping::kStandard));
}

/// Every element under `node`, with the namespace its name resolves to.
void CollectElements(const pugi::xml_node& node, std::vector<std::pair<std::string, std::string>>& out) {
  for (pugi::xml_node child = node.first_child(); child; child = child.next_sibling()) {
    if (child.type() != pugi::node_element) {
      continue;
    }
    const std::string name = child.name();
    const std::string_view uri = io::find_namespace_binding(child, io::qname_prefix(name));
    out.emplace_back(name, std::string(uri));
    CollectElements(child, out);
  }
}

TEST(ChartEditNamespaces, InsertedNamesUseTheBoundPrefixesNotTheHouseOnes) {
  Workbook wb = GridBook();
  Insert(wb, K::kColumn);
  const Located c = Find(wb);
  RespellChart(wb, c.path, false);
  EditChartInPlace(wb, c);

  pugi::xml_document doc;
  const std::string xml = PartText(wb, c.path);
  ASSERT_TRUE(doc.load_string(xml.c_str()));
  std::vector<std::pair<std::string, std::string>> elements;
  CollectElements(doc, elements);
  std::size_t chart_names = 0;
  for (const auto& [name, uri] : elements) {
    SCOPED_TRACE(name);
    EXPECT_NE(uri, "urn:foreign");
    EXPECT_NE(uri, "urn:foreign-a");
    EXPECT_NE(io::qname_prefix(name), "c");
    EXPECT_NE(io::qname_prefix(name), "a");
    if (io::qname_prefix(name) == "ch") {
      EXPECT_EQ(uri, chart_ns::kNsC);
      ++chart_names;
    }
    if (io::qname_prefix(name) == "dm") {
      EXPECT_EQ(uri, chart_ns::kNsA);
    }
  }
  EXPECT_GT(chart_names, 0U);
  for (const char* inserted : {"ch:dLbls", "ch:title", "ch:dispBlanksAs", "ch:lineChart"}) {
    EXPECT_NE(xml.find(std::string("<") + inserted), std::string::npos) << inserted;
  }
  // The edit declared nothing: both house prefixes stay bound to their foreign URIs.
  EXPECT_EQ(xml.find("xmlns:c1="), std::string::npos);
  EXPECT_EQ(xml.find("xmlns:a1="), std::string::npos);
}

TEST(ChartEditNamespaces, ChartNamespaceAsTheDefaultNamespaceInsertsUnprefixedNames) {
  Workbook wb = GridBook();
  Insert(wb, K::kColumn);
  const Located c = Find(wb);
  RespellChart(wb, c.path, true);
  EditChartInPlace(wb, c);

  pugi::xml_document doc;
  const std::string xml = PartText(wb, c.path);
  ASSERT_TRUE(doc.load_string(xml.c_str()));
  std::vector<std::pair<std::string, std::string>> elements;
  CollectElements(doc, elements);
  for (const auto& [name, uri] : elements) {
    SCOPED_TRACE(name);
    EXPECT_NE(io::qname_prefix(name), "c");
    EXPECT_NE(io::qname_prefix(name), "a");
    if (io::qname_prefix(name).empty()) {
      EXPECT_EQ(uri, chart_ns::kNsC);
    }
  }
  for (const char* inserted : {"<dLbls", "<title", "<dispBlanksAs", "<lineChart"}) {
    EXPECT_NE(xml.find(inserted), std::string::npos) << inserted;
  }
}

// A plot whose last series was removed changes type and stays empty: the new chart-type element holds no c:ser.
TEST(ChartEdit, EmptyPlotChangesTypeWithoutASeries) {
  for (const K to : {K::kBar, K::kLine, K::kArea, K::kPie, K::kScatter, K::kDoughnut}) {
    Workbook wb = GridBook();
    const std::uint32_t id = Insert(wb, K::kColumn);
    for (ChartModel m = Must(get_chart(wb, 0, id)); !m.plots[0].series.empty(); m = Must(get_chart(wb, 0, id))) {
      MustOk(remove_chart_series(wb, 0, id, 0, m.plots[0].series[0].idx));
    }
    ASSERT_TRUE(Must(get_chart(wb, 0, id)).plots[0].series.empty());
    MustOk(set_chart_type(wb, 0, id, 0, to, ChartGrouping::kClustered));
    const ChartModel m = Must(get_chart(wb, 0, id));
    ASSERT_EQ(m.plots.size(), 1U) << static_cast<int>(to);
    EXPECT_EQ(m.plots[0].type, PlotType(to)) << static_cast<int>(to);
    EXPECT_TRUE(m.plots[0].series.empty()) << static_cast<int>(to);
    EXPECT_EQ(CountOf(PartText(wb, Find(wb).path), "<c:ser>"), 0U) << static_cast<int>(to);
  }
}

// A series whose values are a literal changes type and keeps the literal as written.
TEST(ChartEdit, LiteralValuesSurviveATypeChange) {
  Workbook wb = GridBook();
  const std::uint32_t id = Insert(wb, K::kColumn);
  const auto num = [](std::uint32_t idx, double v) {
    ChartValue p;
    p.idx = idx;
    p.kind = ChartValue::Kind::kNumber;
    p.number = v;
    return p;
  };
  ChartSeriesPatch literal;
  literal.val = ChartSeriesSource::Literal({num(0, 1.5), num(1, 2.0), num(2, 4.0), num(3, 8.0)});
  MustOk(set_chart_series(wb, 0, id, 0, Must(get_chart(wb, 0, id)).plots[0].series[0].idx, literal));
  const std::string before =
      Between(Between(PartText(wb, Find(wb).path), "<c:val>", "</c:val>"), "<c:numLit>", "</c:numLit>");
  ASSERT_FALSE(before.empty());
  for (const K to : {K::kLine, K::kBar, K::kScatter}) {
    MustOk(set_chart_type(wb, 0, id, 0, to, ChartGrouping::kClustered));
    // A scatter series holds its values as c:yVal.
    const std::string tag = to == K::kScatter ? "c:yVal" : "c:val";
    const std::string held = Between(PartText(wb, Find(wb).path), "<" + tag + ">", "</" + tag + ">");
    EXPECT_EQ(Between(held, "<c:numLit>", "</c:numLit>"), before) << static_cast<int>(to);
  }
}

// A series record read back with no marker passes back unchanged on every plot kind that draws none.
TEST(ChartEdit, ClearedMarkerPassesOnPlotsWithoutMarkers) {
  for (const K kind : {K::kColumn, K::kBar, K::kArea, K::kPie, K::kDoughnut}) {
    Workbook wb = GridBook();
    const std::uint32_t id = Insert(wb, kind);
    const auto before = Parts(wb);
    ChartSeriesPatch cleared;
    cleared.marker = ChartPatchField<ChartMarkerPatch>::Clear();
    MustOk(set_chart_series(wb, 0, id, 0, Must(get_chart(wb, 0, id)).plots[0].series[0].idx, cleared));
    EXPECT_EQ(Parts(wb), before) << static_cast<int>(kind);
  }
}

}  // namespace
}  // namespace formulon
