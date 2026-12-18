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

using Code = FormulonErrorCode;
using D = ChartSeriesDirection;
using H = ChartHeaderMode;
using K = ChartInsertKind;

ColorSpec RgbColor(std::uint32_t argb) {
  ColorSpec spec;
  spec.kind = ColorSpec::Kind::kRgb;
  spec.rgb = argb;
  return spec;
}

DrawingColor Dc(const ColorSpec& base) {
  DrawingColor color;
  color.base = base;
  return color;
}

/// The Rgb value of a colour; unset for no colour or a Theme colour.
std::optional<std::uint32_t> Argb(const std::optional<DrawingColor>& color) {
  if (!color || color->base.kind != ColorSpec::Kind::kRgb) {
    return std::nullopt;
  }
  return color->base.rgb;
}

std::optional<std::uint32_t> Argb(const std::optional<ColorSpec>& color) {
  if (!color || color->kind != ColorSpec::Kind::kRgb) {
    return std::nullopt;
  }
  return color->rgb;
}

std::vector<std::uint8_t> ReadFileBytes(const std::string& path) {
  std::vector<std::uint8_t> out;
  FILE* file = std::fopen(path.c_str(), "rb");
  if (file == nullptr) {
    ADD_FAILURE() << "could not open fixture: " << path;
    return out;
  }
  std::fseek(file, 0, SEEK_END);
  const long size = std::ftell(file);
  std::fseek(file, 0, SEEK_SET);
  if (size > 0) {
    out.resize(static_cast<std::size_t>(size));
    if (std::fread(out.data(), 1, out.size(), file) != out.size()) {
      out.clear();
    }
  }
  std::fclose(file);
  return out;
}

Workbook LoadFixture(const std::string& name) {
  const std::vector<std::uint8_t> bytes = ReadFileBytes(std::string(FORMULON_FIXTURES_DIR) + "/excel/" + name);
  Workbook wb = Workbook::create_empty();
  const io::ByteSpan span{bytes.data(), bytes.size()};
  if (name.substr(name.size() - 5) == ".xlsb") {
    auto read = io::xlsb::read_xlsb(span);
    EXPECT_TRUE(static_cast<bool>(read));
    if (read) {
      wb = std::move(read.value().workbook);
    }
  } else {
    auto read = io::read_ooxml(span);
    EXPECT_TRUE(static_cast<bool>(read));
    if (read) {
      wb = std::move(read.value().workbook);
    }
  }
  wb.set_excel_profile(mac_365_ja_jp_profile());
  return wb;
}

Workbook OoxmlRoundTrip(const Workbook& wb) {
  auto saved = io::write_ooxml(wb);
  EXPECT_TRUE(static_cast<bool>(saved)) << (saved ? "" : saved.error().message);
  if (!saved) {
    return Workbook::create_empty();
  }
  const io::ByteSpan span{saved.value().data(), saved.value().size()};
  auto read = io::read_ooxml(span);
  EXPECT_TRUE(static_cast<bool>(read)) << (read ? "" : read.error().message);
  return read ? std::move(read.value().workbook) : Workbook::create_empty();
}

struct Located {
  std::size_t sheet = 0;
  std::uint32_t id = 0;
  std::string path;
};

/// The chart whose part is `part` (`xl/charts/chartN.xml`), or the first chart when empty.
Located Find(const Workbook& wb, const std::string& part = {}) {
  auto all = all_chart_parts(wb);
  EXPECT_TRUE(static_cast<bool>(all));
  if (all) {
    for (const SheetChartPartRef& e : all.value()) {
      if (part.empty() || e.ref.part_path == part) {
        return Located{e.sheet, e.ref.object_id, e.ref.part_path};
      }
    }
  }
  ADD_FAILURE() << "no chart " << part;
  return {};
}

std::string PartText(const Workbook& wb, const std::string& path) {
  const PassthroughPart* part = io::ooxml::find_passthrough_part(wb, path);
  EXPECT_NE(part, nullptr) << path;
  return part == nullptr ? std::string() : std::string(part->bytes.begin(), part->bytes.end());
}

/// A display patch that sets `blanks` and `vis`; an absent value clears its element.
ChartDisplayPatch DisplayOf(ChartBlanksAs blanks, Tri vis) {
  ChartDisplayPatch p;
  p.blanks_as = blanks == ChartBlanksAs::kAbsent ? ChartPatchField<ChartBlanksAs>::Clear()
                                                 : ChartPatchField<ChartBlanksAs>::Set(blanks);
  p.plot_vis_only =
      vis == Tri::kAbsent ? ChartPatchField<bool>::Clear() : ChartPatchField<bool>::Set(vis == Tri::kTrue);
  return p;
}

std::vector<std::pair<std::string, std::vector<std::uint8_t>>> Parts(const Workbook& wb) {
  std::vector<std::pair<std::string, std::vector<std::uint8_t>>> out;
  for (const PassthroughPart& p : wb.passthrough_parts()) {
    out.emplace_back(p.path, p.bytes);
  }
  return out;
}

/// The `n`th substring from `open` through `close` (inclusive).
std::string Between(const std::string& text, const std::string& open, const std::string& close, int n = 0) {
  std::size_t at = 0;
  for (int i = 0; i <= n; ++i) {
    at = text.find(open, i == 0 ? 0 : at + 1);
    if (at == std::string::npos) {
      return {};
    }
  }
  const std::size_t end = text.find(close, at);
  return end == std::string::npos ? std::string() : text.substr(at, end + close.size() - at);
}

std::size_t CountOf(const std::string& text, const std::string& needle) {
  std::size_t n = 0;
  for (std::size_t at = text.find(needle); at != std::string::npos; at = text.find(needle, at + 1)) {
    ++n;
  }
  return n;
}

std::string NoUid(const std::string& text) {
  return std::regex_replace(text, std::regex("<c16:uniqueId val=\"[^\"]*\"/>"), "<c16:uniqueId/>");
}

/// Equal and non-empty, so a missing element cannot pass vacuously.
void ExpectSameForm(const std::string& got, const std::string& want) {
  EXPECT_FALSE(want.empty());
  EXPECT_EQ(got, want);
}

bool NoRefresh(const Workbook& wb) {
  auto got = refreshed_chart_parts(wb);
  return got && got.value().empty();
}

template <typename T>
T Must(Expected<T, Error> got) {
  EXPECT_TRUE(static_cast<bool>(got)) << (got ? "" : got.error().message);
  return got ? std::move(got.value()) : T{};
}

void MustOk(const Expected<void, Error>& got) {
  EXPECT_TRUE(static_cast<bool>(got)) << (got ? "" : got.error().message);
}

template <typename E>
void ExpectCode(const E& got, Code code) {
  ASSERT_FALSE(static_cast<bool>(got));
  EXPECT_EQ(got.error().code, code) << got.error().message;
}

/// Sheet1: A1 blank, B1:D1 names, A2:A5 text categories, B2:D5 numbers, F1:G5 scatter pairs.
Workbook GridBook() {
  Workbook wb = Workbook::create();
  wb.set_excel_profile(mac_365_ja_jp_profile());
  Sheet& s = wb.sheet(0);
  const char* names[] = {"S1", "S2", "S3"};
  const char* cats[] = {"a", "b", "c", "d"};
  for (std::uint32_t c = 0; c < 3; ++c) {
    s.set_cell_text(0, c + 1, names[c]);
  }
  for (std::uint32_t r = 0; r < 4; ++r) {
    s.set_cell_text(r + 1, 0, cats[r]);
    for (std::uint32_t c = 0; c < 3; ++c) {
      s.set_cell_value(r + 1, c + 1, Value::number(static_cast<double>((r + 1) * (c + 2))));
    }
    s.set_cell_value(r + 1, 5, Value::number(static_cast<double>(r * 3)));
    s.set_cell_value(r + 1, 6, Value::number(static_cast<double>(r * r)));
  }
  s.set_cell_text(0, 5, "X");
  s.set_cell_text(0, 6, "Y");
  return wb;
}

std::uint32_t Insert(Workbook& wb, K kind, ChartGrouping grouping = ChartGrouping::kClustered,
                     const std::string& source = "Sheet1!$A$1:$D$5") {
  ChartInsertOptions o;
  o.kind = kind;
  o.grouping = grouping;
  o.source = kind == K::kScatter && source == "Sheet1!$A$1:$D$5" ? "Sheet1!$F$1:$G$5" : source;
  return Must(insert_chart(wb, 0, o));
}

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

void ExpectSameData(const ChartData& a, const ChartData& b) {
  ASSERT_EQ(a.series.size(), b.series.size());
  EXPECT_EQ(a.categories.labels, b.categories.labels);
  EXPECT_EQ(a.point_count, b.point_count);
  for (std::size_t i = 0; i < a.series.size(); ++i) {
    EXPECT_EQ(a.series[i].name, b.series[i].name);
    ASSERT_EQ(a.series[i].points.size(), b.series[i].points.size());
    for (std::size_t p = 0; p < a.series[i].points.size(); ++p) {
      EXPECT_EQ(a.series[i].points[p].value, b.series[i].points[p].value);
      EXPECT_EQ(a.series[i].points[p].state, b.series[i].points[p].state);
    }
    ASSERT_EQ(a.series[i].xy.size(), b.series[i].xy.size());
  }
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
  ExpectCode(insert_chart(wb, 9, o), Code::kInvalidArgument);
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

// A new data range re-links the axes as Excel does on a chart opened from a file: an automatic category axis
// becomes a date axis over dates and back, a date axis keeps its base unit, linked formats follow the first cells,
// and a manual axis keeps its kind.
TEST(ChartEdit, SourceChangeRelinksAxes) {
  Workbook wb = Workbook::create();
  wb.set_excel_profile(mac_365_ja_jp_profile());
  const auto xf = [&](std::uint16_t fmt) {
    CellXf x;
    x.num_fmt_id = fmt;
    x.apply_number_format = true;
    wb.mutable_styles().cell_xfs.push_back(x);
    return static_cast<std::uint32_t>(wb.mutable_styles().cell_xfs.size() - 1U);
  };
  const std::uint32_t date = xf(14);
  const std::uint32_t fixed = xf(2);
  Sheet& s = wb.sheet(0);
  const double months[] = {45292, 45323, 45352, 45383};
  for (std::uint32_t r = 1; r <= 4; ++r) {
    s.set_cell_text(r, 0, std::string(1, static_cast<char>('a' + r - 1U)));
    s.set_cell_value(r, 1, Value::number(r));
    s.set_cell_value(r, 3, Value::number(months[r - 1U]));
    s.set_cell_value(r, 4, Value::number(r));
    s.set_cell_value(r, 6, Value::number(45291.0 + r));
    s.set_cell_value(r, 7, Value::number(r));
    for (const std::uint32_t c : {3U, 6U}) {
      MustOk(wb.set_cell_xf_index(0, r, c, date));
    }
    MustOk(wb.set_cell_xf_index(0, r, 4, fixed));
  }
  for (const std::uint32_t c : {1U, 4U, 7U}) {
    s.set_cell_text(0, c, "S1");
  }
  ChartInsertOptions o;
  o.kind = K::kColumn;
  o.source = "Sheet1!$A$1:$B$5";
  const std::uint32_t id = Must(insert_chart(wb, 0, o));
  const std::string path = Must(all_chart_parts(wb))[0].ref.part_path;
  const auto edit = [&](const char* source) {
    MustOk(set_chart_source(wb, 0, id, source, D::kAuto, H::kAuto, H::kAuto));
    return PartText(wb, path);
  };

  const std::string dates = edit("Sheet1!$D$1:$E$5");
  const std::string date_axis = Between(dates, "<c:dateAx>", "</c:dateAx>");
  EXPECT_EQ(date_axis.substr(date_axis.find("<c:crossAx")),
            "<c:crossAx val=\"507100002\"/><c:crosses val=\"autoZero\"/><c:auto val=\"1\"/>"
            "<c:lblOffset val=\"100\"/><c:baseTimeUnit val=\"months\"/></c:dateAx>")
      << dates;
  EXPECT_NE(date_axis.find("<c:numFmt formatCode=\"m/d/yy\" sourceLinked=\"1\"/>"), std::string::npos);
  EXPECT_NE(Between(dates, "<c:valAx>", "</c:valAx>").find("<c:numFmt formatCode=\"0.00\" sourceLinked=\"1\"/>"),
            std::string::npos)
      << dates;

  const std::string daily = edit("Sheet1!$G$1:$H$5");
  EXPECT_NE(daily.find("<c:baseTimeUnit val=\"months\"/>"), std::string::npos) << daily;
  EXPECT_NE(Between(daily, "<c:valAx>", "</c:valAx>").find("formatCode=\"General\""), std::string::npos) << daily;

  const std::string text = edit("Sheet1!$A$1:$B$5");
  const std::string cat_axis = Between(text, "<c:catAx>", "</c:catAx>");
  EXPECT_EQ(cat_axis.substr(cat_axis.find("<c:crossAx")),
            "<c:crossAx val=\"507100002\"/><c:crosses val=\"autoZero\"/><c:auto val=\"1\"/>"
            "<c:lblAlgn val=\"ctr\"/><c:lblOffset val=\"100\"/><c:noMultiLvlLbl val=\"1\"/></c:catAx>")
      << text;
  EXPECT_NE(cat_axis.find("<c:numFmt formatCode=\"General\" sourceLinked=\"1\"/>"), std::string::npos);

  std::string manual = text;
  manual.replace(manual.find("<c:auto val=\"1\"/>"), 17, "<c:auto val=\"0\"/>");
  MustOk(wb.replace_passthrough_part(path, std::vector<std::uint8_t>(manual.begin(), manual.end())));
  const std::string kept = edit("Sheet1!$D$1:$E$5");
  EXPECT_EQ(CountOf(kept, "<c:dateAx>"), 0U) << kept;
  EXPECT_NE(Between(kept, "<c:catAx>", "</c:catAx>").find("formatCode=\"m/d/yy\""), std::string::npos) << kept;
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
    if (!is(r.marker, "keep") && !markers) {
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

TEST(ChartEdit, PointsSeriesAndSource) {
  Workbook wb = GridBook();
  const std::uint32_t id = Insert(wb, K::kLine);
  ChartPointPatch pt;
  pt.fill.color = ChartPatchField<DrawingColor>::Set(Dc(RgbColor(0xFF0000FFU)));
  pt.line.width_pt = ChartPatchField<double>::Set(1.0);
  ChartMarkerPatch mk;
  mk.symbol = ChartMarkerSymbol::kTriangle;
  pt.marker = ChartPatchField<ChartMarkerPatch>::Set(mk);
  MustOk(set_chart_point(wb, 0, id, 0, 1, 2, pt));
  MustOk(set_chart_point(wb, 0, id, 0, 1, 0, pt));
  ChartModel m = Must(get_chart(wb, 0, id));
  ASSERT_EQ(m.plots[0].series[1].points.size(), 2U);
  EXPECT_EQ(m.plots[0].series[1].points[0].idx, 0U);
  EXPECT_EQ(m.plots[0].series[1].points[1].idx, 2U);
  EXPECT_FALSE(m.plots[0].series[1].points[1].fill.color.has_value());
  EXPECT_EQ(m.plots[0].series[1].points[1].line.width_emu, std::optional<std::int64_t>(12700));
  EXPECT_EQ(m.plots[0].series[1].points[1].marker->symbol, ChartMarkerSymbol::kTriangle);
  MustOk(set_chart_point(wb, 0, id, 0, 1, 2, ChartPointPatch{}));
  EXPECT_EQ(Must(get_chart(wb, 0, id)).plots[0].series[1].points.size(), 2U);

  ChartSeriesPatch add;
  add.name = ChartSeriesSource::Ref("Sheet1!$D$1");
  add.cat = ChartSeriesSource::Ref("Sheet1!$A$2:$A$5");
  add.val = ChartSeriesSource::Ref("Sheet1!$D$2:$D$5");
  add.line.color = ChartPatchField<DrawingColor>::Set(Dc(RgbColor(0xFF123456U)));
  MustOk(remove_chart_series(wb, 0, id, 0, 2));
  EXPECT_EQ(Must(add_chart_series(wb, 0, id, 0, add)), 2U);
  EXPECT_TRUE(NoRefresh(wb));
  m = Must(get_chart(wb, 0, id));
  ASSERT_EQ(m.plots[0].series.size(), 3U);
  EXPECT_EQ(m.plots[0].series[2].val.formula, "Sheet1!$D$2:$D$5");
  EXPECT_EQ(Argb(m.plots[0].series[2].line.color), std::optional<std::uint32_t>(0xFF123456U));
  EXPECT_EQ(Must(get_chart_data(wb, 0, id)).series[2].name, std::optional<std::string>("S3"));

  ChartSeriesPatch refs;
  refs.name = ChartSeriesSource::None();
  refs.val = ChartSeriesSource::Ref("Sheet1!$C$2:$C$5");
  MustOk(set_chart_series(wb, 0, id, 0, 2, refs));
  EXPECT_TRUE(NoRefresh(wb));
  m = Must(get_chart(wb, 0, id));
  EXPECT_EQ(m.plots[0].series[2].name.kind, ChartDataSource::Kind::kNone);
  EXPECT_EQ(m.plots[0].series[2].val.formula, "Sheet1!$C$2:$C$5");
  ExpectCode(remove_chart_series(wb, 0, id, 0, 7), Code::kNotFound);

  // Source rebuild keeps per-series formatting by idx and drops series past the new count.
  ChartSeriesPatch red;
  red.line.color = ChartPatchField<DrawingColor>::Set(Dc(RgbColor(0xFFFF0000U)));
  MustOk(set_chart_series(wb, 0, id, 0, 0, red));
  MustOk(set_chart_source(wb, 0, id, "Sheet1!$A$1:$C$5", D::kRows, H::kAuto, H::kAuto));
  EXPECT_TRUE(NoRefresh(wb));
  m = Must(get_chart(wb, 0, id));
  ASSERT_EQ(m.plots[0].series.size(), 4U);
  EXPECT_EQ(Argb(m.plots[0].series[0].line.color), std::optional<std::uint32_t>(0xFFFF0000U));
  ASSERT_TRUE(m.source.has_value());
  EXPECT_EQ(m.source->range, "Sheet1!$A$1:$C$5");
  EXPECT_EQ(m.source->direction, D::kRows);
  MustOk(set_chart_source(wb, 0, id, "Sheet1!$A$1:$B$5", D::kColumns, H::kAuto, H::kAuto));
  m = Must(get_chart(wb, 0, id));
  ASSERT_EQ(m.plots[0].series.size(), 1U);
  EXPECT_EQ(Argb(m.plots[0].series[0].line.color), std::optional<std::uint32_t>(0xFFFF0000U));
  ExpectCode(set_chart_source(wb, 0, id, "Nope!$A$1:$B$5", D::kColumns, H::kAuto, H::kAuto),
             Code::kIoChartInvalidReference);
}

// Hiding a category drops the point from every per-point input, a bubble's sizes included.
TEST(ChartEdit, CategoryFilterCoversBubbleSizes) {
  Workbook wb = GridBook();
  const std::uint32_t id = Insert(wb, K::kScatter);
  const Located c = Find(wb);
  std::string xml = std::regex_replace(PartText(wb, c.path), std::regex("(</?c:)scatterChart>"), "$1bubbleChart>");
  xml = std::regex_replace(xml, std::regex("<c:scatterStyle val=\"[a-zA-Z]+\"/>"), "");
  const std::string y_ref = Between(Between(xml, "<c:yVal>", "</c:yVal>"), "<c:f>", "</c:f>");
  ASSERT_FALSE(y_ref.empty());
  std::size_t at = xml.find("</c:yVal>") + std::string("</c:yVal>").size();
  if (xml.compare(at, std::string("<c:smooth").size(), "<c:smooth") == 0) {
    at = xml.find("/>", at) + 2U;
  }
  xml.insert(at, "<c:bubbleSize><c:numRef>" + y_ref + "</c:numRef></c:bubbleSize>");
  MustOk(wb.replace_passthrough_part(c.path, std::vector<std::uint8_t>(xml.begin(), xml.end())));

  MustOk(set_chart_filter(wb, c.sheet, id, {}, {1}));
  const std::string edited = PartText(wb, c.path);
  const std::string y = Between(edited, "<c:yVal>", "</c:yVal>");
  const std::string size = Between(edited, "<c:bubbleSize>", "</c:bubbleSize>");
  ASSERT_FALSE(size.empty());
  EXPECT_NE(Between(y, "<c:f>", "</c:f>"), y_ref);
  EXPECT_EQ(Between(size, "<c:f>", "</c:f>"), Between(y, "<c:f>", "</c:f>"));
  EXPECT_NE(size.find("fullRef"), std::string::npos);
}

TEST(ChartEdit, FilterRoundTrip) {
  Workbook wb = GridBook();
  const std::uint32_t id = Insert(wb, K::kColumn);
  const ChartData full = Must(get_chart_data(wb, 0, id));
  MustOk(set_chart_filter(wb, 0, id, {1}, {0, 2}));
  EXPECT_TRUE(NoRefresh(wb));
  ChartModel m = Must(get_chart(wb, 0, id));
  EXPECT_EQ(m.category_filter, (std::vector<std::uint32_t>{0, 2}));
  int filtered = 0;
  for (const ChartSeries& s : m.plots[0].series) {
    filtered += s.filtered ? 1 : 0;
    EXPECT_EQ(s.filtered, s.idx == 1);
  }
  EXPECT_EQ(filtered, 1);
  const ChartData data = Must(get_chart_data(wb, 0, id));
  // Filtered categories stay in the data; the model's indices say which to hide.
  EXPECT_EQ(data.categories.labels, (std::vector<std::string>{"a", "b", "c", "d"}));
  MustOk(set_chart_filter(wb, 0, id, {0, 2}, {3}));
  m = Must(get_chart(wb, 0, id));
  EXPECT_EQ(m.category_filter, std::vector<std::uint32_t>{3});
  for (const ChartSeries& s : m.plots[0].series) {
    EXPECT_EQ(s.filtered, s.idx != 1);
  }
  // A type change carries the filtered series along.
  MustOk(set_chart_type(wb, 0, id, 0, K::kLine, ChartGrouping::kStacked));
  m = Must(get_chart(wb, 0, id));
  for (const ChartSeries& s : m.plots[0].series) {
    EXPECT_EQ(s.filtered, s.idx != 1);
  }
  MustOk(set_chart_filter(wb, 0, id, {}, {}));
  m = Must(get_chart(wb, 0, id));
  EXPECT_TRUE(m.category_filter.empty());
  EXPECT_EQ(m.plots[0].series[0].val.formula, "Sheet1!$B$2:$B$5");
  ExpectSameData(Must(get_chart_data(wb, 0, id)), full);
  EXPECT_TRUE(NoRefresh(wb));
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

// A filtered group whose part binds c15 under another prefix still gets c15 children, every prefix bound.
TEST(ChartEdit, FilterUnderForeignC15PrefixKeepsC15Bound) {
  Workbook wb = GridBook();
  const std::uint32_t id = Insert(wb, K::kColumn);
  MustOk(set_chart_filter(wb, 0, id, {1}, {}));
  const Located c = Find(wb);
  std::string xml = PartText(wb, c.path);
  for (const auto& [from, to] :
       {std::pair<std::string, std::string>{"xmlns:c15=", "xmlns:x="},
        std::pair<std::string, std::string>{"<c15:", "<x:"}, std::pair<std::string, std::string>{"</c15:", "</x:"}}) {
    for (std::size_t at = xml.find(from); at != std::string::npos; at = xml.find(from, at + to.size())) {
      xml.replace(at, from.size(), to);
    }
  }
  ASSERT_EQ(xml.find("c15:"), std::string::npos);
  ASSERT_TRUE(
      static_cast<bool>(wb.replace_passthrough_part(c.path, std::vector<std::uint8_t>(xml.begin(), xml.end()))));

  MustOk(set_chart_filter(wb, 0, id, {0, 1}, {}));
  const std::string edited = PartText(wb, c.path);
  pugi::xml_document doc;
  ASSERT_TRUE(doc.load_buffer(edited.data(), edited.size()));
  int c15_elements = 0;
  for (const pugi::xpath_node& hit : doc.select_nodes("//*")) {
    const pugi::xml_node node = hit.node();
    const std::string_view prefix = io::qname_prefix(node.name());
    EXPECT_TRUE(prefix.empty() || !io::find_namespace_binding(node, prefix).empty()) << node.name();
    c15_elements += io::find_namespace_binding(node, prefix) == chart_ns::kNsC15 ? 1 : 0;
  }
  EXPECT_GT(c15_elements, 0);
  const ChartModel m = Must(get_chart(wb, 0, id));
  for (const ChartSeries& s : m.plots[0].series) {
    EXPECT_EQ(s.filtered, s.idx <= 1U) << s.idx;
  }
}

// ---------------------------------------------------------------------------
// Excel's XML forms
// ---------------------------------------------------------------------------

// Series and category filters written the way Excel saves them.
TEST(ChartEdit, FilterFormsMatchExcel) {
  Workbook wb = LoadFixture("chart_filter.xlsx");
  const std::string series_form = PartText(wb, "xl/charts/chart1.xml");
  const std::string category_form = PartText(wb, "xl/charts/chart2.xml");
  const Located c = Find(wb, "xl/charts/chart3.xml");
  const std::string original = PartText(wb, c.path);

  MustOk(set_chart_filter(wb, c.sheet, c.id, {1}, {}));
  ExpectSameForm(NoUid(Between(PartText(wb, c.path), "<c:extLst><c:ext uri=\"{02D57815", "</c:extLst></c:barChart>")),
                 NoUid(Between(series_form, "<c:extLst><c:ext uri=\"{02D57815", "</c:extLst></c:barChart>")));
  MustOk(set_chart_filter(wb, c.sheet, c.id, {}, {1}));
  const std::string cat_text = PartText(wb, c.path);
  for (const char* tag : {"c:cat", "c:val"}) {
    for (int n = 0; n < 2; ++n) {
      SCOPED_TRACE(testing::Message() << tag << n);
      ExpectSameForm(Between(cat_text, std::string("<") + tag + ">", std::string("</") + tag + ">", n),
                     Between(category_form, std::string("<") + tag + ">", std::string("</") + tag + ">", n));
    }
  }
  MustOk(set_chart_filter(wb, c.sheet, c.id, {}, {}));
  ExpectSameForm(Between(PartText(wb, c.path), "<c:plotArea>", "</c:plotArea>"),
                 Between(original, "<c:plotArea>", "</c:plotArea>"));
}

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

// ---------------------------------------------------------------------------
// Preview (pairwise: direction x header row x header column x blanks x visibility x source)
// ---------------------------------------------------------------------------

TEST(ChartEdit, PreviewMatchesAppliedEditPairwise) {
  static const int kRows[][6] = {{1, 2, 2, 1, 2, 1}, {0, 2, 0, 0, 1, 0}, {1, 0, 1, 3, 0, 0}, {0, 1, 2, 2, 0, 1},
                                 {2, 1, 2, 1, 1, 0}, {0, 0, 0, 1, 2, 0}, {2, 2, 0, 3, 0, 1}, {1, 2, 1, 1, 0, 0},
                                 {1, 1, 1, 0, 2, 1}, {0, 2, 1, 2, 1, 1}, {1, 2, 0, 2, 2, 0}, {1, 0, 2, 0, 0, 1},
                                 {1, 1, 0, 3, 1, 0}, {2, 0, 1, 2, 1, 0}, {2, 0, 1, 2, 2, 0}, {2, 1, 0, 0, 0, 1},
                                 {0, 0, 2, 3, 2, 0}};
  for (const auto& row : kRows) {
    SCOPED_TRACE(testing::Message() << row[0] << row[1] << row[2] << row[3] << row[4] << row[5]);
    Workbook wb = GridBook();
    const std::uint32_t id = Insert(wb, K::kLine);
    ChartPreviewOverrides o;
    if (row[0] != 0)
      o.direction = static_cast<D>(row[0]);
    if (row[1] != 0)
      o.header_row = row[1] == 1;
    if (row[2] != 0)
      o.header_column = row[2] == 1;
    if (row[3] != 0)
      o.blanks_as = static_cast<ChartBlanksAs>(row[3]);
    if (row[4] != 0)
      o.plot_vis_only = row[4] == 1;
    if (row[5] != 0)
      o.source = "Sheet1!$A$1:$C$4";
    const ChartModel m = Must(get_chart(wb, 0, id));
    const auto before = Parts(wb);
    const ChartData preview = Must(preview_chart_data(wb, 0, id, o));
    EXPECT_EQ(Parts(wb), before);

    const bool resplit = o.source || o.direction || o.header_row || o.header_column;
    const auto mode = [&](const std::optional<bool>& v, bool derived) {
      return v ? (*v ? H::kYes : H::kNo) : o.source ? H::kAuto : (derived ? H::kYes : H::kNo);
    };
    if (resplit) {
      MustOk(set_chart_source(wb, 0, id, o.source ? *o.source : m.source->range,
                              o.direction ? *o.direction
                              : o.source  ? D::kAuto
                                          : m.source->direction,
                              mode(o.header_row, m.source->header_row),
                              mode(o.header_column, m.source->header_column)));
    }
    MustOk(set_chart_display(
        wb, 0, id,
        DisplayOf(o.blanks_as ? *o.blanks_as : m.disp_blanks_as,
                  o.plot_vis_only ? (*o.plot_vis_only ? Tri::kTrue : Tri::kFalse) : m.plot_vis_only)));
    ExpectSameData(preview, Must(get_chart_data(wb, 0, id)));
  }
}

namespace {

constexpr const char* kUnrelatedExt = "<c:ext uri=\"urn:test\"><x:p xmlns:x=\"urn:test\"/></c:ext>";

/// Everything in `c:chart` except its own trailing `c:extLst`.
std::string ChartWithoutExtLst(const std::string& part) {
  return std::regex_replace(part, std::regex("<c:extLst>(?:(?!<c:extLst>)[\\s\\S])*?</c:extLst></c:chart>"),
                            "</c:chart>");
}

/// The chart-level `c:extLst`, empty when absent.
std::string ChartExtLst(const std::string& part) {
  const std::string tail = part.substr(0, part.find("</c:chart>"));
  const std::string end = "</c:extLst>";
  if (tail.size() < end.size() || tail.compare(tail.size() - end.size(), end.size(), end) != 0) {
    return {};
  }
  return tail.substr(tail.rfind("<c:extLst>"));
}

}  // namespace

TEST(ChartEdit, NaAsBlankPatchWritesOnlyTheExtension) {
  const std::string uri = chart_ns::kUriDataDisplayOptions16;
  enum class Op { kKeep, kSet, kSetFalse, kClear };
  for (const bool existing : {true, false}) {
    for (const bool unrelated : {false, true}) {
      for (const Op op : {Op::kKeep, Op::kSet, Op::kSetFalse, Op::kClear}) {
        SCOPED_TRACE(testing::Message() << "existing=" << existing << " unrelated=" << unrelated
                                        << " op=" << static_cast<int>(op));
        Workbook wb = GridBook();
        const std::uint32_t id = Insert(wb, K::kLine);
        const Located c = Find(wb);
        ASSERT_EQ(c.id, id);
        ChartDisplayPatch drop_ext;
        drop_ext.na_as_blank = ChartPatchField<bool>::Clear();
        if (!existing) {
          MustOk(set_chart_display(wb, c.sheet, c.id, drop_ext));
          EXPECT_EQ(ChartExtLst(PartText(wb, c.path)), "");
        }
        if (unrelated) {
          std::string xml = PartText(wb, c.path);
          const std::size_t close = xml.find("</c:chart>");
          ASSERT_NE(close, std::string::npos);
          if (existing) {
            xml.insert(xml.find("</c:extLst></c:chart>"), kUnrelatedExt);
          } else {
            xml.insert(close, std::string("<c:extLst>") + kUnrelatedExt + "</c:extLst>");
          }
          ASSERT_TRUE(static_cast<bool>(
              wb.replace_passthrough_part(c.path, std::vector<std::uint8_t>(xml.begin(), xml.end()))));
        }
        const std::string before = PartText(wb, c.path);

        ChartDisplayPatch patch;
        if (op == Op::kSet) {
          patch.na_as_blank = ChartPatchField<bool>::Set(true);
        } else if (op == Op::kSetFalse) {
          patch.na_as_blank = ChartPatchField<bool>::Set(false);
        } else if (op == Op::kClear) {
          patch.na_as_blank = ChartPatchField<bool>::Clear();
        }
        MustOk(set_chart_display(wb, c.sheet, c.id, patch));
        const std::string after = PartText(wb, c.path);

        EXPECT_EQ(ChartWithoutExtLst(after), ChartWithoutExtLst(before));
        const std::string list = ChartExtLst(after);
        const bool want_ext = op == Op::kSet || (op == Op::kKeep && existing);
        EXPECT_EQ(CountOf(list, "uri=\"" + uri + "\""), want_ext ? 1U : 0U);
        EXPECT_EQ(CountOf(list, "dispNaAsBlank val=\"1\""), want_ext ? 1U : 0U);
        EXPECT_EQ(CountOf(list, "val=\"0\""), 0U);
        EXPECT_EQ(CountOf(list, "urn:test\"><x:p"), unrelated ? 1U : 0U);
        if (list.empty()) {
          EXPECT_FALSE(want_ext || unrelated);
        } else {
          EXPECT_NE(after.find("</c:extLst></c:chart>"), std::string::npos);
        }
        if (op == Op::kKeep) {
          EXPECT_EQ(after, before);
        }
        const ChartModel m = Must(get_chart(wb, c.sheet, c.id));
        EXPECT_EQ(m.disp_na_as_blank, want_ext ? Tri::kTrue : Tri::kAbsent);
      }
    }
  }
}

// A non-element node left beside the removed extension must not keep an otherwise empty c:extLst alive.
TEST(ChartEdit, NaAsBlankClearDropsExtLstHoldingOnlyNonElementNodes) {
  Workbook wb = GridBook();
  Insert(wb, K::kLine);
  const Located c = Find(wb);
  ChartDisplayPatch set;
  set.na_as_blank = ChartPatchField<bool>::Set(true);
  MustOk(set_chart_display(wb, c.sheet, c.id, set));
  std::string xml = PartText(wb, c.path);
  const std::size_t close = xml.find("</c:extLst></c:chart>");
  ASSERT_NE(close, std::string::npos);
  xml.insert(close, "<![CDATA[ ]]>");
  ASSERT_TRUE(
      static_cast<bool>(wb.replace_passthrough_part(c.path, std::vector<std::uint8_t>(xml.begin(), xml.end()))));
  ASSERT_NE(PartText(wb, c.path).find("<![CDATA["), std::string::npos);

  ChartDisplayPatch clear;
  clear.na_as_blank = ChartPatchField<bool>::Clear();
  MustOk(set_chart_display(wb, c.sheet, c.id, clear));
  const std::string after = PartText(wb, c.path);
  EXPECT_EQ(after.find("</c:extLst></c:chart>"), std::string::npos);
  EXPECT_EQ(after.find("<![CDATA["), std::string::npos);
}

TEST(ChartEdit, DisplayKeepLeavesOtherElementsUntouched) {
  Workbook wb = GridBook();
  Insert(wb, K::kLine);
  const Located c = Find(wb);
  ChartDisplayPatch only_na;
  only_na.na_as_blank = ChartPatchField<bool>::Clear();
  const std::string before = PartText(wb, c.path);
  MustOk(set_chart_display(wb, c.sheet, c.id, only_na));
  EXPECT_EQ(ChartWithoutExtLst(PartText(wb, c.path)), ChartWithoutExtLst(before));
  EXPECT_NE(PartText(wb, c.path).find("<c:plotVisOnly val=\"1\"/>"), std::string::npos);
  EXPECT_NE(PartText(wb, c.path).find("<c:dispBlanksAs val=\"gap\"/>"), std::string::npos);

  ChartDisplayPatch clear_blanks;
  clear_blanks.blanks_as = ChartPatchField<ChartBlanksAs>::Clear();
  MustOk(set_chart_display(wb, c.sheet, c.id, clear_blanks));
  EXPECT_EQ(PartText(wb, c.path).find("dispBlanksAs"), std::string::npos);
  EXPECT_NE(PartText(wb, c.path).find("<c:plotVisOnly val=\"1\"/>"), std::string::npos);

  ChartDisplayPatch bad;
  bad.blanks_as = ChartPatchField<ChartBlanksAs>::Set(static_cast<ChartBlanksAs>(9));
  ExpectCode(set_chart_display(wb, c.sheet, c.id, bad), Code::kInvalidArgument);
}

TEST(ChartEdit, PreviewNaAsBlankOverrideTurnsNaIntoBlank) {
  Workbook wb = GridBook();
  wb.sheet(0).set_cell_value(2, 1, Value::error(ErrorCode::NA));
  const std::uint32_t id = Insert(wb, K::kLine);
  ChartPreviewOverrides o;
  o.blanks_as = ChartBlanksAs::kZero;
  o.na_as_blank = true;
  const ChartData blank = Must(preview_chart_data(wb, 0, id, o));
  EXPECT_EQ(blank.series[0].points[1].state, ChartPointState::kValue);
  EXPECT_EQ(blank.series[0].points[1].value, 0.0);
  o.na_as_blank = false;
  const ChartData na = Must(preview_chart_data(wb, 0, id, o));
  EXPECT_NE(na.series[0].points[1].state, ChartPointState::kValue);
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

TEST(ChartEdit, RectRefQuotesSheetNames) {
  EXPECT_EQ(chart_rect_ref("Sheet1", 1, 0, 4, 0), "Sheet1!$A$2:$A$5");
  EXPECT_EQ(chart_rect_ref("My Data", 0, 1, 0, 1), "'My Data'!$B$1");
  EXPECT_EQ(chart_rect_ref("It's", 0, 27, 0, 27), "'It''s'!$AB$1");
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

TEST(ChartEdit, ReferenceInputIsStoredQualifiedAndAbsolute) {
  Workbook wb = GridBook();
  MustOk(wb.rename_sheet(0, "My Data"));
  const std::uint32_t id = Insert(wb, K::kColumn, ChartGrouping::kClustered, "'My Data'!$A$1:$D$5");
  ChartSeriesPatch p;
  p.val = ChartSeriesSource::Ref("(B2:B3,'My Data'!B4:B5)");
  p.name = ChartSeriesSource::Ref("B1");
  MustOk(set_chart_series(wb, 0, id, 0, 0, p));
  ChartModel m = Must(get_chart(wb, 0, id));
  EXPECT_EQ(m.plots[0].series[0].val.formula, "('My Data'!$B$2:$B$3,'My Data'!$B$4:$B$5)");
  EXPECT_EQ(m.plots[0].series[0].name.formula, "'My Data'!$B$1");

  ChartTitle t;
  t.kind = ChartTitleKind::kRef;
  t.ref_formula = "B1";
  ExpectCode(set_chart_title(wb, 0, id, t), Code::kIoChartInvalidReference);
  t.ref_formula = "='My Data'!B1";
  MustOk(set_chart_title(wb, 0, id, t));
  EXPECT_EQ(Must(get_chart(wb, 0, id)).title.ref_formula, "'My Data'!$B$1");

  // An axis title takes the same ingest.
  const std::uint32_t axis = m.axes[0].id;
  ChartAxisPatch ap;
  ap.title = ChartPatchField<ChartTitle>::Set({ChartTitleKind::kRef, "", "C1"});
  ExpectCode(set_chart_axis(wb, 0, id, axis, ap), Code::kIoChartInvalidReference);
  ap.title = ChartPatchField<ChartTitle>::Set({ChartTitleKind::kRef, "", "'My Data'!C1"});
  MustOk(set_chart_axis(wb, 0, id, axis, ap));
  EXPECT_EQ(Must(get_chart(wb, 0, id)).axes[0].title.ref_formula, "'My Data'!$C$1");
}

TEST(ChartEdit, ChartsheetRefusesAnUnqualifiedSeriesReference) {
  Workbook wb = LoadFixture("chart_ref_relative/qualified.xlsx");
  const Located c = Find(wb, "xl/charts/chart1.xml");
  ChartSeriesPatch p;
  p.val = ChartSeriesSource::Ref("B2:B5");
  ExpectCode(set_chart_series(wb, c.sheet, c.id, 0, 0, p), Code::kIoChartInvalidReference);
  p.val = ChartSeriesSource::Ref("Host!B2:B5");
  MustOk(set_chart_series(wb, c.sheet, c.id, 0, 0, p));
  EXPECT_NE(PartText(wb, c.path).find("<c:f>Host!$B$2:$B$5</c:f>"), std::string::npos);
}

TEST(ChartEdit, EditedChartStoresLoadedRelativeReferencesAbsolute) {
  // Each fixture holds a relative c:f in chart2; the expected element is Excel's own re-save of that file.
  struct Case {
    const char* fixture;
    const char* loaded;
    const char* stored;
  };
  const Case cases[] = {
      {"chart_ref_relative/qualified.xlsx", "<c:f>Sheet1!B2:B5</c:f>", "<c:f>Sheet1!$B$2:$B$5</c:f>"},
      {"chart_ref_relative/union.xlsx", "<c:f>(Sheet1!B2:B3,Sheet1!B4:B5)</c:f>",
       "<c:f>(Sheet1!$B$2:$B$3,Sheet1!$B$4:$B$5)</c:f>"},
  };
  for (const auto& [fixture, loaded, stored] : cases) {
    Workbook wb = LoadFixture(fixture);
    const Located c = Find(wb, "xl/charts/chart2.xml");
    const std::string untouched = PartText(wb, "xl/charts/chart3.xml");
    // A save without an edit refreshes the cache but keeps the reference text.
    EXPECT_NE(PartText(OoxmlRoundTrip(wb), c.path).find(loaded), std::string::npos) << fixture;
    ChartTitle t;
    t.kind = ChartTitleKind::kText;
    t.text = "T";
    MustOk(set_chart_title(wb, c.sheet, c.id, t));
    EXPECT_NE(PartText(wb, c.path).find(stored), std::string::npos) << fixture;
    EXPECT_EQ(PartText(wb, "xl/charts/chart3.xml"), untouched) << fixture;
  }
}

TEST(ChartEdit, UnqualifiedStoredReferenceStaysUnresolved) {
  // Excel's own saves: it plots, keeps and writes back the cache of an unqualified c:f, which it never resolves.
  // Only A1 areas are covered; a bare defined name in a stored c:f still resolves with host scope, unmeasured.
  struct Case {
    const char* fixture;
    const char* part;
    const char* formula;
    double cached;
  };
  const Case cases[] = {
      {"chart_ref_relative/unqualified_host.xlsx", "xl/charts/chart4.xml", "$B$2:$B$5", 7.0},
      {"chart_ref_relative/unqualified_chartsheet.xlsx", "xl/charts/chart1.xml", "$B$2:$B$5", 7.0},
      {"chart_ref_relative/unqualified_equals.xlsx", "xl/charts/chart4.xml", "=$B$2:$B$5", 10.0},
  };
  for (const Case& k : cases) {
    Workbook wb = LoadFixture(k.fixture);
    const Located c = Find(wb, k.part);
    const std::string loaded = PartText(wb, c.path);
    EXPECT_EQ(PartText(OoxmlRoundTrip(wb), c.path), loaded) << k.fixture;
    const ChartData data = Must(get_chart_data(wb, c.sheet, c.id));
    ASSERT_FALSE(data.series.empty()) << k.fixture;
    ASSERT_FALSE(data.series[0].points.empty()) << k.fixture;
    EXPECT_EQ(data.series[0].points[0].value, k.cached) << k.fixture;
    EXPECT_TRUE(std::any_of(data.unresolved.begin(), data.unresolved.end(), [](const ChartUnresolved& u) {
      return u.source == "val";
    })) << k.fixture;
    ChartTitle t;
    t.kind = ChartTitleKind::kText;
    t.text = "T";
    MustOk(set_chart_title(wb, c.sheet, c.id, t));
    const std::string edited = PartText(wb, c.path);
    EXPECT_NE(edited.find(std::string("<c:f>") + k.formula + "</c:f>"), std::string::npos) << k.fixture;
    EXPECT_EQ(Between(edited, "<c:val>", "</c:val>"), Between(loaded, "<c:val>", "</c:val>")) << k.fixture;
  }
}

/// The `c:f` text and cached values of the first `c:val` in a chart part.
std::string ValueRefState(const std::string& chart) {
  const std::string val = Between(chart, "<c:val>", "</c:val>");
  std::string out = Between(val, "<c:f>", "</c:f>");
  for (std::size_t at = val.find("<c:v>"); at != std::string::npos; at = val.find("<c:v>", at + 1)) {
    out += ' ' + val.substr(at + 5, val.find("</c:v>", at) - at - 5);
  }
  return out;
}

TEST(ChartEdit, StoredReferenceResolvesOnlyWhenSheetOrBookQualified) {
  // Each book stores 7s in the value cache; after B2 edits on both sheets and a save, the value reference matches
  // Excel's save: refreshed when every area and name in it is sheet- or [0]-qualified, else kept as loaded.
  for (const char* key :
       {"ctl", "unq", "wb", "loc_host", "oth_only", "sheet_qual", "oth_qual", "zero_qual", "c35c_book_qual"}) {
    const std::string dir = "chart_stored_name_refs/";
    Workbook wb = LoadFixture(dir + key + ".xlsx");
    wb.sheet(0).set_cell_value(1, 1, Value::number(55));
    wb.sheet(1).set_cell_value(1, 1, Value::number(99));
    const Workbook saved = OoxmlRoundTrip(wb);
    const std::string excel = PartText(LoadFixture(dir + key + "_excel.xlsx"), "xl/charts/chart1.xml");
    ASSERT_FALSE(ValueRefState(excel).empty()) << key;
    EXPECT_EQ(ValueRefState(PartText(saved, "xl/charts/chart1.xml")), ValueRefState(excel)) << key;
  }
}

}  // namespace
}  // namespace formulon
