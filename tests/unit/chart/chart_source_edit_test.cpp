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

TEST(ChartEdit, RectRefQuotesSheetNames) {
  EXPECT_EQ(chart_rect_ref("Sheet1", 1, 0, 4, 0), "Sheet1!$A$2:$A$5");
  EXPECT_EQ(chart_rect_ref("My Data", 0, 1, 0, 1), "'My Data'!$B$1");
  EXPECT_EQ(chart_rect_ref("It's", 0, 27, 0, 27), "'It''s'!$AB$1");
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
