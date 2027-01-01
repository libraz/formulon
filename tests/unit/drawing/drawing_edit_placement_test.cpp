#include <cstdint>
#include <limits>
#include <string>
#include <utility>
#include <vector>

#include "../small_stack.h"
#include "drawing/drawing_edit.h"
#include "drawing/drawing_edit_internal.h"
#include "drawing/drawing_geometry.h"
#include "drawing_edit_test_helpers.h"
#include "excel_profile.h"
#include "gtest/gtest.h"
#include "io/ooxml/part_graph.h"
#include "io/ooxml_reader.h"
#include "io/ooxml_writer.h"
#include "io/xlsb/reader.h"
#include "io/xlsb/writer.h"
#include "io/xml_utils.h"
#include "passthrough_part.h"
#include "pugixml.hpp"
#include "sheet.h"
#include "unknown_relationship.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace {
using namespace drawing_edit_test;

// ---------------------------------------------------------------------------
// set_drawing_anchor / set_drawing_z_order

constexpr const char* kNsMc = "http://schemas.openxmlformats.org/markup-compatibility/2006";

struct StringWriter : pugi::xml_writer {
  std::string out;
  void write(const void* data, std::size_t size) override { out.append(static_cast<const char*>(data), size); }
};

std::string Raw(const pugi::xml_node& node) {
  StringWriter writer;
  node.print(writer, "", pugi::format_raw);
  return writer.out;
}

std::vector<Bytes> AllBytes(const Workbook& wb) {
  std::vector<Bytes> out;
  for (const PassthroughPart& part : wb.passthrough_parts()) {
    out.push_back(part.bytes);
  }
  return out;
}

void ParseDrawing(const Workbook& wb, pugi::xml_document& doc) {
  ASSERT_NE(Part(wb, kDrawingPath), nullptr);
  ASSERT_TRUE(static_cast<bool>(parse_drawing_part(Part(wb, kDrawingPath)->bytes, doc)));
}

pugi::xml_node PicXfrm(const pugi::xml_node& anchor) {
  return child_local(child_local(anchor_content(anchor), "spPr"), "xfrm");
}

// The anchor with every marker, `xdr:ext`/`xdr:pos` and `a:off`/`a:ext`
// removed: what `set_drawing_anchor` must leave untouched.
std::string Skeleton(const pugi::xml_node& top) {
  pugi::xml_document copy;
  copy.append_copy(top);
  for (pugi::xml_node anchor : drawing_anchors(copy, true)) {
    for (const char* name : {"from", "to", "ext", "pos"}) {
      anchor.remove_child(child_local(anchor, name));
    }
    pugi::xml_node xfrm = PicXfrm(anchor);
    xfrm.remove_child(child_local(xfrm, "off"));
    xfrm.remove_child(child_local(xfrm, "ext"));
  }
  return Raw(copy.document_element());
}

// Moves a marker `extent` EMU along one axis of sheet 0, whose lines all have
// the default size `sheet_offset_emu` gives line 0.
void Advance(const Workbook& wb, bool row_axis, std::uint32_t& line, std::int64_t& off, std::int64_t extent) {
  const std::int64_t size = sheet_offset_emu(wb, 0, row_axis, 1);
  off += extent;
  while (off >= size) {
    off -= size;
    ++line;
  }
}

struct Box {
  AnchorPoint from, to;
  std::int64_t box_w = 0, box_h = 0;
  std::int64_t off_x = 0, off_y = 0;
};

// The anchor box and `a:off` for a `cx` x `cy` picture rotated `deg` degrees
// placed at `a`'s in-cell marker, computed from line offsets alone.
Box ExpectedBox(const Workbook& wb, const DrawingAnchor& a, std::int64_t cx, std::int64_t cy, int deg) {
  const bool swap = (deg >= 45 && deg < 135) || (deg >= 225 && deg < 315);
  Box box;
  box.box_w = swap ? cy : cx;
  box.box_h = swap ? cx : cy;
  box.from = AnchorPoint{a.row, a.col, a.row_off, a.col_off};
  box.to = box.from;
  Advance(wb, false, box.to.col, box.to.col_off, box.box_w);
  Advance(wb, true, box.to.row, box.to.row_off, box.box_h);
  box.off_x = sheet_offset_emu(wb, 0, false, a.col) + a.col_off + (box.box_w - cx) / 2;
  box.off_y = sheet_offset_emu(wb, 0, true, a.row) + a.row_off + (box.box_h - cy) / 2;
  return box;
}

void ExpectPoint(const AnchorPoint& got, const AnchorPoint& want) {
  EXPECT_EQ(got.row, want.row);
  EXPECT_EQ(got.row_off, want.row_off);
  EXPECT_EQ(got.col, want.col);
  EXPECT_EQ(got.col_off, want.col_off);
}

// Checks one anchor element against `box` for a `cx` x `cy` picture.
void ExpectPlaced(const pugi::xml_node& anchor, AnchorKind kind, const Box& box, std::int64_t cx, std::int64_t cy) {
  const DrawingObject obj = read_drawing_object(anchor, {});
  EXPECT_EQ(obj.anchor_kind, kind);
  ExpectPoint(obj.from, box.from);
  if (kind == AnchorKind::kTwoCell) {
    ExpectPoint(obj.to, box.to);
    EXPECT_FALSE(child_local(anchor, "ext"));
  } else {
    EXPECT_FALSE(child_local(anchor, "to"));
    EXPECT_EQ(child_local(anchor, "ext").attribute("cx").as_llong(), box.box_w);
    EXPECT_EQ(child_local(anchor, "ext").attribute("cy").as_llong(), box.box_h);
  }
  EXPECT_FALSE(child_local(anchor, "pos"));
  EXPECT_EQ(local_name(child_local(anchor, "")), "from");
  const pugi::xml_node xfrm = PicXfrm(anchor);
  EXPECT_EQ(child_local(xfrm, "off").attribute("x").as_llong(), box.off_x);
  EXPECT_EQ(child_local(xfrm, "off").attribute("y").as_llong(), box.off_y);
  EXPECT_EQ(child_local(xfrm, "ext").attribute("cx").as_llong(), cx);
  EXPECT_EQ(child_local(xfrm, "ext").attribute("cy").as_llong(), cy);
}

// A picture carrying the Excel extras (creationId, useLocalDpi, an
// empty picLocks) plus a crop and a horizontal flip.
std::string RichPic(std::uint32_t id, const std::string& rot_attr) {
  return "<xdr:pic><xdr:nvPicPr><xdr:cNvPr id=\"" + std::to_string(id) +
         "\" name=\"PicA\"><a:extLst><a:ext uri=\"{FF2B5EF4-FFF2-40B4-BE49-F238E27FC236}\"><a16:creationId "
         "xmlns:a16=\"http://schemas.microsoft.com/office/drawing/2014/main\" "
         "id=\"{916FAF09-56A5-F8BE-D4D0-73AC940BFF01}\"/></a:ext></a:extLst></xdr:cNvPr><xdr:cNvPicPr><a:picLocks/>"
         "</xdr:cNvPicPr></xdr:nvPicPr><xdr:blipFill><a:blip "
         "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" r:embed=\"rId1\">"
         "<a:extLst><a:ext uri=\"{28A0092B-C50C-407E-A947-70E740481C1C}\"><a14:useLocalDpi "
         "xmlns:a14=\"http://schemas.microsoft.com/office/drawing/2010/main\" val=\"0\"/></a:ext></a:extLst>"
         "</a:blip><a:srcRect l=\"1000\" t=\"2000\"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>"
         "<xdr:spPr><a:xfrm" +
         rot_attr +
         " flipH=\"1\"><a:off x=\"0\" y=\"0\"/><a:ext cx=\"381000\" cy=\"762000\"/></a:xfrm><a:prstGeom "
         "prst=\"rect\"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/>";
}

// `RichPic` under a `kind` ("one", "two" or "absolute") anchor.
std::string RichAnchor(const std::string& kind, std::uint32_t id, int rot_deg, const std::string& edit_as_attr = "") {
  const std::string rot = rot_deg == 0 ? "" : " rot=\"" + std::to_string(std::int64_t{rot_deg} * 60000) + "\"";
  if (kind == "one") {
    return "<xdr:oneCellAnchor>" + Marker("from", 1, 38100, 4, 50800) + "<xdr:ext cx=\"381000\" cy=\"762000\"/>" +
           RichPic(id, rot) + "</xdr:oneCellAnchor>";
  }
  if (kind == "absolute") {
    return "<xdr:absoluteAnchor><xdr:pos x=\"5000\" y=\"6000\"/><xdr:ext cx=\"381000\" cy=\"762000\"/>" +
           RichPic(id, rot) + "</xdr:absoluteAnchor>";
  }
  return "<xdr:twoCellAnchor" + edit_as_attr + ">" + Marker("from", 1, 38100, 4, 50800) +
         Marker("to", 1, 419100, 7, 127000) + RichPic(id, rot) + "</xdr:twoCellAnchor>";
}

std::string Wrapped(const std::string& anchor) {
  return std::string("<mc:AlternateContent xmlns:mc=\"") + kNsMc +
         "\"><mc:Choice xmlns:a14=\"http://schemas.microsoft.com/office/drawing/2010/main\" Requires=\"a14\">" +
         anchor + "</mc:Choice><mc:Fallback>" + anchor + "</mc:Fallback></mc:AlternateContent>";
}

Workbook OnePicture(const std::string& top) {
  return WithDrawing(std::string(kWsDrOpen) + top + "</xdr:wsDr>",
                     std::string(kRelsOpen) + Rel("rId1", kImageRel, "../media/image1.png") + "</Relationships>",
                     {"xl/media/image1.png"});
}

DrawingAnchor Placement(AnchorKind kind, EditAs edit_as, std::int64_t width, std::int64_t height) {
  DrawingAnchor a;
  a.anchor_kind = kind;
  a.edit_as = edit_as;
  a.row = 3;
  a.col = 2;
  a.row_off = 1000;
  a.col_off = 2000;
  a.width_emu = width;
  a.height_emu = height;
  return a;
}

DrawingAnchor FromListed(const DrawingObject& obj) {
  DrawingAnchor a;
  a.anchor_kind = obj.anchor_kind;
  a.edit_as = obj.edit_as;
  a.row = obj.from.row;
  a.col = obj.from.col;
  a.row_off = obj.from.row_off;
  a.col_off = obj.from.col_off;
  a.width_emu = obj.cx;
  a.height_emu = obj.cy;
  return a;
}

FormulonErrorCode Code(const Expected<void, Error>& result) {
  return result ? FormulonErrorCode::kOk : result.error().code;
}

constexpr const char* kChartRel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart";
constexpr const char* kCtChart = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml";
constexpr const char* kChartData =
    "<a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/chart\"><c:chart "
    "xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\" "
    "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" r:id=\"{rId}\"/>"
    "</a:graphicData>";

// A two-cell chart frame 2 over B1:H15 (from col 1 row 0 to col 7 row 14)
// showing chart1.xml, whose rels reach a style part, then picture 3.
Workbook ChartAndPicture() {
  const std::string drawing =
      std::string(kWsDrOpen) + "<xdr:twoCellAnchor>" + Marker("from", 1, 0, 0, 0) + Marker("to", 7, 0, 14, 0) +
      "<xdr:graphicFrame macro=\"\"><xdr:nvGraphicFramePr><xdr:cNvPr id=\"2\" name=\"Chart 1\"/>"
      "<xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" cy=\"0\"/>"
      "</xdr:xfrm><a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/chart\">"
      "<c:chart xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\" "
      "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" r:id=\"rId1\"/>"
      "</a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>"
      "<xdr:twoCellAnchor>" +
      Marker("from", 9, 0, 2, 0) + Marker("to", 10, 0, 5, 0) + Pic(3, "rId2") + "</xdr:twoCellAnchor></xdr:wsDr>";
  const std::string rels = std::string(kRelsOpen) + Rel("rId1", kChartRel, "../charts/chart1.xml") +
                           Rel("rId2", kImageRel, "../media/image1.png") + "</Relationships>";
  Workbook wb = WithDrawing(drawing, rels, {"xl/media/image1.png"});
  EXPECT_TRUE(static_cast<bool>(wb.add_passthrough_part(
      PassthroughPart("xl/charts/chart1.xml", kCtChart,
                      ToBytes("<c:chartSpace xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\"/>")))));
  EXPECT_TRUE(static_cast<bool>(wb.add_passthrough_part(PassthroughPart(
      "xl/charts/_rels/chart1.xml.rels", "",
      ToBytes(std::string(kRelsOpen) +
              Rel("rId1", "http://schemas.microsoft.com/office/2011/relationships/chartStyle", "style1.xml") +
              "</Relationships>")))));
  EXPECT_TRUE(static_cast<bool>(wb.add_passthrough_part(
      PassthroughPart("xl/charts/style1.xml", "application/vnd.ms-office.chartstyle+xml",
                      ToBytes("<cs:chartStyle xmlns:cs=\"http://schemas.microsoft.com/office/drawing/2012/"
                              "chartStyle\" id=\"201\"/>")))));
  return wb;
}

TEST(DrawingEdit, RemovesAChartWithItsParts) {
  Workbook wb = ChartAndPicture();
  ASSERT_TRUE(static_cast<bool>(remove_drawing(wb, 0, 2)));
  const std::vector<DrawingObject> objects = List(wb);
  ASSERT_EQ(objects.size(), 1U);
  EXPECT_EQ(objects[0].object_id, 3U);
  for (const char* path : {"xl/charts/chart1.xml", "xl/charts/_rels/chart1.xml.rels", "xl/charts/style1.xml"}) {
    EXPECT_EQ(Part(wb, path), nullptr) << path;
  }
  EXPECT_NE(Part(wb, "xl/media/image1.png"), nullptr);
  const std::string rels(Part(wb, kRelsPath)->bytes.begin(), Part(wb, kRelsPath)->bytes.end());
  EXPECT_EQ(rels.find("chart1.xml"), std::string::npos);
  EXPECT_NE(rels.find("image1.png"), std::string::npos);

  Workbook saved = RoundTrip(wb);
  EXPECT_EQ(List(saved).size(), 1U);
  EXPECT_EQ(Part(saved, "xl/charts/chart1.xml"), nullptr);
}

TEST(DrawingEdit, InsertGraphicFrameAddsAChart) {
  Workbook wb = Workbook::create();
  ImageInsertOptions placement;
  placement.anchor_kind = AnchorKind::kTwoCell;
  placement.row = 3;
  placement.col = 2;
  placement.width_emu = 4572000;
  placement.height_emu = 2743200;
  auto id = insert_graphic_frame(wb, 0, placement, kChartData, "xl/charts/chart1.xml", kChartRel);
  ASSERT_TRUE(static_cast<bool>(id)) << id.error().message();
  EXPECT_EQ(id.value(), 2U);
  const Bytes chart = ToBytes("<c:chartSpace xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\"/>");
  ASSERT_TRUE(static_cast<bool>(wb.add_passthrough_part(PassthroughPart("xl/charts/chart1.xml", kCtChart, chart))));
  EXPECT_EQ(wb.sheet(0).drawing_rel_target(), kDrawingPath);

  std::vector<DrawingObject> objects = List(wb);
  ASSERT_EQ(objects.size(), 1U);
  EXPECT_EQ(objects[0].kind, DrawingObjectKind::kChart);
  EXPECT_EQ(objects[0].anchor_kind, AnchorKind::kTwoCell);
  EXPECT_EQ(objects[0].name, "Chart 1");
  EXPECT_EQ(objects[0].from.row, 3U);
  EXPECT_EQ(objects[0].from.col, 2U);
  EXPECT_EQ(objects[0].cx, 4572000);
  AnchorPoint to{3, 2, 0, 0};
  Advance(wb, true, to.row, to.row_off, 2743200);
  Advance(wb, false, to.col, to.col_off, 4572000);
  ExpectPoint(objects[0].to, to);
  auto refs = list_chart_parts(wb, 0);
  ASSERT_TRUE(static_cast<bool>(refs));
  ASSERT_EQ(refs.value().size(), 1U);
  EXPECT_EQ(refs.value()[0].object_id, 2U);
  EXPECT_EQ(refs.value()[0].part_path, "xl/charts/chart1.xml");
  EXPECT_FALSE(refs.value()[0].is_chartex);

  // A second frame next to a picture takes the next id and relationship.
  const Bytes png = Png(10, 10);
  ASSERT_TRUE(static_cast<bool>(insert_image(wb, 0, png.data(), png.size(), ImageInsertOptions{})));
  placement.name = "Sales";
  placement.descr = "Monthly";
  placement.anchor_kind = AnchorKind::kOneCell;
  auto second = insert_graphic_frame(wb, 0, placement, kChartData, "xl/charts/chart2.xml", kChartRel);
  ASSERT_TRUE(static_cast<bool>(second));
  EXPECT_EQ(second.value(), 4U);
  ASSERT_TRUE(static_cast<bool>(wb.add_passthrough_part(PassthroughPart("xl/charts/chart2.xml", kCtChart, chart))));
  objects = List(wb);
  ASSERT_EQ(objects.size(), 3U);
  EXPECT_EQ(objects[2].name, "Sales");
  EXPECT_EQ(objects[2].descr, "Monthly");
  EXPECT_EQ(objects[2].anchor_kind, AnchorKind::kOneCell);
  EXPECT_EQ(objects[2].cy, 2743200);

  Workbook saved = RoundTrip(wb);
  refs = list_chart_parts(saved, 0);
  ASSERT_TRUE(static_cast<bool>(refs));
  ASSERT_EQ(refs.value().size(), 2U);
  EXPECT_EQ(refs.value()[1].object_id, 4U);
  EXPECT_EQ(refs.value()[1].part_path, "xl/charts/chart2.xml");
  EXPECT_EQ(Part(saved, "xl/charts/chart2.xml")->bytes, chart);
}

TEST(DrawingEdit, InsertGraphicFrameRejectsBadInput) {
  Workbook wb = ChartAndPicture();
  const std::vector<PassthroughPart> before = wb.passthrough_parts();
  ImageInsertOptions ok;
  ok.anchor_kind = AnchorKind::kTwoCell;
  ok.width_emu = 914400;
  ok.height_emu = 914400;
  const auto code = [&wb](const ImageInsertOptions& placement, const char* data, const char* target) {
    auto result = insert_graphic_frame(wb, 0, placement, data, target, kChartRel);
    return result ? FormulonErrorCode::kOk : result.error().code;
  };
  ImageInsertOptions no_size = ok;
  no_size.height_emu = 0;
  EXPECT_EQ(code(no_size, kChartData, "xl/charts/chart2.xml"), FormulonErrorCode::kInvalidArgument);
  ImageInsertOptions absolute = ok;
  absolute.anchor_kind = AnchorKind::kAbsolute;
  EXPECT_EQ(code(absolute, kChartData, "xl/charts/chart2.xml"), FormulonErrorCode::kInvalidArgument);
  ImageInsertOptions off_sheet = ok;
  off_sheet.row = Sheet::kMaxRows;
  EXPECT_EQ(code(off_sheet, kChartData, "xl/charts/chart2.xml"), FormulonErrorCode::kInvalidArgument);
  EXPECT_EQ(code(ok, "<a:graphicData>", "xl/charts/chart2.xml"), FormulonErrorCode::kInvalidArgument);
  EXPECT_EQ(code(ok, kChartData, "../outside.xml"), FormulonErrorCode::kInvalidArgument);
  EXPECT_EQ(insert_graphic_frame(wb, 3, ok, kChartData, "xl/charts/chart2.xml", kChartRel).error().code,
            FormulonErrorCode::kSheetIndexOutOfRange);
  ASSERT_EQ(wb.passthrough_parts().size(), before.size());
  for (std::size_t i = 0; i < before.size(); ++i) {
    EXPECT_EQ(wb.passthrough_parts()[i].bytes, before[i].bytes) << before[i].path;
  }
}

TEST(DrawingAnchorUpdate, MovesAChartKeepingItsAnchorBoxSize) {
  Workbook wb = ChartAndPicture();
  const std::vector<Bytes> before = AllBytes(wb);
  // Excel leaves a chart frame's xfrm zero; its size is the anchor box.
  const DrawingObject chart = List(wb)[0];
  ASSERT_EQ(chart.kind, DrawingObjectKind::kChart);
  DrawingAnchor listed;
  listed.anchor_kind = AnchorKind::kTwoCell;
  listed.row = chart.from.row;
  listed.col = chart.from.col;
  ASSERT_TRUE(static_cast<bool>(set_drawing_anchor(wb, 0, 2, listed)));
  EXPECT_EQ(AllBytes(wb), before);

  DrawingAnchor moved = listed;
  moved.row = 20;
  moved.col = 3;
  ASSERT_TRUE(static_cast<bool>(set_drawing_anchor(wb, 0, 2, moved)));
  DrawingObject after = List(wb)[0];
  ExpectPoint(after.from, AnchorPoint{20, 3, 0, 0});
  ExpectPoint(after.to, AnchorPoint{34, 9, 0, 0});
  pugi::xml_document doc;
  ParseDrawing(wb, doc);
  const pugi::xml_node frame = anchor_content(drawing_anchors(doc.document_element(), false)[0]);
  const pugi::xml_node xfrm = child_local(frame, "xfrm");
  EXPECT_EQ(child_local(xfrm, "off").attribute("x").as_llong(), sheet_offset_emu(wb, 0, false, 3));
  EXPECT_EQ(child_local(xfrm, "off").attribute("y").as_llong(), sheet_offset_emu(wb, 0, true, 20));
  EXPECT_EQ(child_local(xfrm, "ext").attribute("cy").as_llong(), 14 * 18 * 12700);
  // Graphic data and the chart part are untouched.
  EXPECT_NE(Raw(frame).find("r:id=\"rId1\""), std::string::npos);
  EXPECT_EQ(Part(wb, "xl/charts/chart1.xml")->bytes, Part(ChartAndPicture(), "xl/charts/chart1.xml")->bytes);

  DrawingAnchor resized = moved;
  resized.anchor_kind = AnchorKind::kOneCell;
  resized.height_emu = 18 * 12700 * 4;
  ASSERT_TRUE(static_cast<bool>(set_drawing_anchor(wb, 0, 2, resized)));
  after = List(wb)[0];
  EXPECT_EQ(after.anchor_kind, AnchorKind::kOneCell);
  EXPECT_EQ(after.cy, 18 * 12700 * 4);
}

TEST(DrawingAnchorUpdate, SheetOffsetFollowsLineSizes) {
  Workbook wb = ThreePlacements();
  EXPECT_EQ(sheet_offset_emu(wb, 0, true, 0), 0);
  EXPECT_EQ(sheet_offset_emu(wb, 0, true, 6), 6 * 228600);  // 18 pt rows.
  // Four equal default columns land on four times one column's offset.
  const std::int64_t col = sheet_offset_emu(wb, 0, false, 1);
  EXPECT_GT(col, 0);
  EXPECT_EQ(sheet_offset_emu(wb, 0, false, 4), 4 * col);
}

// Mac Calibri 11 (MDW 6, padding 5), base 8 stored: the default column is
// 8 + 213/256 characters and lays out at 53 whole points.
TEST(DrawingAnchorUpdate, MacProfileOffsetsUseWholePointColumns) {
  Workbook wb = ThreePlacements();
  wb.set_excel_profile(mac_365_en_us_profile());
  wb.sheet(0).mutable_format_defaults().custom_height = true;
  constexpr std::int64_t kColumnEmu = 53 * 12700;
  EXPECT_EQ(sheet_offset_emu(wb, 0, false, 1), kColumnEmu);
  EXPECT_EQ(sheet_offset_emu(wb, 0, false, 4), 4 * kColumnEmu);
  // Rows are not part of this model change.
  EXPECT_EQ(sheet_offset_emu(wb, 0, true, 6), 6 * 228600);
}

TEST(DrawingAnchorUpdate, ListedPlacementWritesNothing) {
  Workbook wb = WithDrawing(std::string(kWsDrOpen) + "</xdr:wsDr>", std::string(kRelsOpen) + "</Relationships>", {});
  const Bytes png = Png(40, 80);
  ImageInsertOptions one;
  one.row = 2;
  one.col = 1;
  one.row_off = 1000;
  one.col_off = 2000;
  ASSERT_TRUE(static_cast<bool>(insert_image(wb, 0, png.data(), png.size(), one)));
  ImageInsertOptions two = one;
  two.anchor_kind = AnchorKind::kTwoCell;
  two.edit_as = EditAs::kOneCell;
  ASSERT_TRUE(static_cast<bool>(insert_image(wb, 0, png.data(), png.size(), two)));
  ImageInsertOptions plain = two;
  plain.edit_as = EditAs::kTwoCell;
  ASSERT_TRUE(static_cast<bool>(insert_image(wb, 0, png.data(), png.size(), plain)));
  const std::vector<Bytes> before = AllBytes(wb);
  for (const DrawingObject& obj : List(wb)) {
    ASSERT_TRUE(static_cast<bool>(set_drawing_anchor(wb, 0, obj.object_id, FromListed(obj))));
    DrawingAnchor kept_size = FromListed(obj);
    kept_size.width_emu = 0;
    kept_size.height_emu = 0;
    ASSERT_TRUE(static_cast<bool>(set_drawing_anchor(wb, 0, obj.object_id, kept_size)));
  }
  EXPECT_EQ(AllBytes(wb), before);
}

TEST(DrawingAnchorUpdate, MoveAndResizeRewriteMarkersAndXfrm) {
  Workbook wb = WithDrawing(std::string(kWsDrOpen) + "</xdr:wsDr>", std::string(kRelsOpen) + "</Relationships>", {});
  const Bytes png = Png(40, 80);
  ImageInsertOptions options;
  options.anchor_kind = AnchorKind::kTwoCell;
  auto id = insert_image(wb, 0, png.data(), png.size(), options);
  ASSERT_TRUE(static_cast<bool>(id));
  const DrawingAnchor a = Placement(AnchorKind::kTwoCell, EditAs::kTwoCell, 3048000, 762000);
  ASSERT_TRUE(static_cast<bool>(set_drawing_anchor(wb, 0, id.value(), a)));
  const Box box = ExpectedBox(wb, a, 3048000, 762000, 0);
  EXPECT_EQ(box.off_y, 3 * 228600 + 1000);
  pugi::xml_document doc;
  ParseDrawing(wb, doc);
  ExpectPlaced(drawing_anchors(doc.document_element(), false)[0], AnchorKind::kTwoCell, box, 3048000, 762000);
  const std::vector<DrawingObject> objects = List(wb);
  ASSERT_EQ(objects.size(), 1U);
  EXPECT_EQ(objects[0].object_id, id.value());
  EXPECT_EQ(objects[0].cx, 3048000);
  EXPECT_EQ(objects[0].cy, 762000);

  // A zero size keeps the current one; only the marker moves.
  DrawingAnchor moved = a;
  moved.row = 9;
  moved.width_emu = 0;
  moved.height_emu = 0;
  ASSERT_TRUE(static_cast<bool>(set_drawing_anchor(wb, 0, id.value(), moved)));
  pugi::xml_document again;
  ParseDrawing(wb, again);
  ExpectPlaced(drawing_anchors(again.document_element(), false)[0], AnchorKind::kTwoCell,
               ExpectedBox(wb, moved, 3048000, 762000, 0), 3048000, 762000);
}

TEST(DrawingAnchorUpdate, ExcelPictureKeepsEverythingElse) {
  // Excel's own picture XML: editAs="oneCell", creationId,
  // useLocalDpi and an empty picLocks.
  const std::string excel =
      "<xdr:twoCellAnchor editAs=\"oneCell\"><xdr:from><xdr:col>1</xdr:col><xdr:colOff>317500</xdr:colOff>"
      "<xdr:row>2</xdr:row><xdr:rowOff>127000</xdr:rowOff></xdr:from><xdr:to><xdr:col>3</xdr:col>"
      "<xdr:colOff>444500</xdr:colOff><xdr:row>6</xdr:row><xdr:rowOff>127000</xdr:rowOff></xdr:to><xdr:pic>"
      "<xdr:nvPicPr><xdr:cNvPr id=\"3\" name=\"PicA\"><a:extLst><a:ext uri=\"{FF2B5EF4-FFF2-40B4-BE49-F238E27FC236}\">"
      "<a16:creationId xmlns:a16=\"http://schemas.microsoft.com/office/drawing/2014/main\" "
      "id=\"{916FAF09-56A5-F8BE-D4D0-73AC940BFF01}\"/></a:ext></a:extLst></xdr:cNvPr><xdr:cNvPicPr><a:picLocks/>"
      "</xdr:cNvPicPr></xdr:nvPicPr><xdr:blipFill><a:blip "
      "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" r:embed=\"rId1\"><a:extLst>"
      "<a:ext uri=\"{28A0092B-C50C-407E-A947-70E740481C1C}\"><a14:useLocalDpi "
      "xmlns:a14=\"http://schemas.microsoft.com/office/drawing/2010/main\" val=\"0\"/></a:ext></a:extLst></a:blip>"
      "<a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:xfrm><a:off x=\"1270000\" y=\"635000\"/>"
      "<a:ext cx=\"2032000\" cy=\"1016000\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></xdr:spPr>"
      "</xdr:pic><xdr:clientData/></xdr:twoCellAnchor>";
  Workbook wb = OnePicture(excel);
  pugi::xml_document before;
  ParseDrawing(wb, before);
  const std::string skeleton = Skeleton(before.document_element().first_child());

  const DrawingAnchor a = Placement(AnchorKind::kTwoCell, EditAs::kOneCell, 3048000, 762000);
  ASSERT_TRUE(static_cast<bool>(set_drawing_anchor(wb, 0, 3, a)));
  pugi::xml_document after;
  ParseDrawing(wb, after);
  const pugi::xml_node anchor = after.document_element().first_child();
  EXPECT_EQ(Skeleton(anchor), skeleton);
  EXPECT_STREQ(anchor.attribute("editAs").value(), "oneCell");
  ExpectPlaced(anchor, AnchorKind::kTwoCell, ExpectedBox(wb, a, 3048000, 762000, 0), 3048000, 762000);
}

TEST(DrawingAnchorUpdate, RotatedPictureSwapsTheBox) {
  // An odd width/height difference exercises the truncation toward zero.
  struct Case {
    int deg;
    bool swapped;
  };
  for (const Case& c : {Case{90, true}, Case{30, false}, Case{45, true}, Case{135, false}, Case{-90, true},
                        Case{180, false}, Case{314, true}, Case{315, false}}) {
    SCOPED_TRACE(c.deg);
    Workbook wb = OnePicture(RichAnchor("two", 2, c.deg));
    pugi::xml_document before;
    ParseDrawing(wb, before);
    const std::string skeleton = Skeleton(before.document_element().first_child());
    const DrawingAnchor a = Placement(AnchorKind::kTwoCell, EditAs::kTwoCell, 381000, 762001);
    ASSERT_TRUE(static_cast<bool>(set_drawing_anchor(wb, 0, 2, a)));
    const Box box = ExpectedBox(wb, a, 381000, 762001, c.deg < 0 ? c.deg + 360 : c.deg);
    EXPECT_EQ(box.box_w, c.swapped ? 762001 : 381000);
    if (c.swapped) {
      EXPECT_EQ(box.off_x - (sheet_offset_emu(wb, 0, false, 2) + 2000), 190500);
      EXPECT_EQ(box.off_y - (3 * 228600 + 1000), -190500);
    }
    pugi::xml_document after;
    ParseDrawing(wb, after);
    const pugi::xml_node anchor = after.document_element().first_child();
    ExpectPlaced(anchor, AnchorKind::kTwoCell, box, 381000, 762001);
    EXPECT_EQ(Skeleton(anchor), skeleton);
    // The listed size is the unrotated one, so the list round-trips.
    const std::vector<DrawingObject> objects = List(wb);
    ASSERT_EQ(objects.size(), 1U);
    EXPECT_EQ(objects[0].cx, 381000);
    EXPECT_EQ(objects[0].cy, 762001);
    const std::vector<Bytes> placed = AllBytes(wb);
    ASSERT_TRUE(static_cast<bool>(set_drawing_anchor(wb, 0, 2, FromListed(objects[0]))));
    EXPECT_EQ(AllBytes(wb), placed);
  }
}

TEST(DrawingAnchorUpdate, ConvertsBetweenAnchorKinds) {
  Workbook one = OnePicture(RichAnchor("one", 2, 0));
  const DrawingAnchor to_two = Placement(AnchorKind::kTwoCell, EditAs::kTwoCell, 0, 0);
  ASSERT_TRUE(static_cast<bool>(set_drawing_anchor(one, 0, 2, to_two)));
  pugi::xml_document doc;
  ParseDrawing(one, doc);
  pugi::xml_node anchor = doc.document_element().first_child();
  EXPECT_STREQ(anchor.name(), "xdr:twoCellAnchor");
  EXPECT_FALSE(anchor.attribute("editAs"));
  ExpectPlaced(anchor, AnchorKind::kTwoCell, ExpectedBox(one, to_two, 381000, 762000, 0), 381000, 762000);
  EXPECT_EQ(local_name(child_local(anchor, "to").next_sibling()), "pic");

  const DrawingAnchor back = Placement(AnchorKind::kOneCell, EditAs::kTwoCell, 0, 0);
  ASSERT_TRUE(static_cast<bool>(set_drawing_anchor(one, 0, 2, back)));
  pugi::xml_document doc2;
  ParseDrawing(one, doc2);
  anchor = doc2.document_element().first_child();
  EXPECT_STREQ(anchor.name(), "xdr:oneCellAnchor");
  ExpectPlaced(anchor, AnchorKind::kOneCell, ExpectedBox(one, back, 381000, 762000, 0), 381000, 762000);
  EXPECT_EQ(local_name(child_local(anchor, "ext").next_sibling()), "pic");
  EXPECT_EQ(local_name(anchor.last_child()), "clientData");

  Workbook absolute = OnePicture(RichAnchor("absolute", 2, 0));
  const DrawingAnchor pinned = Placement(AnchorKind::kTwoCell, EditAs::kAbsolute, 0, 0);
  ASSERT_TRUE(static_cast<bool>(set_drawing_anchor(absolute, 0, 2, pinned)));
  pugi::xml_document doc3;
  ParseDrawing(absolute, doc3);
  anchor = doc3.document_element().first_child();
  EXPECT_STREQ(anchor.name(), "xdr:twoCellAnchor");
  EXPECT_STREQ(anchor.attribute("editAs").value(), "absolute");
  ExpectPlaced(anchor, AnchorKind::kTwoCell, ExpectedBox(absolute, pinned, 381000, 762000, 0), 381000, 762000);
}

TEST(DrawingAnchorUpdate, AbsoluteAnchorWithoutPosOrExtGetsThem) {
  for (const std::string& kept : {std::string(), std::string("<xdr:pos x=\"5000\" y=\"6000\"/>"),
                                  std::string("<xdr:ext cx=\"381000\" cy=\"762000\"/>")}) {
    SCOPED_TRACE(kept);
    Workbook wb = OnePicture("<xdr:absoluteAnchor>" + kept + RichPic(2, "") + "</xdr:absoluteAnchor>");
    DrawingAnchor a;
    a.anchor_kind = AnchorKind::kAbsolute;
    a.row_off = 8000;
    a.col_off = 7000;
    a.width_emu = 381000;
    a.height_emu = 762000;
    ASSERT_TRUE(static_cast<bool>(set_drawing_anchor(wb, 0, 2, a)));
    pugi::xml_document doc;
    ParseDrawing(wb, doc);
    const pugi::xml_node anchor = doc.document_element().first_child();
    const pugi::xml_node pos = anchor.first_child();
    ASSERT_STREQ(pos.name(), "xdr:pos");
    EXPECT_STREQ(pos.attribute("x").value(), "7000");
    EXPECT_STREQ(pos.attribute("y").value(), "8000");
    const pugi::xml_node ext = pos.next_sibling();
    ASSERT_STREQ(ext.name(), "xdr:ext");
    EXPECT_STREQ(ext.attribute("cx").value(), "381000");
    EXPECT_STREQ(ext.attribute("cy").value(), "762000");
    EXPECT_EQ(local_name(ext.next_sibling()), "pic");
    EXPECT_EQ(List(wb)[0].from.col_off, 7000);
    EXPECT_EQ(List(wb)[0].from.row_off, 8000);
  }
}

TEST(DrawingAnchorUpdate, EditAsChangesOnlyWithItsValue) {
  struct Case {
    const char* attr;
    EditAs input;
    const char* expected;  // nullptr: no attribute.
  };
  for (const Case& c : {Case{" editAs=\"twoCell\"", EditAs::kTwoCell, "twoCell"}, Case{"", EditAs::kTwoCell, nullptr},
                        Case{" editAs=\"oneCell\"", EditAs::kTwoCell, nullptr}, Case{"", EditAs::kAbsolute, "absolute"},
                        Case{" editAs=\"oneCell\"", EditAs::kOneCell, "oneCell"}}) {
    SCOPED_TRACE(std::string(c.attr) + " -> " + std::to_string(static_cast<int>(c.input)));
    Workbook wb = OnePicture(RichAnchor("two", 2, 0, c.attr));
    ASSERT_TRUE(static_cast<bool>(set_drawing_anchor(wb, 0, 2, Placement(AnchorKind::kTwoCell, c.input, 0, 0))));
    pugi::xml_document doc;
    ParseDrawing(wb, doc);
    const pugi::xml_attribute attr = doc.document_element().first_child().attribute("editAs");
    if (c.expected == nullptr) {
      EXPECT_FALSE(attr);
    } else {
      EXPECT_STREQ(attr.value(), c.expected);
    }
    EXPECT_EQ(List(wb)[0].edit_as, c.input);
  }
}

TEST(DrawingAnchorUpdate, AlternateContentMovesBothBranches) {
  Workbook wb = OnePicture(Wrapped(RichAnchor("two", 2, 90)));
  const DrawingAnchor a = Placement(AnchorKind::kOneCell, EditAs::kTwoCell, 500000, 0);
  ASSERT_TRUE(static_cast<bool>(set_drawing_anchor(wb, 0, 2, a)));
  pugi::xml_document doc;
  ParseDrawing(wb, doc);
  const std::vector<pugi::xml_node> anchors = drawing_anchors(doc.document_element(), true);
  ASSERT_EQ(anchors.size(), 2U);
  const Box box = ExpectedBox(wb, a, 500000, 762000, 90);
  for (const pugi::xml_node& anchor : anchors) {
    ExpectPlaced(anchor, AnchorKind::kOneCell, box, 500000, 762000);
  }
  EXPECT_EQ(local_name(doc.document_element().first_child()), "AlternateContent");
}

TEST(DrawingAnchorUpdate, RefusesBadPlacements) {
  Workbook wb = ThreePlacements();
  const Bytes before = Part(wb, kDrawingPath)->bytes;
  const DrawingAnchor ok = Placement(AnchorKind::kTwoCell, EditAs::kTwoCell, 0, 0);
  DrawingAnchor absolute = ok;
  absolute.anchor_kind = AnchorKind::kAbsolute;
  EXPECT_EQ(Code(set_drawing_anchor(wb, 0, 2, absolute)), FormulonErrorCode::kInvalidArgument);
  DrawingAnchor negative = ok;
  negative.col_off = -1;
  EXPECT_EQ(Code(set_drawing_anchor(wb, 0, 2, negative)), FormulonErrorCode::kInvalidArgument);
  DrawingAnchor huge = ok;
  huge.height_emu = std::int64_t{1} << 31;
  EXPECT_EQ(Code(set_drawing_anchor(wb, 0, 2, huge)), FormulonErrorCode::kInvalidArgument);
  DrawingAnchor off_sheet = ok;
  off_sheet.col = Sheet::kMaxCols;
  EXPECT_EQ(Code(set_drawing_anchor(wb, 0, 2, off_sheet)), FormulonErrorCode::kInvalidArgument);
  DrawingAnchor past_end = ok;
  past_end.row = Sheet::kMaxRows - 1;
  EXPECT_EQ(Code(set_drawing_anchor(wb, 0, 2, past_end)), FormulonErrorCode::kInvalidArgument);
  EXPECT_EQ(Code(set_drawing_anchor(wb, 0, 9, ok)), FormulonErrorCode::kNotFound);
  EXPECT_EQ(Code(set_drawing_anchor(wb, 5, 2, ok)), FormulonErrorCode::kSheetIndexOutOfRange);
  EXPECT_EQ(Part(wb, kDrawingPath)->bytes, before);

  // Only pictures and charts move: the diagram frame with id 2 is refused.
  const std::string chart =
      std::string(kWsDrOpen) + "<xdr:twoCellAnchor>" + Marker("from", 0, 0, 0, 0) + Marker("to", 6, 0, 14, 0) +
      "<xdr:graphicFrame macro=\"\"><xdr:nvGraphicFramePr><xdr:cNvPr id=\"2\" name=\"Diagram 1\"/>"
      "<xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm/><a:graphic><a:graphicData "
      "uri=\"http://schemas.openxmlformats.org/drawingml/2006/diagram\"/></a:graphic></xdr:graphicFrame>"
      "<xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>";
  Workbook charted = WithDrawing(chart, std::string(kRelsOpen) + "</Relationships>", {});
  EXPECT_EQ(Code(set_drawing_anchor(charted, 0, 2, ok)), FormulonErrorCode::kInvalidArgument);
  EXPECT_EQ(Code(set_drawing_z_order(charted, 0, 2, 0)), FormulonErrorCode::kInvalidArgument);

  Workbook xlsb = Workbook::create();
  const Bytes drawing = ToBytes(std::string(kWsDrOpen) + RichAnchor("two", 2, 0) + "</xdr:wsDr>");
  ASSERT_TRUE(static_cast<bool>(xlsb.add_passthrough_part(PassthroughPart(kDrawingPath, kCtDrawing, drawing))));
  xlsb.sheet(0).set_unknown_relationships({UnknownRelationship{"rId1", kRelDrawing, kDrawingPath, false}});
  EXPECT_EQ(Code(set_drawing_anchor(xlsb, 0, 2, ok)), FormulonErrorCode::kIoDrawingUnparseable);
  EXPECT_EQ(Code(set_drawing_z_order(xlsb, 0, 2, 0)), FormulonErrorCode::kIoDrawingUnparseable);
  EXPECT_EQ(Part(xlsb, kDrawingPath)->bytes, drawing);
}

// Pairwise rows (coverwise, strength 2, seed 1) over input kind x current kind
// x edit_as x rotation x AlternateContent x size; see the T-01 model.
struct PairRow {
  AnchorKind input;
  const char* current;
  EditAs edit_as;
  int deg;
  bool wrapped;
  bool sized;
};

TEST(DrawingAnchorUpdate, PairwiseCombinations) {
  constexpr AnchorKind kOne = AnchorKind::kOneCell;
  constexpr AnchorKind kTwo = AnchorKind::kTwoCell;
  const PairRow rows[] = {
      {kOne, "absolute", EditAs::kTwoCell, 90, false, true},  {kTwo, "two", EditAs::kAbsolute, 180, true, true},
      {kTwo, "one", EditAs::kOneCell, 90, false, false},      {kOne, "two", EditAs::kOneCell, 180, true, false},
      {kTwo, "absolute", EditAs::kTwoCell, 0, true, false},   {kOne, "one", EditAs::kAbsolute, 0, false, true},
      {kOne, "absolute", EditAs::kAbsolute, 90, true, false}, {kTwo, "two", EditAs::kTwoCell, 0, false, false},
      {kTwo, "one", EditAs::kTwoCell, 180, false, true},      {kTwo, "one", EditAs::kOneCell, 0, true, true},
      {kTwo, "absolute", EditAs::kOneCell, 0, false, true},   {kTwo, "absolute", EditAs::kOneCell, 180, false, false},
      {kOne, "two", EditAs::kTwoCell, 90, true, false},
  };
  for (const PairRow& row : rows) {
    SCOPED_TRACE(std::string(row.current) + " -> " + (row.input == kOne ? "one" : "two") + " editAs " +
                 std::to_string(static_cast<int>(row.edit_as)) + " rot " + std::to_string(row.deg) +
                 (row.wrapped ? " wrapped" : "") + (row.sized ? " sized" : ""));
    const std::string anchor = RichAnchor(row.current, 2, row.deg);
    Workbook wb = OnePicture(row.wrapped ? Wrapped(anchor) : anchor);
    pugi::xml_document before;
    ParseDrawing(wb, before);
    const std::int64_t cx = row.sized ? 500000 : 381000;
    const std::int64_t cy = row.sized ? 250001 : 762000;
    const DrawingAnchor a = Placement(row.input, row.edit_as, row.sized ? cx : 0, row.sized ? cy : 0);
    ASSERT_TRUE(static_cast<bool>(set_drawing_anchor(wb, 0, 2, a)));

    const std::vector<DrawingObject> objects = List(wb);
    ASSERT_EQ(objects.size(), 1U);
    EXPECT_EQ(objects[0].object_id, 2U);
    EXPECT_EQ(objects[0].name, "PicA");
    EXPECT_EQ(objects[0].edit_as, row.input == kTwo ? row.edit_as : EditAs::kOneCell);
    EXPECT_EQ(objects[0].media_path, "xl/media/image1.png");
    pugi::xml_document doc;
    ParseDrawing(wb, doc);
    const std::vector<pugi::xml_node> anchors = drawing_anchors(doc.document_element(), true);
    ASSERT_EQ(anchors.size(), row.wrapped ? 2U : 1U);
    const Box box = ExpectedBox(wb, a, cx, cy, row.deg);
    for (const pugi::xml_node& node : anchors) {
      ExpectPlaced(node, row.input, box, cx, cy);
      const pugi::xml_node xfrm = PicXfrm(node);
      EXPECT_EQ(xfrm.attribute("rot").as_llong(), std::int64_t{row.deg} * 60000);
      EXPECT_STREQ(xfrm.attribute("flipH").value(), "1");
      const bool attr_expected = row.input == kTwo && row.edit_as != EditAs::kTwoCell;
      EXPECT_EQ(static_cast<bool>(node.attribute("editAs")), attr_expected);
    }
    // Everything below the anchor element is the picture as it was.
    const pugi::xml_node old_pic = anchor_content(drawing_anchors(before.document_element(), false)[0]);
    EXPECT_NE(Skeleton(anchors[0]).find(Raw(child_local(old_pic, "nvPicPr"))), std::string::npos);
    EXPECT_NE(Raw(anchor_content(anchors[0])).find(Raw(child_local(old_pic, "blipFill"))), std::string::npos);
  }
}

TEST(DrawingPictureTransform, ReadsAndWritesRotationAndFlipsInExcelOrder) {
  Workbook wb = OnePicture(RichAnchor("two", 2, 30));
  auto read = get_picture_transform(wb, 0, 2);
  ASSERT_TRUE(static_cast<bool>(read));
  ASSERT_TRUE(read.value().has_value());
  EXPECT_EQ(read.value()->rotation, 30 * 60000);
  EXPECT_TRUE(read.value()->flip_h);
  EXPECT_FALSE(read.value()->flip_v);
  auto unknown = get_picture_transform(wb, 0, 99);
  ASSERT_TRUE(static_cast<bool>(unknown));
  EXPECT_FALSE(unknown.value().has_value());

  PictureTransformPatch patch;
  patch.rotation = -5400000;
  patch.flip_h = false;
  patch.flip_v = true;
  ASSERT_TRUE(static_cast<bool>(update_picture(wb, 0, 2, nullptr, &patch)));
  pugi::xml_document doc;
  ParseDrawing(wb, doc);
  const pugi::xml_node xfrm = PicXfrm(drawing_anchors(doc.document_element(), false)[0]);
  EXPECT_STREQ(xfrm.first_attribute().name(), "rot");
  EXPECT_STREQ(xfrm.attribute("rot").value(), "-5400000");
  EXPECT_FALSE(xfrm.attribute("flipH"));
  EXPECT_STREQ(xfrm.attribute("flipV").value(), "1");
  EXPECT_TRUE(child_local(xfrm, "off"));
  EXPECT_TRUE(child_local(xfrm, "ext"));

  // Rotation 0 removes `rot`; the stored state patched to itself writes nothing.
  PictureTransformPatch zero;
  zero.rotation = 0;
  ASSERT_TRUE(static_cast<bool>(update_picture(wb, 0, 2, nullptr, &zero)));
  const Bytes after_zero = Part(wb, kDrawingPath)->bytes;
  ASSERT_TRUE(static_cast<bool>(update_picture(wb, 0, 2, nullptr, &zero)));
  EXPECT_EQ(Part(wb, kDrawingPath)->bytes, after_zero);
  pugi::xml_document reread;
  ParseDrawing(wb, reread);
  EXPECT_FALSE(PicXfrm(drawing_anchors(reread.document_element(), false)[0]).attribute("rot"));
}

// Picture 2, shape 3 and picture 4 wrapped in mc:AlternateContent.
Workbook ZOrderFixture() {
  const std::string shape = "<xdr:oneCellAnchor>" + Marker("from", 8, 0, 1, 0) +
                            "<xdr:ext cx=\"914400\" cy=\"457200\"/><xdr:sp macro=\"\" textlink=\"\"><xdr:nvSpPr>"
                            "<xdr:cNvPr id=\"3\" name=\"Oval 2\"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr/></xdr:sp>"
                            "<xdr:clientData/></xdr:oneCellAnchor>";
  return OnePicture(RichAnchor("two", 2, 0) + shape + Wrapped(RichAnchor("one", 4, 0)));
}

TEST(DrawingPictureTransform, RefusalsLeaveTheDrawingAsItWas) {
  Workbook wb = ZOrderFixture();
  const Bytes before = Part(wb, kDrawingPath)->bytes;
  PictureTransformPatch patch;
  patch.rotation = 90 * 60000;
  auto shape = update_picture(wb, 0, 3, nullptr, &patch);
  ASSERT_FALSE(static_cast<bool>(shape));
  EXPECT_EQ(shape.error().code, FormulonErrorCode::kInvalidArgument);
  auto missing = update_picture(wb, 0, 99, nullptr, &patch);
  ASSERT_FALSE(static_cast<bool>(missing));
  EXPECT_EQ(missing.error().code, FormulonErrorCode::kNotFound);
  auto none = get_picture_transform(wb, 0, 3);
  ASSERT_TRUE(static_cast<bool>(none));
  EXPECT_FALSE(none.value().has_value());

  // A refused common half undoes the transform that was applied before it.
  DrawingCommonPatch common;
  common.name = "";
  auto refused = update_picture(wb, 0, 2, &common, &patch);
  ASSERT_FALSE(static_cast<bool>(refused));
  EXPECT_EQ(Part(wb, kDrawingPath)->bytes, before);
}

std::vector<std::uint32_t> Ids(const Workbook& wb) {
  std::vector<std::uint32_t> ids;
  for (const DrawingObject& obj : List(wb)) {
    ids.push_back(obj.object_id);
  }
  return ids;
}

TEST(DrawingZOrder, MovesTopLevelElements) {
  using Ids3 = std::vector<std::uint32_t>;
  struct Case {
    std::uint32_t id;
    std::uint32_t index;
    Ids3 expected;
  };
  for (const Case& c : {Case{4, 0, Ids3{4, 2, 3}}, Case{2, 2, Ids3{3, 4, 2}}, Case{2, 1, Ids3{3, 2, 4}},
                        Case{4, 1, Ids3{2, 4, 3}}, Case{3, 0, Ids3{3, 2, 4}}, Case{3, 2, Ids3{2, 4, 3}}}) {
    SCOPED_TRACE(std::to_string(c.id) + " -> " + std::to_string(c.index));
    Workbook wb = ZOrderFixture();
    ASSERT_TRUE(static_cast<bool>(set_drawing_z_order(wb, 0, c.id, c.index)));
    EXPECT_EQ(Ids(wb), c.expected);
    pugi::xml_document doc;
    ParseDrawing(wb, doc);
    std::size_t tops = 0;
    for (pugi::xml_node top = doc.document_element().first_child(); top; top = top.next_sibling()) {
      ++tops;
    }
    EXPECT_EQ(tops, 3U);
    // The wrapper travels whole, so its fallback stays with it.
    EXPECT_EQ(drawing_anchors(doc.document_element(), true).size(), 4U);
  }
}

TEST(DrawingZOrder, UnchangedOrderWritesNothing) {
  Workbook wb = ZOrderFixture();
  const std::vector<Bytes> before = AllBytes(wb);
  ASSERT_TRUE(static_cast<bool>(set_drawing_z_order(wb, 0, 2, 0)));
  ASSERT_TRUE(static_cast<bool>(set_drawing_z_order(wb, 0, 4, 2)));
  EXPECT_EQ(AllBytes(wb), before);
}

TEST(DrawingZOrder, RefusesOutOfRange) {
  Workbook wb = ZOrderFixture();
  const std::vector<Bytes> before = AllBytes(wb);
  EXPECT_EQ(Code(set_drawing_z_order(wb, 0, 2, 3)), FormulonErrorCode::kIndexOutOfRange);
  EXPECT_EQ(Code(set_drawing_z_order(wb, 0, 3, 3)), FormulonErrorCode::kIndexOutOfRange);
  EXPECT_EQ(Code(set_drawing_z_order(wb, 0, 7, 0)), FormulonErrorCode::kNotFound);
  EXPECT_EQ(Code(set_drawing_z_order(wb, 2, 2, 0)), FormulonErrorCode::kSheetIndexOutOfRange);
  Workbook empty = Workbook::create();
  EXPECT_EQ(Code(set_drawing_z_order(empty, 0, 2, 0)), FormulonErrorCode::kNotFound);
  EXPECT_EQ(AllBytes(wb), before);
}

TEST(DrawingZOrder, MovesAChart) {
  Workbook wb = ChartAndPicture();
  ASSERT_TRUE(static_cast<bool>(set_drawing_z_order(wb, 0, 2, 1)));
  EXPECT_EQ(Ids(wb), (std::vector<std::uint32_t>{3, 2}));
  auto refs = list_chart_parts(wb, 0);
  ASSERT_TRUE(static_cast<bool>(refs));
  ASSERT_EQ(refs.value().size(), 1U);
  EXPECT_EQ(refs.value()[0].part_path, "xl/charts/chart1.xml");
}

// A picture stored with an absolute anchor moves and resizes with its kind kept; nothing else becomes absolute.
TEST(DrawingAnchorUpdate, AnAbsoluteAnchorKeepsItsKind) {
  const std::string drawing = std::string(kWsDrOpen) + "<xdr:oneCellAnchor>" + Marker("from", 1, 0, 4, 0) +
                              "<xdr:ext cx=\"381000\" cy=\"762000\"/>" + Pic(2, "rId1") +
                              "</xdr:oneCellAnchor><xdr:absoluteAnchor><xdr:pos x=\"5000\" y=\"6000\"/>"
                              "<xdr:ext cx=\"381000\" cy=\"762000\"/>" +
                              Pic(3, "rId1") + "</xdr:absoluteAnchor></xdr:wsDr>";
  const std::string rels = std::string(kRelsOpen) + Rel("rId1", kImageRel, "../media/image1.png") + "</Relationships>";
  Workbook wb = WithDrawing(drawing, rels, {"xl/media/image1.png"});

  DrawingAnchor moved = Placement(AnchorKind::kAbsolute, EditAs::kTwoCell, 400000, 500000);
  moved.row = 0;
  moved.col = 0;
  moved.row_off = 9000;
  moved.col_off = 7000;
  ASSERT_TRUE(static_cast<bool>(set_drawing_anchor(wb, 0, 3, moved)));
  DrawingObject pic = List(wb)[1];
  EXPECT_EQ(pic.anchor_kind, AnchorKind::kAbsolute);
  EXPECT_EQ(pic.from.col_off, 7000);
  EXPECT_EQ(pic.from.row_off, 9000);
  EXPECT_EQ(pic.cx, 400000);
  EXPECT_EQ(pic.cy, 500000);
  const std::string text(Part(wb, kDrawingPath)->bytes.begin(), Part(wb, kDrawingPath)->bytes.end());
  EXPECT_NE(text.find("<xdr:absoluteAnchor><xdr:pos x=\"7000\" y=\"9000\"/><xdr:ext cx=\"400000\" cy=\"500000\"/>"),
            std::string::npos)
      << text;

  // A patch merges into the absolute anchor whether or not it restates the kind.
  DrawingCommonPatch right;
  right.anchor.from_col_off = 1000;
  ASSERT_TRUE(static_cast<bool>(update_drawing(wb, 0, 3, right)));
  DrawingCommonPatch taller;
  taller.anchor.kind = AnchorKind::kAbsolute;
  taller.anchor.height_emu = 600000;
  ASSERT_TRUE(static_cast<bool>(update_drawing(wb, 0, 3, taller)));
  pic = List(wb)[1];
  EXPECT_EQ(pic.anchor_kind, AnchorKind::kAbsolute);
  EXPECT_EQ(pic.from.col_off, 1000);
  EXPECT_EQ(pic.from.row_off, 9000);
  EXPECT_EQ(pic.cy, 600000);
  const auto check_saved = [](const Workbook& again) {
    const DrawingObject read = List(again)[1];
    EXPECT_EQ(read.anchor_kind, AnchorKind::kAbsolute);
    EXPECT_EQ(read.from.col_off, 1000);
    EXPECT_EQ(read.cy, 600000);
  };
  check_saved(RoundTrip(wb));
  auto xlsb = io::xlsb::write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(xlsb));
  auto read_back = io::xlsb::read_xlsb(io::ByteSpan{xlsb.value().data(), xlsb.value().size()});
  ASSERT_TRUE(static_cast<bool>(read_back));
  check_saved(read_back.value().workbook);

  // Cells on an absolute anchor, or an absolute kind on any other anchor, are refused and change nothing.
  const Bytes before = Part(wb, kDrawingPath)->bytes;
  DrawingCommonPatch cells;
  cells.anchor.from_row = 2;
  EXPECT_EQ(Code(update_drawing(wb, 0, 3, cells)), FormulonErrorCode::kInvalidArgument);
  DrawingAnchor with_cells = moved;
  with_cells.col = 1;
  EXPECT_EQ(Code(set_drawing_anchor(wb, 0, 3, with_cells)), FormulonErrorCode::kInvalidArgument);
  DrawingCommonPatch made_absolute;
  made_absolute.anchor.kind = AnchorKind::kAbsolute;
  EXPECT_EQ(Code(update_drawing(wb, 0, 2, made_absolute)), FormulonErrorCode::kInvalidArgument);
  EXPECT_EQ(Code(set_drawing_anchor(wb, 0, 2, moved)), FormulonErrorCode::kInvalidArgument);
  EXPECT_EQ(Part(wb, kDrawingPath)->bytes, before);

  // Converting it to a cell anchor still works.
  DrawingCommonPatch to_cell;
  to_cell.anchor.kind = AnchorKind::kOneCell;
  ASSERT_TRUE(static_cast<bool>(update_drawing(wb, 0, 3, to_cell)));
  EXPECT_EQ(List(wb)[1].anchor_kind, AnchorKind::kOneCell);
}

// A transform flip attribute is an xsd:boolean: the four literals, anything else is the default (false).

// An absolute offset past the first cell stays the whole offset from A1 in `xdr:pos`, matching its `a:off`.
TEST(DrawingAnchorUpdate, AnAbsoluteOffsetPastTheFirstCellIsWrittenWhole) {
  const std::string drawing = std::string(kWsDrOpen) +
                              "<xdr:absoluteAnchor><xdr:pos x=\"5000\" y=\"6000\"/>"
                              "<xdr:ext cx=\"381000\" cy=\"762000\"/>" +
                              Pic(3, "rId1") + "</xdr:absoluteAnchor></xdr:wsDr>";
  const std::string rels = std::string(kRelsOpen) + Rel("rId1", kImageRel, "../media/image1.png") + "</Relationships>";
  Workbook wb = WithDrawing(drawing, rels, {"xl/media/image1.png"});

  DrawingCommonPatch down;
  down.anchor.from_row_off = 5000000;
  down.anchor.from_col_off = 3000000;
  ASSERT_TRUE(static_cast<bool>(update_drawing(wb, 0, 3, down)));
  const DrawingObject pic = List(wb)[0];
  EXPECT_EQ(pic.anchor_kind, AnchorKind::kAbsolute);
  EXPECT_EQ(pic.from.row_off, 5000000);
  EXPECT_EQ(pic.from.col_off, 3000000);
  const std::string text(Part(wb, kDrawingPath)->bytes.begin(), Part(wb, kDrawingPath)->bytes.end());
  EXPECT_NE(text.find("<xdr:pos x=\"3000000\" y=\"5000000\"/>"), std::string::npos) << text;
  EXPECT_NE(text.find("<a:off x=\"3000000\" y=\"5000000\"/>"), std::string::npos) << text;
}
TEST(DrawingEdit, XfrmFlipReadsXsdBooleanSpellings) {
  const std::pair<const char*, bool> kCases[] = {{"1", true},     {"true", true}, {"0", false}, {"false", false},
                                                 {"TRUE", false}, {"yes", false}, {"", false}};
  for (const auto& [text, want] : kCases) {
    pugi::xml_document doc;
    ASSERT_TRUE(doc.load_string((std::string("<a:xfrm flipH=\"") + text + "\" flipV=\"" + text + "\"/>").c_str()));
    const drawing_edit::XfrmTransform t = drawing_edit::read_xfrm_transform(doc.first_child());
    EXPECT_EQ(t.flip_h, want) << text;
    EXPECT_EQ(t.flip_v, want) << text;
  }
}

}  // namespace
}  // namespace formulon
