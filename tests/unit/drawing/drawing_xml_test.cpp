#include "drawing/drawing_xml.h"

#include <cstdint>
#include <string>
#include <vector>

#include "drawing/drawing_edit.h"
#include "gtest/gtest.h"
#include "io/ooxml_reader.h"
#include "io/ooxml_writer.h"
#include "passthrough_part.h"
#include "sheet.h"
#include "workbook.h"

namespace formulon {
namespace {

using Bytes = std::vector<std::uint8_t>;

Bytes ToBytes(const std::string& s) {
  return Bytes(s.begin(), s.end());
}

// A picture (move but don't size), a one-cell shape, an absolute chart, a
// group, a connector and a chartex frame wrapped in mc:AlternateContent.
constexpr const char* kDrawing =
    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n"
    "<xdr:wsDr xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\" "
    "xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\">"
    "<xdr:twoCellAnchor editAs=\"oneCell\">"
    "<xdr:from><xdr:col>1</xdr:col><xdr:colOff>38100</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>50800</xdr:rowOff>"
    "</xdr:from>"
    "<xdr:to><xdr:col>1</xdr:col><xdr:colOff>419100</xdr:colOff><xdr:row>7</xdr:row><xdr:rowOff>127000</xdr:rowOff>"
    "</xdr:to>"
    "<xdr:pic><xdr:nvPicPr><xdr:cNvPr id=\"2\" name=\"Picture 1\" descr=\"Logo &amp; mark\"/>"
    "<xdr:cNvPicPr><a:picLocks noChangeAspect=\"1\"/></xdr:cNvPicPr></xdr:nvPicPr>"
    "<xdr:blipFill><a:blip xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" "
    "r:embed=\"rId2\"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>"
    "<xdr:spPr><a:xfrm><a:off x=\"647700\" y=\"965200\"/><a:ext cx=\"381000\" cy=\"762000\"/></a:xfrm>"
    "<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/></xdr:twoCellAnchor>"
    "<xdr:oneCellAnchor><xdr:from><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row>"
    "<xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx=\"914400\" cy=\"457200\"/>"
    "<xdr:sp macro=\"\" textlink=\"\"><xdr:nvSpPr><xdr:cNvPr id=\"3\" name=\"Rectangle 2\"/><xdr:cNvSpPr/></xdr:nvSpPr>"
    "<xdr:spPr><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></xdr:spPr></xdr:sp><xdr:clientData/>"
    "</xdr:oneCellAnchor>"
    "<xdr:absoluteAnchor><xdr:pos x=\"100\" y=\"200\"/><xdr:ext cx=\"4572000\" cy=\"2743200\"/>"
    "<xdr:graphicFrame macro=\"\"><xdr:nvGraphicFramePr><xdr:cNvPr id=\"4\" name=\"Chart 3\"/>"
    "<xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" cy=\"0\"/>"
    "</xdr:xfrm><a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/chart\">"
    "<c:chart xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\" "
    "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" r:id=\"rId1\"/>"
    "</a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:absoluteAnchor>"
    "<xdr:twoCellAnchor><xdr:from><xdr:col>5</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row>"
    "<xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>6</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>3</xdr:row>"
    "<xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id=\"7\" name=\"Group 6\"/>"
    "<xdr:cNvGrpSpPr/></xdr:nvGrpSpPr><xdr:grpSpPr><a:xfrm><a:off x=\"1\" y=\"2\"/><a:ext cx=\"600\" cy=\"700\"/>"
    "<a:chOff x=\"0\" y=\"0\"/><a:chExt cx=\"600\" cy=\"700\"/></a:xfrm></xdr:grpSpPr></xdr:grpSp><xdr:clientData/>"
    "</xdr:twoCellAnchor>"
    "<xdr:twoCellAnchor editAs=\"absolute\"><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff>"
    "<xdr:row>9</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>2</xdr:col><xdr:colOff>0</xdr:colOff>"
    "<xdr:row>9</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:cxnSp macro=\"\"><xdr:nvCxnSpPr>"
    "<xdr:cNvPr id=\"8\" name=\"Straight Connector 7\"/><xdr:cNvCxnSpPr/></xdr:nvCxnSpPr><xdr:spPr/></xdr:cxnSp>"
    "<xdr:clientData/></xdr:twoCellAnchor>"
    "<mc:AlternateContent xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\">"
    "<mc:Choice xmlns:cx1=\"http://schemas.microsoft.com/office/drawing/2015/9/8/chartex\" Requires=\"cx1\">"
    "<xdr:twoCellAnchor><xdr:from><xdr:col>8</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>2</xdr:row>"
    "<xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>12</xdr:col><xdr:colOff>0</xdr:colOff>"
    "<xdr:row>12</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:graphicFrame macro=\"\"><xdr:nvGraphicFramePr>"
    "<xdr:cNvPr id=\"9\" name=\"Chart 8\"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm/>"
    "<a:graphic><a:graphicData uri=\"http://schemas.microsoft.com/office/drawing/2014/chartex\"/></a:graphic>"
    "</xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor></mc:Choice>"
    "<mc:Fallback><xdr:twoCellAnchor><xdr:from><xdr:col>8</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>2</xdr:row>"
    "<xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>12</xdr:col><xdr:colOff>0</xdr:colOff>"
    "<xdr:row>12</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:sp macro=\"\" textlink=\"\"><xdr:nvSpPr>"
    "<xdr:cNvPr id=\"0\" name=\"\"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr/></xdr:sp><xdr:clientData/>"
    "</xdr:twoCellAnchor></mc:Fallback></mc:AlternateContent>"
    "</xdr:wsDr>";

constexpr const char* kRels =
    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n"
    "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
    "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart\" "
    "Target=\"../charts/chart1.xml\"/>"
    "<Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/image\" "
    "Target=\"../media/image1.png\"/>"
    "<Relationship Id=\"rId3\" "
    "Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink\" "
    "Target=\"https://example.com/a\" TargetMode=\"External\"/>"
    "</Relationships>";

std::vector<DrawingObject> ReadObjects(const std::string& xml, const std::vector<io::ooxml::DrawingRel>& rels) {
  pugi::xml_document doc;
  EXPECT_TRUE(static_cast<bool>(parse_drawing_part(ToBytes(xml), doc)));
  return read_drawing_objects(doc, rels);
}

void ExpectSameDrawingObject(const DrawingObject& actual, const DrawingObject& expected) {
  EXPECT_EQ(actual.object_id, expected.object_id);
  EXPECT_EQ(actual.kind, expected.kind);
  EXPECT_EQ(actual.anchor_kind, expected.anchor_kind);
  EXPECT_EQ(actual.edit_as, expected.edit_as);
  EXPECT_EQ(actual.from.row, expected.from.row);
  EXPECT_EQ(actual.from.col, expected.from.col);
  EXPECT_EQ(actual.from.row_off, expected.from.row_off);
  EXPECT_EQ(actual.from.col_off, expected.from.col_off);
  EXPECT_EQ(actual.to.row, expected.to.row);
  EXPECT_EQ(actual.to.col, expected.to.col);
  EXPECT_EQ(actual.to.row_off, expected.to.row_off);
  EXPECT_EQ(actual.to.col_off, expected.to.col_off);
  EXPECT_EQ(actual.cx, expected.cx);
  EXPECT_EQ(actual.cy, expected.cy);
  EXPECT_EQ(actual.name, expected.name);
  EXPECT_EQ(actual.descr, expected.descr);
  EXPECT_EQ(actual.image_rel_id, expected.image_rel_id);
  EXPECT_EQ(actual.media_path, expected.media_path);
  EXPECT_EQ(actual.image_format, expected.image_format);
}

TEST(DrawingXml, ReadsEveryObjectKindAndAnchor) {
  auto rels = io::ooxml::parse_part_rels(ToBytes(kRels), "xl/drawings");
  ASSERT_TRUE(static_cast<bool>(rels));
  const std::vector<DrawingObject> objects = ReadObjects(kDrawing, rels.value());
  ASSERT_EQ(objects.size(), 6U);

  const DrawingObject& pic = objects[0];
  EXPECT_EQ(pic.kind, DrawingObjectKind::kPicture);
  EXPECT_EQ(pic.anchor_kind, AnchorKind::kTwoCell);
  EXPECT_EQ(pic.edit_as, EditAs::kOneCell);
  EXPECT_EQ(pic.object_id, 2U);
  EXPECT_EQ(pic.name, "Picture 1");
  EXPECT_EQ(pic.descr, "Logo & mark");
  EXPECT_EQ(pic.from.col, 1U);
  EXPECT_EQ(pic.from.col_off, 38100);
  EXPECT_EQ(pic.from.row, 4U);
  EXPECT_EQ(pic.from.row_off, 50800);
  EXPECT_EQ(pic.to.col_off, 419100);
  EXPECT_EQ(pic.to.row, 7U);
  EXPECT_EQ(pic.to.row_off, 127000);
  EXPECT_EQ(pic.cx, 381000);
  EXPECT_EQ(pic.cy, 762000);
  EXPECT_EQ(pic.image_rel_id, "rId2");
  EXPECT_EQ(pic.media_path, "xl/media/image1.png");

  const DrawingObject& shape = objects[1];
  EXPECT_EQ(shape.kind, DrawingObjectKind::kShape);
  EXPECT_EQ(shape.anchor_kind, AnchorKind::kOneCell);
  EXPECT_EQ(shape.edit_as, EditAs::kOneCell);
  EXPECT_EQ(shape.from.col, 3U);
  EXPECT_EQ(shape.cx, 914400);
  EXPECT_EQ(shape.cy, 457200);
  EXPECT_TRUE(shape.media_path.empty());

  const DrawingObject& chart = objects[2];
  EXPECT_EQ(chart.kind, DrawingObjectKind::kChart);
  EXPECT_EQ(chart.anchor_kind, AnchorKind::kAbsolute);
  EXPECT_EQ(chart.edit_as, EditAs::kAbsolute);
  EXPECT_EQ(chart.from.col_off, 100);
  EXPECT_EQ(chart.from.row_off, 200);
  EXPECT_EQ(chart.cx, 4572000);
  EXPECT_EQ(chart.name, "Chart 3");

  EXPECT_EQ(objects[3].kind, DrawingObjectKind::kGroup);
  EXPECT_EQ(objects[3].edit_as, EditAs::kTwoCell);
  EXPECT_EQ(objects[3].object_id, 7U);
  EXPECT_EQ(objects[3].cx, 600);
  EXPECT_EQ(objects[3].cy, 700);

  EXPECT_EQ(objects[4].kind, DrawingObjectKind::kConnector);
  EXPECT_EQ(objects[4].edit_as, EditAs::kAbsolute);

  // The chartex frame is reported once, from its mc:Choice branch.
  EXPECT_EQ(objects[5].kind, DrawingObjectKind::kChart);
  EXPECT_EQ(objects[5].object_id, 9U);
  EXPECT_EQ(objects[5].to.row, 12U);
}

TEST(DrawingXml, DescendantLookupKeepsDepthFirstFirstMatchOrder) {
  const std::string drawing =
      "<xdr:wsDr xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\" "
      "xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"><xdr:twoCellAnchor>"
      "<xdr:pic><xdr:nvPicPr><xdr:cNvPr id=\"2\" name=\"first\"/></xdr:nvPicPr>"
      "<x:first><a:blip xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" "
      "r:embed=\"rId2\"/></x:first><x:second><a:blip "
      "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" r:embed=\"rId1\"/>"
      "</x:second></xdr:pic></xdr:twoCellAnchor></xdr:wsDr>";
  const auto rels = io::ooxml::parse_part_rels(ToBytes(kRels), "xl/drawings");
  ASSERT_TRUE(static_cast<bool>(rels));

  const std::vector<DrawingObject> objects = ReadObjects(drawing, rels.value());
  ASSERT_EQ(objects.size(), 1U);
  EXPECT_EQ(objects[0].image_rel_id, "rId2");
  EXPECT_EQ(objects[0].media_path, "xl/media/image1.png");
}

TEST(DrawingXml, BatchObjectReadsMatchSingleReadsAndResolveLastInternalRelationship) {
  std::string drawing = kDrawing;
  const auto extra_picture = [](std::uint32_t id, const std::string& rel_id) {
    return "<xdr:oneCellAnchor><xdr:from/><xdr:ext cx=\"1\" cy=\"2\"/><xdr:pic><xdr:nvPicPr>"
           "<xdr:cNvPr id=\"" +
           std::to_string(id) + "\" name=\"P\"/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed=\"" + rel_id +
           "\"/></xdr:blipFill></xdr:pic><xdr:clientData/></xdr:oneCellAnchor>";
  };
  const std::size_t close = drawing.rfind("</xdr:wsDr>");
  ASSERT_NE(close, std::string::npos);
  drawing.insert(close, extra_picture(10U, "rID2") + extra_picture(11U, "") + extra_picture(12U, "missing"));

  const std::vector<io::ooxml::DrawingRel> rels = {
      {"", "image", "xl/media/empty-id.png", false},
      {"rId2", "image", "xl/media/first.png", false},
      {"rId2", "image", "https://example.com/external.png", true},
      {"RID2", "image", "xl/media/different-case.png", false},
      {"rId2", "image", "xl/media/last-internal.png", false},
      {"rId2", "image", "https://example.com/external-late.png", true},
  };
  pugi::xml_document doc;
  ASSERT_TRUE(static_cast<bool>(parse_drawing_part(ToBytes(drawing), doc)));
  const std::vector<pugi::xml_node> anchors = drawing_anchors(doc.document_element(), false);
  const std::vector<DrawingObject> objects = read_drawing_objects(doc, rels);
  ASSERT_EQ(objects.size(), anchors.size());
  ASSERT_EQ(objects.size(), 9U);
  for (std::size_t i = 0; i < objects.size(); ++i) {
    SCOPED_TRACE(i);
    ExpectSameDrawingObject(objects[i], read_drawing_object(anchors[i], rels));
  }

  EXPECT_EQ(objects[0].image_rel_id, "rId2");
  EXPECT_EQ(objects[0].media_path, "xl/media/last-internal.png");
  EXPECT_EQ(objects[6].image_rel_id, "rID2");
  EXPECT_TRUE(objects[6].media_path.empty());
  EXPECT_TRUE(objects[7].image_rel_id.empty());
  EXPECT_TRUE(objects[7].media_path.empty());
  EXPECT_EQ(objects[8].image_rel_id, "missing");
  EXPECT_TRUE(objects[8].media_path.empty());
}

TEST(DrawingXml, FallbackAnchorsAreIncludedOnlyOnRequest) {
  pugi::xml_document doc;
  ASSERT_TRUE(static_cast<bool>(parse_drawing_part(ToBytes(kDrawing), doc)));
  EXPECT_EQ(drawing_anchors(doc.document_element(), false).size(), 6U);
  EXPECT_EQ(drawing_anchors(doc.document_element(), true).size(), 7U);
}

TEST(DrawingXml, MatchesElementsByLocalName) {
  const std::string xml =
      "<wsDr xmlns=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\" "
      "xmlns:d=\"http://schemas.openxmlformats.org/drawingml/2006/main\"><oneCellAnchor><from><col>2</col>"
      "<colOff>5</colOff><row>3</row><rowOff>6</rowOff></from><ext cx=\"10\" cy=\"20\"/><pic><nvPicPr>"
      "<cNvPr id=\"11\" name=\"P\"/></nvPicPr><blipFill><d:blip xmlns:rel=\"http://schemas.openxmlformats.org/"
      "officeDocument/2006/relationships\" rel:embed=\"rId9\"/></blipFill></pic><clientData/></oneCellAnchor></wsDr>";
  const std::vector<DrawingObject> objects = ReadObjects(xml, {{"rId9", "image", "xl/media/x.gif", false}});
  ASSERT_EQ(objects.size(), 1U);
  EXPECT_EQ(objects[0].kind, DrawingObjectKind::kPicture);
  EXPECT_EQ(objects[0].object_id, 11U);
  EXPECT_EQ(objects[0].from.row, 3U);
  EXPECT_EQ(objects[0].from.col_off, 5);
  EXPECT_EQ(objects[0].image_rel_id, "rId9");
  EXPECT_EQ(objects[0].media_path, "xl/media/x.gif");
}

TEST(DrawingXml, UnparseablePartIsRefused) {
  pugi::xml_document doc;
  auto broken = parse_drawing_part(ToBytes("<xdr:wsDr><xdr:twoCellAnchor>"), doc);
  ASSERT_FALSE(static_cast<bool>(broken));
  EXPECT_EQ(broken.error().code, FormulonErrorCode::kIoDrawingUnparseable);
  auto wrong_root = parse_drawing_part(ToBytes("<c:chartSpace xmlns:c=\"urn:x\"/>"), doc);
  ASSERT_FALSE(static_cast<bool>(wrong_root));
  EXPECT_EQ(wrong_root.error().code, FormulonErrorCode::kIoDrawingUnparseable);
}

TEST(DrawingXml, PictureSizeReadsXfrmBeforeAnchorExt) {
  // A rotated one-cell picture: `xdr:ext` holds the swapped box, `a:xfrm`
  // the picture's own size. A shape keeps reading `xdr:ext`.
  const std::string xml =
      "<xdr:wsDr xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\" "
      "xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"><xdr:oneCellAnchor>"
      "<xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff>"
      "</xdr:from><xdr:ext cx=\"200\" cy=\"100\"/><xdr:pic><xdr:nvPicPr><xdr:cNvPr id=\"2\" name=\"P\"/>"
      "</xdr:nvPicPr><xdr:spPr><a:xfrm rot=\"5400000\"><a:off x=\"50\" y=\"-50\"/><a:ext cx=\"100\" cy=\"200\"/>"
      "</a:xfrm></xdr:spPr></xdr:pic><xdr:clientData/></xdr:oneCellAnchor><xdr:oneCellAnchor><xdr:from>"
      "<xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>"
      "<xdr:ext cx=\"300\" cy=\"400\"/><xdr:sp><xdr:nvSpPr><xdr:cNvPr id=\"3\" name=\"S\"/></xdr:nvSpPr>"
      "<xdr:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"1\" cy=\"2\"/></a:xfrm></xdr:spPr></xdr:sp>"
      "<xdr:clientData/></xdr:oneCellAnchor><xdr:oneCellAnchor><xdr:from><xdr:col>0</xdr:col>"
      "<xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>"
      "<xdr:ext cx=\"500\" cy=\"600\"/><xdr:pic><xdr:nvPicPr><xdr:cNvPr id=\"4\" name=\"Q\"/></xdr:nvPicPr>"
      "<xdr:spPr/></xdr:pic><xdr:clientData/></xdr:oneCellAnchor></xdr:wsDr>";
  const std::vector<DrawingObject> objects = ReadObjects(xml, {});
  ASSERT_EQ(objects.size(), 3U);
  EXPECT_EQ(objects[0].cx, 100);
  EXPECT_EQ(objects[0].cy, 200);
  EXPECT_EQ(objects[1].cx, 300);
  EXPECT_EQ(objects[1].cy, 400);
  // A picture without `a:xfrm/a:ext` falls back to `xdr:ext`.
  EXPECT_EQ(objects[2].cx, 500);
  EXPECT_EQ(objects[2].cy, 600);
}

// Marker text and ids read as Excel reads DrawingML integers: `+N` holds, whitespace and junk read as 0.
TEST(DrawingXml, IntegersTakeTheDrawingGrammar) {
  const std::string xml =
      "<xdr:wsDr xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\" "
      "xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"><xdr:oneCellAnchor>"
      "<xdr:from><xdr:col>+3</xdr:col><xdr:colOff>-304800</xdr:colOff><xdr:row> 2</xdr:row>"
      "<xdr:rowOff>7abc</xdr:rowOff></xdr:from><xdr:ext cx=\"+200\" cy=\"0x10\"/><xdr:sp><xdr:nvSpPr>"
      "<xdr:cNvPr id=\"+5\" name=\"S\"/></xdr:nvSpPr><xdr:spPr/></xdr:sp><xdr:clientData/></xdr:oneCellAnchor>"
      "</xdr:wsDr>";
  const std::vector<DrawingObject> objects = ReadObjects(xml, {});
  ASSERT_EQ(objects.size(), 1U);
  EXPECT_EQ(objects[0].from.col, 3U);
  EXPECT_EQ(objects[0].from.col_off, -304800);
  EXPECT_EQ(objects[0].from.row, 0U);
  EXPECT_EQ(objects[0].from.row_off, 0);
  EXPECT_EQ(objects[0].cx, 200);
  EXPECT_EQ(objects[0].cy, 0);
  EXPECT_EQ(objects[0].object_id, 5U);
}

TEST(DrawingXml, RelativeTargets) {
  EXPECT_EQ(relative_target("xl/drawings", "xl/media/image1.png"), "../media/image1.png");
  EXPECT_EQ(relative_target("xl/drawings", "xl/drawings/drawing2.xml"), "drawing2.xml");
  EXPECT_EQ(relative_target("xl/worksheets", "xl/drawings/drawing1.xml"), "../drawings/drawing1.xml");
}

TEST(DrawingXml, AnchorPointWriteReadRoundTrip) {
  pugi::xml_document doc;
  ASSERT_TRUE(static_cast<bool>(parse_drawing_part(ToBytes(kDrawing), doc)));
  const pugi::xml_node anchor = drawing_anchors(doc.document_element(), false)[0];
  const AnchorPoint written{12U, 3U, 9000000000LL, 4};
  write_anchor_point(child_local(anchor, "to"), written);
  const AnchorPoint read = read_anchor_point(child_local(anchor, "to"));
  EXPECT_EQ(read.row, 12U);
  EXPECT_EQ(read.col, 3U);
  EXPECT_EQ(read.row_off, 9000000000LL);
  EXPECT_EQ(read.col_off, 4);
}

TEST(DrawingXml, WorkbookRoundTripKeepsDrawingBytes) {
  Workbook wb = Workbook::create();
  const Bytes png = {0x89, 'P', 'N', 'G', 0x0D, 0x0A, 0x1A, 0x0A, 0, 0, 0, 13,
                     'I',  'H', 'D', 'R', 0,    0,    0,    40,   0, 0, 0, 80};
  ASSERT_TRUE(static_cast<bool>(wb.add_passthrough_part(PassthroughPart(
      "xl/drawings/drawing1.xml", "application/vnd.openxmlformats-officedocument.drawing+xml", ToBytes(kDrawing)))));
  ASSERT_TRUE(static_cast<bool>(
      wb.add_passthrough_part(PassthroughPart("xl/drawings/_rels/drawing1.xml.rels", "", ToBytes(kRels)))));
  ASSERT_TRUE(static_cast<bool>(wb.add_passthrough_part(PassthroughPart("xl/media/image1.png", "", png))));
  ASSERT_TRUE(static_cast<bool>(wb.add_passthrough_part(
      PassthroughPart("xl/charts/chart1.xml", "application/vnd.openxmlformats-officedocument.drawingml.chart+xml",
                      ToBytes("<c:chartSpace xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\"/>")))));
  wb.set_default_content_types({{"png", "image/png"}});
  wb.sheet(0).set_drawing_rel_target("xl/drawings/drawing1.xml");

  auto bytes = io::write_ooxml(wb);
  ASSERT_TRUE(static_cast<bool>(bytes));
  auto read = io::read_ooxml(io::ByteSpan{bytes.value().data(), bytes.value().size()});
  ASSERT_TRUE(static_cast<bool>(read));
  const Workbook& reloaded = read.value().workbook;
  EXPECT_EQ(reloaded.sheet(0).drawing_rel_target(), "xl/drawings/drawing1.xml");
  for (const char* path : {"xl/drawings/drawing1.xml", "xl/media/image1.png", "xl/charts/chart1.xml"}) {
    const PassthroughPart* before = nullptr;
    const PassthroughPart* after = nullptr;
    for (const PassthroughPart& p : wb.passthrough_parts()) {
      before = p.path == path ? &p : before;
    }
    for (const PassthroughPart& p : reloaded.passthrough_parts()) {
      after = p.path == path ? &p : after;
    }
    ASSERT_NE(after, nullptr) << path;
    EXPECT_EQ(after->bytes, before->bytes) << path;
  }
  auto listed = list_drawing_objects(reloaded, 0);
  ASSERT_TRUE(static_cast<bool>(listed));
  ASSERT_EQ(listed.value().size(), 6U);
  EXPECT_EQ(listed.value()[0].media_path, "xl/media/image1.png");
  EXPECT_EQ(listed.value()[0].image_format, ImageFormat::kPng);
}

constexpr const char* kCtDrawing = "application/vnd.openxmlformats-officedocument.drawing+xml";
constexpr const char* kCtChart = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml";
constexpr const char* kChartRelType = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart";
constexpr const char* kWsDrOpen =
    "<xdr:wsDr xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\" "
    "xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" "
    "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">";
constexpr const char* kMarkers =
    "<xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff>"
    "</xdr:from><xdr:to><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>8</xdr:row><xdr:rowOff>0</xdr:rowOff>"
    "</xdr:to>";

std::string Frame(std::uint32_t id, const std::string& data) {
  return "<xdr:graphicFrame macro=\"\"><xdr:nvGraphicFramePr><xdr:cNvPr id=\"" + std::to_string(id) +
         "\" name=\"F\"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm/><a:graphic>" + data +
         "</a:graphic></xdr:graphicFrame>";
}

std::string ChartData(const std::string& rid_attr) {
  return "<a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/chart\"><c:chart "
         "xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\" " +
         rid_attr + "/></a:graphicData>";
}

std::string Relationship(const char* id, const char* type, const char* target) {
  return std::string("<Relationship Id=\"") + id + "\" Type=\"" + type + "\" Target=\"" + target + "\"/>";
}

std::string RelsOf(const std::string& body) {
  return "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" + body +
         "</Relationships>";
}

void AddPart(Workbook& wb, const std::string& path, const char* content_type, const std::string& bytes) {
  ASSERT_TRUE(static_cast<bool>(wb.add_passthrough_part(PassthroughPart(path, content_type, ToBytes(bytes)))));
}

// Sheet 0: a chart, a chartex frame wrapped in mc:AlternateContent, a chart
// frame without a relationship, a diagram frame and a picture.
Workbook ChartSheetZero() {
  const std::string chartex =
      "<mc:AlternateContent xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\">"
      "<mc:Choice xmlns:cx1=\"http://schemas.microsoft.com/office/drawing/2015/9/8/chartex\" Requires=\"cx1\">"
      "<xdr:twoCellAnchor>" +
      std::string(kMarkers) +
      Frame(3,
            "<a:graphicData uri=\"http://schemas.microsoft.com/office/drawing/2014/chartex\"><cx:chart "
            "xmlns:cx=\"http://schemas.microsoft.com/office/drawing/2014/chartex\" r:id=\"rId2\"/></a:graphicData>") +
      "<xdr:clientData/></xdr:twoCellAnchor></mc:Choice><mc:Fallback><xdr:twoCellAnchor>" + kMarkers +
      "<xdr:sp macro=\"\" textlink=\"\"><xdr:nvSpPr><xdr:cNvPr id=\"0\" name=\"\"/><xdr:cNvSpPr/></xdr:nvSpPr>"
      "<xdr:spPr/></xdr:sp><xdr:clientData/></xdr:twoCellAnchor></mc:Fallback></mc:AlternateContent>";
  const std::string drawing =
      std::string(kWsDrOpen) + "<xdr:twoCellAnchor>" + kMarkers + Frame(2, ChartData("r:id=\"rId1\"")) +
      "<xdr:clientData/></xdr:twoCellAnchor>" + chartex + "<xdr:twoCellAnchor>" + kMarkers + Frame(4, ChartData("")) +
      "<xdr:clientData/></xdr:twoCellAnchor><xdr:twoCellAnchor>" + kMarkers +
      Frame(5, "<a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/diagram\"/>") +
      "<xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>";
  Workbook wb = Workbook::create();
  AddPart(wb, "xl/drawings/drawing1.xml", kCtDrawing, drawing);
  AddPart(wb, "xl/drawings/_rels/drawing1.xml.rels", "",
          RelsOf(Relationship("rId1", kChartRelType, "../charts/chart1.xml") +
                 Relationship("rId2", "http://schemas.microsoft.com/office/2014/relationships/chartEx",
                              "../charts/chartEx1.xml")));
  AddPart(wb, "xl/charts/chart1.xml", kCtChart, "<c:chartSpace/>");
  AddPart(wb, "xl/charts/chartEx1.xml", "application/vnd.ms-office.chartex+xml", "<cx:chartSpace/>");
  wb.sheet(0).set_drawing_rel_target("xl/drawings/drawing1.xml");
  return wb;
}

// Adds chartsheet `name` whose drawing shows chart part `chart`.
std::size_t AddChartsheet(Workbook& wb, const std::string& name, int n) {
  const std::size_t index = wb.add_sheet(name);
  const std::string sheet_path = "xl/chartsheets/sheet" + std::to_string(n) + ".xml";
  const std::string drawing_path = "xl/drawings/drawing" + std::to_string(n + 1) + ".xml";
  const std::string chart_target = "../charts/chart" + std::to_string(n + 1) + ".xml";
  wb.sheet(index).set_opaque_ooxml_sheet(
      sheet_path, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chartsheet");
  AddPart(wb, sheet_path, "application/vnd.openxmlformats-officedocument.spreadsheetml.chartsheet+xml",
          "<chartsheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" "
          "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"><sheetViews><sheetView "
          "zoomScale=\"100\" workbookViewId=\"0\"/></sheetViews><drawing r:id=\"rId1\"/></chartsheet>");
  AddPart(wb, "xl/chartsheets/_rels/sheet" + std::to_string(n) + ".xml.rels", "",
          RelsOf(Relationship("rId1", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing",
                              ("../drawings/drawing" + std::to_string(n + 1) + ".xml").c_str())));
  AddPart(wb, drawing_path, kCtDrawing,
          std::string(kWsDrOpen) +
              "<xdr:absoluteAnchor><xdr:pos x=\"0\" y=\"0\"/><xdr:ext cx=\"8666049\" cy=\"6293304\"/>" +
              Frame(2, ChartData("r:id=\"rId1\"")) + "<xdr:clientData/></xdr:absoluteAnchor></xdr:wsDr>");
  AddPart(wb, "xl/drawings/_rels/drawing" + std::to_string(n + 1) + ".xml.rels", "",
          RelsOf(Relationship("rId1", kChartRelType, chart_target.c_str())));
  AddPart(wb, "xl/charts/chart" + std::to_string(n + 1) + ".xml", kCtChart, "<c:chartSpace/>");
  return index;
}

TEST(DrawingXml, ListsChartPartsOfASheet) {
  Workbook wb = ChartSheetZero();
  auto refs = list_chart_parts(wb, 0);
  ASSERT_TRUE(static_cast<bool>(refs));
  ASSERT_EQ(refs.value().size(), 3U);
  EXPECT_EQ(refs.value()[0].object_id, 2U);
  EXPECT_EQ(refs.value()[0].part_path, "xl/charts/chart1.xml");
  EXPECT_FALSE(refs.value()[0].is_chartex);
  EXPECT_EQ(refs.value()[1].object_id, 3U);
  EXPECT_EQ(refs.value()[1].part_path, "xl/charts/chartEx1.xml");
  EXPECT_TRUE(refs.value()[1].is_chartex);
  // A frame whose relationship does not resolve is listed without a part.
  EXPECT_EQ(refs.value()[2].object_id, 4U);
  EXPECT_TRUE(refs.value()[2].part_path.empty());

  Workbook empty = Workbook::create();
  auto none = list_chart_parts(empty, 0);
  ASSERT_TRUE(static_cast<bool>(none));
  EXPECT_TRUE(none.value().empty());
  EXPECT_EQ(list_chart_parts(empty, 1).error().code, FormulonErrorCode::kInvalidArgument);
  ASSERT_TRUE(static_cast<bool>(
      empty.add_passthrough_part(PassthroughPart("xl/drawings/drawing1.xml", kCtDrawing, ToBytes("<notDrawing/>")))));
  empty.sheet(0).set_drawing_rel_target("xl/drawings/drawing1.xml");
  EXPECT_EQ(list_chart_parts(empty, 0).error().code, FormulonErrorCode::kIoDrawingUnparseable);
}

TEST(DrawingXml, ChartRelationshipIndexKeepsLastInternalTargetAndOrder) {
  Workbook wb = ChartSheetZero();
  const std::string external_rid1 = "<Relationship Id=\"rId1\" Type=\"" + std::string(kChartRelType) +
                                    "\" Target=\"https://example.com/external.xml\" TargetMode=\"External\"/>";
  const std::string external_rid2 = "<Relationship Id=\"rId2\" Type=\"" + std::string(kChartRelType) +
                                    "\" Target=\"https://example.com/chartex.xml\" TargetMode=\"External\"/>";
  const std::string rels = RelsOf(Relationship("rId1", kChartRelType, "../charts/first.xml") + external_rid1 +
                                  Relationship("rId1", kChartRelType, "../charts/last.xml") + external_rid1 +
                                  Relationship("rID1", kChartRelType, "../charts/different-case.xml") + external_rid2);
  const auto replaced = wb.replace_passthrough_part("xl/drawings/_rels/drawing1.xml.rels", ToBytes(rels));
  ASSERT_TRUE(static_cast<bool>(replaced));

  const auto refs = list_chart_parts(wb, 0U);
  ASSERT_TRUE(static_cast<bool>(refs));
  ASSERT_EQ(refs.value().size(), 3U);
  EXPECT_EQ(refs.value()[0].object_id, 2U);
  EXPECT_EQ(refs.value()[0].part_path, "xl/charts/last.xml");
  EXPECT_FALSE(refs.value()[0].is_chartex);
  EXPECT_EQ(refs.value()[1].object_id, 3U);
  EXPECT_TRUE(refs.value()[1].part_path.empty());
  EXPECT_TRUE(refs.value()[1].is_chartex);
  EXPECT_EQ(refs.value()[2].object_id, 4U);
  EXPECT_TRUE(refs.value()[2].part_path.empty());
  EXPECT_FALSE(refs.value()[2].is_chartex);
}

TEST(DrawingXml, ChartsheetDrawingIsListed) {
  Workbook wb = ChartSheetZero();
  const std::size_t chartsheet = AddChartsheet(wb, "Chart1", 1);
  auto objects = list_drawing_objects(wb, chartsheet);
  ASSERT_TRUE(static_cast<bool>(objects));
  ASSERT_EQ(objects.value().size(), 1U);
  EXPECT_EQ(objects.value()[0].kind, DrawingObjectKind::kChart);
  EXPECT_EQ(objects.value()[0].anchor_kind, AnchorKind::kAbsolute);
  EXPECT_EQ(objects.value()[0].cx, 8666049);
  auto path = sheet_drawing_path(wb, chartsheet);
  ASSERT_TRUE(static_cast<bool>(path));
  EXPECT_EQ(path.value(), "xl/drawings/drawing2.xml");
  auto refs = list_chart_parts(wb, chartsheet);
  ASSERT_TRUE(static_cast<bool>(refs));
  ASSERT_EQ(refs.value().size(), 1U);
  EXPECT_EQ(refs.value()[0].part_path, "xl/charts/chart2.xml");

  // A chartsheet's drawing is listed but not edited.
  DrawingAnchor anchor;
  anchor.anchor_kind = AnchorKind::kTwoCell;
  EXPECT_EQ(set_drawing_anchor(wb, chartsheet, 2, anchor).error().code, FormulonErrorCode::kInvalidArgument);
  EXPECT_EQ(remove_drawing(wb, chartsheet, 2).error().code, FormulonErrorCode::kInvalidArgument);
  ImageInsertOptions placement;
  placement.width_emu = 100;
  placement.height_emu = 100;
  EXPECT_EQ(insert_graphic_frame(wb, chartsheet, placement, ChartData("r:id=\"{rId}\""), "xl/charts/chart9.xml",
                                 kChartRelType)
                .error()
                .code,
            FormulonErrorCode::kInvalidArgument);
  EXPECT_TRUE(wb.sheet(chartsheet).drawing_rel_target().empty());

  // A chartsheet whose rels part does not parse.
  ASSERT_TRUE(static_cast<bool>(wb.replace_passthrough_part("xl/chartsheets/_rels/sheet1.xml.rels", ToBytes("<x"))));
  EXPECT_EQ(list_drawing_objects(wb, chartsheet).error().code, FormulonErrorCode::kIoDrawingUnparseable);
}

TEST(DrawingXml, AllChartPartsCoversEverySheet) {
  Workbook wb = ChartSheetZero();
  wb.add_sheet("Plain");
  const std::size_t chartsheet = AddChartsheet(wb, "Chart1", 1);
  const std::size_t broken = wb.add_sheet("Broken");
  ASSERT_TRUE(static_cast<bool>(
      wb.add_passthrough_part(PassthroughPart("xl/drawings/drawing9.xml", kCtDrawing, ToBytes("<x")))));
  wb.sheet(broken).set_drawing_rel_target("xl/drawings/drawing9.xml");

  auto all = all_chart_parts(wb);
  ASSERT_TRUE(static_cast<bool>(all));
  ASSERT_EQ(all.value().size(), 4U);
  EXPECT_EQ(all.value()[0].sheet, 0U);
  EXPECT_EQ(all.value()[0].ref.part_path, "xl/charts/chart1.xml");
  EXPECT_EQ(all.value()[1].sheet, 0U);
  EXPECT_TRUE(all.value()[1].ref.is_chartex);
  EXPECT_EQ(all.value()[2].sheet, 0U);
  EXPECT_EQ(all.value()[3].sheet, chartsheet);
  EXPECT_EQ(all.value()[3].ref.object_id, 2U);
  EXPECT_EQ(all.value()[3].ref.part_path, "xl/charts/chart2.xml");
}

TEST(DrawingXml, ChartsheetSurvivesSaveAndReload) {
  Workbook wb = ChartSheetZero();
  const std::size_t chartsheet = AddChartsheet(wb, "Chart1", 1);
  auto bytes = io::write_ooxml(wb);
  ASSERT_TRUE(static_cast<bool>(bytes)) << bytes.error().message;
  auto read = io::read_ooxml(io::ByteSpan{bytes.value().data(), bytes.value().size()});
  ASSERT_TRUE(static_cast<bool>(read)) << read.error().message;
  const Workbook& reloaded = read.value().workbook;
  ASSERT_TRUE(reloaded.sheet(chartsheet).is_opaque_ooxml_sheet());
  auto all = all_chart_parts(reloaded);
  ASSERT_TRUE(static_cast<bool>(all));
  ASSERT_EQ(all.value().size(), 4U);
  EXPECT_EQ(all.value()[3].sheet, chartsheet);
  EXPECT_EQ(all.value()[3].ref.part_path, "xl/charts/chart2.xml");
}

}  // namespace
}  // namespace formulon
