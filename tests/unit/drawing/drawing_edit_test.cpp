#include "drawing/drawing_edit.h"

#include <cstdint>
#include <functional>
#include <limits>
#include <string>
#include <utility>
#include <vector>

#include "../small_stack.h"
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
#include "sheet_layout.h"
#include "styles.h"
#include "unknown_relationship.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace {

using namespace drawing_edit_test;

Bytes Jpeg(std::uint16_t w, std::uint16_t h) {
  return {0xFF,
          0xD8,
          0xFF,
          0xC0,
          0x00,
          0x11,
          0x08,
          static_cast<std::uint8_t>(h >> 8),
          static_cast<std::uint8_t>(h),
          static_cast<std::uint8_t>(w >> 8),
          static_cast<std::uint8_t>(w),
          0x03,
          0xFF,
          0xD9};
}

Workbook WithMaximumObjectId() {
  const std::uint32_t max_id = std::numeric_limits<std::uint32_t>::max();
  const std::string drawing = std::string(kWsDrOpen) + "<xdr:twoCellAnchor>" + Marker("from", 0, 0, 0, 0) +
                              Marker("to", 0, 0, 1, 0) + Pic(max_id, "rId1") + "</xdr:twoCellAnchor></xdr:wsDr>";
  const std::string rels = std::string(kRelsOpen) + Rel("rId1", kImageRel, "../media/image1.png") + "</Relationships>";
  return WithDrawing(drawing, rels, {"xl/media/image1.png"});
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

TEST(DrawingEdit, DeepExtensionIsWalkedByDrawingApis) {
  std::string picture = Pic(2, "rId1");
  const std::string blip =
      "<a:blip xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" r:embed=\"rId1\"/>";
  const std::size_t at = picture.find(blip);
  ASSERT_NE(at, std::string::npos);
  picture.replace(at, blip.size(), DeepXml(10000U, "<xdr:cNvPr id=\"41\"/>" + blip));
  const std::string drawing = std::string(kWsDrOpen) + "<xdr:twoCellAnchor>" + Marker("from", 0, 0, 0, 0) +
                              Marker("to", 0, 0, 1, 0) + picture + "</xdr:twoCellAnchor></xdr:wsDr>";
  const std::string rels = std::string(kRelsOpen) + Rel("rId1", kImageRel, "../media/image1.png") + "</Relationships>";
  Workbook wb = WithDrawing(drawing, rels, {"xl/media/image1.png"});

  testing_support::RunOnSmallStack([&] {
    const std::vector<DrawingObject> objects = List(wb);
    ASSERT_EQ(objects.size(), 1U);
    EXPECT_EQ(objects[0].object_id, 2U);
    EXPECT_EQ(objects[0].image_rel_id, "rId1");

    const Bytes png = Png(1, 1);
    auto inserted = insert_image(wb, 0, png.data(), png.size(), ImageInsertOptions{});
    ASSERT_TRUE(static_cast<bool>(inserted));
    EXPECT_NE(inserted.value(), 2U);
    EXPECT_NE(inserted.value(), 41U);

    auto snapshot = snapshot_drawing(wb, 0, 2U);
    ASSERT_TRUE(static_cast<bool>(snapshot));
    EXPECT_FALSE(snapshot.value().empty());
  });
}

TEST(DrawingEdit, InsertUsesThePrefixBoundByTheRelationshipsRoot) {
  const std::string empty_drawing = std::string(kWsDrOpen) + "</xdr:wsDr>";
  const std::string prefixed_rels =
      "<p:Relationships xmlns:p=\"http://schemas.openxmlformats.org/package/2006/relationships\"/>";
  Workbook wb = WithDrawing(empty_drawing, prefixed_rels, {});
  const Bytes png = Png(10, 10);

  auto inserted = insert_image(wb, 0, png.data(), png.size(), ImageInsertOptions{});

  ASSERT_TRUE(static_cast<bool>(inserted));
  auto rels = io::ooxml::parse_part_rels(Part(wb, kRelsPath)->bytes, "xl/drawings");
  ASSERT_TRUE(static_cast<bool>(rels));
  ASSERT_EQ(rels.value().size(), 1U);
  EXPECT_EQ(rels.value()[0].id, "rId1");
  EXPECT_EQ(rels.value()[0].target, "xl/media/image1.png");
  const std::string xml(Part(wb, kRelsPath)->bytes.begin(), Part(wb, kRelsPath)->bytes.end());
  EXPECT_NE(xml.find("<p:Relationship"), std::string::npos);
}

// Every element name of the drawing part at `path`, with the namespace it resolves to.
std::vector<std::pair<std::string, std::string>> ElementNamespaces(const Workbook& wb, const char* path) {
  std::vector<std::pair<std::string, std::string>> out;
  pugi::xml_document doc;
  const PassthroughPart* part = Part(wb, path);
  if (part == nullptr || !doc.load_buffer(part->bytes.data(), part->bytes.size())) {
    ADD_FAILURE() << "drawing part does not parse";
    return out;
  }
  std::vector<pugi::xml_node> todo{doc.document_element()};
  while (!todo.empty()) {
    const pugi::xml_node node = todo.back();
    todo.pop_back();
    const std::string name = node.name();
    out.emplace_back(name, std::string(io::find_namespace_binding(node, io::qname_prefix(name))));
    for (pugi::xml_node child = node.first_child(); child; child = child.next_sibling()) {
      if (child.type() == pugi::node_element) {
        todo.push_back(child);
      }
    }
  }
  return out;
}

TEST(DrawingEdit, InsertedNamesUseThePrefixesTheDrawingBinds) {
  const std::string drawing =
      "<d:wsDr xmlns:d=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\" "
      "xmlns:g=\"http://schemas.openxmlformats.org/drawingml/2006/main\" xmlns:xdr=\"urn:foreign-xdr\" "
      "xmlns:a=\"urn:foreign-a\"></d:wsDr>";
  Workbook wb = WithDrawing(drawing, std::string(kRelsOpen) + "</Relationships>", {});
  const Bytes png = Png(10, 10);

  ASSERT_TRUE(static_cast<bool>(insert_image(wb, 0, png.data(), png.size(), ImageInsertOptions{})));

  const auto names = ElementNamespaces(wb, kDrawingPath);
  ASSERT_GT(names.size(), 10U);
  for (const auto& [name, uri] : names) {
    SCOPED_TRACE(name);
    EXPECT_NE(uri, "urn:foreign-xdr");
    EXPECT_NE(uri, "urn:foreign-a");
    EXPECT_TRUE(name.rfind("d:", 0) == 0 || name.rfind("g:", 0) == 0);
  }
  const std::string xml(Part(wb, kDrawingPath)->bytes.begin(), Part(wb, kDrawingPath)->bytes.end());
  EXPECT_NE(xml.find("<d:pic>"), std::string::npos);
  EXPECT_NE(xml.find("<g:blip "), std::string::npos);
  EXPECT_EQ(xml.find("xmlns:xdr=\"http"), std::string::npos);
}

TEST(DrawingEdit, InsertedNamesAreUnprefixedUnderTheDefaultNamespace) {
  const std::string drawing =
      "<wsDr xmlns=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\" "
      "xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"></wsDr>";
  Workbook wb = WithDrawing(drawing, std::string(kRelsOpen) + "</Relationships>", {});
  const Bytes png = Png(10, 10);

  ASSERT_TRUE(static_cast<bool>(insert_image(wb, 0, png.data(), png.size(), ImageInsertOptions{})));

  const std::string xml(Part(wb, kDrawingPath)->bytes.begin(), Part(wb, kDrawingPath)->bytes.end());
  EXPECT_NE(xml.find("<pic>"), std::string::npos);
  EXPECT_NE(xml.find("<oneCellAnchor>"), std::string::npos) << xml;
  EXPECT_NE(xml.find("<a:blip "), std::string::npos);
  EXPECT_EQ(xml.find("<xdr:"), std::string::npos);
}

std::string Rect(std::uint32_t id) {
  return "<xdr:sp><xdr:nvSpPr><xdr:cNvPr id=\"" + std::to_string(id) + "\" name=\"Rectangle " + std::to_string(id - 1) +
         "\"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></xdr:spPr>"
         "</xdr:sp><xdr:clientData/>";
}

TEST(DrawingEdit, RemovesAUsedPrefixedRelationshipAndItsPart) {
  const std::string drawing = std::string(kWsDrOpen) + "<xdr:twoCellAnchor>" + Marker("from", 0, 0, 0, 0) +
                              Marker("to", 0, 0, 1, 0) + Pic(2, "rId1") + "</xdr:twoCellAnchor><xdr:twoCellAnchor>" +
                              Marker("from", 2, 0, 0, 0) + Marker("to", 3, 0, 1, 0) + Rect(3) +
                              "</xdr:twoCellAnchor></xdr:wsDr>";
  const std::string rels =
      "<p:Relationships xmlns:p=\"http://schemas.openxmlformats.org/package/2006/relationships\"><p:Relationship "
      "Id=\"rId1\" Type=\"" +
      std::string(kImageRel) +
      "\" Target=\"../media/image1.png\"/>"
      "</p:Relationships>";
  Workbook wb = WithDrawing(drawing, rels, {"xl/media/image1.png"});

  ASSERT_TRUE(static_cast<bool>(remove_drawing(wb, 0, 2)));

  EXPECT_EQ(Part(wb, "xl/media/image1.png"), nullptr);
  auto remaining = io::ooxml::parse_part_rels(Part(wb, kRelsPath)->bytes, "xl/drawings");
  ASSERT_TRUE(static_cast<bool>(remaining));
  EXPECT_TRUE(remaining.value().empty());
  const std::string xml(Part(wb, kRelsPath)->bytes.begin(), Part(wb, kRelsPath)->bytes.end());
  EXPECT_NE(xml.find("<p:Relationships"), std::string::npos);
  EXPECT_EQ(xml.find("<p:Relationship "), std::string::npos);
}

// Removing the last object drops the drawing part, its rels and the sheet's link, whatever the kind.
TEST(DrawingEdit, RemovingTheLastObjectDropsTheDrawingPart) {
  const std::string picture = std::string(kWsDrOpen) + "<xdr:twoCellAnchor>" + Marker("from", 0, 0, 0, 0) +
                              Marker("to", 0, 0, 1, 0) + Pic(2, "rId1") + "</xdr:twoCellAnchor></xdr:wsDr>";
  const std::string picture_rels =
      std::string(kRelsOpen) + Rel("rId1", kImageRel, "../media/image1.png") + "</Relationships>";
  const std::string shapes = std::string(kWsDrOpen) + "<xdr:twoCellAnchor>" + Marker("from", 0, 0, 0, 0) +
                             Marker("to", 1, 0, 1, 0) + Rect(2) + "</xdr:twoCellAnchor><xdr:twoCellAnchor>" +
                             Marker("from", 2, 0, 0, 0) + Marker("to", 3, 0, 1, 0) + Rect(3) +
                             "</xdr:twoCellAnchor></xdr:wsDr>";
  const std::string shape_rels = std::string(kRelsOpen) + "</Relationships>";

  Workbook wb = WithDrawing(picture, picture_rels, {"xl/media/image1.png"});
  ASSERT_TRUE(static_cast<bool>(remove_drawing(wb, 0, 2)));
  EXPECT_TRUE(wb.sheet(0).drawing_rel_target().empty());
  EXPECT_EQ(Part(wb, kDrawingPath), nullptr);
  EXPECT_EQ(Part(wb, kRelsPath), nullptr);
  EXPECT_EQ(Part(wb, "xl/media/image1.png"), nullptr);

  Workbook two = WithDrawing(shapes, shape_rels, {});
  ASSERT_TRUE(static_cast<bool>(remove_drawing(two, 0, 2)));
  EXPECT_EQ(two.sheet(0).drawing_rel_target(), kDrawingPath);
  EXPECT_EQ(List(two).size(), 1U);
  ASSERT_TRUE(static_cast<bool>(remove_drawing(two, 0, 3)));
  EXPECT_TRUE(two.sheet(0).drawing_rel_target().empty());
  EXPECT_EQ(Part(two, kDrawingPath), nullptr);
  EXPECT_EQ(Part(two, kRelsPath), nullptr);
  const Workbook saved = RoundTrip(two);
  EXPECT_TRUE(saved.sheet(0).drawing_rel_target().empty());
}

TEST(DrawingEdit, ExhaustedObjectIdRejectsMutationsWithoutChangingPackage) {
  Workbook wb = WithMaximumObjectId();
  const std::uint32_t max_id = std::numeric_limits<std::uint32_t>::max();
  wb.sheet(0).set_next_drawing_id(max_id);
  auto snapshot = snapshot_drawing(wb, 0, max_id);
  ASSERT_TRUE(static_cast<bool>(snapshot));
  auto original = io::write_ooxml(wb);
  ASSERT_TRUE(static_cast<bool>(original));

  const Bytes png = Png(1, 1);
  auto image = insert_image(wb, 0, png.data(), png.size(), ImageInsertOptions{});
  ASSERT_FALSE(static_cast<bool>(image));
  EXPECT_EQ(image.error().code, FormulonErrorCode::kPreconditionFailed);
  auto after_image = io::write_ooxml(wb);
  ASSERT_TRUE(static_cast<bool>(after_image));
  EXPECT_EQ(after_image.value(), original.value());

  ImageInsertOptions placement;
  placement.width_emu = 100000;
  placement.height_emu = 100000;
  auto frame = insert_graphic_frame(
      wb, 0, placement, "<a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/chart\"/>",
      "xl/charts/chart1.xml", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart");
  ASSERT_FALSE(static_cast<bool>(frame));
  EXPECT_EQ(frame.error().code, FormulonErrorCode::kPreconditionFailed);
  auto after_frame = io::write_ooxml(wb);
  ASSERT_TRUE(static_cast<bool>(after_frame));
  EXPECT_EQ(after_frame.value(), original.value());

  auto restored = restore_drawing(wb, 0, snapshot.value().data(), snapshot.value().size(), kDrawingRestoreNewId);
  ASSERT_FALSE(static_cast<bool>(restored));
  EXPECT_EQ(restored.error().code, FormulonErrorCode::kPreconditionFailed);
  auto after_restore = io::write_ooxml(wb);
  ASSERT_TRUE(static_cast<bool>(after_restore));
  EXPECT_EQ(after_restore.value(), original.value());
}

void ExpectAnchor(const DrawingObject& obj, const AnchorPoint& from, const AnchorPoint& to) {
  EXPECT_EQ(obj.from.row, from.row);
  EXPECT_EQ(obj.from.row_off, from.row_off);
  EXPECT_EQ(obj.from.col, from.col);
  EXPECT_EQ(obj.from.col_off, from.col_off);
  EXPECT_EQ(obj.to.row, to.row);
  EXPECT_EQ(obj.to.row_off, to.row_off);
  EXPECT_EQ(obj.to.col, to.col);
  EXPECT_EQ(obj.to.col_off, to.col_off);
}

TEST(DrawingEdit, InsertTwoRemoveOneKeepsOthers) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0, 0, 0, Value::number(21))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 0, 1, "=A1*2")));
  ASSERT_TRUE(static_cast<bool>(wb.add_merge(0, MergeRange{2, 0, 3, 1})));

  const Bytes png = Png(40, 80);
  ImageInsertOptions first;
  first.name = "First";
  first.descr = "first image";
  first.row = 1;
  first.col = 1;
  auto id1 = insert_image(wb, 0, png.data(), png.size(), first);
  ASSERT_TRUE(static_cast<bool>(id1));

  const Bytes jpeg = Jpeg(100, 50);
  ImageInsertOptions second;
  second.descr = "second <image>";
  second.anchor_kind = AnchorKind::kTwoCell;
  second.edit_as = EditAs::kOneCell;
  second.row = 10;
  second.col = 2;
  second.width_emu = 952500;
  second.height_emu = 476250;
  auto id2 = insert_image(wb, 0, jpeg.data(), jpeg.size(), second);
  ASSERT_TRUE(static_cast<bool>(id2));
  EXPECT_EQ(id1.value(), 2U);
  EXPECT_EQ(id2.value(), 3U);

  Workbook saved = RoundTrip(wb);
  std::vector<DrawingObject> objects = List(saved);
  ASSERT_EQ(objects.size(), 2U);
  EXPECT_EQ(objects[0].anchor_kind, AnchorKind::kOneCell);
  EXPECT_EQ(objects[0].name, "First");
  EXPECT_EQ(objects[0].descr, "first image");
  EXPECT_EQ(objects[0].cx, 40 * 9525);
  EXPECT_EQ(objects[0].cy, 80 * 9525);
  EXPECT_EQ(objects[0].image_format, ImageFormat::kPng);
  EXPECT_EQ(objects[1].anchor_kind, AnchorKind::kTwoCell);
  EXPECT_EQ(objects[1].edit_as, EditAs::kOneCell);
  EXPECT_EQ(objects[1].image_format, ImageFormat::kJpeg);
  EXPECT_EQ(objects[1].descr, "second <image>");
  ASSERT_NE(Part(saved, objects[0].media_path), nullptr);
  EXPECT_EQ(Part(saved, objects[0].media_path)->bytes, png);
  const std::string jpeg_path = objects[1].media_path;
  EXPECT_EQ(Part(saved, jpeg_path)->bytes, jpeg);

  const std::string png_path = objects[0].media_path;
  ASSERT_TRUE(static_cast<bool>(remove_drawing(saved, 0, id1.value())));
  objects = List(saved);
  ASSERT_EQ(objects.size(), 1U);
  EXPECT_EQ(objects[0].object_id, id2.value());
  EXPECT_EQ(Part(saved, png_path), nullptr);

  Workbook again = RoundTrip(saved);
  objects = List(again);
  ASSERT_EQ(objects.size(), 1U);
  EXPECT_EQ(objects[0].descr, "second <image>");
  EXPECT_EQ(Part(again, jpeg_path)->bytes, jpeg);
  EXPECT_EQ(Part(again, png_path), nullptr);
  EXPECT_EQ(again.sheet(0).cell_at(0, 1)->formula_text, "=A1*2");
  ASSERT_EQ(again.sheet(0).merges().size(), 1U);
  EXPECT_EQ(again.sheet(0).merges()[0].last_row, 3U);
}

TEST(DrawingEdit, CoexistsWithChart) {
  const std::string drawing =
      std::string(kWsDrOpen) + "<xdr:twoCellAnchor>" + Marker("from", 0, 0, 0, 0) + Marker("to", 6, 0, 14, 0) +
      "<xdr:graphicFrame macro=\"\"><xdr:nvGraphicFramePr><xdr:cNvPr id=\"2\" name=\"Chart 1\"/>"
      "<xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" cy=\"0\"/>"
      "</xdr:xfrm><a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/chart\">"
      "<c:chart xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\" "
      "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" r:id=\"rId1\"/>"
      "</a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>"
      "<xdr:oneCellAnchor>" +
      Marker("from", 8, 0, 1, 0) +
      "<xdr:ext cx=\"914400\" cy=\"457200\"/><xdr:sp macro=\"\" textlink=\"\"><xdr:nvSpPr>"
      "<xdr:cNvPr id=\"3\" name=\"Oval 2\"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:prstGeom prst=\"ellipse\">"
      "<a:avLst/></a:prstGeom></xdr:spPr></xdr:sp><xdr:clientData/></xdr:oneCellAnchor></xdr:wsDr>";
  const std::string rels =
      std::string(kRelsOpen) +
      Rel("rId1", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart", "../charts/chart1.xml") +
      "</Relationships>";
  Workbook wb = WithDrawing(drawing, rels, {});
  const Bytes chart = ToBytes("<c:chartSpace xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\"/>");
  ASSERT_TRUE(static_cast<bool>(wb.add_passthrough_part(PassthroughPart(
      "xl/charts/chart1.xml", "application/vnd.openxmlformats-officedocument.drawingml.chart+xml", chart))));

  const Bytes png = Png(10, 10);
  auto id = insert_image(wb, 0, png.data(), png.size(), ImageInsertOptions{});
  ASSERT_TRUE(static_cast<bool>(id));
  EXPECT_EQ(id.value(), 4U);

  Workbook saved = RoundTrip(wb);
  std::vector<DrawingObject> objects = List(saved);
  ASSERT_EQ(objects.size(), 3U);
  EXPECT_EQ(objects[0].kind, DrawingObjectKind::kChart);
  EXPECT_EQ(objects[0].to.col, 6U);
  EXPECT_EQ(objects[0].to.row, 14U);
  EXPECT_EQ(objects[1].kind, DrawingObjectKind::kShape);
  EXPECT_EQ(objects[1].name, "Oval 2");
  EXPECT_EQ(objects[2].kind, DrawingObjectKind::kPicture);
  EXPECT_EQ(objects[2].image_rel_id, "rId2");
  ASSERT_NE(Part(saved, "xl/charts/chart1.xml"), nullptr);
  EXPECT_EQ(Part(saved, "xl/charts/chart1.xml")->bytes, chart);
  const std::string saved_rels(Part(saved, kRelsPath)->bytes.begin(), Part(saved, kRelsPath)->bytes.end());
  EXPECT_NE(saved_rels.find("Target=\"../charts/chart1.xml\""), std::string::npos);

  // Removing the picture leaves the chart, its relationship and its part.
  ASSERT_TRUE(static_cast<bool>(remove_drawing(saved, 0, id.value())));
  objects = List(saved);
  ASSERT_EQ(objects.size(), 2U);
  EXPECT_EQ(objects[0].kind, DrawingObjectKind::kChart);
  EXPECT_NE(Part(saved, "xl/charts/chart1.xml"), nullptr);
  const std::string after_rels(Part(saved, kRelsPath)->bytes.begin(), Part(saved, kRelsPath)->bytes.end());
  EXPECT_NE(after_rels.find("rId1"), std::string::npos);
  EXPECT_EQ(after_rels.find("rId2"), std::string::npos);
  // The shape goes through the same remover.
  ASSERT_TRUE(static_cast<bool>(remove_drawing(saved, 0, 3)));
  EXPECT_EQ(List(saved).size(), 1U);
}

TEST(DrawingEdit, TwoCellDeletedWithRows) {
  // Rows 5..8 hold all three pictures and are deleted.
  Workbook wb = ThreePlacements();
  ASSERT_TRUE(static_cast<bool>(wb.delete_rows(0, 4, 4)));
  const std::vector<DrawingObject> objects = List(wb);
  ASSERT_EQ(objects.size(), 2U);
  EXPECT_EQ(objects[0].object_id, 3U);
  ExpectAnchor(objects[0], {4, 3, 0, 38100}, {7, 3, 76200, 419100});
  EXPECT_EQ(objects[1].object_id, 4U);
  ExpectAnchor(objects[1], {4, 5, 50800, 38100}, {7, 5, 127000, 419100});
  // The removed picture's relationship and media go with it.
  EXPECT_EQ(Part(wb, "xl/media/image1.png"), nullptr);
  EXPECT_NE(Part(wb, "xl/media/image2.png"), nullptr);
  const std::string rels(Part(wb, kRelsPath)->bytes.begin(), Part(wb, kRelsPath)->bytes.end());
  EXPECT_EQ(rels.find("image1.png"), std::string::npos);
  EXPECT_NE(rels.find("image3.png"), std::string::npos);
}

struct AnchorCase {
  const char* name;
  std::uint32_t index;
  std::uint32_t count;
  bool is_delete;
  bool row_axis;
  bool move_and_size_removed;
  AnchorPoint move_and_size_from, move_and_size_to;
  AnchorPoint move_from, move_to;
};

TEST(DrawingEdit, AnchorsFollowExcelRowColumnRules) {
  // {row, col, row_off, col_off}; Excel's anchors after each edit.
  const AnchorCase cases[] = {
      {"delete rows 3-4 above",
       2,
       2,
       true,
       true,
       false,
       {2, 1, 50800, 38100},
       {5, 1, 127000, 419100},
       {2, 3, 50800, 38100},
       {5, 3, 127000, 419100}},
      {"delete rows 6-7 inside",
       5,
       2,
       true,
       true,
       false,
       {4, 1, 50800, 38100},
       {5, 1, 127000, 419100},
       {4, 3, 50800, 38100},
       {7, 3, 127000, 419100}},
      {"delete rows 7-10 bottom overlap",
       6,
       4,
       true,
       true,
       false,
       {4, 1, 50800, 38100},
       {6, 1, 0, 419100},
       {4, 3, 50800, 38100},
       {7, 3, 127000, 419100}},
      {"delete rows 3-6 top overlap",
       2,
       4,
       true,
       true,
       false,
       {2, 1, 0, 38100},
       {3, 1, 127000, 419100},
       {2, 3, 0, 38100},
       {5, 3, 76200, 419100}},
      {"delete row 5 first row",
       4,
       1,
       true,
       true,
       false,
       {4, 1, 0, 38100},
       {6, 1, 127000, 419100},
       {4, 3, 0, 38100},
       {7, 3, 76200, 419100}},
      {"delete row 8 last row",
       7,
       1,
       true,
       true,
       false,
       {4, 1, 50800, 38100},
       {7, 1, 0, 419100},
       {4, 3, 50800, 38100},
       {7, 3, 127000, 419100}},
      {"insert rows 6-7 inside",
       5,
       2,
       false,
       true,
       false,
       {4, 1, 50800, 38100},
       {9, 1, 127000, 419100},
       {4, 3, 50800, 38100},
       {7, 3, 127000, 419100}},
      {"delete column C",
       2,
       1,
       true,
       false,
       false,
       {4, 1, 50800, 38100},
       {7, 1, 127000, 419100},
       {4, 2, 50800, 38100},
       {7, 2, 127000, 419100}},
      {"delete column D",
       3,
       1,
       true,
       false,
       false,
       {4, 1, 50800, 38100},
       {7, 1, 127000, 419100},
       {4, 3, 50800, 0},
       {7, 3, 127000, 381000}},
      {"delete columns B-D", 1, 3, true, false, true, {}, {}, {4, 1, 50800, 0}, {7, 1, 127000, 381000}},
  };
  for (const AnchorCase& c : cases) {
    SCOPED_TRACE(c.name);
    Workbook wb = ThreePlacements();
    shift_drawing_anchors(wb, 0, c.index, c.count, c.is_delete, c.row_axis);
    const std::vector<DrawingObject> objects = List(wb);
    ASSERT_EQ(objects.size(), c.move_and_size_removed ? 2U : 3U);
    std::size_t i = 0;
    if (!c.move_and_size_removed) {
      ExpectAnchor(objects[i++], c.move_and_size_from, c.move_and_size_to);
    }
    ExpectAnchor(objects[i++], c.move_from, c.move_to);
    ExpectAnchor(objects[i], {4, 5, 50800, 38100}, {7, 5, 127000, 419100});
  }
}

TEST(DrawingEdit, LargeInsertClampsAnchorsWithoutWrapping) {
  const std::uint32_t huge_count = std::numeric_limits<std::uint32_t>::max();

  Workbook rows = ThreePlacements();
  shift_drawing_anchors(rows, 0, 0, huge_count, false, true);
  std::vector<DrawingObject> objects = List(rows);
  ASSERT_EQ(objects.size(), 3U);
  EXPECT_EQ(objects[0].from.row, Sheet::kMaxRows - 1U);
  EXPECT_EQ(objects[0].to.row, Sheet::kMaxRows - 1U);
  EXPECT_EQ(objects[1].from.row, Sheet::kMaxRows - 1U);
  EXPECT_EQ(objects[1].to.row, Sheet::kMaxRows - 1U);
  EXPECT_EQ(objects[2].from.row, 4U);
  EXPECT_EQ(objects[2].to.row, 7U);

  Workbook columns = ThreePlacements();
  shift_drawing_anchors(columns, 0, 0, huge_count, false, false);
  objects = List(columns);
  ASSERT_EQ(objects.size(), 3U);
  EXPECT_EQ(objects[0].from.col, Sheet::kMaxCols - 1U);
  EXPECT_EQ(objects[0].to.col, Sheet::kMaxCols - 1U);
  EXPECT_EQ(objects[1].from.col, Sheet::kMaxCols - 1U);
  EXPECT_EQ(objects[1].to.col, Sheet::kMaxCols - 1U);
  EXPECT_EQ(objects[2].from.col, 5U);
  EXPECT_EQ(objects[2].to.col, 5U);

  // A regular insertion still shifts anchors by its exact count.
  Workbook ordinary = ThreePlacements();
  shift_drawing_anchors(ordinary, 0, 5, 2, false, true);
  objects = List(ordinary);
  ASSERT_EQ(objects.size(), 3U);
  EXPECT_EQ(objects[0].from.row, 4U);
  EXPECT_EQ(objects[0].to.row, 9U);
  EXPECT_EQ(objects[1].from.row, 4U);
  EXPECT_EQ(objects[1].to.row, 7U);
}

TEST(DrawingEdit, OneCellAndAbsoluteAnchorsOnRowDelete) {
  const std::string drawing = std::string(kWsDrOpen) + "<xdr:oneCellAnchor>" + Marker("from", 1, 38100, 4, 50800) +
                              "<xdr:ext cx=\"381000\" cy=\"762000\"/>" + Pic(2, "rId1") +
                              "</xdr:oneCellAnchor><xdr:absoluteAnchor><xdr:pos x=\"5000\" y=\"6000\"/>"
                              "<xdr:ext cx=\"381000\" cy=\"762000\"/>" +
                              Pic(3, "rId1") + "</xdr:absoluteAnchor></xdr:wsDr>";
  const std::string rels = std::string(kRelsOpen) + Rel("rId1", kImageRel, "../media/image1.png") + "</Relationships>";

  Workbook covering = WithDrawing(drawing, rels, {"xl/media/image1.png"});
  shift_drawing_anchors(covering, 0, 4, 4, true, true);
  std::vector<DrawingObject> objects = List(covering);
  ASSERT_EQ(objects.size(), 2U);
  EXPECT_EQ(objects[0].from.row, 4U);
  EXPECT_EQ(objects[0].from.row_off, 0);
  EXPECT_EQ(objects[0].from.col_off, 38100);
  EXPECT_EQ(objects[0].cy, 762000);
  EXPECT_EQ(objects[1].from.col_off, 5000);
  EXPECT_EQ(objects[1].from.row_off, 6000);

  Workbook above = WithDrawing(drawing, rels, {"xl/media/image1.png"});
  shift_drawing_anchors(above, 0, 0, 2, true, true);
  objects = List(above);
  ASSERT_EQ(objects.size(), 2U);
  EXPECT_EQ(objects[0].from.row, 2U);
  EXPECT_EQ(objects[0].from.row_off, 50800);
}

TEST(DrawingEdit, MoveOnlyShapeWithoutSizeKeepsItsLineSpan) {
  // A form control's shape: editAs="oneCell" over D5:E6 with a zero xfrm.
  const std::string drawing =
      std::string(kWsDrOpen) + "<xdr:twoCellAnchor editAs=\"oneCell\">" + Marker("from", 3, 0, 4, 0) +
      Marker("to", 5, 0, 6, 0) +
      "<xdr:sp macro=\"\" textlink=\"\"><xdr:nvSpPr><xdr:cNvPr id=\"1025\" name=\"Check Box 1\"/><xdr:cNvSpPr/>"
      "</xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" cy=\"0\"/></a:xfrm>"
      "<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></xdr:spPr></xdr:sp><xdr:clientData/></xdr:twoCellAnchor>"
      "</xdr:wsDr>";
  const std::string rels = std::string(kRelsOpen) + "</Relationships>";
  struct Case {
    const char* name;
    std::uint32_t index, count;
    bool is_delete, row_axis;
    AnchorPoint from, to;
  };
  // {row, col, row_off, col_off}; Mac Excel 16.115's anchors after each edit.
  const Case cases[] = {
      {"insert row 6 inside", 5, 1, false, true, {4, 3, 0, 0}, {6, 5, 0, 0}},
      {"delete row 6 inside", 5, 1, true, true, {4, 3, 0, 0}, {6, 5, 0, 0}},
      {"delete rows 4-13 over its top", 3, 10, true, true, {3, 3, 0, 0}, {5, 5, 0, 0}},
      {"insert column E inside", 4, 1, false, false, {4, 3, 0, 0}, {6, 5, 0, 0}},
      {"insert column B before", 1, 1, false, false, {4, 4, 0, 0}, {6, 6, 0, 0}},
  };
  for (const Case& c : cases) {
    Workbook wb = WithDrawing(drawing, rels, {});
    shift_drawing_anchors(wb, 0, c.index, c.count, c.is_delete, c.row_axis);
    const std::vector<DrawingObject> objects = List(wb);
    ASSERT_EQ(objects.size(), 1U) << c.name;
    SCOPED_TRACE(c.name);
    ExpectAnchor(objects[0], c.from, c.to);
  }
}

// A move-only shape or group turned a quarter keeps its rotated box: the anchor spans cx along rows and cy along
// columns. A group states its turn in `grpSpPr`.
TEST(DrawingEdit, MoveOnlyQuarterTurnedShapeKeepsItsRotatedBox) {
  const std::string shape =
      "<xdr:sp macro=\"\" textlink=\"\"><xdr:nvSpPr><xdr:cNvPr id=\"2\" name=\"Rectangle 1\"/><xdr:cNvSpPr/>"
      "</xdr:nvSpPr><xdr:spPr><a:xfrm rot=\"5400000\"><a:off x=\"0\" y=\"0\"/><a:ext cx=\"381000\" cy=\"762000\"/>"
      "</a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></xdr:spPr></xdr:sp>";
  const std::string group =
      "<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id=\"3\" name=\"Group 2\"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr>"
      "<xdr:grpSpPr><a:xfrm rot=\"5400000\"><a:off x=\"0\" y=\"0\"/><a:ext cx=\"381000\" cy=\"762000\"/>"
      "<a:chOff x=\"0\" y=\"0\"/><a:chExt cx=\"381000\" cy=\"762000\"/></a:xfrm></xdr:grpSpPr>"
      "<xdr:sp macro=\"\" textlink=\"\"><xdr:nvSpPr><xdr:cNvPr id=\"2\" name=\"Rectangle 1\"/><xdr:cNvSpPr/>"
      "</xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"381000\" cy=\"762000\"/></a:xfrm>"
      "<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></xdr:spPr></xdr:sp></xdr:grpSp>";
  const std::string rels = std::string(kRelsOpen) + "</Relationships>";
  for (const std::string* content : {&shape, &group}) {
    const std::string drawing = std::string(kWsDrOpen) + "<xdr:twoCellAnchor editAs=\"oneCell\">" +
                                Marker("from", 3, 0, 4, 0) + Marker("to", 5, 0, 6, 0) + *content +
                                "<xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>";
    for (const bool row_axis : {true, false}) {
      SCOPED_TRACE(std::string(content == &shape ? "shape, " : "group, ") +
                   (row_axis ? "insert a row above" : "insert a column before"));
      Workbook wb = WithDrawing(drawing, rels, {});
      shift_drawing_anchors(wb, 0, 0, 1, false, row_axis);
      const DrawingObject moved = List(wb)[0];
      EXPECT_EQ(moved.from.row, row_axis ? 5U : 4U);
      EXPECT_EQ(moved.from.col, row_axis ? 3U : 4U);
      const Geometry geo(wb, wb.sheet(0));
      EXPECT_EQ(geo.span(row_axis, moved.from, moved.to), row_axis ? 381000 : 762000);
    }
  }
}

TEST(DrawingEdit, DeleteCoveringAMoveAndSizeShapeRemovesIt) {
  // A move-and-size button over D5:E6; `to` sits on row 7 (index 6) at offset 0.
  const auto drawing = [](std::int64_t to_row_off) {
    return std::string(kWsDrOpen) + "<xdr:twoCellAnchor>" + Marker("from", 3, 0, 4, 0) +
           Marker("to", 5, 0, 6, to_row_off) +
           "<xdr:sp macro=\"\" textlink=\"\"><xdr:nvSpPr><xdr:cNvPr id=\"1026\" name=\"Button 2\"/><xdr:cNvSpPr/>"
           "</xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" cy=\"0\"/></a:xfrm>"
           "<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></xdr:spPr></xdr:sp><xdr:clientData/>"
           "</xdr:twoCellAnchor></xdr:wsDr>";
  };
  const std::string rels = std::string(kRelsOpen) + "</Relationships>";
  // Deleting rows 5:6 covers it: its `to` is exclusive at offset 0. The emptied drawing goes too.
  Workbook covered = WithDrawing(drawing(0), rels, {});
  EXPECT_EQ(shift_drawing_anchors(covered, 0, 4, 2, true, true), std::vector<std::uint32_t>{1026U});
  EXPECT_TRUE(covered.sheet(0).drawing_rel_target().empty());
  EXPECT_EQ(Part(covered, kDrawingPath), nullptr);
  // A `to` reaching into row 7 keeps a sliver of it, as does a delete one row lower.
  Workbook reaching = WithDrawing(drawing(1000), rels, {});
  EXPECT_TRUE(shift_drawing_anchors(reaching, 0, 4, 2, true, true).empty());
  ASSERT_EQ(List(reaching).size(), 1U);
  Workbook lower = WithDrawing(drawing(0), rels, {});
  EXPECT_TRUE(shift_drawing_anchors(lower, 0, 5, 2, true, true).empty());
  ASSERT_EQ(List(lower).size(), 1U);
  ExpectAnchor(List(lower)[0], {4, 3, 0, 0}, {5, 5, 0, 0});
}

// A covered move-and-size rectangle stays without a size when the sheet's used range starts past the frame's first line
// on the other axis. The kept cases are Mac Excel's saves; those of a format, a height or a merge in the frame's first
// row follow from the rule.
TEST(DrawingEdit, CoveredShapeStartingBeforeTheUsedRangeStaysWithoutASize) {
  const auto fill = [](std::uint32_t row, std::uint32_t col) {
    return [row, col](Workbook& wb) { wb.sheet(0).set_cell_value(row, col, Value::number(1.0)); };
  };
  const auto blank = [](Workbook&) {};
  const auto format = [](std::uint32_t row) {
    return [row](Workbook& wb) {
      CellXf xf = wb.styles().cell_xfs.front();
      xf.num_fmt_id = 2U;
      ASSERT_TRUE(static_cast<bool>(wb.set_cell_xf_index(0, row, 0, intern_cell_xf(wb.mutable_styles(), xf))));
    };
  };
  const auto height = [](std::uint32_t row) {
    return [row](Workbook& wb) {
      RowLayout layout;
      layout.row = row;
      layout.height = 30.0;
      layout.has_height = true;
      layout.custom_height = true;
      wb.sheet(0).mutable_layout().row_overrides.push_back(layout);
    };
  };
  const auto merge = [](std::uint32_t row) {
    return [row](Workbook& wb) { wb.sheet(0).add_merge(MergeRange{row, 0, row, 1}); };
  };
  const auto width = [](Workbook& wb) {
    ColumnLayout column;
    column.first = 0;
    column.last = 0;
    column.width = 20.0;
    column.has_width = true;
    column.custom_width = true;
    wb.sheet(0).mutable_layout().columns.push_back(column);
    wb.sheet(0).set_cell_value(0, 3, Value::number(1.0));
  };
  struct Case {
    const char* name;
    std::function<void(Workbook&)> setup;
    std::uint32_t frame_row;  // The frame's first row.
    bool row_axis;
    bool kept;
  };
  const Case cases[] = {
      {"columns, cells from row 3", fill(2, 0), 0, false, true},
      {"columns, cells below the frame", fill(39, 0), 0, false, true},
      {"columns, the only cells among those deleted", fill(2, 3), 0, false, true},
      {"columns, a formatted empty cell in row 3", format(2), 0, false, true},
      {"columns, only a height, of row 3", height(2), 0, false, true},
      {"columns, only a merge, in row 3", merge(2), 0, false, true},
      {"columns, a formatted empty cell in row 1", format(0), 0, false, false},
      {"columns, only a height, of row 1", height(0), 0, false, false},
      {"columns, only a merge, in row 1", merge(0), 0, false, false},
      {"columns, cells from row 1", fill(0, 0), 0, false, false},
      {"columns, cells from the frame's first row", fill(2, 0), 2, false, false},
      {"columns, an empty sheet", blank, 0, false, false},
      {"rows, cells from column D", fill(0, 3), 9, true, true},
      {"rows, cells from column M", fill(0, 12), 9, true, true},
      {"rows, column A with a width only", width, 9, true, true},
      {"rows, cells from column A", fill(0, 0), 9, true, false},
  };
  const std::string rels = std::string(kRelsOpen) + "</Relationships>";
  for (const Case& c : cases) {
    SCOPED_TRACE(c.name);
    const std::uint32_t col = c.row_axis ? 1U : 2U;
    const std::int64_t col_off = c.row_axis ? 76200 : 0;
    const std::string drawing =
        std::string(kWsDrOpen) + "<xdr:twoCellAnchor>" + Marker("from", col, col_off, c.frame_row, 76201) +
        Marker("to", col + 5U, 495300, c.frame_row + 5U, 47625) +
        "<xdr:sp macro=\"\" textlink=\"\"><xdr:nvSpPr><xdr:cNvPr id=\"2\" name=\"Rectangle 1\"/><xdr:cNvSpPr/>"
        "</xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"381000\" cy=\"762000\"/></a:xfrm>"
        "<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></xdr:spPr></xdr:sp><xdr:clientData/>"
        "</xdr:twoCellAnchor></xdr:wsDr>";
    Workbook wb = WithDrawing(drawing, rels, {});
    c.setup(wb);
    ASSERT_TRUE(static_cast<bool>(c.row_axis ? wb.delete_rows(0, 9, 7) : wb.delete_cols(0, 2, 7)));
    if (!c.kept) {
      EXPECT_EQ(Part(wb, kDrawingPath), nullptr);
      continue;
    }
    const std::vector<DrawingObject> objects = List(wb);
    ASSERT_EQ(objects.size(), 1U);
    if (c.row_axis) {
      ExpectAnchor(objects[0], {9, 1, 0, 76200}, {9, 6, 0, 495300});
    } else {
      ExpectAnchor(objects[0], {0, 2, 76201, 0}, {5, 2, 47625, 0});
    }
  }
}

TEST(DrawingEdit, EditAfterEveryObjectKeepsBytes) {
  Workbook wb = ThreePlacements();
  const Bytes before = Part(wb, kDrawingPath)->bytes;
  shift_drawing_anchors(wb, 0, 20, 3, true, true);
  shift_drawing_anchors(wb, 0, 10, 2, false, false);
  EXPECT_EQ(Part(wb, kDrawingPath)->bytes, before);
}

TEST(DrawingEdit, RefusesXlsbRetainedDrawing) {
  Workbook wb = Workbook::create();
  const Bytes drawing = ToBytes(std::string(kWsDrOpen) + "</xdr:wsDr>");
  ASSERT_TRUE(static_cast<bool>(wb.add_passthrough_part(PassthroughPart(kDrawingPath, kCtDrawing, drawing))));
  wb.sheet(0).set_unknown_relationships({UnknownRelationship{"rId1", kRelDrawing, kDrawingPath, false}});
  const Bytes png = Png(4, 4);
  auto inserted = insert_image(wb, 0, png.data(), png.size(), ImageInsertOptions{});
  ASSERT_FALSE(static_cast<bool>(inserted));
  EXPECT_EQ(inserted.error().code, FormulonErrorCode::kIoDrawingUnparseable);
  auto removed = remove_drawing(wb, 0, 2);
  ASSERT_FALSE(static_cast<bool>(removed));
  EXPECT_EQ(removed.error().code, FormulonErrorCode::kIoDrawingUnparseable);
  EXPECT_EQ(wb.passthrough_parts().size(), 1U);
  EXPECT_EQ(Part(wb, kDrawingPath)->bytes, drawing);
  EXPECT_TRUE(wb.sheet(0).drawing_rel_target().empty());
}

TEST(DrawingEdit, UnparseableDrawingRefusesEdits) {
  Workbook wb =
      WithDrawing(std::string(kWsDrOpen) + "<xdr:twoCellAnchor>", std::string(kRelsOpen) + "</Relationships>", {});
  const Bytes before = Part(wb, kDrawingPath)->bytes;
  const Bytes png = Png(4, 4);
  auto inserted = insert_image(wb, 0, png.data(), png.size(), ImageInsertOptions{});
  ASSERT_FALSE(static_cast<bool>(inserted));
  EXPECT_EQ(inserted.error().code, FormulonErrorCode::kIoDrawingUnparseable);
  auto listed = list_drawing_objects(wb, 0);
  ASSERT_FALSE(static_cast<bool>(listed));
  EXPECT_EQ(listed.error().code, FormulonErrorCode::kIoDrawingUnparseable);
  shift_drawing_anchors(wb, 0, 0, 1, true, true);
  EXPECT_EQ(Part(wb, kDrawingPath)->bytes, before);
  EXPECT_EQ(wb.passthrough_parts().size(), 2U);
}

TEST(DrawingEdit, InsertSaveReloadKeepsBytes) {
  Workbook wb = Workbook::create();
  const Bytes png = Png(16, 8);
  ImageInsertOptions options;
  options.descr = "alt";
  options.row = 3;
  options.col = 2;
  options.row_off = 1000;
  options.col_off = 2000;
  ASSERT_TRUE(static_cast<bool>(insert_image(wb, 0, png.data(), png.size(), options)));
  EXPECT_EQ(wb.sheet(0).drawing_rel_target(), kDrawingPath);
  const Bytes drawing = Part(wb, kDrawingPath)->bytes;
  const Bytes rels = Part(wb, kRelsPath)->bytes;

  Workbook reloaded = RoundTrip(wb);
  ASSERT_NE(Part(reloaded, kDrawingPath), nullptr);
  EXPECT_EQ(Part(reloaded, kDrawingPath)->bytes, drawing);
  EXPECT_EQ(Part(reloaded, kDrawingPath)->content_type, kCtDrawing);
  EXPECT_EQ(Part(reloaded, kRelsPath)->bytes, rels);
  EXPECT_EQ(Part(reloaded, "xl/media/image1.png")->bytes, png);
  bool png_default = false;
  for (const DefaultContentType& def : reloaded.default_content_types()) {
    png_default = png_default || (def.extension == "png" && def.content_type == "image/png");
  }
  EXPECT_TRUE(png_default);
  const std::vector<DrawingObject> objects = List(reloaded);
  ASSERT_EQ(objects.size(), 1U);
  EXPECT_EQ(objects[0].from.row, 3U);
  EXPECT_EQ(objects[0].from.row_off, 1000);
  EXPECT_EQ(objects[0].from.col, 2U);
  EXPECT_EQ(objects[0].from.col_off, 2000);
  EXPECT_EQ(objects[0].cx, 16 * 9525);
  EXPECT_EQ(objects[0].cy, 8 * 9525);
  EXPECT_EQ(objects[0].descr, "alt");
}

// A new workbook carries no source Default registry; the XLSB writer still emits the canonical `rels` Default.
TEST(DrawingEdit, InsertSaveAsXlsbReloadKeepsBytes) {
  Workbook wb = Workbook::create();
  const Bytes png = Png(16, 8);
  ASSERT_TRUE(static_cast<bool>(insert_image(wb, 0, png.data(), png.size(), ImageInsertOptions{})));
  const Bytes rels = Part(wb, kRelsPath)->bytes;

  auto bytes = io::xlsb::write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(bytes)) << bytes.error().message();
  auto read = io::xlsb::read_xlsb(io::ByteSpan{bytes.value().data(), bytes.value().size()});
  ASSERT_TRUE(static_cast<bool>(read)) << read.error().message();
  const Workbook& reloaded = read.value().workbook;
  ASSERT_NE(Part(reloaded, kRelsPath), nullptr);
  EXPECT_EQ(Part(reloaded, kRelsPath)->bytes, rels);
  ASSERT_NE(Part(reloaded, "xl/media/image1.png"), nullptr);
  EXPECT_EQ(Part(reloaded, "xl/media/image1.png")->bytes, png);
}

TEST(DrawingEdit, TwoCellInsertDerivesToFromSize) {
  // A 30 x 60 pt picture at B5 + (3 pt, 4 pt) on 18 pt rows ends 10 pt into
  // row 8, as Excel anchors it.
  Workbook wb = WithDrawing(std::string(kWsDrOpen) + "</xdr:wsDr>", std::string(kRelsOpen) + "</Relationships>", {});
  const Bytes png = Png(4, 4);
  ImageInsertOptions options;
  options.anchor_kind = AnchorKind::kTwoCell;
  options.row = 4;
  options.col = 1;
  options.row_off = 50800;
  options.col_off = 38100;
  options.width_emu = 381000;
  options.height_emu = 762000;
  ASSERT_TRUE(static_cast<bool>(insert_image(wb, 0, png.data(), png.size(), options)));
  const std::vector<DrawingObject> objects = List(wb);
  ASSERT_EQ(objects.size(), 1U);
  EXPECT_EQ(objects[0].anchor_kind, AnchorKind::kTwoCell);
  EXPECT_EQ(objects[0].edit_as, EditAs::kTwoCell);
  ExpectAnchor(objects[0], {4, 1, 50800, 38100}, {7, 1, 127000, 419100});
  const std::string xml(Part(wb, kDrawingPath)->bytes.begin(), Part(wb, kDrawingPath)->bytes.end());
  EXPECT_EQ(xml.find("editAs"), std::string::npos);
}

// Inserts a 160 x 60 px two-cell picture at E3 and returns the inserted object.
DrawingObject InsertTwoCellPicture(Workbook& wb) {
  const Bytes png = Png(160, 60);
  ImageInsertOptions options;
  options.anchor_kind = AnchorKind::kTwoCell;
  options.edit_as = EditAs::kOneCell;
  options.row = 2;
  options.col = 4;
  options.width_emu = 160 * 9525;
  options.height_emu = 60 * 9525;
  EXPECT_TRUE(static_cast<bool>(insert_image(wb, 0, png.data(), png.size(), options)));
  const std::vector<DrawingObject> objects = List(wb);
  EXPECT_EQ(objects.size(), 1U);
  return objects.empty() ? DrawingObject{} : objects[0];
}

TEST(DrawingEdit, TwoCellInsertSpansRowsAtTheNormalFontRowHeight) {
  // Calibri 11 on Windows: 15 pt rows and 48 pt columns, so 45 pt is three
  // whole rows and 120 pt is two columns plus 24 pt.
  Workbook wb = Workbook::create();
  ASSERT_FALSE(wb.sheet(0).format_defaults().has_default_row_height);
  ExpectAnchor(InsertTwoCellPicture(wb), {2, 4, 0, 0}, {5, 6, 0, 304800});
}

TEST(DrawingEdit, TwoCellInsertSpansRowsAtTheJapaneseProfileRowHeight) {
  // 游ゴシック 11 on Windows: 18.75 pt rows, so 45 pt is two rows plus 7.5 pt.
  Workbook wb = Workbook::create_for_profile(win_365_ja_jp_profile());
  wb.sheet(0).mutable_format_defaults().has_default_row_height = false;
  const DrawingObject obj = InsertTwoCellPicture(wb);
  EXPECT_EQ(obj.to.row, 4U);
  EXPECT_EQ(obj.to.row_off, 95250);
}

// An undeclared row height is saved as the height the sheet lays out at, so
// the reloaded sheet keeps its rows and the picture its size.
void ExpectUndeclaredRowHeightSurvives(Workbook (*reload)(const Workbook&)) {
  Workbook wb = Workbook::create_for_profile(win_365_ja_jp_profile());
  Sheet& sheet = wb.sheet(0);
  sheet.mutable_format_defaults().has_default_row_height = false;
  // An outline level makes the xlsx writer state `<sheetFormatPr>`.
  RowLayout grouped;
  grouped.row = 20U;
  grouped.outline_level = 1U;
  sheet.mutable_layout().row_overrides.push_back(grouped);
  const DrawingObject inserted = InsertTwoCellPicture(wb);

  const Workbook reloaded = reload(wb);
  const SheetFormatDefaults& defaults = reloaded.sheet(0).format_defaults();
  EXPECT_TRUE(defaults.has_default_row_height);
  EXPECT_EQ(defaults.default_row_height, 18.75);
  const std::vector<DrawingObject> objects = List(reloaded);
  ASSERT_EQ(objects.size(), 1U);
  ExpectAnchor(objects[0], inserted.from, inserted.to);
  const Geometry before(wb, wb.sheet(0));
  const Geometry after(reloaded, reloaded.sheet(0));
  EXPECT_EQ(after.size(true, 7U), before.size(true, 7U));
  EXPECT_EQ(after.span(true, objects[0].from, objects[0].to), 60 * 9525);
}

Workbook RoundTripXlsb(const Workbook& wb) {
  auto bytes = io::xlsb::write_xlsb(wb);
  EXPECT_TRUE(static_cast<bool>(bytes));
  auto read = io::xlsb::read_xlsb(io::ByteSpan{bytes.value().data(), bytes.value().size()});
  EXPECT_TRUE(static_cast<bool>(read));
  return std::move(read.value().workbook);
}

TEST(DrawingEdit, UndeclaredRowHeightSurvivesAnXlsxRoundTrip) {
  ExpectUndeclaredRowHeightSurvives(&RoundTrip);
}

TEST(DrawingEdit, UndeclaredRowHeightSurvivesAnXlsbRoundTrip) {
  ExpectUndeclaredRowHeightSurvives(&RoundTripXlsb);
}

TEST(DrawingEdit, IdsStayUniqueAcrossNestedObjects) {
  const std::string drawing =
      std::string(kWsDrOpen) + "<xdr:twoCellAnchor>" + Marker("from", 0, 0, 0, 0) + Marker("to", 2, 0, 2, 0) +
      "<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id=\"2\" name=\"Group 1\"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr>"
      "<xdr:grpSpPr/><xdr:sp macro=\"\" textlink=\"\"><xdr:nvSpPr><xdr:cNvPr id=\"5\" name=\"Shape 4\"/>"
      "<xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr/></xdr:sp></xdr:grpSp><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>";
  Workbook wb = WithDrawing(drawing, std::string(kRelsOpen) + "</Relationships>", {});
  const Bytes jpeg = Jpeg(8, 8);
  auto id = insert_image(wb, 0, jpeg.data(), jpeg.size(), ImageInsertOptions{});
  ASSERT_TRUE(static_cast<bool>(id));
  EXPECT_NE(id.value(), 2U);
  EXPECT_NE(id.value(), 5U);
  EXPECT_NE(Part(wb, "xl/media/image1.jpeg"), nullptr);
  bool jpeg_default = false;
  for (const DefaultContentType& def : wb.default_content_types()) {
    jpeg_default = jpeg_default || (def.extension == "jpeg" && def.content_type == "image/jpeg");
  }
  EXPECT_TRUE(jpeg_default);
}

TEST(DrawingEdit, APackageWithTooManyPartsIsAResourceLimit) {
  Workbook wb = Workbook::create();
  for (std::size_t i = 0; i < io::kMaxParts; ++i) {
    ASSERT_TRUE(static_cast<bool>(
        wb.add_passthrough_part(PassthroughPart("xl/media/filler" + std::to_string(i) + ".png", "", ToBytes("x")))));
  }
  const Bytes png = Png(4, 4);
  auto result = insert_image(wb, 0, png.data(), png.size(), ImageInsertOptions{});
  ASSERT_FALSE(static_cast<bool>(result));
  EXPECT_EQ(result.error().code, FormulonErrorCode::kSecurityResourceLimit);
  EXPECT_EQ(result.error().context().rfind("part=zip_parts requested=", 0U), 0U) << result.error().context();
  EXPECT_NE(result.error().context().find(" limit=" + std::to_string(io::kMaxParts)), std::string::npos);
}

TEST(DrawingEdit, RejectsInvalidInsertions) {
  Workbook wb = Workbook::create();
  const Bytes png = Png(4, 4);
  const auto code = [&](const ImageInsertOptions& options, const Bytes& bytes) {
    auto result = insert_image(wb, 0, bytes.data(), bytes.size(), options);
    return result ? FormulonErrorCode::kOk : result.error().code;
  };
  ImageInsertOptions absolute;
  absolute.anchor_kind = AnchorKind::kAbsolute;
  EXPECT_EQ(code(absolute, png), FormulonErrorCode::kInvalidArgument);
  ImageInsertOptions negative;
  negative.row_off = -1;
  EXPECT_EQ(code(negative, png), FormulonErrorCode::kInvalidArgument);
  ImageInsertOptions huge;
  huge.width_emu = std::int64_t{1} << 31;
  EXPECT_EQ(code(huge, png), FormulonErrorCode::kInvalidArgument);
  ImageInsertOptions off_sheet;
  off_sheet.row = Sheet::kMaxRows;
  EXPECT_EQ(code(off_sheet, png), FormulonErrorCode::kInvalidArgument);
  ImageInsertOptions past_end;
  past_end.row = Sheet::kMaxRows - 1;
  past_end.height_emu = 762000;
  EXPECT_EQ(code(past_end, png), FormulonErrorCode::kInvalidArgument);
  EXPECT_EQ(code(ImageInsertOptions{}, ToBytes("not an image")), FormulonErrorCode::kIoImageUnsupported);
  Bytes oversized = Png(4, 4);
  oversized.resize(kMaxImageBytes + 1);
  EXPECT_EQ(code(ImageInsertOptions{}, oversized), FormulonErrorCode::kSecurityResourceLimit);
  EXPECT_EQ(
      insert_image(wb, 0, oversized.data(), oversized.size(), ImageInsertOptions{}).error().context(),
      "part=image_bytes requested=" + std::to_string(kMaxImageBytes + 1U) + " limit=" + std::to_string(kMaxImageBytes));
  auto bad_sheet = insert_image(wb, 3, png.data(), png.size(), ImageInsertOptions{});
  ASSERT_FALSE(static_cast<bool>(bad_sheet));
  EXPECT_EQ(bad_sheet.error().code, FormulonErrorCode::kSheetIndexOutOfRange);
  // Nothing was added by the refused insertions.
  EXPECT_TRUE(wb.passthrough_parts().empty());
  EXPECT_TRUE(wb.sheet(0).drawing_rel_target().empty());
}

}  // namespace
}  // namespace formulon
