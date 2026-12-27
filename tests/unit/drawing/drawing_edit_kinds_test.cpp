#include <algorithm>
#include <cstdint>
#include <cstdio>
#include <iterator>
#include <optional>
#include <sstream>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "chart/chart_model.h"
#include "drawing/drawing_edit.h"
#include "drawing/drawing_geometry.h"
#include "drawing/drawing_xml.h"
#include "drawing/shape_edit.h"
#include "drawing/slicer_edit.h"
#include "gtest/gtest.h"
#include "io/ooxml/package_validator.h"
#include "io/ooxml/part_dom.h"
#include "io/ooxml/part_graph.h"
#include "io/ooxml_reader.h"
#include "io/ooxml_writer.h"
#include "io/xlsb/reader.h"
#include "io/xlsb/writer.h"
#include "passthrough_part.h"
#include "pugixml.hpp"
#include "sheet.h"
#include "table.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace {

using Bytes = std::vector<std::uint8_t>;

constexpr const char* kCtDrawing = "application/vnd.openxmlformats-officedocument.drawing+xml";
constexpr const char* kImageRel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image";
constexpr const char* kHyperlinkRel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink";
constexpr const char* kDrawingPath = "xl/drawings/drawing1.xml";
constexpr const char* kRelsPath = "xl/drawings/_rels/drawing1.xml.rels";
constexpr const char* kLink = "https://example.com/";
constexpr const char* kWsDrOpen =
    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n"
    "<xdr:wsDr xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\" "
    "xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" "
    "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">";
constexpr const char* kRelsOpen =
    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n"
    "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">";

Bytes ToBytes(const std::string& s) {
  return Bytes(s.begin(), s.end());
}

Bytes Png(std::uint32_t w, std::uint32_t h) {
  Bytes b = {0x89, 'P', 'N', 'G', 0x0D, 0x0A, 0x1A, 0x0A, 0, 0, 0, 13, 'I', 'H', 'D', 'R'};
  for (std::uint32_t v : {w, h}) {
    for (int shift = 24; shift >= 0; shift -= 8) {
      b.push_back(static_cast<std::uint8_t>(v >> shift));
    }
  }
  b.insert(b.end(), {8, 6, 0, 0, 0, 0x1F, 0x15, 0xC4, 0x89});
  return b;
}

std::string Marker(const char* tag, std::uint32_t col, std::uint32_t row) {
  return std::string("<xdr:") + tag + "><xdr:col>" + std::to_string(col) +
         "</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>" + std::to_string(row) +
         "</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:" + tag + ">";
}

std::string Anchor(std::uint32_t row, const std::string& content) {
  return "<xdr:twoCellAnchor>" + Marker("from", 1, row) + Marker("to", 3, row + 3) + content +
         "<xdr:clientData/></xdr:twoCellAnchor>";
}

std::string Pic(std::uint32_t id, const char* rid) {
  return "<xdr:pic><xdr:nvPicPr><xdr:cNvPr id=\"" + std::to_string(id) + "\" name=\"Picture " + std::to_string(id - 1) +
         "\"/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed=\"" + rid +
         "\"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/>"
         "<a:ext cx=\"381000\" cy=\"762000\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></xdr:spPr>"
         "</xdr:pic>";
}

// A rectangle; `cnvpr_body` goes inside its `cNvPr`, `fill` inside its `spPr`.
std::string Sp(std::uint32_t id, const char* name, const std::string& cnvpr_body, const std::string& fill) {
  return "<xdr:sp macro=\"\" textlink=\"\"><xdr:nvSpPr><xdr:cNvPr id=\"" + std::to_string(id) + "\" name=\"" + name +
         "\">" + cnvpr_body +
         "</xdr:cNvPr><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/>"
         "<a:ext cx=\"914400\" cy=\"457200\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom>" +
         fill + "</xdr:spPr></xdr:sp>";
}

std::string Frame(std::uint32_t id, const char* uri, const std::string& data) {
  return "<xdr:graphicFrame macro=\"\"><xdr:nvGraphicFramePr><xdr:cNvPr id=\"" + std::to_string(id) +
         "\" name=\"Frame " + std::to_string(id) +
         "\"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" "
         "cy=\"0\"/></xdr:xfrm><a:graphic><a:graphicData uri=\"" +
         uri + "\">" + data + "</a:graphicData></a:graphic></xdr:graphicFrame>";
}

std::string Rel(const char* id, const char* type, const char* target, bool external = false) {
  return std::string("<Relationship Id=\"") + id + "\" Type=\"" + type + "\" Target=\"" + target + "\"" +
         (external ? " TargetMode=\"External\"" : "") + "/>";
}

const PassthroughPart* Part(const Workbook& wb, const std::string& path) {
  for (const PassthroughPart& part : wb.passthrough_parts()) {
    if (part.path == path) {
      return &part;
    }
  }
  return nullptr;
}

std::vector<Bytes> AllBytes(const Workbook& wb) {
  std::vector<Bytes> out;
  for (const PassthroughPart& part : wb.passthrough_parts()) {
    out.push_back(part.bytes);
  }
  return out;
}

Workbook RoundTrip(const Workbook& wb) {
  auto bytes = io::write_ooxml(wb);
  EXPECT_TRUE(static_cast<bool>(bytes));
  auto read = io::read_ooxml(io::ByteSpan{bytes.value().data(), bytes.value().size()});
  EXPECT_TRUE(static_cast<bool>(read));
  return std::move(read.value().workbook);
}

std::vector<DrawingObject> List(const Workbook& wb, std::size_t sheet = 0) {
  auto objects = list_drawing_objects(wb, sheet);
  EXPECT_TRUE(static_cast<bool>(objects));
  return objects ? objects.value() : std::vector<DrawingObject>{};
}

std::vector<std::uint32_t> Ids(const Workbook& wb, std::size_t sheet = 0) {
  std::vector<std::uint32_t> ids;
  for (const DrawingObject& obj : List(wb, sheet)) {
    ids.push_back(obj.object_id);
  }
  return ids;
}

std::vector<std::string> Names(const Workbook& wb, std::size_t sheet = 0) {
  std::vector<std::string> names;
  for (const DrawingObject& obj : List(wb, sheet)) {
    names.push_back(obj.name);
  }
  return names;
}

template <typename T>
FormulonErrorCode Code(const Expected<T, Error>& result) {
  return result ? FormulonErrorCode::kOk : result.error().code;
}

void ParseDrawing(const Workbook& wb, std::size_t sheet, pugi::xml_document& doc) {
  const PassthroughPart* part = Part(wb, wb.sheet(sheet).drawing_rel_target());
  ASSERT_NE(part, nullptr);
  ASSERT_TRUE(static_cast<bool>(parse_drawing_part(part->bytes, doc)));
}

std::vector<pugi::xml_node> Tops(const pugi::xml_document& doc) {
  std::vector<pugi::xml_node> tops;
  for (pugi::xml_node top = doc.document_element().first_child(); top; top = top.next_sibling()) {
    if (top.type() == pugi::node_element) {
      tops.push_back(top);
    }
  }
  return tops;
}

// Picture 2, shape 3 filled with image2.png, and shape 4 carrying an external hyperlink.
Workbook ShapeFixture() {
  const std::string drawing =
      std::string(kWsDrOpen) + Anchor(0, Pic(2, "rId1")) +
      Anchor(5, Sp(3, "Rectangle 2", "",
                   "<a:blipFill><a:blip r:embed=\"rId2\"/><a:stretch><a:fillRect/></a:stretch></a:blipFill>")) +
      Anchor(10, Sp(4, "Rectangle 3", "<a:hlinkClick r:id=\"rId3\"/>", "<a:noFill/>")) + "</xdr:wsDr>";
  const std::string rels = std::string(kRelsOpen) + Rel("rId1", kImageRel, "../media/image1.png") +
                           Rel("rId2", kImageRel, "../media/image2.png") + Rel("rId3", kHyperlinkRel, kLink, true) +
                           "</Relationships>";
  Workbook wb = Workbook::create();
  EXPECT_TRUE(static_cast<bool>(wb.add_passthrough_part(PassthroughPart(kDrawingPath, kCtDrawing, ToBytes(drawing)))));
  EXPECT_TRUE(static_cast<bool>(wb.add_passthrough_part(PassthroughPart(kRelsPath, "", ToBytes(rels)))));
  EXPECT_TRUE(static_cast<bool>(wb.add_passthrough_part(PassthroughPart("xl/media/image1.png", "", Png(40, 80)))));
  EXPECT_TRUE(static_cast<bool>(wb.add_passthrough_part(PassthroughPart("xl/media/image2.png", "", Png(10, 10)))));
  wb.set_default_content_types({{"png", "image/png"}});
  wb.sheet(0).set_drawing_rel_target(kDrawingPath);
  return wb;
}

// The relationship the `attr` attribute of the first `element` under sheet
// `sheet`'s object `id` names.
io::ooxml::DrawingRel NamedRel(const Workbook& wb, std::size_t sheet, std::uint32_t id, std::string_view element,
                               const char* attr) {
  const std::string path = wb.sheet(sheet).drawing_rel_target();
  const PassthroughPart* rels_part = Part(wb, "xl/drawings/_rels/" + path.substr(path.rfind('/') + 1) + ".rels");
  if (rels_part == nullptr) {
    ADD_FAILURE() << "no drawing rels on sheet " << sheet;
    return {};
  }
  auto rels = io::ooxml::parse_part_rels(rels_part->bytes, "xl/drawings");
  EXPECT_TRUE(static_cast<bool>(rels));
  pugi::xml_document doc;
  ParseDrawing(wb, sheet, doc);
  for (const pugi::xml_node& anchor : drawing_anchors(doc.document_element(), false)) {
    if (read_drawing_object(anchor, {}).object_id != id) {
      continue;
    }
    const pugi::xml_node node = anchor.find_node(
        [element](const pugi::xml_node& n) { return n.type() == pugi::node_element && local_name(n) == element; });
    for (const io::ooxml::DrawingRel& rel : rels.value()) {
      if (rel.id == node.attribute(attr).value()) {
        return rel;
      }
    }
  }
  ADD_FAILURE() << "no relationship for object " << id;
  return {};
}

TEST(DrawingEditKinds, ShapeRenameAndZOrderSurviveSaveAndReload) {
  Workbook wb = ShapeFixture();
  ASSERT_TRUE(static_cast<bool>(set_drawing_name(wb, 0, 3, "Photo frame")));
  ASSERT_TRUE(static_cast<bool>(set_drawing_name(wb, 0, 4, "Link")));
  ASSERT_TRUE(static_cast<bool>(set_drawing_z_order(wb, 0, 4, 0)));
  ASSERT_TRUE(static_cast<bool>(set_drawing_z_order(wb, 0, 3, 1)));
  EXPECT_EQ(Ids(wb), (std::vector<std::uint32_t>{4, 3, 2}));
  EXPECT_EQ(Names(wb), (std::vector<std::string>{"Link", "Photo frame", "Picture 1"}));
  // An unchanged order or name writes nothing.
  const std::vector<Bytes> before = AllBytes(wb);
  ASSERT_TRUE(static_cast<bool>(set_drawing_z_order(wb, 0, 3, 1)));
  ASSERT_TRUE(static_cast<bool>(set_drawing_name(wb, 0, 4, "Link")));
  EXPECT_EQ(AllBytes(wb), before);

  const Workbook reloaded = RoundTrip(wb);
  EXPECT_EQ(Ids(reloaded), (std::vector<std::uint32_t>{4, 3, 2}));
  EXPECT_EQ(Names(reloaded), (std::vector<std::string>{"Link", "Photo frame", "Picture 1"}));
  const io::ooxml::DrawingRel link = NamedRel(reloaded, 0, 4, "hlinkClick", "r:id");
  EXPECT_EQ(link.type, kHyperlinkRel);
  EXPECT_TRUE(link.external);
  EXPECT_EQ(link.target, kLink);
  const io::ooxml::DrawingRel fill = NamedRel(reloaded, 0, 3, "blip", "r:embed");
  EXPECT_EQ(fill.target, "xl/media/image2.png");
  ASSERT_NE(Part(reloaded, fill.target), nullptr);
  EXPECT_EQ(Part(reloaded, fill.target)->bytes, Png(10, 10));
}

TEST(DrawingEditKinds, ShapeStillRefusesAnchor) {
  Workbook wb = ShapeFixture();
  const std::vector<Bytes> before = AllBytes(wb);
  DrawingAnchor anchor;
  anchor.row = 20;
  EXPECT_EQ(Code(set_drawing_anchor(wb, 0, 3, anchor)), FormulonErrorCode::kInvalidArgument);
  // An id no object holds is unknown rather than of the wrong kind.
  EXPECT_EQ(Code(set_drawing_anchor(wb, 0, 99, anchor)), FormulonErrorCode::kNotFound);
  EXPECT_EQ(AllBytes(wb), before);
}

TEST(DrawingEditKinds, RemoveDrawingRemovesAShape) {
  Workbook wb = ShapeFixture();
  const std::vector<Bytes> before = AllBytes(wb);
  EXPECT_EQ(Code(remove_drawing(wb, 0, 99)), FormulonErrorCode::kNotFound);
  EXPECT_EQ(AllBytes(wb), before);
  ASSERT_TRUE(static_cast<bool>(remove_drawing(wb, 0, 3)));
  EXPECT_EQ(Ids(wb), (std::vector<std::uint32_t>{2, 4}));
  EXPECT_EQ(Code(remove_drawing(wb, 0, 3)), FormulonErrorCode::kNotFound);
}

TEST(DrawingEditKinds, ShapeSnapshotCarriesItsRelationshipsToAnotherSheet) {
  Workbook wb = ShapeFixture();
  const std::size_t other = wb.add_sheet("Other");
  for (const std::uint32_t id : {3U, 4U}) {
    auto snap = snapshot_drawing(wb, 0, id);
    ASSERT_TRUE(static_cast<bool>(snap));
    auto restored = restore_drawing(wb, other, snap.value().data(), snap.value().size(), 0);
    ASSERT_TRUE(static_cast<bool>(restored));
    EXPECT_EQ(restored.value(), id);
  }
  const auto check = [other](const Workbook& book) {
    const std::vector<DrawingObject> objects = List(book, other);
    ASSERT_EQ(objects.size(), 2U);
    EXPECT_EQ(objects[0].kind, DrawingObjectKind::kShape);
    EXPECT_EQ(objects[0].name, "Rectangle 2");
    EXPECT_EQ(objects[1].kind, DrawingObjectKind::kShape);
    EXPECT_EQ(objects[1].name, "Rectangle 3");
    const io::ooxml::DrawingRel fill = NamedRel(book, other, 3, "blip", "r:embed");
    EXPECT_EQ(fill.type, kImageRel);
    EXPECT_FALSE(fill.external);
    EXPECT_EQ(fill.target, "xl/media/image2.png");
    ASSERT_NE(Part(book, fill.target), nullptr);
    EXPECT_EQ(Part(book, fill.target)->bytes, Png(10, 10));
    const io::ooxml::DrawingRel link = NamedRel(book, other, 4, "hlinkClick", "r:id");
    EXPECT_EQ(link.type, kHyperlinkRel);
    EXPECT_TRUE(link.external);
    EXPECT_EQ(link.target, kLink);
  };
  check(wb);
  // The identical media part is shared, not copied.
  EXPECT_EQ(Part(wb, "xl/media/image3.png"), nullptr);
  check(RoundTrip(wb));
  EXPECT_EQ(Ids(wb, 0), (std::vector<std::uint32_t>{2, 3, 4}));
}

// Sheet 0's drawing relationships as "id|type|target|external", in rels order.
std::vector<std::string> Rels(const Workbook& wb) {
  auto rels = io::ooxml::parse_part_rels(Part(wb, kRelsPath)->bytes, "xl/drawings");
  EXPECT_TRUE(static_cast<bool>(rels));
  std::vector<std::string> out;
  for (const io::ooxml::DrawingRel& rel : rels ? rels.value() : std::vector<io::ooxml::DrawingRel>{}) {
    out.push_back(rel.id + "|" + rel.type + "|" + rel.target + "|" + (rel.external ? "1" : "0"));
  }
  return out;
}

TEST(DrawingEditKinds, ShapeRestoreReplacesInPlaceOrAddsACopy) {
  Workbook wb = ShapeFixture();
  auto snap = snapshot_drawing(wb, 0, 3);
  ASSERT_TRUE(static_cast<bool>(snap));
  const std::vector<std::string> rels_before = Rels(wb);
  ASSERT_TRUE(static_cast<bool>(set_drawing_name(wb, 0, 3, "Renamed")));
  ASSERT_TRUE(static_cast<bool>(set_drawing_z_order(wb, 0, 3, 2)));
  ASSERT_EQ(Ids(wb), (std::vector<std::uint32_t>{2, 4, 3}));

  auto restored = restore_drawing(wb, 0, snap.value().data(), snap.value().size(), 0);
  ASSERT_TRUE(static_cast<bool>(restored));
  EXPECT_EQ(restored.value(), 3U);
  EXPECT_EQ(Ids(wb), (std::vector<std::uint32_t>{2, 3, 4}));
  EXPECT_EQ(Names(wb), (std::vector<std::string>{"Picture 1", "Rectangle 2", "Rectangle 3"}));
  EXPECT_EQ(Rels(wb), rels_before);
  EXPECT_EQ(NamedRel(wb, 0, 3, "blip", "r:embed").target, "xl/media/image2.png");

  auto link = snapshot_drawing(wb, 0, 4);
  ASSERT_TRUE(static_cast<bool>(link));
  auto copy = restore_drawing(wb, 0, link.value().data(), link.value().size(), kDrawingRestoreNewId);
  ASSERT_TRUE(static_cast<bool>(copy));
  EXPECT_EQ(Ids(wb), (std::vector<std::uint32_t>{2, 3, 4, copy.value()}));
  EXPECT_EQ(List(wb)[3].kind, DrawingObjectKind::kShape);
  // The copy names the same hyperlink relationship.
  EXPECT_EQ(Rels(wb), rels_before);
  EXPECT_EQ(NamedRel(wb, 0, copy.value(), "hlinkClick", "r:id").target, kLink);
  const Workbook reloaded = RoundTrip(wb);
  EXPECT_EQ(Ids(reloaded), (std::vector<std::uint32_t>{2, 3, 4, copy.value()}));
}

// Sheet 0 with table Sales over A1:B3, a picture, a slicer on Product and a shape, back to front.
struct SlicerBook {
  Workbook wb = Workbook::create();
  std::uint32_t picture = 0;
  std::uint32_t slicer = 0;
  std::uint32_t shape = 0;
};

// Table Sales over A1:B3 on sheet 0, columns Product and Amount.
void AddSalesTable(Workbook& wb) {
  EXPECT_TRUE(static_cast<bool>(wb.set_cell_value(0, 0, 0, Value::text("Product"))));
  EXPECT_TRUE(static_cast<bool>(wb.set_cell_value(0, 0, 1, Value::text("Amount"))));
  EXPECT_TRUE(static_cast<bool>(wb.set_cell_value(0, 1, 0, Value::text("Widget"))));
  EXPECT_TRUE(static_cast<bool>(wb.set_cell_value(0, 1, 1, Value::number(10.0))));
  TableMetadata table;
  table.sheet_index = 0;
  table.name = "Sales";
  table.display_name = "Sales";
  table.ref = "A1:B3";
  for (const char* name : {"Product", "Amount"}) {
    TableColumn column;
    column.name = name;
    table.columns.push_back(std::move(column));
  }
  EXPECT_TRUE(static_cast<bool>(wb.add_table(std::move(table))));
}

SlicerBook MakeSlicerBook() {
  SlicerBook book;
  Workbook& wb = book.wb;
  AddSalesTable(wb);
  const Bytes png = Png(40, 80);
  auto picture = insert_image(wb, 0, png.data(), png.size(), ImageInsertOptions{});
  EXPECT_TRUE(static_cast<bool>(picture));
  SlicerSpec slicer;
  slicer.fields = slicer_field::kAnchor;
  slicer.from = AnchorPoint{3, 4, 0, 0};
  slicer.to = AnchorPoint{13, 6, 0, 0};
  auto frame = add_slicer(wb, 0, 0, 0, slicer);
  EXPECT_TRUE(static_cast<bool>(frame));
  ShapeSpec shape;
  shape.fields = shape_field::kAnchor;
  shape.anchor_kind = AnchorKind::kOneCell;
  shape.from = AnchorPoint{1, 8, 0, 0};
  shape.cx = 914400;
  shape.cy = 457200;
  auto box = insert_shape(wb, 0, shape);
  EXPECT_TRUE(static_cast<bool>(box));
  book.picture = picture ? picture.value() : 0;
  book.slicer = frame ? frame.value() : 0;
  book.shape = box ? box.value() : 0;
  return book;
}

// The slicer frame is a nested `mc:AlternateContent` whose `sle15` choice holds the frame and whose fallback a shape.
void ExpectSlicerFrame(const pugi::xml_node& top, std::uint32_t id) {
  ASSERT_TRUE(is_slicer_frame(top));
  EXPECT_EQ(anchor_cnvpr(top).attribute("id").as_uint(), id);
  const pugi::xml_node wrapper = child_local(top, "AlternateContent");
  EXPECT_STREQ(child_local(wrapper, "Choice").attribute("Requires").value(), "sle15");
  EXPECT_EQ(local_name(child_local(child_local(wrapper, "Choice"), "")), "graphicFrame");
  EXPECT_EQ(local_name(child_local(child_local(wrapper, "Fallback"), "")), "sp");
}

TEST(DrawingEditKinds, SlicerZOrderMovesTheWholeFrame) {
  SlicerBook book = MakeSlicerBook();
  Workbook& wb = book.wb;
  ASSERT_EQ(Ids(wb), (std::vector<std::uint32_t>{book.picture, book.slicer, book.shape}));
  ASSERT_TRUE(static_cast<bool>(set_drawing_z_order(wb, 0, book.slicer, 2)));
  EXPECT_EQ(Ids(wb), (std::vector<std::uint32_t>{book.picture, book.shape, book.slicer}));
  // A shape moves past the slicer too, by the same index space.
  ASSERT_TRUE(static_cast<bool>(set_drawing_z_order(wb, 0, book.shape, 0)));
  EXPECT_EQ(Ids(wb), (std::vector<std::uint32_t>{book.shape, book.picture, book.slicer}));

  const auto check = [&book](const Workbook& source) {
    EXPECT_EQ(Ids(source), (std::vector<std::uint32_t>{book.shape, book.picture, book.slicer}));
    pugi::xml_document doc;
    ParseDrawing(source, 0, doc);
    const std::vector<pugi::xml_node> tops = Tops(doc);
    ASSERT_EQ(tops.size(), 3U);
    ExpectSlicerFrame(tops[2], book.slicer);
    auto slicers = list_slicers(source, 0);
    ASSERT_TRUE(static_cast<bool>(slicers));
    ASSERT_EQ(slicers.value().size(), 1U);
    EXPECT_EQ(slicers.value()[0].name, "Product");
    EXPECT_EQ(slicers.value()[0].object.object_id, book.slicer);
  };
  check(wb);
  Workbook reloaded = RoundTrip(wb);
  check(reloaded);
  ASSERT_TRUE(static_cast<bool>(set_drawing_z_order(reloaded, 0, book.slicer, 0)));
  EXPECT_EQ(Ids(reloaded), (std::vector<std::uint32_t>{book.slicer, book.shape, book.picture}));
  pugi::xml_document doc;
  ParseDrawing(reloaded, 0, doc);
  ExpectSlicerFrame(Tops(doc)[0], book.slicer);
}

TEST(DrawingEditKinds, ManySlicersEachListWithTheirOwnFrame) {
  constexpr std::size_t kColumns = 96;
  Workbook wb = Workbook::create();
  TableMetadata table;
  table.sheet_index = 0;
  table.name = "Wide";
  table.display_name = "Wide";
  for (std::size_t c = 0; c < kColumns; ++c) {
    const std::string name = "C" + std::to_string(c);
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0, 0, static_cast<std::uint32_t>(c), Value::text(name))));
    TableColumn column;
    column.name = name;
    table.columns.push_back(std::move(column));
  }
  table.ref = "A1:CR2";
  ASSERT_TRUE(static_cast<bool>(wb.add_table(std::move(table))));
  std::vector<std::uint32_t> ids;
  for (std::size_t c = 0; c < kColumns; ++c) {
    SlicerSpec spec;
    spec.fields = slicer_field::kAnchor;
    const auto row = static_cast<std::uint32_t>(3U + 5U * c);
    spec.from = AnchorPoint{row, 1, 0, 0};
    spec.to = AnchorPoint{row + 4U, 3, 0, 0};
    auto id = add_slicer(wb, 0, 0, c, spec);
    ASSERT_TRUE(static_cast<bool>(id)) << c;
    ids.push_back(id.value());
  }
  auto slicers = list_slicers(wb, 0);
  ASSERT_TRUE(static_cast<bool>(slicers));
  ASSERT_EQ(slicers.value().size(), kColumns);
  for (std::size_t c = 0; c < kColumns; ++c) {
    const SlicerInfo& info = slicers.value()[c];
    EXPECT_EQ(info.name, "C" + std::to_string(c));
    EXPECT_EQ(info.column_name, "C" + std::to_string(c));
    EXPECT_EQ(info.object.object_id, ids[c]) << c;
  }
}

// Two anchors naming the same slicer: the first in document order is its frame, and the renamed one frames nothing.
TEST(DrawingEditKinds, SlicerNameOnTwoAnchorsResolvesToTheFirst) {
  Workbook wb = Workbook::create();
  AddSalesTable(wb);
  std::vector<std::uint32_t> ids;
  for (std::size_t c = 0; c < 2; ++c) {
    SlicerSpec spec;
    spec.fields = slicer_field::kAnchor;
    spec.from = AnchorPoint{static_cast<std::uint32_t>(3U + 10U * c), 4, 0, 0};
    spec.to = AnchorPoint{static_cast<std::uint32_t>(12U + 10U * c), 6, 0, 0};
    auto id = add_slicer(wb, 0, 0, c, spec);
    ASSERT_TRUE(static_cast<bool>(id));
    ids.push_back(id.value());
  }
  pugi::xml_document doc;
  ParseDrawing(wb, 0, doc);
  const std::vector<pugi::xml_node> tops = Tops(doc);
  ASSERT_EQ(tops.size(), 2U);
  pugi::xml_node second = find_descendant(tops[1], "slicer");
  ASSERT_STREQ(second.attribute("name").value(), "Amount");
  second.attribute("name").set_value("Product");
  std::ostringstream xml;
  doc.save(xml, "", pugi::format_raw);
  const std::string text = xml.str();
  ASSERT_TRUE(static_cast<bool>(
      wb.replace_passthrough_part(wb.sheet(0).drawing_rel_target(), Bytes(text.begin(), text.end()))));

  auto slicers = list_slicers(wb, 0);
  ASSERT_TRUE(static_cast<bool>(slicers));
  ASSERT_EQ(slicers.value().size(), 2U);
  EXPECT_EQ(slicers.value()[0].name, "Product");
  EXPECT_EQ(slicers.value()[0].object.object_id, ids[0]);
  EXPECT_EQ(slicers.value()[1].name, "Amount");
  EXPECT_EQ(slicers.value()[1].object.object_id, 0U);
}

TEST(DrawingEditKinds, SlicerFrameUsesThePrefixesTheDrawingBinds) {
  Workbook wb = Workbook::create();
  AddSalesTable(wb);
  const std::string drawing =
      "<d:wsDr xmlns:d=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\" "
      "xmlns:g=\"http://schemas.openxmlformats.org/drawingml/2006/main\" xmlns:xdr=\"urn:foreign-xdr\" "
      "xmlns:a=\"urn:foreign-a\"></d:wsDr>";
  ASSERT_TRUE(static_cast<bool>(wb.add_passthrough_part(PassthroughPart(kDrawingPath, kCtDrawing, ToBytes(drawing)))));
  ASSERT_TRUE(static_cast<bool>(
      wb.add_passthrough_part(PassthroughPart(kRelsPath, "", ToBytes(std::string(kRelsOpen) + "</Relationships>")))));
  wb.sheet(0).set_drawing_rel_target(kDrawingPath);
  SlicerSpec spec;
  spec.fields = slicer_field::kAnchor;
  spec.from = AnchorPoint{3, 4, 0, 0};
  spec.to = AnchorPoint{13, 6, 0, 0};
  auto frame = add_slicer(wb, 0, 0, 0, spec);
  ASSERT_TRUE(static_cast<bool>(frame));

  const PassthroughPart* part = Part(wb, kDrawingPath);
  ASSERT_NE(part, nullptr);
  const std::string xml(part->bytes.begin(), part->bytes.end());
  EXPECT_EQ(xml.find("<xdr:"), std::string::npos) << xml;
  EXPECT_EQ(xml.find("<a:"), std::string::npos) << xml;
  EXPECT_NE(xml.find("<d:twoCellAnchor editAs=\"oneCell\"><d:from>"), std::string::npos) << xml;
  EXPECT_NE(xml.find("<g:graphicData "), std::string::npos) << xml;
  pugi::xml_document doc;
  ParseDrawing(wb, 0, doc);
  const std::vector<pugi::xml_node> tops = Tops(doc);
  ASSERT_EQ(tops.size(), 1U);
  ExpectSlicerFrame(tops[0], frame.value());
  EXPECT_STREQ(doc.document_element().attribute("xmlns:xdr").value(), "urn:foreign-xdr");
  EXPECT_STREQ(doc.document_element().attribute("xmlns:a").value(), "urn:foreign-a");
}

TEST(DrawingEditKinds, RemoveDrawingRemovesASlicerWithItsFrame) {
  SlicerBook book = MakeSlicerBook();
  Workbook& wb = book.wb;
  ASSERT_TRUE(static_cast<bool>(remove_drawing(wb, 0, book.slicer)));
  EXPECT_EQ(Ids(wb), (std::vector<std::uint32_t>{book.picture, book.shape}));
  EXPECT_TRUE(list_slicers(wb, 0).value().empty());
  EXPECT_EQ(Code(remove_drawing(wb, 0, book.slicer)), FormulonErrorCode::kNotFound);
}

// The listed object with `id`, or a default one.
DrawingObject ObjectWithId(const Workbook& wb, std::uint32_t id) {
  for (const DrawingObject& obj : List(wb)) {
    if (obj.object_id == id) {
      return obj;
    }
  }
  ADD_FAILURE() << "no object " << id;
  return DrawingObject{};
}

TEST(DrawingEditKinds, UpdateDrawingWritesHiddenAndDescriptionForEveryKind) {
  SlicerBook book = MakeSlicerBook();
  Workbook& wb = book.wb;
  for (const std::uint32_t id : {book.picture, book.slicer, book.shape}) {
    DrawingCommonPatch patch;
    patch.hidden = true;
    patch.description = "Object " + std::to_string(id);
    ASSERT_TRUE(static_cast<bool>(update_drawing(wb, 0, id, patch))) << id;
  }
  DrawingCommonPatch rename;
  rename.name = "Logo";
  ASSERT_TRUE(static_cast<bool>(update_drawing(wb, 0, book.picture, rename)));
  rename.name = "Box";
  ASSERT_TRUE(static_cast<bool>(update_drawing(wb, 0, book.shape, rename)));

  const Workbook reloaded = RoundTrip(wb);
  for (const std::uint32_t id : {book.picture, book.slicer, book.shape}) {
    const DrawingObject obj = ObjectWithId(reloaded, id);
    EXPECT_TRUE(obj.hidden) << id;
    EXPECT_EQ(obj.descr, "Object " + std::to_string(id));
  }
  EXPECT_EQ(ObjectWithId(reloaded, book.picture).name, "Logo");
  EXPECT_EQ(ObjectWithId(reloaded, book.shape).name, "Box");
  // Both branches of the slicer's `mc:AlternateContent` carry the flags.
  pugi::xml_document doc;
  ParseDrawing(reloaded, 0, doc);
  std::size_t flagged = 0;
  doc.document_element().find_node([&](const pugi::xml_node& node) {
    if (node.type() == pugi::node_element && local_name(node) == "cNvPr" &&
        node.attribute("id").as_uint() == book.slicer) {
      EXPECT_STREQ(node.attribute("hidden").value(), "1");
      ++flagged;
    }
    return false;
  });
  EXPECT_EQ(flagged, 2U);
}

TEST(DrawingEditKinds, UpdateDrawingLeavesUnsetFieldsAndRefusesAsAWhole) {
  SlicerBook book = MakeSlicerBook();
  Workbook& wb = book.wb;
  DrawingCommonPatch describe;
  describe.description = "Sales logo";
  ASSERT_TRUE(static_cast<bool>(update_drawing(wb, 0, book.picture, describe)));
  const DrawingObject before = ObjectWithId(wb, book.picture);
  EXPECT_EQ(before.descr, "Sales logo");
  EXPECT_FALSE(before.hidden);

  // Only the start row moves; name, description and the rest of the anchor stay.
  DrawingCommonPatch move;
  move.anchor.from_row = 20;
  ASSERT_TRUE(static_cast<bool>(update_drawing(wb, 0, book.picture, move)));
  const DrawingObject moved = ObjectWithId(wb, book.picture);
  EXPECT_EQ(moved.from.row, 20U);
  EXPECT_EQ(moved.from.col, before.from.col);
  EXPECT_EQ(moved.anchor_kind, before.anchor_kind);
  EXPECT_EQ(moved.cx, before.cx);
  EXPECT_EQ(moved.name, before.name);
  EXPECT_EQ(moved.descr, "Sales logo");

  DrawingCommonPatch clear;
  clear.description = "";
  ASSERT_TRUE(static_cast<bool>(update_drawing(wb, 0, book.picture, clear)));
  EXPECT_TRUE(ObjectWithId(wb, book.picture).descr.empty());

  const std::vector<Bytes> unchanged = AllBytes(wb);
  DrawingCommonPatch bad;
  bad.hidden = true;
  bad.anchor.to_row = 30;  // The picture is one-cell.
  EXPECT_EQ(Code(update_drawing(wb, 0, book.picture, bad)), FormulonErrorCode::kInvalidArgument);
  DrawingCommonPatch empty_name;
  empty_name.name = "";
  EXPECT_EQ(Code(update_drawing(wb, 0, book.shape, empty_name)), FormulonErrorCode::kInvalidArgument);
  DrawingCommonPatch slicer_name;
  slicer_name.name = "Renamed";
  EXPECT_EQ(Code(update_drawing(wb, 0, book.slicer, slicer_name)), FormulonErrorCode::kPreconditionFailed);
  DrawingCommonPatch one_cell_slicer;
  one_cell_slicer.anchor.kind = AnchorKind::kOneCell;
  EXPECT_EQ(Code(update_drawing(wb, 0, book.slicer, one_cell_slicer)), FormulonErrorCode::kInvalidArgument);
  EXPECT_EQ(Code(update_drawing(wb, 0, 99, describe)), FormulonErrorCode::kNotFound);
  EXPECT_EQ(AllBytes(wb), unchanged);
}

TEST(DrawingEditKinds, UpdateDrawingMergesShapeAndSlicerAnchors) {
  SlicerBook book = MakeSlicerBook();
  Workbook& wb = book.wb;
  DrawingCommonPatch shape;
  shape.anchor.from_col = 10;
  shape.anchor.width_emu = 457200;
  ASSERT_TRUE(static_cast<bool>(update_drawing(wb, 0, book.shape, shape)));
  const DrawingObject box = ObjectWithId(wb, book.shape);
  EXPECT_EQ(box.from.col, 10U);
  EXPECT_EQ(box.from.row, 1U);
  EXPECT_EQ(box.cx, 457200);
  EXPECT_EQ(box.cy, 457200);

  DrawingCommonPatch slicer;
  slicer.anchor.to_row = 20;
  slicer.hidden = true;
  ASSERT_TRUE(static_cast<bool>(update_drawing(wb, 0, book.slicer, slicer)));
  auto slicers = list_slicers(wb, 0);
  ASSERT_TRUE(static_cast<bool>(slicers));
  ASSERT_EQ(slicers.value().size(), 1U);
  EXPECT_EQ(slicers.value()[0].object.from.row, 3U);
  EXPECT_EQ(slicers.value()[0].object.to.row, 20U);
  EXPECT_EQ(slicers.value()[0].object.to.col, 6U);
  EXPECT_TRUE(slicers.value()[0].object.hidden);
}

TEST(DrawingEditKinds, SlicerRefusesAnchorRenameAndSnapshot) {
  SlicerBook book = MakeSlicerBook();
  Workbook& wb = book.wb;
  const std::vector<Bytes> before = AllBytes(wb);
  DrawingAnchor anchor;
  anchor.row = 20;
  EXPECT_EQ(Code(set_drawing_anchor(wb, 0, book.slicer, anchor)), FormulonErrorCode::kInvalidArgument);
  EXPECT_EQ(Code(set_drawing_name(wb, 0, book.slicer, "Renamed")), FormulonErrorCode::kInvalidArgument);
  EXPECT_EQ(Code(snapshot_drawing(wb, 0, book.slicer)), FormulonErrorCode::kInvalidArgument);
  EXPECT_EQ(AllBytes(wb), before);
  EXPECT_EQ(list_slicers(wb, 0).value().size(), 1U);
}

constexpr const char* kSlicerUri = "http://schemas.microsoft.com/office/drawing/2010/slicer";

// Picture 2, slicer 3 wrapped whole in a top-level `mc:AlternateContent`, and a diagram frame 4.
Workbook WrappedSlicerFixture() {
  const std::string slicer =
      Frame(3, kSlicerUri, std::string("<sle:slicer xmlns:sle=\"") + kSlicerUri + "\" name=\"Product\"/>");
  const std::string wrapped =
      "<mc:AlternateContent xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\"><mc:Choice "
      "xmlns:sle15=\"http://schemas.microsoft.com/office/drawing/2012/slicer\" Requires=\"sle15\">" +
      Anchor(5, slicer) + "</mc:Choice><mc:Fallback>" + Anchor(5, Sp(3, "Product", "", "")) +
      "</mc:Fallback></mc:AlternateContent>";
  const std::string diagram = Anchor(10, Frame(4, "http://schemas.openxmlformats.org/drawingml/2006/diagram", ""));
  const std::string drawing = std::string(kWsDrOpen) + Anchor(0, Pic(2, "rId1")) + wrapped + diagram + "</xdr:wsDr>";
  const std::string rels = std::string(kRelsOpen) + Rel("rId1", kImageRel, "../media/image1.png") + "</Relationships>";
  Workbook wb = Workbook::create();
  EXPECT_TRUE(static_cast<bool>(wb.add_passthrough_part(PassthroughPart(kDrawingPath, kCtDrawing, ToBytes(drawing)))));
  EXPECT_TRUE(static_cast<bool>(wb.add_passthrough_part(PassthroughPart(kRelsPath, "", ToBytes(rels)))));
  EXPECT_TRUE(static_cast<bool>(wb.add_passthrough_part(PassthroughPart("xl/media/image1.png", "", Png(40, 80)))));
  wb.set_default_content_types({{"png", "image/png"}});
  wb.sheet(0).set_drawing_rel_target(kDrawingPath);
  return wb;
}

TEST(DrawingEditKinds, WrappedSlicerMovesWithItsFallback) {
  Workbook wb = WrappedSlicerFixture();
  ASSERT_EQ(Ids(wb), (std::vector<std::uint32_t>{2, 3, 4}));
  ASSERT_TRUE(static_cast<bool>(set_drawing_z_order(wb, 0, 3, 2)));
  EXPECT_EQ(Ids(wb), (std::vector<std::uint32_t>{2, 4, 3}));
  ASSERT_TRUE(static_cast<bool>(set_drawing_z_order(wb, 0, 3, 0)));
  EXPECT_EQ(Ids(wb), (std::vector<std::uint32_t>{3, 2, 4}));
  pugi::xml_document doc;
  ParseDrawing(wb, 0, doc);
  const std::vector<pugi::xml_node> tops = Tops(doc);
  ASSERT_EQ(tops.size(), 3U);
  EXPECT_EQ(local_name(tops[0]), "AlternateContent");
  EXPECT_STREQ(child_local(tops[0], "Choice").attribute("Requires").value(), "sle15");
  EXPECT_TRUE(is_slicer_frame(child_local(child_local(tops[0], "Choice"), "twoCellAnchor")));
  EXPECT_EQ(local_name(anchor_content(child_local(child_local(tops[0], "Fallback"), "twoCellAnchor"))), "sp");
  EXPECT_EQ(drawing_anchors(doc.document_element(), true).size(), 4U);

  // Only the slicer uri makes a graphic frame orderable or keeps it from the other edits.
  const std::vector<Bytes> before = AllBytes(wb);
  EXPECT_EQ(Code(set_drawing_z_order(wb, 0, 4, 0)), FormulonErrorCode::kInvalidArgument);
  EXPECT_EQ(Code(set_drawing_name(wb, 0, 3, "Renamed")), FormulonErrorCode::kInvalidArgument);
  EXPECT_EQ(Code(snapshot_drawing(wb, 0, 3)), FormulonErrorCode::kInvalidArgument);
  EXPECT_EQ(Code(remove_drawing(wb, 0, 3)), FormulonErrorCode::kInvalidArgument);
  EXPECT_EQ(AllBytes(wb), before);

  const Workbook reloaded = RoundTrip(wb);
  EXPECT_EQ(Ids(reloaded), (std::vector<std::uint32_t>{3, 2, 4}));
}

// The listed shape with `id`, or a default one.
ShapeInfo ShapeWithId(const Workbook& wb, std::uint32_t id) {
  auto shapes = list_shapes(wb, 0);
  EXPECT_TRUE(static_cast<bool>(shapes));
  if (shapes) {
    for (const ShapeInfo& shape : shapes.value()) {
      if (shape.object.object_id == id) {
        return shape;
      }
    }
  }
  ADD_FAILURE() << "no shape " << id;
  return ShapeInfo{};
}

ShapeSpec OneCellShape(std::string prst) {
  ShapeSpec spec;
  spec.fields = shape_field::kAnchor | shape_field::kPrst;
  spec.prst = std::move(prst);
  spec.anchor_kind = AnchorKind::kOneCell;
  spec.from = AnchorPoint{1, 1, 0, 0};
  spec.cx = 914400;
  spec.cy = 457200;
  return spec;
}

DrawingColor Rgb(std::uint32_t argb) {
  DrawingColor color;
  color.base.kind = ColorSpec::Kind::kRgb;
  color.base.rgb = argb;
  return color;
}

TEST(ShapeUpdateAtomic, InvalidKindPatchLeavesNameUnchanged) {
  SlicerBook book = MakeSlicerBook();
  Workbook& wb = book.wb;
  const std::string before = ObjectWithId(wb, book.shape).name;
  DrawingCommonPatch common;
  common.name = std::string("Renamed");
  ShapeSpec bad;
  bad.paint_line.width_pt = ChartPatchField<double>::Set(-1.0);
  EXPECT_EQ(Code(update_shape(wb, 0, book.shape, &common, &bad)), FormulonErrorCode::kInvalidArgument);
  EXPECT_EQ(ObjectWithId(wb, book.shape).name, before);

  EXPECT_TRUE(static_cast<bool>(update_shape(wb, 0, book.shape, nullptr, nullptr)));
  ShapeSpec width;
  width.paint_line.width_pt = ChartPatchField<double>::Set(1.0);
  ASSERT_TRUE(static_cast<bool>(update_shape(wb, 0, book.shape, &common, &width)));
  EXPECT_EQ(ObjectWithId(wb, book.shape).name, "Renamed");
  EXPECT_EQ(ShapeWithId(wb, book.shape).paint_line.width_emu, std::optional<std::int64_t>(12700));
}

TEST(SlicerUpdateAtomic, InvalidKindPatchLeavesHiddenUnchanged) {
  SlicerBook book = MakeSlicerBook();
  Workbook& wb = book.wb;
  ASSERT_FALSE(ObjectWithId(wb, book.slicer).hidden);
  DrawingCommonPatch common;
  common.hidden = true;
  SlicerSpec bad;
  bad.fields = slicer_field::kColumnCount;
  bad.column_count = 0;
  EXPECT_EQ(Code(update_slicer(wb, 0, book.slicer, &common, &bad)), FormulonErrorCode::kInvalidArgument);
  EXPECT_FALSE(ObjectWithId(wb, book.slicer).hidden);

  SlicerSpec columns;
  columns.fields = slicer_field::kColumnCount;
  columns.column_count = 2;
  ASSERT_TRUE(static_cast<bool>(update_slicer(wb, 0, book.slicer, &common, &columns)));
  EXPECT_TRUE(ObjectWithId(wb, book.slicer).hidden);
  auto slicers = list_slicers(wb, 0);
  ASSERT_TRUE(static_cast<bool>(slicers));
  ASSERT_EQ(slicers.value().size(), 1U);
  EXPECT_EQ(slicers.value()[0].column_count, 2U);
  EXPECT_EQ(Code(update_slicer(wb, 0, book.shape, &common, &columns)), FormulonErrorCode::kNotFound);
}

// Slicer integers read as SpreadsheetML unsigned: plain digits; `+N` reads as absent.
TEST(SlicerRead, IntegersTakePlainDigits) {
  SlicerBook book = MakeSlicerBook();
  Workbook& wb = book.wb;
  std::string path;
  std::string xml;
  for (const PassthroughPart& part : wb.passthrough_parts()) {
    if (part.path.rfind("xl/slicers/", 0) == 0) {
      path = part.path;
      xml.assign(part.bytes.begin(), part.bytes.end());
    }
  }
  ASSERT_FALSE(path.empty());
  const std::size_t height = xml.find(" rowHeight=\"");
  ASSERT_NE(height, std::string::npos);
  const std::size_t end = xml.find('"', height + 12);
  const auto read_with = [&](const std::string& attrs) {
    const std::string edited = xml.substr(0, height) + attrs + xml.substr(end + 1);
    EXPECT_TRUE(
        static_cast<bool>(wb.replace_passthrough_part(path, std::vector<std::uint8_t>(edited.begin(), edited.end()))));
    auto slicers = list_slicers(wb, 0);
    EXPECT_TRUE(static_cast<bool>(slicers));
    return slicers && slicers.value().size() == 1U ? slicers.value()[0] : SlicerInfo{};
  };
  const SlicerInfo plain = read_with(" columnCount=\"3\" rowHeight=\"241300\"");
  EXPECT_EQ(plain.column_count, 3U);
  EXPECT_EQ(plain.row_height, 241300);
  const SlicerInfo signed_form = read_with(" columnCount=\"+3\" rowHeight=\" 241300\"");
  EXPECT_EQ(signed_form.column_count, 1U);
  EXPECT_EQ(signed_form.row_height, 0);
}

// The unrotated `a:xfrm` of drawing object `id`: off x, off y, ext cx, ext cy.
std::vector<long long> XfrmOf(const Workbook& wb, std::uint32_t id) {
  const PassthroughPart* part = io::ooxml::find_passthrough_part(wb, kDrawingPath);
  EXPECT_NE(part, nullptr);
  pugi::xml_document doc;
  if (part == nullptr || !doc.load_buffer(part->bytes.data(), part->bytes.size())) {
    return {};
  }
  const std::string xpath = "//*[local-name()='cNvPr'][@id='" + std::to_string(id) + "']/../..";
  const pugi::xml_node content = doc.select_node(xpath.c_str()).node();
  const pugi::xml_node xfrm = content.select_node(".//*[local-name()='xfrm']").node();
  const pugi::xml_node off = xfrm.select_node("*[local-name()='off']").node();
  const pugi::xml_node ext = xfrm.select_node("*[local-name()='ext']").node();
  return {off.attribute("x").as_llong(), off.attribute("y").as_llong(), ext.attribute("cx").as_llong(),
          ext.attribute("cy").as_llong()};
}

TEST(ShapeAnchorEdit, RotatedShapeKeepsItsUnrotatedFrameCentredInTheBox) {
  Workbook wb = Workbook::create();
  auto id = insert_shape(wb, 0, OneCellShape("rect"));
  ASSERT_TRUE(static_cast<bool>(id));
  // Unrotated, the frame starts at the box origin (the from marker's corner).
  const std::vector<long long> origin = XfrmOf(wb, id.value());
  ASSERT_EQ(origin.size(), 4U);
  ShapeSpec rotate;
  rotate.fields = shape_field::kRotation;
  rotate.rotation = 90 * 60000;
  ASSERT_TRUE(static_cast<bool>(update_shape(wb, 0, id.value(), rotate)));
  // The box (the anchor's ext) is 1000000 wide and 300000 tall; the quarter-turned frame is its transpose.
  ShapeSpec move = OneCellShape("rect");
  move.fields = shape_field::kAnchor;
  move.cx = 1000000;
  move.cy = 300000;
  ASSERT_TRUE(static_cast<bool>(update_shape(wb, 0, id.value(), move)));
  const std::vector<long long> after = XfrmOf(wb, id.value());
  ASSERT_EQ(after.size(), 4U);
  EXPECT_EQ(after[2], 300000);
  EXPECT_EQ(after[3], 1000000);
  // The from marker is unchanged, so the frame sits half the size difference inside the same box.
  EXPECT_EQ(after[0], origin[0] + 350000);
  EXPECT_EQ(after[1], origin[1] - 350000);
}

bool SamePoint(const AnchorPoint& a, const AnchorPoint& b) {
  return a.row == b.row && a.col == b.col && a.row_off == b.row_off && a.col_off == b.col_off;
}

TEST(ShapeAnchorEdit, TwoCellEndBeforeStartInOneCellIsKeptWithZeroExtent) {
  // Excel 16.118 opens such an anchor, draws the inverted axis with extent 0 at `from`, and saves it as read.
  Workbook wb = Workbook::create();
  auto id = insert_shape(wb, 0, OneCellShape("rect"));
  ASSERT_TRUE(static_cast<bool>(id));
  const Geometry geo(wb, wb.sheet(0));
  ShapeSpec box = OneCellShape("rect");
  box.fields = shape_field::kAnchor;
  box.anchor_kind = AnchorKind::kTwoCell;
  box.from = AnchorPoint{1, 2, 0, 500000};
  box.to = AnchorPoint{3, 2, 0, 100000};
  ASSERT_TRUE(static_cast<bool>(update_shape(wb, 0, id.value(), box)));
  DrawingObject obj = ShapeWithId(wb, id.value()).object;
  EXPECT_TRUE(SamePoint(obj.from, box.from));
  EXPECT_TRUE(SamePoint(obj.to, box.to));
  EXPECT_EQ(XfrmOf(wb, id.value()),
            (std::vector<long long>{geo.point_offset(false, box.from), geo.point_offset(true, box.from), 0,
                                    geo.span(true, box.from, box.to)}));
  // The anchor merge keeps a same-row inversion as given.
  DrawingCommonPatch patch;
  patch.anchor.from_row = 2U;
  patch.anchor.from_col = 1U;
  patch.anchor.from_row_off = 150000;
  patch.anchor.from_col_off = 0;
  patch.anchor.to_row = 2U;
  patch.anchor.to_col = 3U;
  patch.anchor.to_row_off = 50000;
  patch.anchor.to_col_off = 0;
  ASSERT_TRUE(static_cast<bool>(update_drawing(wb, 0, id.value(), patch)));
  obj = ShapeWithId(wb, id.value()).object;
  EXPECT_TRUE(SamePoint(obj.from, AnchorPoint{2, 1, 150000, 0}));
  EXPECT_TRUE(SamePoint(obj.to, AnchorPoint{2, 3, 50000, 0}));
  EXPECT_EQ(XfrmOf(wb, id.value())[3], 0);
  ShapeSpec fresh = box;
  fresh.fields |= shape_field::kPrst;
  auto added = insert_shape(wb, 0, fresh);
  ASSERT_TRUE(static_cast<bool>(added));
  EXPECT_TRUE(SamePoint(ShapeWithId(wb, added.value()).object.to, box.to));
  EXPECT_EQ(XfrmOf(wb, added.value())[2], 0);
}

TEST(ShapeAnchorEdit, SlicerFrameKeepsAnInOneCellInversionAndRefusesAnEarlierCell) {
  SlicerBook book = MakeSlicerBook();
  Workbook& wb = book.wb;
  DrawingCommonPatch patch;
  patch.anchor.from_col_off = 500000;
  patch.anchor.to_col = 4U;
  patch.anchor.to_col_off = 100000;
  ASSERT_TRUE(static_cast<bool>(update_drawing(wb, 0, book.slicer, patch)));
  auto slicers = list_slicers(wb, 0);
  ASSERT_TRUE(static_cast<bool>(slicers));
  ASSERT_EQ(slicers.value().size(), 1U);
  EXPECT_TRUE(SamePoint(slicers.value()[0].object.from, AnchorPoint{3, 4, 0, 500000}));
  EXPECT_TRUE(SamePoint(slicers.value()[0].object.to, AnchorPoint{13, 4, 0, 100000}));
  // The fallback shape's box takes the drawn extent, never a negative width.
  const PassthroughPart* part = io::ooxml::find_passthrough_part(wb, kDrawingPath);
  ASSERT_NE(part, nullptr);
  pugi::xml_document doc;
  ASSERT_TRUE(doc.load_buffer(part->bytes.data(), part->bytes.size()));
  const pugi::xml_node ext = doc.select_node("//*[local-name()='Fallback']//*[local-name()='ext']").node();
  ASSERT_TRUE(ext);
  EXPECT_EQ(ext.attribute("cx").as_llong(), 0);
  const std::vector<Bytes> before = AllBytes(wb);
  patch.anchor.to_col = 3U;
  EXPECT_EQ(Code(update_drawing(wb, 0, book.slicer, patch)), FormulonErrorCode::kInvalidArgument);
  EXPECT_EQ(AllBytes(wb), before);
}

TEST(ShapeAnchorEdit, ExcelWrittenInOneCellInversionsReadWithZeroExtentAndSaveVerbatim) {
  for (const char* name : {"same_col", "same_row", "both"}) {
    const std::string path = std::string(FORMULON_FIXTURES_DIR) + "/excel/shapes/inverted_anchor_" + name + ".xlsx";
    Bytes bytes;
    if (FILE* file = std::fopen(path.c_str(), "rb")) {
      for (int c = std::fgetc(file); c != EOF; c = std::fgetc(file)) {
        bytes.push_back(static_cast<std::uint8_t>(c));
      }
      std::fclose(file);
    }
    auto read = io::read_ooxml(io::ByteSpan{bytes.data(), bytes.size()});
    ASSERT_TRUE(static_cast<bool>(read)) << name;
    const Workbook& wb = read.value().workbook;
    // C2_rect, id 2, is the re-anchored shape.
    const DrawingObject obj = ObjectWithId(wb, 2);
    const Geometry geo(wb, wb.sheet(0));
    const bool cols = std::string_view(name) != "same_row";
    const bool rows = std::string_view(name) != "same_col";
    EXPECT_EQ(geo.span(false, obj.from, obj.to) == 0, cols) << name;
    EXPECT_EQ(geo.span(true, obj.from, obj.to) == 0, rows) << name;
    const Workbook reloaded = RoundTrip(wb);
    const DrawingObject back = ObjectWithId(reloaded, 2);
    EXPECT_TRUE(SamePoint(back.from, obj.from)) << name;
    EXPECT_TRUE(SamePoint(back.to, obj.to)) << name;
  }
}

Workbook ReadFixtureBook(const std::string& relative) {
  const std::string path = std::string(FORMULON_FIXTURES_DIR) + "/excel/" + relative;
  Bytes bytes;
  if (FILE* file = std::fopen(path.c_str(), "rb")) {
    for (int c = std::fgetc(file); c != EOF; c = std::fgetc(file)) {
      bytes.push_back(static_cast<std::uint8_t>(c));
    }
    std::fclose(file);
  }
  auto read = io::read_ooxml(io::ByteSpan{bytes.data(), bytes.size()});
  EXPECT_TRUE(static_cast<bool>(read)) << relative;
  return read ? std::move(read.value().workbook) : Workbook::create();
}

TEST(ShapeAnchorEdit, QuarterTurnReboxesTheAnchorAboutTheFrameCentre) {
  // Excel 16.118 keeps the unrotated frame and moves the anchor to the rotated box, centred on the frame.
  Workbook wb = ReadFixtureBook("drawing_rotate_anchor/base.xlsx");
  // The books come from Mac Excel ja-JP, whose display geometry places the cells.
  wb.set_excel_profile(mac_365_ja_jp_profile());
  const Workbook excel = ReadFixtureBook("drawing_rotate_anchor/rotated_excel.xlsx");
  const DrawingObject before = ObjectWithId(wb, 2);
  const std::vector<long long> frame = XfrmOf(wb, 2);
  ShapeSpec rotate;
  rotate.fields = shape_field::kRotation;
  rotate.rotation = 90 * 60000;
  ASSERT_TRUE(static_cast<bool>(update_shape(wb, 0, 2, rotate)));
  const DrawingObject expected = ObjectWithId(excel, 2);
  const DrawingObject after = ObjectWithId(wb, 2);
  EXPECT_TRUE(SamePoint(after.from, expected.from));
  EXPECT_TRUE(SamePoint(after.to, expected.to));
  EXPECT_EQ(XfrmOf(wb, 2), XfrmOf(excel, 2));
  EXPECT_EQ(XfrmOf(wb, 2), frame);
  // A further turn that keeps the box orientation leaves the anchor alone; turning back restores it.
  rotate.rotation = 270 * 60000;
  ASSERT_TRUE(static_cast<bool>(update_shape(wb, 0, 2, rotate)));
  EXPECT_TRUE(SamePoint(ObjectWithId(wb, 2).from, expected.from));
  EXPECT_TRUE(SamePoint(ObjectWithId(wb, 2).to, expected.to));
  rotate.rotation = 0;
  ASSERT_TRUE(static_cast<bool>(update_shape(wb, 0, 2, rotate)));
  EXPECT_TRUE(SamePoint(ObjectWithId(wb, 2).from, before.from));
  EXPECT_TRUE(SamePoint(ObjectWithId(wb, 2).to, before.to));
  EXPECT_EQ(XfrmOf(wb, 2), frame);
}

// Every off / ext / chOff / chExt value of the drawing part, in document order.
std::vector<long long> AllFrameValues(const Workbook& wb) {
  std::vector<long long> values;
  const PassthroughPart* part = io::ooxml::find_passthrough_part(wb, kDrawingPath);
  pugi::xml_document doc;
  if (part == nullptr || !doc.load_buffer(part->bytes.data(), part->bytes.size())) {
    return values;
  }
  for (const pugi::xpath_node& n : doc.select_nodes("//*[local-name()='xfrm']/*")) {
    for (const char* attr : {"x", "y", "cx", "cy"}) {
      if (const pugi::xml_attribute a = n.node().attribute(attr)) {
        values.push_back(a.as_llong());
      }
    }
  }
  return values;
}

TEST(ShapeAnchorEdit, RowAndColumnEditsMoveAGroupsFrameWithItsAnchorButNotAShapes) {
  // Excel 16.118 moves a moved group's own off by the lines inserted or deleted before it, turned a quarter or not;
  // a shape's frame and the group's child frame stay as stored.
  for (const char* book : {"turned", "flat"}) {
    for (const char* edit : {"insrow", "inscol", "delrow", "delcol"}) {
      SCOPED_TRACE(std::string(book) + " " + edit);
      Workbook wb = ReadFixtureBook(std::string("drawing_group_move/") + book + ".xlsx");
      wb.set_excel_profile(mac_365_ja_jp_profile());
      const Workbook excel = ReadFixtureBook(std::string("drawing_group_move/") + book + "_" + edit + "_excel.xlsx");
      const std::string_view e = edit;
      const bool done = e == "insrow"   ? static_cast<bool>(wb.insert_rows(0, 0, 1))
                        : e == "inscol" ? static_cast<bool>(wb.insert_cols(0, 0, 1))
                        : e == "delrow" ? static_cast<bool>(wb.delete_rows(0, 0, 1))
                                        : static_cast<bool>(wb.delete_cols(0, 0, 1));
      ASSERT_TRUE(done);
      for (const std::uint32_t id : {2U, 3U}) {
        EXPECT_TRUE(SamePoint(ObjectWithId(wb, id).from, ObjectWithId(excel, id).from)) << id;
        EXPECT_TRUE(SamePoint(ObjectWithId(wb, id).to, ObjectWithId(excel, id).to)) << id;
      }
      EXPECT_EQ(AllFrameValues(wb), AllFrameValues(excel));
    }
  }
}

TEST(ShapeAnchorEdit, GroupFrameStaysWhenADeleteCoversItsFromPoint) {
  // The group's from point sits on row 9 (index 8); deleting rows 8:9 moves the anchor to row 8 and leaves its off
  // as stored.
  Workbook wb = ReadFixtureBook("drawing_group_move/turned.xlsx");
  wb.set_excel_profile(mac_365_ja_jp_profile());
  const std::vector<long long> before = XfrmOf(wb, 3);
  ASSERT_TRUE(static_cast<bool>(wb.delete_rows(0, 7, 2)));
  EXPECT_EQ(ObjectWithId(wb, 3).from.row, 7U);
  EXPECT_EQ(XfrmOf(wb, 3), before);
}

TEST(ShapeAnchorEdit, TwoCellEndInAnEarlierCellIsRefusedOnEveryRoute) {
  // Excel 16.118 refuses to open a two-cell anchor whose end column precedes its start column.
  Workbook wb = Workbook::create();
  auto id = insert_shape(wb, 0, OneCellShape("rect"));
  ASSERT_TRUE(static_cast<bool>(id));
  const std::vector<long long> before = XfrmOf(wb, id.value());
  // The end offset exceeds the start offset, so only the cell order shows the inversion.
  DrawingCommonPatch patch;
  patch.anchor.kind = AnchorKind::kTwoCell;
  patch.anchor.from_row = 1U;
  patch.anchor.from_col = 3U;
  patch.anchor.from_col_off = 0;
  patch.anchor.to_row = 3U;
  patch.anchor.to_col = 1U;
  patch.anchor.to_col_off = 100000;
  EXPECT_EQ(Code(update_drawing(wb, 0, id.value(), patch)), FormulonErrorCode::kInvalidArgument);
  ShapeSpec box = OneCellShape("rect");
  box.fields = shape_field::kAnchor;
  box.anchor_kind = AnchorKind::kTwoCell;
  box.from = AnchorPoint{1, 3, 0, 0};
  box.to = AnchorPoint{3, 1, 0, 100000};
  EXPECT_EQ(Code(update_shape(wb, 0, id.value(), box)), FormulonErrorCode::kInvalidArgument);
  EXPECT_EQ(ShapeWithId(wb, id.value()).object.anchor_kind, AnchorKind::kOneCell);
  EXPECT_EQ(XfrmOf(wb, id.value()), before);
}

TEST(ShapePresetGeometryValidation, UnknownPresetInvalidArgument) {
  Workbook wb = Workbook::create();
  EXPECT_EQ(Code(insert_shape(wb, 0, OneCellShape("notAShape"))), FormulonErrorCode::kInvalidArgument);
  EXPECT_EQ(Code(insert_shape(wb, 0, OneCellShape("Rect"))), FormulonErrorCode::kInvalidArgument);
  auto id = insert_shape(wb, 0, OneCellShape("rect"));
  ASSERT_TRUE(static_cast<bool>(id));
  ShapeSpec prst;
  prst.fields = shape_field::kPrst;
  prst.prst = "notAShape";
  EXPECT_EQ(Code(update_shape(wb, 0, id.value(), prst)), FormulonErrorCode::kInvalidArgument);
  EXPECT_EQ(ShapeWithId(wb, id.value()).prst, "rect");
}

TEST(ShapePresetGeometryValidation, KnownPresetAccepted) {
  Workbook wb = Workbook::create();
  for (const char* name : {"rect", "roundRect", "ellipse", "rightArrow", "flowChartProcess", "wedgeRectCallout"}) {
    auto id = insert_shape(wb, 0, OneCellShape(name));
    ASSERT_TRUE(static_cast<bool>(id)) << name;
    EXPECT_EQ(ShapeWithId(wb, id.value()).prst, name);
  }
  auto connector = insert_shape(wb, 0, OneCellShape("straightConnector1"));
  ASSERT_TRUE(static_cast<bool>(connector));
  EXPECT_EQ(ShapeWithId(wb, connector.value()).prst, "straightConnector1");
  auto defaulted = insert_shape(wb, 0, OneCellShape(""));
  ASSERT_TRUE(static_cast<bool>(defaulted));
  EXPECT_EQ(ShapeWithId(wb, defaulted.value()).prst, "rect");
}

// The full `ST_ShapeType` list in byte order: every name is accepted, and near
// misses on either side of an entry are refused.
TEST(ShapePresetGeometryValidation, EveryShapeTypeAcceptedInByteOrder) {
  // clang-format off
  constexpr std::string_view kAll[] = {
      "accentBorderCallout1", "accentBorderCallout2", "accentBorderCallout3", "accentCallout1", "accentCallout2",
      "accentCallout3", "actionButtonBackPrevious", "actionButtonBeginning", "actionButtonBlank",
      "actionButtonDocument", "actionButtonEnd", "actionButtonForwardNext", "actionButtonHelp", "actionButtonHome",
      "actionButtonInformation", "actionButtonMovie", "actionButtonReturn", "actionButtonSound", "arc", "bentArrow",
      "bentConnector2", "bentConnector3", "bentConnector4", "bentConnector5", "bentUpArrow", "bevel", "blockArc",
      "borderCallout1", "borderCallout2", "borderCallout3", "bracePair", "bracketPair", "callout1", "callout2",
      "callout3", "can", "chartPlus", "chartStar", "chartX", "chevron", "chord", "circularArrow", "cloud",
      "cloudCallout", "corner", "cornerTabs", "cube", "curvedConnector2", "curvedConnector3", "curvedConnector4",
      "curvedConnector5", "curvedDownArrow", "curvedLeftArrow", "curvedRightArrow", "curvedUpArrow", "decagon",
      "diagStripe", "diamond", "dodecagon", "donut", "doubleWave", "downArrow", "downArrowCallout", "ellipse",
      "ellipseRibbon", "ellipseRibbon2", "flowChartAlternateProcess", "flowChartCollate", "flowChartConnector",
      "flowChartDecision", "flowChartDelay", "flowChartDisplay", "flowChartDocument", "flowChartExtract",
      "flowChartInputOutput", "flowChartInternalStorage", "flowChartMagneticDisk", "flowChartMagneticDrum",
      "flowChartMagneticTape", "flowChartManualInput", "flowChartManualOperation", "flowChartMerge",
      "flowChartMultidocument", "flowChartOfflineStorage", "flowChartOffpageConnector", "flowChartOnlineStorage",
      "flowChartOr", "flowChartPredefinedProcess", "flowChartPreparation", "flowChartProcess", "flowChartPunchedCard",
      "flowChartPunchedTape", "flowChartSort", "flowChartSummingJunction", "flowChartTerminator", "foldedCorner",
      "frame", "funnel", "gear6", "gear9", "halfFrame", "heart", "heptagon", "hexagon", "homePlate", "horizontalScroll",
      "irregularSeal1", "irregularSeal2", "leftArrow", "leftArrowCallout", "leftBrace", "leftBracket",
      "leftCircularArrow", "leftRightArrow", "leftRightArrowCallout", "leftRightCircularArrow", "leftRightRibbon",
      "leftRightUpArrow", "leftUpArrow", "lightningBolt", "line", "lineInv", "mathDivide", "mathEqual", "mathMinus",
      "mathMultiply", "mathNotEqual", "mathPlus", "moon", "noSmoking", "nonIsoscelesTrapezoid", "notchedRightArrow",
      "octagon", "parallelogram", "pentagon", "pie", "pieWedge", "plaque", "plaqueTabs", "plus", "quadArrow",
      "quadArrowCallout", "rect", "ribbon", "ribbon2", "rightArrow", "rightArrowCallout", "rightBrace", "rightBracket",
      "round1Rect", "round2DiagRect", "round2SameRect", "roundRect", "rtTriangle", "smileyFace", "snip1Rect",
      "snip2DiagRect", "snip2SameRect", "snipRoundRect", "squareTabs", "star10", "star12", "star16", "star24", "star32",
      "star4", "star5", "star6", "star7", "star8", "straightConnector1", "stripedRightArrow", "sun", "swooshArrow",
      "teardrop", "trapezoid", "triangle", "upArrow", "upArrowCallout", "upDownArrow", "upDownArrowCallout",
      "uturnArrow", "verticalScroll", "wave", "wedgeEllipseCallout", "wedgeRectCallout", "wedgeRoundRectCallout",
  };
  // clang-format on
  EXPECT_EQ(std::size(kAll), 187U);
  EXPECT_TRUE(std::is_sorted(std::begin(kAll), std::end(kAll)));
  EXPECT_EQ(std::adjacent_find(std::begin(kAll), std::end(kAll)), std::end(kAll));
  Workbook wb = Workbook::create();
  auto id = insert_shape(wb, 0, OneCellShape("rect"));
  ASSERT_TRUE(static_cast<bool>(id));
  ShapeSpec spec;
  spec.fields = shape_field::kPrst;
  for (const std::string_view name : kAll) {
    spec.prst = std::string(name);
    EXPECT_TRUE(static_cast<bool>(update_shape(wb, 0, id.value(), spec))) << name;
    spec.prst = std::string(name) + "x";
    EXPECT_EQ(Code(update_shape(wb, 0, id.value(), spec)), FormulonErrorCode::kInvalidArgument) << spec.prst;
  }
  for (const char* miss : {"accentBorderCallout", "Rect", "aaa", "zzz", "wedgeRoundRectCallou"}) {
    spec.prst = miss;
    EXPECT_EQ(Code(update_shape(wb, 0, id.value(), spec)), FormulonErrorCode::kInvalidArgument) << miss;
  }
  EXPECT_EQ(ShapeWithId(wb, id.value()).prst, "wedgeRoundRectCallout");
}

TEST(ShapePaintRecord, SolidNoneTransparencyDashRoundTrip) {
  Workbook wb = Workbook::create();
  ShapeSpec spec = OneCellShape("rect");
  spec.paint_fill.color = ChartPatchField<DrawingColor>::Set(Rgb(0xFF336699U));
  spec.paint_fill.transparency_pct = ChartPatchField<double>::Set(25.0);
  spec.paint_line.color = ChartPatchField<DrawingColor>::Set(Rgb(0xFFAA0000U));
  spec.paint_line.width_pt = ChartPatchField<double>::Set(2.0);
  spec.paint_line.dash = ChartPatchField<ChartLineDash>::Set(ChartLineDash::kDash);
  auto id = insert_shape(wb, 0, spec);
  ASSERT_TRUE(static_cast<bool>(id));

  const ShapeInfo read = ShapeWithId(RoundTrip(wb), id.value());
  ASSERT_TRUE(read.paint_fill.color.has_value());
  EXPECT_EQ(read.paint_fill.color->base.rgb, 0xFF336699U);
  EXPECT_EQ(read.paint_fill.alpha, std::optional<std::uint32_t>(75000U));
  EXPECT_FALSE(read.paint_fill.none);
  EXPECT_FALSE(read.paint_fill.other);
  ASSERT_TRUE(read.paint_line.color.has_value());
  EXPECT_EQ(read.paint_line.color->base.rgb, 0xFFAA0000U);
  EXPECT_EQ(read.paint_line.width_emu, std::optional<std::int64_t>(25400));
  EXPECT_EQ(read.paint_line.dash, std::optional<ChartLineDash>(ChartLineDash::kDash));
  EXPECT_FALSE(read.paint_line.none);

  ShapeSpec none;
  none.paint_fill.none = true;
  none.paint_line.none = true;
  ASSERT_TRUE(static_cast<bool>(update_shape(wb, 0, id.value(), none)));
  ShapeInfo hidden = ShapeWithId(wb, id.value());
  EXPECT_TRUE(hidden.paint_fill.none);
  EXPECT_FALSE(hidden.paint_fill.color.has_value());
  EXPECT_TRUE(hidden.paint_line.none);

  // Clearing returns both parts to the style's paint.
  ShapeSpec clear;
  clear.paint_fill.color = ChartPatchField<DrawingColor>::Clear();
  clear.paint_fill.none = false;
  clear.paint_line.color = ChartPatchField<DrawingColor>::Clear();
  clear.paint_line.none = false;
  ASSERT_TRUE(static_cast<bool>(update_shape(wb, 0, id.value(), clear)));
  const ShapeInfo styled = ShapeWithId(wb, id.value());
  EXPECT_FALSE(styled.paint_fill.none);
  EXPECT_FALSE(styled.paint_fill.color.has_value());
  EXPECT_FALSE(styled.paint_line.none);
  EXPECT_FALSE(styled.paint_line.color.has_value());
}

TEST(ShapePaintRecord, GradientReadsOther) {
  const std::string grad =
      "<a:gradFill><a:gsLst><a:gs pos=\"0\"><a:srgbClr val=\"FF0000\"/></a:gs>"
      "<a:gs pos=\"100000\"><a:srgbClr val=\"0000FF\"/></a:gs></a:gsLst></a:gradFill>";
  const std::string drawing =
      std::string(kWsDrOpen) + Anchor(0, Sp(2, "Gradient", "", grad + "<a:ln w=\"12700\">" + grad + "</a:ln>")) +
      Anchor(5, Sp(3, "Plain", "", "<a:solidFill><a:srgbClr val=\"00FF00\"/></a:solidFill>")) + "</xdr:wsDr>";
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.add_passthrough_part(PassthroughPart(kDrawingPath, kCtDrawing, ToBytes(drawing)))));
  wb.sheet(0).set_drawing_rel_target(kDrawingPath);

  const ShapeInfo gradient = ShapeWithId(wb, 2);
  EXPECT_TRUE(gradient.paint_fill.other);
  EXPECT_FALSE(gradient.paint_fill.none);
  EXPECT_FALSE(gradient.paint_fill.color.has_value());
  EXPECT_TRUE(gradient.paint_line.other);
  EXPECT_EQ(gradient.paint_line.width_emu, std::optional<std::int64_t>(12700));

  const ShapeInfo plain = ShapeWithId(wb, 3);
  EXPECT_FALSE(plain.paint_fill.other);
  ASSERT_TRUE(plain.paint_fill.color.has_value());
  EXPECT_EQ(plain.paint_fill.color->base.rgb, 0xFF00FF00U);
}

// ---------------------------------------------------------------------------
// Connector glue
// ---------------------------------------------------------------------------

// A straight connector; `glue` goes inside its `cNvCxnSpPr`.
std::string Cxn(std::uint32_t id, const std::string& glue) {
  return "<xdr:cxnSp macro=\"\"><xdr:nvCxnSpPr><xdr:cNvPr id=\"" + std::to_string(id) + "\" name=\"Connector " +
         std::to_string(id) + "\"/><xdr:cNvCxnSpPr>" + glue +
         "</xdr:cNvCxnSpPr></xdr:nvCxnSpPr><xdr:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"914400\" "
         "cy=\"457200\"/></a:xfrm><a:prstGeom prst=\"straightConnector1\"><a:avLst/></a:prstGeom></xdr:spPr>"
         "</xdr:cxnSp>";
}

// Rectangles 2 and 3; connector 4 glued at both ends, connector 5 at its start only.
Workbook ConnectorFixture() {
  const std::string drawing = std::string(kWsDrOpen) + Anchor(0, Sp(2, "Rectangle 1", "", "")) +
                              Anchor(5, Sp(3, "Rectangle 2", "", "")) +
                              Anchor(10, Cxn(4, "<a:stCxn id=\"2\" idx=\"3\"/><a:endCxn id=\"3\" idx=\"1\"/>")) +
                              Anchor(15, Cxn(5, "<a:stCxn id=\"2\" idx=\"0\"/>")) + "</xdr:wsDr>";
  Workbook wb = Workbook::create();
  EXPECT_TRUE(static_cast<bool>(wb.add_passthrough_part(PassthroughPart(kDrawingPath, kCtDrawing, ToBytes(drawing)))));
  wb.sheet(0).set_drawing_rel_target(kDrawingPath);
  return wb;
}

Workbook XlsbRoundTrip(const Workbook& wb) {
  auto bytes = io::xlsb::write_xlsb(wb);
  EXPECT_TRUE(static_cast<bool>(bytes));
  auto read = io::xlsb::read_xlsb(io::ByteSpan{bytes.value().data(), bytes.value().size()});
  EXPECT_TRUE(static_cast<bool>(read));
  return std::move(read.value().workbook);
}

// The `cxnSp` with `cNvPr/@id` == `id` in sheet 0's drawing, printed raw.
std::string ConnectorXml(const Workbook& wb, std::uint32_t id) {
  pugi::xml_document doc;
  ParseDrawing(wb, 0, doc);
  const pugi::xml_node cxn = doc.document_element().find_node([id](const pugi::xml_node& n) {
    return local_name(n) == "cxnSp" && n.child("xdr:nvCxnSpPr").child("xdr:cNvPr").attribute("id").as_uint() == id;
  });
  std::ostringstream out;
  cxn.print(out, "", pugi::format_raw);
  return out.str();
}

TEST(ShapeConnectorGlue, ReadsGluedAndFreeEnds) {
  const Workbook wb = ConnectorFixture();
  const ShapeInfo both = ShapeWithId(wb, 4);
  EXPECT_EQ(both.start_connection, std::optional<ShapeConnection>(ShapeConnection{2, 3}));
  EXPECT_EQ(both.end_connection, std::optional<ShapeConnection>(ShapeConnection{3, 1}));
  const ShapeInfo start_only = ShapeWithId(wb, 5);
  EXPECT_EQ(start_only.start_connection, std::optional<ShapeConnection>(ShapeConnection{2, 0}));
  EXPECT_FALSE(start_only.end_connection.has_value());
  EXPECT_FALSE(ShapeWithId(wb, 2).start_connection.has_value());
  EXPECT_FALSE(ShapeWithId(wb, 2).end_connection.has_value());
  EXPECT_EQ(ShapeWithId(RoundTrip(wb), 4).end_connection, std::optional<ShapeConnection>(ShapeConnection{3, 1}));
  EXPECT_EQ(ShapeWithId(XlsbRoundTrip(wb), 4).end_connection, std::optional<ShapeConnection>(ShapeConnection{3, 1}));
}

TEST(ShapeConnectorGlue, FlipOrRotationDetachesBothEnds) {
  ShapeSpec flip_h;
  flip_h.fields = shape_field::kFlipH;
  flip_h.flip_h = true;
  ShapeSpec flip_v;
  flip_v.fields = shape_field::kFlipV;
  flip_v.flip_v = true;
  ShapeSpec rotate;
  rotate.fields = shape_field::kRotation;
  rotate.rotation = 45 * 60000;
  for (const ShapeSpec& spec : {flip_h, flip_v, rotate}) {
    for (const std::uint32_t id : {4U, 5U}) {
      Workbook wb = ConnectorFixture();
      ASSERT_TRUE(static_cast<bool>(update_shape(wb, 0, id, spec)));
      const ShapeInfo shape = ShapeWithId(wb, id);
      EXPECT_FALSE(shape.start_connection.has_value()) << id;
      EXPECT_FALSE(shape.end_connection.has_value()) << id;
      EXPECT_EQ(shape.flip_h, spec.flip_h);
      EXPECT_EQ(shape.flip_v, spec.flip_v);
      EXPECT_EQ(shape.rotation, spec.rotation);
      // Excel's save keeps the emptied element.
      EXPECT_NE(ConnectorXml(wb, id).find("<xdr:cNvCxnSpPr/>"), std::string::npos) << ConnectorXml(wb, id);
      EXPECT_EQ(ConnectorXml(RoundTrip(wb), id).find("stCxn"), std::string::npos);
      EXPECT_EQ(ConnectorXml(XlsbRoundTrip(wb), id).find("stCxn"), std::string::npos);
    }
  }
}

TEST(ShapeConnectorGlue, OtherEditsAndUnchangedTransformsKeepTheGlue) {
  Workbook wb = ConnectorFixture();
  ShapeSpec rename;
  rename.fields = shape_field::kName;
  rename.name = "Arrow";
  ASSERT_TRUE(static_cast<bool>(update_shape(wb, 0, 4, rename)));
  ShapeSpec same;
  same.fields = shape_field::kRotation | shape_field::kFlipH | shape_field::kFlipV;
  ASSERT_TRUE(static_cast<bool>(update_shape(wb, 0, 4, same)));
  const ShapeInfo shape = ShapeWithId(wb, 4);
  EXPECT_EQ(shape.start_connection, std::optional<ShapeConnection>(ShapeConnection{2, 3}));
  EXPECT_EQ(shape.end_connection, std::optional<ShapeConnection>(ShapeConnection{3, 1}));
}

// Moving a connector detaches both ends; a move and a resize in one patch counts as a move.
TEST(ShapeConnectorGlue, MovingTheConnectorDetachesBothEnds) {
  DrawingCommonPatch down;
  down.anchor.from_row = 11;
  DrawingCommonPatch right;
  right.anchor.from_col_off = 9525;
  DrawingCommonPatch move_and_resize;
  move_and_resize.anchor.from_row = 11;
  move_and_resize.anchor.to_row = 20;
  for (const DrawingCommonPatch& patch : {down, right, move_and_resize}) {
    for (const std::uint32_t id : {4U, 5U}) {
      Workbook wb = ConnectorFixture();
      ASSERT_TRUE(static_cast<bool>(update_drawing(wb, 0, id, patch))) << id;
      const ShapeInfo shape = ShapeWithId(wb, id);
      EXPECT_FALSE(shape.start_connection.has_value()) << id;
      EXPECT_FALSE(shape.end_connection.has_value()) << id;
    }
  }
}

// Resizing a connector from its fixed top-left keeps its glue, as does restating its current start.
TEST(ShapeConnectorGlue, ResizingFromTheTopLeftKeepsTheGlue) {
  DrawingCommonPatch taller;
  taller.anchor.to_row = 20;
  DrawingCommonPatch same_start;
  same_start.anchor.from_row = 10;
  same_start.anchor.from_col = 1;
  for (const DrawingCommonPatch& patch : {taller, same_start}) {
    Workbook wb = ConnectorFixture();
    ASSERT_TRUE(static_cast<bool>(update_drawing(wb, 0, 4, patch)));
    const ShapeInfo shape = ShapeWithId(wb, 4);
    EXPECT_EQ(shape.start_connection, std::optional<ShapeConnection>(ShapeConnection{2, 3}));
    EXPECT_EQ(shape.end_connection, std::optional<ShapeConnection>(ShapeConnection{3, 1}));
  }
}

// Removing a glued shape removes only the ends that name it; the connectors keep their geometry.
TEST(ShapeConnectorGlue, RemovingAGluedShapeDropsTheEndsThatNameIt) {
  Workbook wb = ConnectorFixture();
  const DrawingObject before = ObjectWithId(wb, 4);
  ASSERT_TRUE(static_cast<bool>(remove_drawing(wb, 0, 3)));
  const ShapeInfo both = ShapeWithId(wb, 4);
  EXPECT_EQ(both.start_connection, std::optional<ShapeConnection>(ShapeConnection{2, 3}));
  EXPECT_FALSE(both.end_connection.has_value());
  const DrawingObject after = ObjectWithId(wb, 4);
  EXPECT_EQ(std::make_pair(after.from.row, after.to.row), std::make_pair(before.from.row, before.to.row));
  EXPECT_EQ(std::make_pair(after.from.col, after.to.col), std::make_pair(before.from.col, before.to.col));
  EXPECT_EQ(ShapeWithId(wb, 5).start_connection, std::optional<ShapeConnection>(ShapeConnection{2, 0}));

  ASSERT_TRUE(static_cast<bool>(remove_drawing(wb, 0, 2)));
  for (const std::uint32_t id : {4U, 5U}) {
    EXPECT_FALSE(ShapeWithId(wb, id).start_connection.has_value()) << id;
    EXPECT_FALSE(ShapeWithId(wb, id).end_connection.has_value()) << id;
  }
}

// A glued shape inside a removed group, or under deleted rows, goes the same way.
TEST(ShapeConnectorGlue, RemovingAGroupOrRowsHoldingTheShapeDropsItsEnds) {
  const std::string group =
      "<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id=\"6\" name=\"Group 5\"/><xdr:cNvGrpSpPr/>"
      "</xdr:nvGrpSpPr><xdr:grpSpPr/>" +
      Sp(3, "Rectangle 2", "", "") + "</xdr:grpSp>";
  const std::string drawing = std::string(kWsDrOpen) + Anchor(0, Sp(2, "Rectangle 1", "", "")) + Anchor(5, group) +
                              Anchor(10, Cxn(4, "<a:stCxn id=\"2\" idx=\"3\"/><a:endCxn id=\"3\" idx=\"1\"/>")) +
                              "</xdr:wsDr>";
  Workbook grouped = Workbook::create();
  ASSERT_TRUE(
      static_cast<bool>(grouped.add_passthrough_part(PassthroughPart(kDrawingPath, kCtDrawing, ToBytes(drawing)))));
  grouped.sheet(0).set_drawing_rel_target(kDrawingPath);
  ASSERT_TRUE(static_cast<bool>(remove_drawing(grouped, 0, 6)));
  EXPECT_EQ(ShapeWithId(grouped, 4).start_connection, std::optional<ShapeConnection>(ShapeConnection{2, 3}));
  EXPECT_FALSE(ShapeWithId(grouped, 4).end_connection.has_value());

  // Rows 5..8 hold rectangle 3 whole; the connector below them moves up and keeps its start.
  Workbook rows = ConnectorFixture();
  const std::vector<std::uint32_t> removed = shift_drawing_anchors(rows, 0, 5, 4, true, true);
  EXPECT_EQ(removed, std::vector<std::uint32_t>{3});
  EXPECT_EQ(ShapeWithId(rows, 4).start_connection, std::optional<ShapeConnection>(ShapeConnection{2, 3}));
  EXPECT_FALSE(ShapeWithId(rows, 4).end_connection.has_value());
}

// Excel's own save after a horizontal flip of a connector glued at both ends: the same edit on the glued connector
// writes what Excel wrote.
TEST(ShapeConnectorGlue, FlipMatchesExcelsSave) {
  const std::string path = std::string(FORMULON_FIXTURES_DIR) + "/excel/connector_flip_detached.xlsx";
  FILE* file = std::fopen(path.c_str(), "rb");
  ASSERT_NE(file, nullptr) << path;
  Bytes bytes;
  for (int c = std::fgetc(file); c != EOF; c = std::fgetc(file)) {
    bytes.push_back(static_cast<std::uint8_t>(c));
  }
  std::fclose(file);
  auto read = io::read_ooxml(io::ByteSpan{bytes.data(), bytes.size()});
  ASSERT_TRUE(static_cast<bool>(read));
  Workbook wb = std::move(read.value().workbook);
  for (const std::uint32_t id : {4U, 7U, 10U, 13U, 16U, 19U}) {
    EXPECT_FALSE(ShapeWithId(wb, id).start_connection.has_value()) << id;
    EXPECT_FALSE(ShapeWithId(wb, id).end_connection.has_value()) << id;
  }
  const std::string excel = ConnectorXml(wb, 4);
  ASSERT_NE(excel.find("<a:xfrm flipH=\"1\">"), std::string::npos) << excel;

  // Connector 4 as it was before the flip: unflipped, glued to rectangles 2 and 3.
  const std::string drawing_path = wb.sheet(0).drawing_rel_target();
  const PassthroughPart* part = Part(wb, drawing_path);
  ASSERT_NE(part, nullptr);
  std::string text(part->bytes.begin(), part->bytes.end());
  const std::size_t at = text.find("name=\"C_both_flipH\"");
  ASSERT_NE(at, std::string::npos);
  const std::size_t glue = text.find("<xdr:cNvCxnSpPr/>", at);
  ASSERT_NE(glue, std::string::npos);
  text.replace(glue, 17,
               "<xdr:cNvCxnSpPr><a:stCxn id=\"2\" idx=\"3\"/><a:endCxn id=\"3\" idx=\"1\"/></xdr:cNvCxnSpPr>");
  const std::size_t xfrm = text.find("<a:xfrm flipH=\"1\">", at);
  ASSERT_NE(xfrm, std::string::npos);
  text.replace(xfrm, 18, "<a:xfrm>");
  ASSERT_TRUE(static_cast<bool>(wb.replace_passthrough_part(drawing_path, ToBytes(text))));
  ASSERT_TRUE(ShapeWithId(wb, 4).end_connection.has_value());

  ShapeSpec flip;
  flip.fields = shape_field::kFlipH;
  flip.flip_h = true;
  ASSERT_TRUE(static_cast<bool>(update_shape(wb, 0, 4, flip)));
  EXPECT_EQ(ConnectorXml(wb, 4), excel);
}

TEST(ShapePaintRecord, ConnectorEndsAndDashRoundTripInBothFormats) {
  Workbook wb = Workbook::create();
  ShapeSpec spec = OneCellShape("straightConnector1");
  ChartLineEnd arrow;
  arrow.type = ChartLineEndType::kTriangle;
  spec.paint_line.tail_end = ChartPatchField<ChartLineEnd>::Set(arrow);
  spec.paint_line.dash = ChartPatchField<ChartLineDash>::Set(ChartLineDash::kSysDash);
  auto id = insert_shape(wb, 0, spec);
  ASSERT_TRUE(static_cast<bool>(id));
  const Workbook xlsx = RoundTrip(wb);
  const Workbook xlsb = XlsbRoundTrip(wb);
  for (const Workbook* again : {&xlsx, &xlsb}) {
    const ShapeInfo read = ShapeWithId(*again, id.value());
    EXPECT_EQ(read.paint_line.tail_end, std::optional<ChartLineEnd>(arrow));
    EXPECT_FALSE(read.paint_line.head_end.has_value());
    EXPECT_EQ(read.paint_line.dash, std::optional<ChartLineDash>(ChartLineDash::kSysDash));
  }

  // An end on a glued connector is a style edit: the glue stays.
  Workbook glued = ConnectorFixture();
  ShapeSpec ends;
  ends.paint_line.head_end = ChartPatchField<ChartLineEnd>::Set(arrow);
  ASSERT_TRUE(static_cast<bool>(update_shape(glued, 0, 4, ends)));
  const std::string xml = ConnectorXml(glued, 4);
  EXPECT_NE(xml.find("<a:stCxn id=\"2\" idx=\"3\"/><a:endCxn id=\"3\" idx=\"1\"/>"), std::string::npos);
  EXPECT_NE(xml.find("<a:ln><a:headEnd type=\"triangle\"/></a:ln>"), std::string::npos);
}

// The `a:avLst` of the object with `cNvPr/@id` == `id` in sheet 0's drawing, printed raw.
std::string AvLstXml(const Workbook& wb, std::uint32_t id) {
  pugi::xml_document doc;
  ParseDrawing(wb, 0, doc);
  const pugi::xml_node cnvpr = doc.document_element().find_node(
      [id](const pugi::xml_node& n) { return local_name(n) == "cNvPr" && n.attribute("id").as_uint() == id; });
  const pugi::xml_node av = cnvpr.parent().parent().child("xdr:spPr").child("a:prstGeom").child("a:avLst");
  std::ostringstream out;
  av.print(out, "", pugi::format_raw);
  return out.str();
}

ShapeAdjustPatch Adjust(std::string name, std::optional<std::int32_t> value) {
  ShapeAdjustPatch patch;
  patch.name = std::move(name);
  patch.value = value;
  return patch;
}

TEST(ShapeAdjustValues, InsertSetsAndRoundTripsInBothFormats) {
  Workbook wb = Workbook::create();
  ShapeSpec spec = OneCellShape("roundRect");
  spec.adjust_values = {Adjust("adj", 25000)};
  auto id = insert_shape(wb, 0, spec);
  ASSERT_TRUE(static_cast<bool>(id));
  EXPECT_EQ(AvLstXml(wb, id.value()), "<a:avLst><a:gd name=\"adj\" fmla=\"val 25000\"/></a:avLst>");
  const Workbook xlsx = RoundTrip(wb);
  const Workbook xlsb = XlsbRoundTrip(wb);
  for (const Workbook* again : {&xlsx, &xlsb}) {
    EXPECT_EQ(ShapeWithId(*again, id.value()).adjust_values, std::vector<ShapeAdjust>({{"adj", 25000}}));
  }
}

TEST(ShapeAdjustValues, PatchSetsRemovesAndKeepsByName) {
  std::string drawing = std::string(kWsDrOpen) + Anchor(0, Sp(2, "Callout 1", "", "")) + "</xdr:wsDr>";
  const std::string rect = "<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom>";
  drawing.replace(drawing.find(rect), rect.size(),
                  "<a:prstGeom prst=\"wedgeRoundRectCallout\"><a:avLst><a:gd name=\"adj1\" fmla=\"val -20833\"/>"
                  "<a:gd name=\"adj2\" fmla=\"*/ 1 2 3\"/></a:avLst></a:prstGeom>");
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.add_passthrough_part(PassthroughPart(kDrawingPath, kCtDrawing, ToBytes(drawing)))));
  wb.sheet(0).set_drawing_rel_target(kDrawingPath);

  // Only the `val` guide reads; the formula guide is not listed but stays in the file.
  EXPECT_EQ(ShapeWithId(wb, 2).adjust_values, std::vector<ShapeAdjust>({{"adj1", -20833}}));

  ShapeSpec patch;
  patch.adjust_values = {Adjust("adj2", 62500), Adjust("adj3", 16667)};
  ASSERT_TRUE(static_cast<bool>(update_shape(wb, 0, 2, patch)));
  EXPECT_EQ(AvLstXml(wb, 2),
            "<a:avLst><a:gd name=\"adj1\" fmla=\"val -20833\"/><a:gd name=\"adj2\" fmla=\"val 62500\"/>"
            "<a:gd name=\"adj3\" fmla=\"val 16667\"/></a:avLst>");

  patch.adjust_values = {Adjust("adj1", std::nullopt)};
  ASSERT_TRUE(static_cast<bool>(update_shape(wb, 0, 2, patch)));
  EXPECT_EQ(ShapeWithId(wb, 2).adjust_values, std::vector<ShapeAdjust>({{"adj2", 62500}, {"adj3", 16667}}));

  // A preset change drops every guide, then the patch's guides apply.
  patch.fields = shape_field::kPrst;
  patch.prst = "roundRect";
  patch.adjust_values = {Adjust("adj", 5000)};
  ASSERT_TRUE(static_cast<bool>(update_shape(wb, 0, 2, patch)));
  EXPECT_EQ(AvLstXml(wb, 2), "<a:avLst><a:gd name=\"adj\" fmla=\"val 5000\"/></a:avLst>");
}

TEST(ShapeAdjustValues, BadEditsAreRefusedWhole) {
  Workbook wb = Workbook::create();
  auto id = insert_shape(wb, 0, OneCellShape("roundRect"));
  ASSERT_TRUE(static_cast<bool>(id));
  const std::string before = AvLstXml(wb, id.value());
  const std::vector<std::vector<ShapeAdjustPatch>> bad = {
      {Adjust("", 1)},
      {Adjust("1adj", 1)},
      {Adjust("adj-1", 1)},
      {Adjust(std::string(33, 'a'), 1)},
      {Adjust("adj", 1), Adjust("adj", std::nullopt)},
      // Excel refuses to open a file whose avLst names a guide the preset does not define.
      {Adjust("adj1", 1)},
      {Adjust("adj", 1), Adjust("adj2", std::nullopt)},
  };
  for (const std::vector<ShapeAdjustPatch>& edits : bad) {
    ShapeSpec patch;
    patch.fields = shape_field::kName;
    patch.name = "Renamed";
    patch.adjust_values = edits;
    EXPECT_EQ(Code(update_shape(wb, 0, id.value(), patch)), FormulonErrorCode::kInvalidArgument);
  }
  // A preset without adjust guides takes none, on insert or update.
  ShapeSpec plain = OneCellShape("rect");
  plain.adjust_values = {Adjust("adj", 1)};
  EXPECT_EQ(Code(insert_shape(wb, 0, plain)), FormulonErrorCode::kInvalidArgument);
  ShapeSpec to_rect;
  to_rect.fields = shape_field::kPrst;
  to_rect.prst = "rect";
  to_rect.adjust_values = {Adjust("adj", 1)};
  EXPECT_EQ(Code(update_shape(wb, 0, id.value(), to_rect)), FormulonErrorCode::kInvalidArgument);
  ShapeSpec many;
  many.adjust_values.assign(kMaxAdjustPatches + 1, Adjust("adj", 1));
  EXPECT_EQ(Code(update_shape(wb, 0, id.value(), many)), FormulonErrorCode::kSecurityResourceLimit);
  EXPECT_EQ(AvLstXml(wb, id.value()), before);
  EXPECT_NE(ShapeWithId(wb, id.value()).object.name, "Renamed");
}

// The `txBody` of the shape with `cNvPr/@id` == `id` in sheet 0's drawing, printed raw; empty when it has none.
std::string TextBodyXml(const Workbook& wb, std::uint32_t id) {
  pugi::xml_document doc;
  ParseDrawing(wb, 0, doc);
  const pugi::xml_node cnvpr = doc.document_element().find_node(
      [id](const pugi::xml_node& n) { return local_name(n) == "cNvPr" && n.attribute("id").as_uint() == id; });
  std::ostringstream out;
  cnvpr.parent().parent().child("xdr:txBody").print(out, "", pugi::format_raw);
  return out.str();
}

TEST(ShapeTextVert, EveryDirectionWritesAndRoundTripsInBothFormats) {
  const std::pair<ShapeTextVert, const char*> directions[] = {
      {ShapeTextVert::kHorz, "horz"},
      {ShapeTextVert::kVert, "vert"},
      {ShapeTextVert::kVert270, "vert270"},
      {ShapeTextVert::kEaVert, "eaVert"},
      {ShapeTextVert::kWordArtVert, "wordArtVert"},
      {ShapeTextVert::kWordArtVertRtl, "wordArtVertRtl"},
      {ShapeTextVert::kMongolianVert, "mongolianVert"},
  };
  for (const auto& [vert, token] : directions) {
    Workbook wb = Workbook::create();
    ShapeSpec spec = OneCellShape("rect");
    spec.fields |= shape_field::kText | shape_field::kTextVert;
    spec.text = "A";
    spec.text_vert = vert;
    auto id = insert_shape(wb, 0, spec);
    ASSERT_TRUE(static_cast<bool>(id));
    EXPECT_NE(TextBodyXml(wb, id.value()).find(std::string(" vert=\"") + token + "\""), std::string::npos) << token;
    const Workbook xlsx = RoundTrip(wb);
    const Workbook xlsb = XlsbRoundTrip(wb);
    for (const Workbook* again : {&xlsx, &xlsb}) {
      EXPECT_EQ(ShapeWithId(*again, id.value()).text_vert, std::optional<ShapeTextVert>(vert)) << token;
    }
  }
}

TEST(ShapeTextVert, AbsentStaysAbsentAndUnsetRemoves) {
  Workbook wb = Workbook::create();
  ShapeSpec spec = OneCellShape("rect");
  spec.fields |= shape_field::kText;
  spec.text = "A";
  auto id = insert_shape(wb, 0, spec);
  ASSERT_TRUE(static_cast<bool>(id));
  EXPECT_FALSE(ShapeWithId(RoundTrip(wb), id.value()).text_vert.has_value());
  EXPECT_EQ(TextBodyXml(wb, id.value()).find(" vert="), std::string::npos);

  ShapeSpec set;
  set.fields = shape_field::kTextVert;
  set.text_vert = ShapeTextVert::kVert270;
  ASSERT_TRUE(static_cast<bool>(update_shape(wb, 0, id.value(), set)));
  ShapeSpec unset;
  unset.fields = shape_field::kTextVert;
  ASSERT_TRUE(static_cast<bool>(update_shape(wb, 0, id.value(), unset)));
  EXPECT_EQ(TextBodyXml(wb, id.value()).find(" vert="), std::string::npos);
  EXPECT_NE(TextBodyXml(wb, id.value()).find("<a:t>A</a:t>"), std::string::npos);

  // An unknown token reads as unset and stays in the file.
  pugi::xml_document doc;
  ParseDrawing(wb, 0, doc);
  const std::string drawing_path = wb.sheet(0).drawing_rel_target();
  std::ostringstream text;
  doc.save(text, "", pugi::format_raw);
  std::string xml = text.str();
  const std::string body = "<a:bodyPr ";
  xml.replace(xml.find(body), body.size(), "<a:bodyPr vert=\"sideways\" ");
  ASSERT_TRUE(static_cast<bool>(wb.replace_passthrough_part(drawing_path, ToBytes(xml))));
  EXPECT_FALSE(ShapeWithId(wb, id.value()).text_vert.has_value());
  EXPECT_NE(TextBodyXml(RoundTrip(wb), id.value()).find("vert=\"sideways\""), std::string::npos);
}

TEST(ShapeTextVert, ShapeWithoutTextGetsABodyOnlyWhenSet) {
  Workbook wb = ConnectorFixture();
  ShapeSpec unset;
  unset.fields = shape_field::kTextVert;
  ASSERT_TRUE(static_cast<bool>(update_shape(wb, 0, 2, unset)));
  EXPECT_EQ(TextBodyXml(wb, 2), "");

  ShapeSpec set;
  set.fields = shape_field::kTextVert;
  set.text_vert = ShapeTextVert::kEaVert;
  ASSERT_TRUE(static_cast<bool>(update_shape(wb, 0, 2, set)));
  EXPECT_EQ(TextBodyXml(wb, 2),
            "<xdr:txBody><a:bodyPr vertOverflow=\"clip\" horzOverflow=\"clip\" rtlCol=\"0\" anchor=\"t\" "
            "vert=\"eaVert\"/><a:lstStyle/><a:p><a:pPr algn=\"l\"/><a:endParaRPr lang=\"en-US\" sz=\"1100\"/></a:p>"
            "</xdr:txBody>");
  EXPECT_EQ(ShapeWithId(wb, 2).text_vert, std::optional<ShapeTextVert>(ShapeTextVert::kEaVert));

  // Clearing the direction leaves the default body without the attribute.
  ASSERT_TRUE(static_cast<bool>(update_shape(wb, 0, 2, unset)));
  EXPECT_EQ(TextBodyXml(wb, 2),
            "<xdr:txBody><a:bodyPr vertOverflow=\"clip\" horzOverflow=\"clip\" rtlCol=\"0\" anchor=\"t\"/>"
            "<a:lstStyle/><a:p><a:pPr algn=\"l\"/><a:endParaRPr lang=\"en-US\" sz=\"1100\"/></a:p></xdr:txBody>");
  EXPECT_FALSE(ShapeWithId(wb, 2).text_vert.has_value());
  ASSERT_TRUE(static_cast<bool>(update_shape(wb, 0, 2, set)));

  // A connector carries no text, and a value outside the enum is refused.
  EXPECT_EQ(Code(update_shape(wb, 0, 4, set)), FormulonErrorCode::kInvalidArgument);
  set.text_vert = static_cast<ShapeTextVert>(7);
  EXPECT_EQ(Code(update_shape(wb, 0, 2, set)), FormulonErrorCode::kInvalidArgument);
}

// The relationships part of a drawing at `path`, as text.
std::string RelsText(const Workbook& wb, const std::string& path) {
  const PassthroughPart* part = Part(wb, io::ooxml::rels_path_for_part(path));
  return part == nullptr ? std::string() : std::string(part->bytes.begin(), part->bytes.end());
}

// A drawing kept at the package root, as a loaded file may place it: the targets written from it
// name their parts from the root and never climb above it.
TEST(DrawingEditKinds, InsertsIntoARootLevelDrawingWithTargetsInsideThePackage) {
  constexpr const char* kRootDrawing = "drawing1.xml";
  constexpr const char* kChartRel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart";
  constexpr const char* kCtChart = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml";
  Workbook built = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(built.add_passthrough_part(
      PassthroughPart(kRootDrawing, kCtDrawing, ToBytes(std::string(kWsDrOpen) + "</xdr:wsDr>")))));
  built.sheet(0).set_drawing_rel_target(kRootDrawing);
  Workbook wb = RoundTrip(built);
  ASSERT_EQ(wb.sheet(0).drawing_rel_target(), kRootDrawing);

  const Bytes png = Png(4, 4);
  auto picture = insert_image(wb, 0, png.data(), png.size(), ImageInsertOptions{});
  ASSERT_TRUE(static_cast<bool>(picture));
  ImageInsertOptions placement;
  placement.width_emu = 100000;
  placement.height_emu = 100000;
  auto frame = insert_graphic_frame(wb, 0, placement,
                                    "<a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/chart\">"
                                    "<c:chart xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\" "
                                    "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" "
                                    "r:id=\"{rId}\"/></a:graphicData>",
                                    "xl/charts/chart1.xml", kChartRel);
  ASSERT_TRUE(static_cast<bool>(frame));
  ASSERT_TRUE(static_cast<bool>(wb.add_passthrough_part(
      PassthroughPart("xl/charts/chart1.xml", kCtChart,
                      ToBytes("<c:chartSpace xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\"/>")))));
  const std::string rels = RelsText(wb, kRootDrawing);
  EXPECT_NE(rels.find("Target=\"xl/media/image1.png\""), std::string::npos) << rels;
  EXPECT_NE(rels.find("Target=\"xl/charts/chart1.xml\""), std::string::npos) << rels;
  EXPECT_EQ(rels.find("../"), std::string::npos) << rels;

  Workbook reloaded = RoundTrip(wb);
  ASSERT_EQ(reloaded.sheet(0).drawing_rel_target(), kRootDrawing);
  const std::vector<DrawingObject> objects = List(reloaded);
  ASSERT_EQ(objects.size(), 2U);
  EXPECT_EQ(objects[0].object_id, picture.value());
  EXPECT_EQ(objects[0].media_path, "xl/media/image1.png");
  ASSERT_NE(Part(reloaded, "xl/media/image1.png"), nullptr);
  EXPECT_EQ(Part(reloaded, "xl/media/image1.png")->bytes, png);
  EXPECT_EQ(objects[1].object_id, frame.value());
  auto charts = list_chart_parts(reloaded, 0);
  ASSERT_TRUE(static_cast<bool>(charts));
  ASSERT_EQ(charts.value().size(), 1U);
  EXPECT_EQ(charts.value()[0].part_path, "xl/charts/chart1.xml");
}

// A slicer's new parts skip a number another part already takes under a different extension, as a new
// picture's drawing and media parts do.
TEST(DrawingEditKinds, SlicerPartsSkipANumberTakenUnderAnotherExtension) {
  Workbook wb = Workbook::create();
  AddSalesTable(wb);
  for (const char* path : {"xl/drawings/drawing1.bin", "xl/slicers/slicer1.bin", "xl/slicerCaches/slicerCache1.bin"}) {
    ASSERT_TRUE(static_cast<bool>(wb.add_passthrough_part(PassthroughPart(path, "", Bytes{0}))));
  }
  SlicerSpec slicer;
  slicer.fields = slicer_field::kAnchor;
  slicer.from = AnchorPoint{3, 4, 0, 0};
  slicer.to = AnchorPoint{13, 6, 0, 0};
  ASSERT_TRUE(static_cast<bool>(add_slicer(wb, 0, 0, 0, slicer)));
  for (const char* stem : {"xl/drawings/drawing", "xl/slicers/slicer", "xl/slicerCaches/slicerCache"}) {
    EXPECT_EQ(io::ooxml::find_passthrough_part(wb, std::string(stem) + "1.xml"), nullptr) << stem;
    EXPECT_NE(io::ooxml::find_passthrough_part(wb, std::string(stem) + "2.xml"), nullptr) << stem;
  }
}

}  // namespace
}  // namespace formulon
