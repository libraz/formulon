#pragma once

#include <cstdint>
#include <limits>
#include <string>
#include <utility>
#include <vector>

#include "drawing/drawing_edit.h"
#include "drawing/drawing_edit_internal.h"
#include "drawing/drawing_geometry.h"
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
namespace drawing_edit_test {

using Bytes = std::vector<std::uint8_t>;

constexpr const char* kCtDrawing = "application/vnd.openxmlformats-officedocument.drawing+xml";
constexpr const char* kRelDrawing = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing";
constexpr const char* kDrawingPath = "xl/drawings/drawing1.xml";
constexpr const char* kRelsPath = "xl/drawings/_rels/drawing1.xml.rels";
constexpr const char* kWsDrOpen =
    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n"
    "<xdr:wsDr xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\" "
    "xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\">";
constexpr const char* kRelsOpen =
    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n"
    "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">";
constexpr const char* kImageRel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image";

inline Bytes ToBytes(const std::string& s) {
  return Bytes(s.begin(), s.end());
}

inline Bytes Png(std::uint32_t w, std::uint32_t h) {
  Bytes b = {0x89, 'P', 'N', 'G', 0x0D, 0x0A, 0x1A, 0x0A, 0, 0, 0, 13, 'I', 'H', 'D', 'R'};
  for (std::uint32_t v : {w, h}) {
    for (int shift = 24; shift >= 0; shift -= 8) {
      b.push_back(static_cast<std::uint8_t>(v >> shift));
    }
  }
  b.insert(b.end(), {8, 6, 0, 0, 0, 0x1F, 0x15, 0xC4, 0x89});
  return b;
}

inline std::string Marker(const char* tag, std::uint32_t col, std::int64_t col_off, std::uint32_t row,
                          std::int64_t row_off) {
  return std::string("<xdr:") + tag + "><xdr:col>" + std::to_string(col) + "</xdr:col><xdr:colOff>" +
         std::to_string(col_off) + "</xdr:colOff><xdr:row>" + std::to_string(row) + "</xdr:row><xdr:rowOff>" +
         std::to_string(row_off) + "</xdr:rowOff></xdr:" + tag + ">";
}

inline std::string Pic(std::uint32_t id, const char* rid) {
  return "<xdr:pic><xdr:nvPicPr><xdr:cNvPr id=\"" + std::to_string(id) + "\" name=\"Picture " + std::to_string(id - 1) +
         "\"/><xdr:cNvPicPr><a:picLocks noChangeAspect=\"1\"/></xdr:cNvPicPr></xdr:nvPicPr><xdr:blipFill>"
         "<a:blip xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" r:embed=\"" +
         rid +
         "\"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/>"
         "<a:ext cx=\"381000\" cy=\"762000\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></xdr:spPr>"
         "</xdr:pic><xdr:clientData/>";
}

inline std::string Rel(const char* id, const char* type, const char* target) {
  return std::string("<Relationship Id=\"") + id + "\" Type=\"" + type + "\" Target=\"" + target + "\"/>";
}

inline const PassthroughPart* Part(const Workbook& wb, const std::string& path) {
  for (const PassthroughPart& part : wb.passthrough_parts()) {
    if (part.path == path) {
      return &part;
    }
  }
  return nullptr;
}

inline Workbook RoundTrip(const Workbook& wb) {
  auto bytes = io::write_ooxml(wb);
  EXPECT_TRUE(static_cast<bool>(bytes));
  auto read = io::read_ooxml(io::ByteSpan{bytes.value().data(), bytes.value().size()});
  EXPECT_TRUE(static_cast<bool>(read));
  return std::move(read.value().workbook);
}

inline std::vector<DrawingObject> List(const Workbook& wb) {
  auto objects = list_drawing_objects(wb, 0);
  EXPECT_TRUE(static_cast<bool>(objects));
  return objects ? objects.value() : std::vector<DrawingObject>{};
}

// A workbook whose first sheet uses 18 pt rows and carries `drawing` with
// `rels`, plus the given media parts.
inline Workbook WithDrawing(const std::string& drawing, const std::string& rels,
                            const std::vector<std::string>& media) {
  Workbook wb = Workbook::create();
  SheetFormatDefaults& defaults = wb.sheet(0).mutable_format_defaults();
  defaults.default_row_height = 18.0;
  defaults.has_default_row_height = true;
  EXPECT_TRUE(static_cast<bool>(wb.add_passthrough_part(PassthroughPart(kDrawingPath, kCtDrawing, ToBytes(drawing)))));
  EXPECT_TRUE(static_cast<bool>(wb.add_passthrough_part(PassthroughPart(kRelsPath, "", ToBytes(rels)))));
  for (const std::string& path : media) {
    EXPECT_TRUE(static_cast<bool>(wb.add_passthrough_part(PassthroughPart(path, "", Png(40, 80)))));
  }
  wb.set_default_content_types({{"png", "image/png"}});
  wb.sheet(0).set_drawing_rel_target(kDrawingPath);
  return wb;
}
// Three 30 x 60 pt pictures at B5, D5 and F5 on 18 pt rows: move and size
// with cells, move only, and free floating.
inline Workbook ThreePlacements() {
  const std::string drawing = std::string(kWsDrOpen) + "<xdr:twoCellAnchor>" + Marker("from", 1, 38100, 4, 50800) +
                              Marker("to", 1, 419100, 7, 127000) + Pic(2, "rId1") +
                              "</xdr:twoCellAnchor><xdr:twoCellAnchor editAs=\"oneCell\">" +
                              Marker("from", 3, 38100, 4, 50800) + Marker("to", 3, 419100, 7, 127000) + Pic(3, "rId2") +
                              "</xdr:twoCellAnchor><xdr:twoCellAnchor editAs=\"absolute\">" +
                              Marker("from", 5, 38100, 4, 50800) + Marker("to", 5, 419100, 7, 127000) + Pic(4, "rId3") +
                              "</xdr:twoCellAnchor></xdr:wsDr>";
  const std::string rels = std::string(kRelsOpen) + Rel("rId1", kImageRel, "../media/image1.png") +
                           Rel("rId2", kImageRel, "../media/image2.png") +
                           Rel("rId3", kImageRel, "../media/image3.png") + "</Relationships>";
  return WithDrawing(drawing, rels, {"xl/media/image1.png", "xl/media/image2.png", "xl/media/image3.png"});
}

}  // namespace drawing_edit_test
}  // namespace formulon
