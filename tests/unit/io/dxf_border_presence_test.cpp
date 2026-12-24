// A differential border states only the edges it sets, and may state diagonalUp / diagonalDown as "0"; the
// `<borders>` list always writes all five edges.

#include <cstdint>
#include <string>
#include <vector>

#include "gtest/gtest.h"
#include "io/styles_reader.h"
#include "io/styles_writer.h"

namespace formulon {
namespace io {
namespace {

constexpr const char* kTop = "<top style=\"thin\"><color theme=\"7\" tint=\"0.39997558519241921\"/></top>";

StylesTable Read(const std::string& borders, const std::string& dxfs) {
  const std::string xml = std::string(
                              "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n"
                              "<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">"
                              "<fonts count=\"1\"><font><sz val=\"11\"/><name val=\"Calibri\"/></font></fonts>"
                              "<fills count=\"1\"><fill><patternFill patternType=\"none\"/></fill></fills>"
                              "<borders count=\"1\">") +
                          borders +
                          "</borders><cellXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" "
                          "borderId=\"0\"/></cellXfs><dxfs count=\"1\">" +
                          dxfs + "</dxfs></styleSheet>";
  const std::vector<std::uint8_t> bytes(xml.begin(), xml.end());
  auto read_or = read_styles(bytes);
  EXPECT_TRUE(static_cast<bool>(read_or));
  return read_or ? read_or.value() : StylesTable{};
}

std::string Section(const std::string& xml, const std::string& open, const std::string& close) {
  const std::size_t pos = xml.find(open);
  if (pos == std::string::npos) {
    return {};
  }
  return xml.substr(pos, xml.find(close, pos) - pos);
}

constexpr const char* kCellBorder = "<border><left/><right/><top/><bottom/><diagonal/></border>";

TEST(DxfBorderPresence, StatedFalseDiagonalsAndBareEdgesRoundTrip) {
  const std::string dxf =
      std::string("<dxf><border diagonalUp=\"0\" diagonalDown=\"0\" outline=\"0\"><left/><right/>") + kTop +
      "<bottom/></border></dxf>";
  const std::string dxfs = Section(write_styles(Read(kCellBorder, dxf)), "<dxfs", "</dxfs>");
  EXPECT_NE(dxfs.find(dxf), std::string::npos) << dxfs;
}

TEST(DxfBorderPresence, OneEdgeWritesOneEdge) {
  const std::string dxf = std::string("<dxf><border>") + kTop + "</border></dxf>";
  const std::string dxfs = Section(write_styles(Read(kCellBorder, dxf)), "<dxfs", "</dxfs>");
  EXPECT_NE(dxfs.find(dxf), std::string::npos) << dxfs;
}

TEST(DxfBorderPresence, StyledDiagonalKeepsItsFlags) {
  const std::string dxf =
      "<dxf><border diagonalUp=\"1\" diagonalDown=\"1\"><diagonal style=\"thin\"><color rgb=\"FF111111\"/>"
      "</diagonal></border></dxf>";
  const std::string dxfs = Section(write_styles(Read(kCellBorder, dxf)), "<dxfs", "</dxfs>");
  EXPECT_NE(dxfs.find(dxf), std::string::npos) << dxfs;
}

TEST(DxfBorderPresence, CellBorderWritesAllFiveEdges) {
  const StylesTable table = Read(std::string("<border diagonalUp=\"0\">") + kTop + "</border>", "<dxf/>");
  const std::string borders = Section(write_styles(table), "<borders", "</borders>");
  EXPECT_NE(borders.find(std::string("<border><left/><right/>") + kTop + "<bottom/><diagonal/></border>"),
            std::string::npos)
      << borders;
}

TEST(DxfBorderPresence, BuiltBorderWritesAllFiveEdges) {
  StylesTable table;
  DifferentialFormat dxf;
  dxf.has_border = true;
  dxf.border.top.style = 1;
  table.dxfs.push_back(dxf);
  const std::string dxfs = Section(write_styles(table), "<dxfs", "</dxfs>");
  EXPECT_NE(dxfs.find("<border><left/><right/><top style=\"thin\"/><bottom/><diagonal/></border>"), std::string::npos)
      << dxfs;
}

TEST(DxfBorderPresence, StatedEdgesAreNotAllEdges) {
  const StylesTable one = Read(kCellBorder, std::string("<dxf><border>") + kTop + "</border></dxf>");
  const StylesTable all =
      Read(kCellBorder, std::string("<dxf><border><left/><right/>") + kTop + "<bottom/><diagonal/></border></dxf>");
  const StylesTable zero = Read(kCellBorder, std::string("<dxf><border diagonalUp=\"0\"><left/><right/>") + kTop +
                                                 "<bottom/><diagonal/></border></dxf>");
  ASSERT_EQ(one.dxfs.size(), 1U);
  ASSERT_EQ(all.dxfs.size(), 1U);
  ASSERT_EQ(zero.dxfs.size(), 1U);
  EXPECT_FALSE(dxf_records_equal(one.dxfs[0], all.dxfs[0]));
  EXPECT_FALSE(dxf_records_equal(zero.dxfs[0], all.dxfs[0]));
  EXPECT_TRUE(dxf_records_equal(one.dxfs[0], one.dxfs[0]));
}

}  // namespace
}  // namespace io
}  // namespace formulon
