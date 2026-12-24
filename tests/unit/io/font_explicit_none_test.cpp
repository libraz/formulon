// A differential or run font's explicit `<u val="none"/>` / `<vertAlign val="baseline"/>` turns the
// underline / offset off over the cell's own font, so it is kept apart from an absent element.

#include <cstdint>
#include <string>
#include <vector>

#include "gtest/gtest.h"
#include "io/styles_reader.h"
#include "io/styles_writer.h"
#include "pugixml.hpp"

namespace formulon {
namespace io {
namespace {

constexpr const char* kHead =
    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n"
    "<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">";

StylesTable Read(const std::string& xml) {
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

std::string StylesWithDxfs(const std::string& dxfs) {
  return std::string(kHead) +
         "<fonts count=\"1\"><font><sz val=\"11\"/><name val=\"Calibri\"/></font></fonts>"
         "<fills count=\"1\"><fill><patternFill patternType=\"none\"/></fill></fills>"
         "<borders count=\"1\"><border/></borders>"
         "<cellXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellXfs>"
         "<dxfs count=\"2\">" +
         dxfs + "</dxfs></styleSheet>";
}

TEST(FontExplicitNone, DifferentialFontKeepsExplicitNoneAndBaseline) {
  const StylesTable table =
      Read(StylesWithDxfs("<dxf><font><b/><u val=\"none\"/><vertAlign val=\"baseline\"/></font></dxf>"
                          "<dxf><font><b/></font></dxf>"));
  ASSERT_EQ(table.dxfs.size(), 2U);
  const std::string dxfs = Section(write_styles(table), "<dxfs", "</dxfs>");
  EXPECT_NE(dxfs.find("<dxf><font><b/><u val=\"none\"/><vertAlign val=\"baseline\"/></font></dxf>"), std::string::npos)
      << dxfs;
  EXPECT_NE(dxfs.find("<dxf><font><b/></font></dxf>"), std::string::npos) << dxfs;
}

TEST(FontExplicitNone, ExplicitNoneIsNotTheAbsentElement) {
  const StylesTable table =
      Read(StylesWithDxfs("<dxf><font><u val=\"none\"/></font></dxf>"
                          "<dxf><font><vertAlign val=\"baseline\"/></font></dxf>"));
  ASSERT_EQ(table.dxfs.size(), 2U);
  DifferentialFormat absent;
  absent.has_font = true;
  EXPECT_FALSE(dxf_records_equal(table.dxfs[0], absent));
  EXPECT_FALSE(dxf_records_equal(table.dxfs[1], absent));
  EXPECT_FALSE(dxf_records_equal(table.dxfs[0], table.dxfs[1]));
  EXPECT_TRUE(dxf_records_equal(table.dxfs[0], table.dxfs[0]));
}

TEST(FontExplicitNone, SetValuesWriteTheirNames) {
  const StylesTable table =
      Read(StylesWithDxfs("<dxf><font><u/><vertAlign val=\"superscript\"/></font></dxf>"
                          "<dxf><font><u val=\"double\"/><vertAlign val=\"subscript\"/></font></dxf>"));
  const std::string dxfs = Section(write_styles(table), "<dxfs", "</dxfs>");
  EXPECT_NE(dxfs.find("<dxf><font><u val=\"single\"/><vertAlign val=\"superscript\"/></font></dxf>"), std::string::npos)
      << dxfs;
  EXPECT_NE(dxfs.find("<dxf><font><u val=\"double\"/><vertAlign val=\"subscript\"/></font></dxf>"), std::string::npos)
      << dxfs;
}

// A cell font is the base itself, so an explicit none or baseline says nothing and is omitted, as a false flag is.
TEST(FontExplicitNone, CellFontOmitsExplicitNoneAndBaseline) {
  const std::string xml =
      std::string(kHead) +
      "<fonts count=\"1\"><font><u val=\"none\"/><vertAlign val=\"baseline\"/><sz val=\"11\"/>"
      "<name val=\"Calibri\"/></font></fonts>"
      "<cellXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellXfs></styleSheet>";
  const std::string fonts = Section(write_styles(Read(xml)), "<fonts", "</fonts>");
  EXPECT_NE(fonts.find("<font><sz val=\"11\"/><name val=\"Calibri\"/></font>"), std::string::npos) << fonts;
}

TEST(FontExplicitNone, RunPropertiesKeepExplicitNoneAndBaseline) {
  pugi::xml_document doc;
  ASSERT_TRUE(doc.load_string("<rPr><u val=\"none\"/><vertAlign val=\"baseline\"/><sz val=\"11\"/></rPr>"));
  auto font_or = read_font(doc.child("rPr"));
  ASSERT_TRUE(static_cast<bool>(font_or));
  std::string out;
  append_run_properties(out, font_or.value());
  EXPECT_EQ(out, "<rPr><u val=\"none\"/><vertAlign val=\"baseline\"/><sz val=\"11\"/></rPr>");

  pugi::xml_document bare;
  ASSERT_TRUE(bare.load_string("<rPr><sz val=\"11\"/></rPr>"));
  auto bare_or = read_font(bare.child("rPr"));
  ASSERT_TRUE(static_cast<bool>(bare_or));
  out.clear();
  append_run_properties(out, bare_or.value());
  EXPECT_EQ(out, "<rPr><sz val=\"11\"/></rPr>");
}

}  // namespace
}  // namespace io
}  // namespace formulon
