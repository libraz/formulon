#include "io/color_spec_xml.h"

#include <cstdint>
#include <string>

#include "gtest/gtest.h"
#include "pugixml.hpp"

namespace formulon::io {
namespace {

ColorSpec Read(const char* xml) {
  pugi::xml_document doc;
  EXPECT_TRUE(doc.load_string(xml));
  return read_color_spec(doc.first_child());
}

std::string Write(const ColorSpec& spec, std::uint32_t fallback = 0xFF000000U) {
  std::string out;
  append_color_spec_attrs(out, spec, fallback);
  return out;
}

TEST(ColorSpecXml, RgbRoundTrips) {
  const ColorSpec spec = Read("<color rgb=\"FF336699\"/>");
  EXPECT_EQ(spec.kind, ColorSpec::Kind::kRgb);
  EXPECT_EQ(spec.rgb, 0xFF336699U);
  EXPECT_EQ(Write(spec), " rgb=\"FF336699\"");
}

// A tint loads as Excel holds it, trunc(tint * 32767) / 32767, and saves in Excel's spelling of that value.
TEST(ColorSpecXml, ThemeTintLoadsQuantisedAndSavesExcelText) {
  const ColorSpec spec = Read("<color theme=\"4\" tint=\"-0.25\"/>");
  EXPECT_EQ(spec.kind, ColorSpec::Kind::kTheme);
  EXPECT_EQ(spec.theme, 4U);
  EXPECT_EQ(spec.tint, -8191.0 / 32767.0);
  EXPECT_EQ(Write(spec), " theme=\"4\" tint=\"-0.249977111117893\"");
  const ColorSpec lighter = Read("<color theme=\"4\" tint=\"0.4\"/>");
  EXPECT_EQ(lighter.tint, 13106.0 / 32767.0);
  EXPECT_EQ(Write(lighter), " theme=\"4\" tint=\"0.39997558519241921\"");
  EXPECT_EQ(Write(Read("<color theme=\"4\" tint=\"0.39997558519241921\"/>")),
            " theme=\"4\" tint=\"0.39997558519241921\"");
}

TEST(ColorSpecXml, TintTooLargeToScaleIsKeptAsRead) {
  const ColorSpec spec = Read("<color theme=\"4\" tint=\"1e308\"/>");
  EXPECT_EQ(spec.tint, 1e308);
  EXPECT_EQ(Write(spec), " theme=\"4\" tint=\"1E+308\"");
  EXPECT_EQ(Read("<color theme=\"4\" tint=\"-1e308\"/>").tint, -1e308);
}

TEST(ColorSpecXml, TintBelowOneStepLoadsAsNoTint) {
  const ColorSpec spec = Read("<color theme=\"4\" tint=\"0.00003\"/>");
  EXPECT_EQ(spec.tint, 0.0);
  EXPECT_EQ(Write(spec), " theme=\"4\"");
}

TEST(ColorSpecXml, ThemeWithoutTintOmitsTint) {
  EXPECT_EQ(Write(Read("<color theme=\"1\"/>")), " theme=\"1\"");
}

TEST(ColorSpecXml, IndexedRoundTrips) {
  const ColorSpec spec = Read("<color indexed=\"10\"/>");
  EXPECT_EQ(spec.kind, ColorSpec::Kind::kIndexed);
  EXPECT_EQ(spec.indexed, 10U);
  EXPECT_EQ(Write(spec), " indexed=\"10\"");
}

TEST(ColorSpecXml, AutoRoundTrips) {
  const ColorSpec spec = Read("<color auto=\"1\"/>");
  EXPECT_EQ(spec.kind, ColorSpec::Kind::kAuto);
  EXPECT_EQ(Write(spec), " auto=\"1\"");
}

// Excel keeps a tint on every selector, quantised as a theme tint is, and writes it after the selector.
TEST(ColorSpecXml, TintIsKeptOnEverySelector) {
  for (const char* xml : {"<color rgb=\"FFFF0000\" tint=\"-0.5\"/>", "<color indexed=\"65\" tint=\"-0.5\"/>",
                          "<color auto=\"1\" tint=\"-0.5\"/>"}) {
    const ColorSpec spec = Read(xml);
    EXPECT_EQ(spec.tint, -16383.0 / 32767.0) << xml;
    const std::string written = Write(spec);
    EXPECT_EQ(written.substr(written.find(" tint=")), " tint=\"-0.499984740745262\"") << xml;
  }
  EXPECT_EQ(Write(Read("<color rgb=\"FF4472C4\" tint=\"0.6\"/>")), " rgb=\"FF4472C4\" tint=\"0.59999389629810485\"");
}

// The element form of the same attributes, replacing whatever the element held.
TEST(ColorSpecXml, SetAttrsReplacesTheElementsAttributes) {
  pugi::xml_document doc;
  ASSERT_TRUE(doc.load_string("<tabColor theme=\"3\" tint=\"0.25\"/>"));
  set_color_spec_attrs(doc.first_child(), Read("<color indexed=\"10\" tint=\"0.4\"/>"));
  std::string attrs;
  for (const pugi::xml_attribute a : doc.first_child().attributes()) {
    attrs.append(" ").append(a.name()).append("=").append(a.value());
  }
  EXPECT_EQ(attrs, " indexed=10 tint=0.39997558519241921");
}

TEST(ColorSpecXml, AbsentOrEmptyIsNoneAndWritesFallback) {
  EXPECT_EQ(Read("<color/>").kind, ColorSpec::Kind::kNone);
  EXPECT_EQ(read_color_spec(pugi::xml_node()).kind, ColorSpec::Kind::kNone);
  EXPECT_EQ(Write(ColorSpec{}, 0x80112233U), " rgb=\"80112233\"");
}

// Index attributes take plain decimal digits, as Excel reads them: any other text reads as 0.
TEST(ColorSpecXml, MalformedIndexReadsAsZero) {
  for (const char* text : {"0x4", " 4", "4px", "-1", "", "4294967296"}) {
    const std::string theme = std::string("<color theme=\"") + text + "\"/>";
    EXPECT_EQ(Read(theme.c_str()).theme, 0U) << text;
    const std::string indexed = std::string("<color indexed=\"") + text + "\"/>";
    EXPECT_EQ(Read(indexed.c_str()).indexed, 0U) << text;
  }
  EXPECT_EQ(Read("<color theme=\"4294967295\"/>").theme, 4294967295U);
}

}  // namespace
}  // namespace formulon::io
