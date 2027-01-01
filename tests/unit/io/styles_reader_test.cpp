//
// Unit tests for `formulon::io::read_styles`. The reader builds a flat
// `StylesTable` carrying every record kind needed for round-trip
// (`fonts`, `fills`, `borders`, `num_fmts`, `cell_xfs`) plus an
// interned vector of custom number-format strings.

#include "io/styles_reader.h"

#include <cstdint>
#include <string>
#include <string_view>
#include <vector>

#include "gtest/gtest.h"
#include "io/styles_writer.h"
#include "utils/error.h"

namespace formulon {
namespace io {
namespace {

std::vector<std::uint8_t> Bytes(std::string_view xml) {
  return std::vector<std::uint8_t>(xml.begin(), xml.end());
}

constexpr std::string_view kXmlDecl = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n";

TEST(StylesReader, EmptyStyleSheetSelfClosing) {
  std::string xml(kXmlDecl);
  xml.append("<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"/>");

  auto result_or = read_styles(Bytes(xml));
  ASSERT_TRUE(static_cast<bool>(result_or)) << "read failed: " << result_or.error().message();
  // Default tables guarantee `xf_index = 0` always resolves: each list
  // carries at least one default entry even when the source document
  // has no children.
  EXPECT_EQ(result_or.value().fonts.size(), 1U);
  EXPECT_EQ(result_or.value().fills.size(), 1U);
  EXPECT_EQ(result_or.value().borders.size(), 1U);
  EXPECT_EQ(result_or.value().cell_xfs.size(), 1U);
  EXPECT_TRUE(result_or.value().num_fmts.empty());
}

TEST(StylesReader, EmptyStyleSheetWithChildren) {
  std::string xml(kXmlDecl);
  xml.append("<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">\n");
  xml.append("  <fonts count=\"1\"><font><sz val=\"11\"/><name val=\"Calibri\"/></font></fonts>\n");
  xml.append("  <fills count=\"1\"><fill><patternFill patternType=\"none\"/></fill></fills>\n");
  xml.append("  <borders count=\"1\"><border/></borders>\n");
  xml.append(
      "  <cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs>\n");
  xml.append("  <cellXfs count=\"0\"></cellXfs>\n");
  xml.append("</styleSheet>");

  auto result_or = read_styles(Bytes(xml));
  ASSERT_TRUE(static_cast<bool>(result_or));
  // Empty `cellXfs` falls back to one default `<xf>` so the index
  // space stays self-consistent.
  EXPECT_EQ(result_or.value().cell_xfs.size(), 1U);
  EXPECT_TRUE(result_or.value().num_fmts.empty());
}

TEST(StylesReader, ReadsCellXfFields) {
  std::string xml(kXmlDecl);
  xml.append("<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">\n");
  // The record tables an `<xf>` may reference; without them `fontId="1"`
  // and `fillId="2"` name nothing and the reader falls back to record 0.
  xml.append("  <fonts count=\"2\"><font><sz val=\"11\"/></font><font><b/></font></fonts>\n");
  xml.append(
      "  <fills count=\"3\"><fill><patternFill patternType=\"none\"/></fill>"
      "<fill><patternFill patternType=\"gray125\"/></fill>"
      "<fill><patternFill patternType=\"solid\"/></fill></fills>\n");
  xml.append("  <cellXfs count=\"3\">\n");
  xml.append("    <xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/>\n");
  xml.append("    <xf numFmtId=\"14\" fontId=\"1\" fillId=\"2\" borderId=\"0\"/>\n");
  xml.append("    <xf numFmtId=\"164\" fontId=\"0\" fillId=\"0\" borderId=\"0\">");
  xml.append("<alignment horizontal=\"center\" vertical=\"top\" wrapText=\"1\"/></xf>\n");
  xml.append("  </cellXfs>\n");
  xml.append("</styleSheet>");

  auto result_or = read_styles(Bytes(xml));
  ASSERT_TRUE(static_cast<bool>(result_or));
  ASSERT_EQ(result_or.value().cell_xfs.size(), 3U);
  EXPECT_EQ(result_or.value().cell_xfs[0].num_fmt_id, 0U);
  EXPECT_EQ(result_or.value().cell_xfs[1].num_fmt_id, 14U);
  EXPECT_EQ(result_or.value().cell_xfs[1].font_index, 1U);
  EXPECT_EQ(result_or.value().cell_xfs[1].fill_index, 2U);
  EXPECT_EQ(result_or.value().cell_xfs[2].horizontal_align, 2U);  // center
  EXPECT_EQ(result_or.value().cell_xfs[2].vertical_align, 0U);    // top
  EXPECT_TRUE(result_or.value().cell_xfs[2].wrap_text);
  EXPECT_TRUE(result_or.value().cell_xfs[2].has_horizontal_align);
  EXPECT_TRUE(result_or.value().cell_xfs[2].has_vertical_align);
  EXPECT_TRUE(result_or.value().cell_xfs[2].has_wrap_text);
}

TEST(StylesReader, CollapsesXmlWhitespaceInNumbersAndAcceptsSignedLexicalForms) {
  std::string xml(kXmlDecl);
  xml.append("<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">");
  xml.append("<fonts count=\"2\"><font><sz val=\"11\"/></font><font><b/></font></fonts>");
  xml.append("<cellXfs count=\"1\"><xf fontId=\"1\" fillId=\"0\" borderId=\"0\" numFmtId=\"14\" ");
  xml.append("applyFont=\"true\" quotePrefix=\" 1 \">");
  xml.append("<alignment horizontal=\"center\" vertical=\"bottom\" wrapText=\" 0 \" ");
  xml.append("justifyLastLine=\" false \" textRotation=\" +255 \" indent=\" +7 \" ");
  xml.append("relativeIndent=\" +3 \" shrinkToFit=\" 0 \" readingOrder=\" +2 \"/></xf>");
  xml.append("</cellXfs></styleSheet>");

  auto result_or = read_styles(Bytes(xml));
  ASSERT_TRUE(static_cast<bool>(result_or)) << result_or.error().message();
  const CellXf& xf = result_or.value().cell_xfs[0];
  EXPECT_EQ(xf.font_index, 1U);
  EXPECT_EQ(xf.num_fmt_id, 14U);
  EXPECT_TRUE(xf.apply_font);
  // A padded boolean is not one of the four literals, so it reads as the default.
  EXPECT_FALSE(xf.quote_prefix);
  EXPECT_EQ(xf.horizontal_align, 2U);
  EXPECT_EQ(xf.vertical_align, 2U);
  EXPECT_FALSE(xf.wrap_text);
  EXPECT_FALSE(xf.justify_last_line);
  EXPECT_TRUE(xf.has_horizontal_align);
  EXPECT_TRUE(xf.has_vertical_align);
  // Padded `wrapText` / `justifyLastLine` read as absent.
  EXPECT_FALSE(xf.has_wrap_text);
  EXPECT_FALSE(xf.has_justify_last_line);
  EXPECT_EQ(xf.text_rotation, 255U);
  EXPECT_EQ(xf.indent, 7U);
  EXPECT_EQ(xf.relative_indent, 3);
  EXPECT_FALSE(xf.shrink_to_fit);
  EXPECT_EQ(xf.reading_order, 2U);
}

TEST(StylesReader, ReadsCellXfProtection) {
  // Excel-shaped input: default xf (no protection) plus an unlocked
  // input-cell xf. The reader must distinguish "no element" from
  // "explicit locked=0".
  std::string xml(kXmlDecl);
  xml.append("<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">\n");
  xml.append("  <cellXfs count=\"2\">\n");
  xml.append("    <xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/>\n");
  xml.append("    <xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" applyProtection=\"1\">");
  xml.append("<protection locked=\"0\" hidden=\"1\"/></xf>\n");
  xml.append("  </cellXfs>\n");
  xml.append("</styleSheet>");

  auto result_or = read_styles(Bytes(xml));
  ASSERT_TRUE(static_cast<bool>(result_or)) << "read failed: " << result_or.error().message();
  const StylesTable& table = result_or.value();
  ASSERT_EQ(table.cell_xfs.size(), 2U);
  EXPECT_FALSE(table.cell_xfs[0].has_protection);
  EXPECT_TRUE(table.cell_xfs[0].locked);  // schema default
  EXPECT_FALSE(table.cell_xfs[0].hidden);
  EXPECT_TRUE(table.cell_xfs[1].has_protection);
  EXPECT_TRUE(table.cell_xfs[1].has_locked);
  EXPECT_FALSE(table.cell_xfs[1].locked);
  EXPECT_TRUE(table.cell_xfs[1].has_hidden);
  EXPECT_TRUE(table.cell_xfs[1].hidden);
}

TEST(StylesReader, ReadsWhichProtectionAttributesAreStated) {
  std::string xml(kXmlDecl);
  xml.append("<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">\n");
  xml.append("  <cellXfs count=\"4\">\n");
  xml.append("    <xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"><protection/></xf>\n");
  xml.append("    <xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"><protection locked=\"1\"/></xf>\n");
  xml.append("    <xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"><protection hidden=\"0\"/></xf>\n");
  xml.append("    <xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/>\n");
  xml.append("  </cellXfs>\n");
  xml.append("</styleSheet>");

  auto result_or = read_styles(Bytes(xml));
  ASSERT_TRUE(static_cast<bool>(result_or)) << "read failed: " << result_or.error().message();
  const std::vector<CellXf>& xfs = result_or.value().cell_xfs;
  ASSERT_EQ(xfs.size(), 4U);
  EXPECT_TRUE(xfs[0].has_protection);
  EXPECT_FALSE(xfs[0].has_locked);
  EXPECT_FALSE(xfs[0].has_hidden);
  EXPECT_TRUE(xfs[1].has_protection);
  EXPECT_TRUE(xfs[1].has_locked);
  EXPECT_TRUE(xfs[1].locked);
  EXPECT_FALSE(xfs[1].has_hidden);
  EXPECT_TRUE(xfs[2].has_protection);
  EXPECT_FALSE(xfs[2].has_locked);
  EXPECT_TRUE(xfs[2].has_hidden);
  EXPECT_FALSE(xfs[2].hidden);
  EXPECT_FALSE(xfs[3].has_protection);
}

TEST(StylesReader, ReadsOptionalAlignmentAttributesWithPresence) {
  std::string xml(kXmlDecl);
  xml.append("<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">\n");
  xml.append("  <cellXfs count=\"3\">\n");
  xml.append("    <xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/>\n");
  xml.append("    <xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\">");
  xml.append("<alignment textRotation=\"255\" indent=\"7\" relativeIndent=\"-3\" ");
  xml.append("shrinkToFit=\"0\" readingOrder=\"2\"/></xf>\n");
  xml.append("    <xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\">");
  xml.append("<alignment textRotation=\"0\" indent=\"0\" relativeIndent=\"0\" ");
  xml.append("shrinkToFit=\"1\" readingOrder=\"0\"/></xf>\n");
  xml.append("  </cellXfs>\n</styleSheet>");

  auto result_or = read_styles(Bytes(xml));
  ASSERT_TRUE(static_cast<bool>(result_or)) << result_or.error().message();
  const auto& xfs = result_or.value().cell_xfs;
  ASSERT_EQ(xfs.size(), 3U);
  EXPECT_FALSE(xfs[0].has_text_rotation);
  EXPECT_FALSE(xfs[0].has_indent);
  EXPECT_FALSE(xfs[0].has_relative_indent);
  EXPECT_FALSE(xfs[0].has_shrink_to_fit);
  EXPECT_FALSE(xfs[0].has_reading_order);
  EXPECT_TRUE(xfs[1].has_text_rotation);
  EXPECT_EQ(xfs[1].text_rotation, 255U);
  EXPECT_TRUE(xfs[1].has_indent);
  EXPECT_EQ(xfs[1].indent, 7U);
  EXPECT_TRUE(xfs[1].has_relative_indent);
  EXPECT_EQ(xfs[1].relative_indent, -3);
  EXPECT_TRUE(xfs[1].has_shrink_to_fit);
  EXPECT_FALSE(xfs[1].shrink_to_fit);
  EXPECT_TRUE(xfs[1].has_reading_order);
  EXPECT_EQ(xfs[1].reading_order, 2U);
  EXPECT_TRUE(xfs[2].has_text_rotation);
  EXPECT_EQ(xfs[2].text_rotation, 0U);
  EXPECT_TRUE(xfs[2].has_shrink_to_fit);
  EXPECT_TRUE(xfs[2].shrink_to_fit);
}

TEST(StylesReader, PreservesEmptyAlignmentPresence) {
  std::string xml(kXmlDecl);
  xml.append("<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">");
  xml.append("<cellXfs count=\"2\"><xf/><xf><alignment/></xf></cellXfs></styleSheet>");

  auto result_or = read_styles(Bytes(xml));
  ASSERT_TRUE(static_cast<bool>(result_or)) << result_or.error().message();
  ASSERT_EQ(result_or.value().cell_xfs.size(), 2U);
  EXPECT_FALSE(result_or.value().cell_xfs[0].has_alignment);
  EXPECT_TRUE(result_or.value().cell_xfs[1].has_alignment);
  EXPECT_EQ(result_or.value().cell_xfs[1].vertical_align, 2U);
}

TEST(StylesReader, RejectsMalformedAlignmentAttributesWithContext) {
  const std::vector<std::string> alignments = {
      "<alignment textRotation=\"256\"/>",
      "<alignment textRotation=\"wat\"/>",
      "<alignment indent=\"256\"/>",
      "<alignment readingOrder=\"3\"/>",
      "<alignment relativeIndent=\"2147483648\"/>",
      "<alignment horizontal=\"sideways\"/>",
      "<alignment horizontal=\" center \"/>",
      "<alignment vertical=\" bottom \"/>",
      "<alignment horizontal=\" center nope \"/>",
      "<alignment textRotation=\"-1\"/>",
      "<alignment indent=\"-1\"/>",
      "<alignment readingOrder=\"4294967296\"/>",
      "<alignment readingOrder=\"+\"/>",
  };
  for (const std::string& alignment : alignments) {
    std::string xml(kXmlDecl);
    xml.append("<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">");
    xml.append("<cellXfs count=\"1\"><xf>");
    xml.append(alignment);
    xml.append("</xf></cellXfs></styleSheet>");
    auto result_or = read_styles(Bytes(xml));
    ASSERT_FALSE(static_cast<bool>(result_or)) << alignment;
    EXPECT_EQ(result_or.error().code, FormulonErrorCode::kIoSheetCorrupt) << alignment;
    EXPECT_NE(result_or.error().context().find("section=cellXfs"), std::string::npos) << alignment;
    EXPECT_NE(result_or.error().context().find("index=0"), std::string::npos) << alignment;
  }
}

TEST(StylesReader, KeepsATextRotationPastTheSettableRange) {
  for (const std::uint32_t rotation : {181U, 200U, 254U}) {
    std::string xml(kXmlDecl);
    xml.append("<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">");
    xml.append("<cellXfs count=\"1\"><xf><alignment textRotation=\"" + std::to_string(rotation) + "\"/>");
    xml.append("</xf></cellXfs></styleSheet>");
    auto result_or = read_styles(Bytes(xml));
    ASSERT_TRUE(static_cast<bool>(result_or)) << rotation << ": " << result_or.error().message();
    ASSERT_EQ(result_or.value().cell_xfs.size(), 1U);
    EXPECT_TRUE(result_or.value().cell_xfs[0].has_text_rotation);
    EXPECT_EQ(result_or.value().cell_xfs[0].text_rotation, rotation);
  }
}

TEST(StylesReader, MalformedBooleanAttributesReadAsTheirSchemaDefault) {
  std::string xml(kXmlDecl);
  xml.append("<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">");
  xml.append("<cellXfs count=\"1\"><xf applyFont=\"TRUE\" quotePrefix=\"yes\">");
  xml.append("<alignment wrapText=\"yes\" shrinkToFit=\"tr ue\"/>");
  xml.append("<protection locked=\"False\" hidden=\"\"/></xf></cellXfs></styleSheet>");

  auto result_or = read_styles(Bytes(xml));
  ASSERT_TRUE(static_cast<bool>(result_or)) << result_or.error().message();
  const CellXf& xf = result_or.value().cell_xfs[0];
  EXPECT_FALSE(xf.apply_font);
  EXPECT_FALSE(xf.quote_prefix);
  EXPECT_FALSE(xf.wrap_text);
  EXPECT_FALSE(xf.shrink_to_fit);
  EXPECT_FALSE(xf.has_wrap_text);
  EXPECT_FALSE(xf.has_shrink_to_fit);
  EXPECT_FALSE(xf.has_locked);
  EXPECT_FALSE(xf.has_hidden);
  EXPECT_TRUE(xf.locked);
  EXPECT_FALSE(xf.hidden);
}

TEST(StylesReader, NonFiniteFontSizeAndTintKeepTheirDefaults) {
  // `strtod` would turn these into an infinite font size and a NaN tint,
  // which then flow into the row-height estimate and into every channel of
  // the resolved colour. `tint` is signed by schema, so the gate here is
  // finiteness rather than non-negativity; `sz` is a measurement and takes
  // both.
  for (const char* spelling : {"INF", "NaN", "1e999", "0x10", "abc"}) {
    std::string xml(kXmlDecl);
    xml.append("<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">\n");
    xml.append("  <fonts count=\"1\"><font><sz val=\"");
    xml.append(spelling);
    xml.append("\"/><color theme=\"3\" tint=\"");
    xml.append(spelling);
    xml.append("\"/><name val=\"Calibri\"/></font></fonts>\n");
    xml.append("</styleSheet>");

    auto result_or = read_styles(Bytes(xml));
    ASSERT_TRUE(static_cast<bool>(result_or)) << spelling << ": " << result_or.error().message();
    ASSERT_EQ(result_or.value().fonts.size(), 1U) << spelling;
    EXPECT_EQ(result_or.value().fonts[0].size, 11.0) << spelling;
    EXPECT_EQ(result_or.value().fonts[0].color.tint, 0.0) << spelling;
  }
}

TEST(StylesReader, NegativeTintIsKeptButNegativeFontSizeIsNot) {
  std::string xml(kXmlDecl);
  xml.append("<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">\n");
  xml.append("  <fonts count=\"1\"><font><sz val=\"-11\"/><color theme=\"3\" tint=\"-0.25\"/>");
  xml.append("<name val=\"Calibri\"/></font></fonts>\n");
  xml.append("</styleSheet>");

  auto result_or = read_styles(Bytes(xml));
  ASSERT_TRUE(static_cast<bool>(result_or)) << "read failed: " << result_or.error().message();
  ASSERT_EQ(result_or.value().fonts.size(), 1U);
  // ECMA-376 bounds `tint` to [-1.0, 1.0]; a darkening tint is ordinary.
  EXPECT_EQ(result_or.value().fonts[0].color.tint, -8191.0 / 32767.0);
  EXPECT_EQ(result_or.value().fonts[0].size, 11.0);
}

TEST(StylesReader, ReadsColorSelectorsWithoutResolvingArgb) {
  std::string xml(kXmlDecl);
  xml.append("<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">\n");
  xml.append("  <fonts count=\"1\"><font><sz val=\"11\"/><color theme=\"3\" tint=\"0.5\"/>");
  xml.append("<name val=\"Calibri\"/></font></fonts>\n");
  xml.append("  <fills count=\"1\"><fill><patternFill patternType=\"solid\">");
  xml.append("<fgColor indexed=\"9\"/><bgColor auto=\"1\"/></patternFill></fill></fills>\n");
  xml.append("</styleSheet>");

  auto result_or = read_styles(Bytes(xml));
  ASSERT_TRUE(static_cast<bool>(result_or)) << "read failed: " << result_or.error().message();
  StylesTable& table = result_or.value();
  ASSERT_EQ(table.fonts.size(), 1U);
  EXPECT_EQ(table.fonts[0].color.kind, ColorSpec::Kind::kTheme);
  EXPECT_EQ(table.fonts[0].color.theme, 3U);
  EXPECT_EQ(table.fonts[0].color.tint, 16383.0 / 32767.0);
  ASSERT_EQ(table.fills.size(), 1U);
  EXPECT_EQ(table.fills[0].fg.kind, ColorSpec::Kind::kIndexed);
  EXPECT_EQ(table.fills[0].fg.indexed, 9U);
  EXPECT_EQ(table.fills[0].bg.kind, ColorSpec::Kind::kAuto);

  // The selector is authoritative. Deliberately change the compatibility
  // ARGB fallbacks to unrelated values and verify that serialization still
  // emits theme/indexed/auto selectors rather than treating those values as
  // Excel-rendered colours. No theme or indexed fallback RGB is assumed.
  table.fonts[0].color_argb = 0xFFFFFFFFU;
  table.fills[0].fg_argb = 0xFF00FF00U;
  table.fills[0].bg_argb = 0xFF0000FFU;
  const std::string serialized = write_styles(table);
  EXPECT_NE(serialized.find("<color theme=\"3\" tint=\"0.499984740745262\"/>"), std::string::npos);
  EXPECT_NE(serialized.find("<fgColor indexed=\"9\"/>"), std::string::npos);
  EXPECT_NE(serialized.find("<bgColor auto=\"1\"/>"), std::string::npos);
  EXPECT_EQ(serialized.find("<color rgb=\"FFFFFFFF\"/>"), std::string::npos);
  EXPECT_EQ(serialized.find("<fgColor rgb=\"FF00FF00\"/>"), std::string::npos);
  EXPECT_EQ(serialized.find("<bgColor rgb=\"FF0000FF\"/>"), std::string::npos);
}

TEST(StylesReader, ReadsFontVertAlignFamilyCharset) {
  std::string xml(kXmlDecl);
  xml.append("<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">\n");
  xml.append("  <fonts count=\"1\"><font><vertAlign val=\"subscript\"/><sz val=\"11\"/>");
  xml.append("<name val=\"MS Gothic\"/><family val=\"3\"/><charset val=\"128\"/></font></fonts>\n");
  xml.append("</styleSheet>");

  auto result_or = read_styles(Bytes(xml));
  ASSERT_TRUE(static_cast<bool>(result_or)) << "read failed: " << result_or.error().message();
  const StylesTable& table = result_or.value();
  ASSERT_EQ(table.fonts.size(), 1U);
  EXPECT_EQ(table.fonts[0].vert_align, 2U);  // subscript
  EXPECT_TRUE(table.fonts[0].has_family);
  EXPECT_EQ(table.fonts[0].family, 3U);
  EXPECT_TRUE(table.fonts[0].has_charset);
  EXPECT_EQ(table.fonts[0].charset, 128U);
}

// Measured in Mac Excel: an `xsd:int` family or charset keeps its low byte, a low
// byte of 0 is dropped on save, and a value outside `xsd:int` refuses the file.
TEST(StylesReader, FontFamilyAndCharsetKeepTheLowByteOfAnXsdInt) {
  const auto read = [](std::string_view family, std::string_view charset) {
    std::string xml(kXmlDecl);
    xml.append("<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><fonts count=\"1\">");
    xml.append("<font><sz val=\"11\"/><family val=\"").append(family).append("\"/><charset val=\"");
    xml.append(charset).append("\"/></font></fonts></styleSheet>");
    return read_styles(Bytes(xml));
  };
  struct Case {
    std::string_view text;
    bool present;
    std::uint8_t value;
  };
  for (const Case& c :
       {Case{"300", true, 44U}, Case{"65580", true, 44U}, Case{"+300", true, 44U}, Case{"-1", true, 255U},
        Case{"-300", true, 212U}, Case{"255", true, 255U}, Case{"256", false, 0U}, Case{"0", false, 0U}}) {
    const auto charset_or = read("2", c.text);
    ASSERT_TRUE(static_cast<bool>(charset_or)) << c.text << ": " << charset_or.error().message();
    const FontRecord& by_charset = charset_or.value().fonts[0];
    EXPECT_EQ(by_charset.has_charset, c.present) << c.text;
    EXPECT_EQ(by_charset.charset, c.value) << c.text;
    const auto family_or = read(c.text, "128");
    ASSERT_TRUE(static_cast<bool>(family_or)) << c.text << ": " << family_or.error().message();
    const FontRecord& by_family = family_or.value().fonts[0];
    EXPECT_EQ(by_family.has_family, c.present) << c.text;
    EXPECT_EQ(by_family.family, c.value) << c.text;
  }
  for (const std::string_view bad : {"abc", "128.5", "2147483948", "4294967296"}) {
    const auto charset_or = read("2", bad);
    ASSERT_FALSE(static_cast<bool>(charset_or)) << bad;
    EXPECT_EQ(charset_or.error().code, FormulonErrorCode::kIoSheetCorrupt) << bad;
    const auto family_or = read(bad, "128");
    ASSERT_FALSE(static_cast<bool>(family_or)) << bad;
    EXPECT_EQ(family_or.error().code, FormulonErrorCode::kIoSheetCorrupt) << bad;
  }
}

TEST(StylesReader, ReadsFontThemeScheme) {
  std::string xml(kXmlDecl);
  xml.append("<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">\n");
  xml.append("  <fonts count=\"3\">");
  // The shape Excel writes for a ja-JP workbook's Normal font.
  xml.append("<font><sz val=\"11\"/><name val=\"\xE6\xB8\xB8\xE3\x82\xB4\xE3\x82\xB7\xE3\x83\x83\xE3\x82\xAF\"/>");
  xml.append("<family val=\"3\"/><charset val=\"128\"/><scheme val=\"minor\"/></font>");
  xml.append("<font><sz val=\"18\"/><name val=\"Calibri Light\"/><scheme val=\"major\"/></font>");
  // A value from a future schema must not become a link Excel cannot follow.
  xml.append("<font><sz val=\"11\"/><name val=\"Calibri\"/><scheme val=\"tertiary\"/></font>");
  xml.append("</fonts>\n</styleSheet>");

  auto result_or = read_styles(Bytes(xml));
  ASSERT_TRUE(static_cast<bool>(result_or)) << "read failed: " << result_or.error().message();
  const StylesTable& table = result_or.value();
  ASSERT_EQ(table.fonts.size(), 3U);
  EXPECT_EQ(table.fonts[0].scheme, 2U);  // minor
  EXPECT_EQ(table.fonts[1].scheme, 1U);  // major
  EXPECT_EQ(table.fonts[2].scheme, 0U);
}

TEST(StylesReader, InternsCustomNumFmts) {
  std::string xml(kXmlDecl);
  xml.append("<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">\n");
  xml.append("  <numFmts count=\"2\">\n");
  xml.append("    <numFmt numFmtId=\"164\" formatCode=\"0.0000\"/>\n");
  xml.append("    <numFmt numFmtId=\"165\" formatCode=\"yyyy/mm/dd\"/>\n");
  xml.append("  </numFmts>\n");
  xml.append("  <cellXfs count=\"1\"><xf numFmtId=\"0\"/></cellXfs>\n");
  xml.append("</styleSheet>");

  auto result_or = read_styles(Bytes(xml));
  ASSERT_TRUE(static_cast<bool>(result_or));
  ASSERT_EQ(result_or.value().num_fmts.size(), 2U);
  EXPECT_EQ(result_or.value().num_fmts[0].id, 164U);
  EXPECT_EQ(result_or.value().num_fmts[1].id, 165U);
  ASSERT_EQ(result_or.value().num_fmt_strings.size(), 2U);
  EXPECT_EQ(result_or.value().num_fmt_strings[result_or.value().num_fmts[0].format_string_index], "0.0000");
  EXPECT_EQ(result_or.value().num_fmt_strings[result_or.value().num_fmts[1].format_string_index], "yyyy/mm/dd");
}

TEST(StylesReader, ReadsFontFields) {
  std::string xml(kXmlDecl);
  xml.append("<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">\n");
  xml.append("  <fonts count=\"2\">\n");
  xml.append("    <font><sz val=\"11\"/><name val=\"Calibri\"/></font>\n");
  xml.append("    <font><b/><i/><u val=\"double\"/><sz val=\"14\"/>");
  xml.append("<color rgb=\"FFFF0000\"/><name val=\"Meiryo\"/></font>\n");
  xml.append("  </fonts>\n");
  xml.append("</styleSheet>");

  auto result_or = read_styles(Bytes(xml));
  ASSERT_TRUE(static_cast<bool>(result_or));
  ASSERT_EQ(result_or.value().fonts.size(), 2U);
  EXPECT_EQ(result_or.value().fonts[0].name, "Calibri");
  EXPECT_EQ(static_cast<float>(result_or.value().fonts[0].size), 11.0F);
  EXPECT_FALSE(result_or.value().fonts[0].bold);
  EXPECT_TRUE(result_or.value().fonts[1].bold);
  EXPECT_TRUE(result_or.value().fonts[1].italic);
  EXPECT_EQ(result_or.value().fonts[1].underline, 2U);
  EXPECT_EQ(result_or.value().fonts[1].name, "Meiryo");
  EXPECT_EQ(result_or.value().fonts[1].color_argb, 0xFFFF0000U);
}

TEST(StylesReader, ReadsFillsAndBorders) {
  std::string xml(kXmlDecl);
  xml.append("<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">\n");
  xml.append("  <fills count=\"2\">\n");
  xml.append("    <fill><patternFill patternType=\"none\"/></fill>\n");
  xml.append("    <fill><patternFill patternType=\"solid\"><fgColor rgb=\"FF00FF00\"/></patternFill></fill>\n");
  xml.append("  </fills>\n");
  xml.append("  <borders count=\"1\">\n");
  xml.append("    <border>");
  xml.append("<left style=\"thin\"><color rgb=\"FF000000\"/></left>");
  xml.append("<right style=\"medium\"/>");
  xml.append("<top/><bottom/><diagonal/>");
  xml.append("</border>\n");
  xml.append("  </borders>\n");
  xml.append("</styleSheet>");

  auto result_or = read_styles(Bytes(xml));
  ASSERT_TRUE(static_cast<bool>(result_or));
  ASSERT_EQ(result_or.value().fills.size(), 2U);
  EXPECT_EQ(result_or.value().fills[1].pattern, 1U);  // solid
  EXPECT_EQ(result_or.value().fills[1].fg_argb, 0xFF00FF00U);
  ASSERT_EQ(result_or.value().borders.size(), 1U);
  EXPECT_EQ(result_or.value().borders[0].left.style, 1U);   // thin
  EXPECT_EQ(result_or.value().borders[0].right.style, 2U);  // medium
  EXPECT_EQ(result_or.value().borders[0].left.color_argb, 0xFF000000U);
}

TEST(StylesReader, RejectsMissingStyleSheetRoot) {
  std::string xml(kXmlDecl);
  xml.append("<notAStyleSheet/>");
  auto result_or = read_styles(Bytes(xml));
  ASSERT_FALSE(static_cast<bool>(result_or));
  EXPECT_EQ(result_or.error().code, FormulonErrorCode::kIoContentTypeInvalid);
}

TEST(StylesReader, RejectsMalformedXml) {
  std::string xml = "<styleSheet><cellXfs>";  // unterminated
  auto result_or = read_styles(Bytes(xml));
  ASSERT_FALSE(static_cast<bool>(result_or));
  EXPECT_EQ(result_or.error().code, FormulonErrorCode::kIoXmlParse);
}

TEST(StylesReader, IgnoresUnknownChildren) {
  std::string xml(kXmlDecl);
  xml.append("<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">\n");
  xml.append("  <cellXfs count=\"1\"><xf numFmtId=\"0\"/></cellXfs>\n");
  xml.append("  <dxfs count=\"0\"/>\n");
  xml.append("  <tableStyles count=\"0\" defaultTableStyle=\"TableStyleMedium2\"/>\n");
  xml.append("  <extLst><ext uri=\"{...}\"/></extLst>\n");
  xml.append("</styleSheet>");

  auto result_or = read_styles(Bytes(xml));
  ASSERT_TRUE(static_cast<bool>(result_or));
  EXPECT_EQ(result_or.value().cell_xfs.size(), 1U);
  EXPECT_TRUE(result_or.value().num_fmts.empty());
}

TEST(StylesReader, ReadsDifferentialFormats) {
  std::string xml(kXmlDecl);
  xml.append("<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">\n");
  xml.append("  <dxfs count=\"1\"><dxf>");
  xml.append("<font><b/><color rgb=\"FFFF0000\"/></font>");
  xml.append("<numFmt numFmtId=\"164\" formatCode=\"0.00\"/>");
  xml.append("<fill><patternFill patternType=\"solid\"><fgColor rgb=\"FFFFFF00\"/></patternFill></fill>");
  xml.append("<border><left style=\"thin\"><color rgb=\"FF000000\"/></left></border>");
  xml.append("</dxf></dxfs>\n");
  xml.append("</styleSheet>");

  auto result_or = read_styles(Bytes(xml));
  ASSERT_TRUE(static_cast<bool>(result_or));
  ASSERT_EQ(result_or.value().dxfs.size(), 1U);
  const DifferentialFormat& dxf = result_or.value().dxfs[0];
  ASSERT_TRUE(dxf.has_font);
  EXPECT_TRUE(dxf.font.bold);
  EXPECT_EQ(dxf.font.color_argb, 0xFFFF0000U);
  ASSERT_TRUE(dxf.has_num_fmt);
  EXPECT_EQ(dxf.num_fmt_id, 164U);
  EXPECT_EQ(dxf.num_fmt_code, "0.00");
  ASSERT_TRUE(dxf.has_fill);
  EXPECT_EQ(dxf.fill.fg_argb, 0xFFFFFF00U);
  ASSERT_TRUE(dxf.has_border);
  EXPECT_EQ(dxf.border.left.style, 1U);
}

TEST(StylesReader, PreservesExplicitFalseFontTogglesInDifferentialFormat) {
  const std::string xml =
      "<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">"
      "<dxfs count=\"1\"><dxf><font><b val=\"0\"/><i val=\"0\"/><strike val=\"0\"/></font></dxf></dxfs>"
      "</styleSheet>";
  auto result_or = read_styles(Bytes(xml));
  ASSERT_TRUE(static_cast<bool>(result_or));
  ASSERT_EQ(result_or.value().dxfs.size(), 1U);
  const FontRecord& font = result_or.value().dxfs[0].font;
  EXPECT_TRUE(font.has_bold);
  EXPECT_FALSE(font.bold);
  EXPECT_TRUE(font.has_italic);
  EXPECT_FALSE(font.italic);
  EXPECT_TRUE(font.has_strike);
  EXPECT_FALSE(font.strike);
}

// An xf id reads as Excel reads it: plain digits within uint32. A sign, whitespace, hex, a suffix, an empty value or an
// overflow reads as the attribute being absent, and the load goes on.
TEST(StylesReader, MalformedXfIdsReadAsAbsent) {
  for (const char* bad : {"+1", " 1", "1 ", "\t1", "0x1", "1abc", "", "-1", "-0", "4294967296"}) {
    std::string xml(kXmlDecl);
    xml.append("<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">");
    xml.append("<fonts count=\"2\"><font><sz val=\"11\"/></font><font><b/></font></fonts>");
    xml.append("<fills count=\"2\"><fill/><fill/></fills><borders count=\"2\"><border/><border/></borders>");
    xml.append("<cellStyleXfs count=\"2\"><xf xfId=\"");
    xml.append(bad);
    xml.append("\"/><xf/></cellStyleXfs><cellXfs count=\"1\"><xf");
    for (const char* attr : {"fontId", "fillId", "borderId", "numFmtId", "xfId"}) {
      xml.append(" ").append(attr).append("=\"").append(bad).append("\"");
    }
    xml.append("/></cellXfs></styleSheet>");
    auto result_or = read_styles(Bytes(xml));
    ASSERT_TRUE(static_cast<bool>(result_or)) << bad << ": " << result_or.error().message();
    const CellXf& xf = result_or.value().cell_xfs[0];
    EXPECT_EQ(xf.font_index, 0U) << bad;
    EXPECT_EQ(xf.fill_index, 0U) << bad;
    EXPECT_EQ(xf.border_index, 0U) << bad;
    EXPECT_EQ(xf.num_fmt_id, 0U) << bad;
    EXPECT_EQ(xf.xf_id, 0U) << bad;
    EXPECT_EQ(result_or.value().cell_style_xfs[0].xf_id, 0U) << bad;
  }
}

// numFmtId keeps the low 16 bits of a value past 65535, as Excel does: 65550 is 14 and 65736 is 200.
TEST(StylesReader, XfNumFmtIdKeepsItsLow16Bits) {
  std::string xml(kXmlDecl);
  xml.append("<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">");
  xml.append("<numFmts count=\"1\"><numFmt numFmtId=\"200\" formatCode=\"0.000\"/></numFmts>");
  xml.append("<cellXfs count=\"3\"><xf numFmtId=\"65550\"/><xf numFmtId=\"65736\"/>");
  xml.append("<xf numFmtId=\"4294967295\"/></cellXfs></styleSheet>");
  auto result_or = read_styles(Bytes(xml));
  ASSERT_TRUE(static_cast<bool>(result_or)) << result_or.error().message();
  const StylesTable& table = result_or.value();
  ASSERT_EQ(table.cell_xfs.size(), 3U);
  EXPECT_EQ(table.cell_xfs[0].num_fmt_id, 14U);
  EXPECT_EQ(table.cell_xfs[1].num_fmt_id, 200U);
  EXPECT_EQ(table.cell_xfs[2].num_fmt_id, 65535U);
}

// A third-party writer can emit an `<xf>` naming records the part does
// not define. Such a workbook loads (Excel opens it too, falling back to
// the default format), so every index it stores must resolve: otherwise
// `fm_styles_get_*` fails on a workbook that loaded, and a save writes
// the dangling reference back for Excel to repair.
TEST(StylesReader, DanglingXfRecordIndicesFallBackToDefault) {
  std::string xml(kXmlDecl);
  xml.append(
      "<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">"
      "<fonts count=\"2\"><font><sz val=\"11\"/></font><font><b/></font></fonts>"
      "<fills count=\"1\"><fill><patternFill patternType=\"none\"/></fill></fills>"
      "<borders count=\"1\"><border/></borders>"
      "<cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs>"
      "<cellXfs count=\"2\">"
      "<xf numFmtId=\"0\" fontId=\"1\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/>"
      "<xf numFmtId=\"0\" fontId=\"7\" fillId=\"9\" borderId=\"4\" xfId=\"3\"/>"
      "</cellXfs>"
      "</styleSheet>");

  auto result_or = read_styles(Bytes(xml));
  ASSERT_TRUE(static_cast<bool>(result_or)) << "read failed: " << result_or.error().message();
  const StylesTable& table = result_or.value();
  ASSERT_EQ(table.cell_xfs.size(), 2U);
  // The in-range xf is untouched.
  EXPECT_EQ(table.cell_xfs[0].font_index, 1U);
  // Every out-of-range id falls back to record 0 and now resolves.
  EXPECT_EQ(table.cell_xfs[1].font_index, 0U);
  EXPECT_EQ(table.cell_xfs[1].fill_index, 0U);
  EXPECT_EQ(table.cell_xfs[1].border_index, 0U);
  EXPECT_EQ(table.cell_xfs[1].xf_id, 0U);
  for (const CellXf& xf : table.cell_xfs) {
    EXPECT_LT(xf.font_index, table.fonts.size());
    EXPECT_LT(xf.fill_index, table.fills.size());
    EXPECT_LT(xf.border_index, table.borders.size());
    EXPECT_LT(xf.xf_id, table.cell_style_xfs.size());
  }
}

// Serialization-level counterpart: an id that only became dangling in
// memory must not reach the emitted `<cellXfs>` either.
TEST(StylesWriter, DanglingXfRecordIndicesAreNotEmitted) {
  StylesTable table;
  table.fonts.resize(1);
  table.fills.resize(1);
  table.borders.resize(1);
  table.cell_style_xfs.resize(1);
  CellXf xf;
  xf.font_index = 7;
  xf.fill_index = 9;
  xf.border_index = 4;
  xf.xf_id = 3;
  table.cell_xfs.push_back(xf);

  const std::string out = write_styles(table);
  EXPECT_EQ(out.find("fontId=\"7\""), std::string::npos) << out;
  EXPECT_EQ(out.find("fillId=\"9\""), std::string::npos) << out;
  EXPECT_EQ(out.find("borderId=\"4\""), std::string::npos) << out;
  EXPECT_EQ(out.find("xfId=\"3\""), std::string::npos) << out;
  EXPECT_NE(out.find("<xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\""), std::string::npos)
      << out;
}

TEST(BuiltinNumFmt, ResolvesKnownIds) {
  // Built-in 0 = "General"; 14 = "mm-dd-yy"; 49 = "@".
  EXPECT_STREQ(builtin_num_fmt(0), "General");
  EXPECT_STREQ(builtin_num_fmt(14), "mm-dd-yy");
  EXPECT_STREQ(builtin_num_fmt(49), "@");
  // Reserved-but-undocumented slots return the empty string.
  EXPECT_STREQ(builtin_num_fmt(5), "");
  // Above the documented range, returns empty string.
  EXPECT_STREQ(builtin_num_fmt(200), "");
}

std::string GradientStyles(std::size_t stops, bool in_dxf) {
  std::string gradient = "<gradientFill degree=\"90\">";
  for (std::size_t i = 0; i < stops; ++i) {
    gradient += "<stop position=\"0\"><color rgb=\"FF112233\"/></stop>";
  }
  gradient += "</gradientFill>";
  std::string xml(kXmlDecl);
  xml.append("<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">");
  if (in_dxf) {
    xml.append("<dxfs count=\"1\"><dxf><fill>" + gradient + "</fill></dxf></dxfs>");
  } else {
    xml.append("<fills count=\"1\"><fill>" + gradient + "</fill></fills>");
  }
  xml.append("</styleSheet>");
  return xml;
}

TEST(StylesReader, GradientStopsAtTheCeilingLoadAndPastItFailTheLoad) {
  for (const bool in_dxf : {false, true}) {
    auto fits = read_styles(Bytes(GradientStyles(kMaxGradientStops, in_dxf)));
    ASSERT_TRUE(static_cast<bool>(fits)) << in_dxf << ": " << fits.error().message();
    const GradientFill& kept = in_dxf ? fits.value().dxfs[0].fill.gradient : fits.value().fills[0].gradient;
    EXPECT_EQ(kept.stops.size(), kMaxGradientStops);

    auto over = read_styles(Bytes(GradientStyles(kMaxGradientStops + 1U, in_dxf)));
    ASSERT_FALSE(static_cast<bool>(over)) << in_dxf;
    EXPECT_EQ(over.error().code, FormulonErrorCode::kSecurityResourceLimit);
    EXPECT_EQ(over.error().context(), "part=gradient_stops requested=1025 limit=1024");
  }
}

TEST(StylesReader, AlignmentFragmentReadsBackThroughTheWriterElement) {
  CellXf read;
  ASSERT_TRUE(read_alignment_xml("<alignment wrapText=\"true\" textRotation=\"255\" horizontal=\"center\"/>", &read));
  EXPECT_TRUE(read.has_alignment);
  EXPECT_TRUE(read.has_horizontal_align);
  EXPECT_EQ(read.horizontal_align, 2U);
  EXPECT_TRUE(read.has_wrap_text);
  EXPECT_TRUE(read.wrap_text);
  EXPECT_TRUE(read.has_text_rotation);
  EXPECT_EQ(read.text_rotation, 255U);
  EXPECT_FALSE(read.has_vertical_align);
  std::string element;
  append_alignment_element(element, read);
  EXPECT_EQ(element, "<alignment horizontal=\"center\" wrapText=\"1\" textRotation=\"255\"/>");

  CellXf empty;
  ASSERT_TRUE(read_alignment_xml("<alignment/>", &empty));
  EXPECT_TRUE(empty.has_alignment);
  element.clear();
  append_alignment_element(element, empty);
  EXPECT_EQ(element, "<alignment/>");
}

TEST(StylesReader, ProtectionFragmentReadsBackThroughTheWriterElement) {
  CellXf read;
  ASSERT_TRUE(read_protection_xml("<protection hidden=\"true\" locked=\"false\"/>", &read));
  EXPECT_TRUE(read.has_protection);
  EXPECT_TRUE(read.has_locked);
  EXPECT_FALSE(read.locked);
  EXPECT_TRUE(read.has_hidden);
  EXPECT_TRUE(read.hidden);
  std::string element;
  append_protection_element(element, read);
  EXPECT_EQ(element, "<protection locked=\"0\" hidden=\"1\"/>");

  CellXf empty;
  ASSERT_TRUE(read_protection_xml("<protection/>", &empty));
  EXPECT_TRUE(empty.has_protection);
  element.clear();
  append_protection_element(element, empty);
  EXPECT_EQ(element, "<protection/>");
}

TEST(StylesReader, ProtectionFragmentSkipsWhatItCannotHold) {
  // Not a boolean: the attribute reads as omitted, the rest is kept.
  CellXf malformed;
  EXPECT_FALSE(read_protection_xml("<protection locked=\"maybe\" hidden=\"1\"/>", &malformed));
  EXPECT_TRUE(malformed.has_protection);
  EXPECT_FALSE(malformed.has_locked);
  EXPECT_TRUE(malformed.locked);
  EXPECT_TRUE(malformed.has_hidden);
  CellXf unknown;
  EXPECT_FALSE(read_protection_xml("<protection mystery=\"1\"/>", &unknown));
  EXPECT_TRUE(unknown.has_protection);
  CellXf other;
  EXPECT_FALSE(read_protection_xml("<alignment horizontal=\"left\"/>", &other));
  EXPECT_FALSE(other.has_protection);
}

TEST(StylesReader, AlignmentFragmentSkipsWhatItCannotHold) {
  // Out of range: the attribute reads as omitted, the rest is kept.
  CellXf ranged;
  EXPECT_FALSE(read_alignment_xml("<alignment indent=\"256\" vertical=\"top\"/>", &ranged));
  EXPECT_TRUE(ranged.has_alignment);
  EXPECT_FALSE(ranged.has_indent);
  EXPECT_EQ(ranged.indent, 0U);
  EXPECT_TRUE(ranged.has_vertical_align);
  EXPECT_EQ(ranged.vertical_align, 0U);

  CellXf malformed;
  EXPECT_FALSE(read_alignment_xml("<alignment horizontal=\" center\"/>", &malformed));
  EXPECT_FALSE(malformed.has_horizontal_align);
  CellXf unknown;
  EXPECT_FALSE(read_alignment_xml("<alignment mystery=\"1\"/>", &unknown));
  EXPECT_TRUE(unknown.has_alignment);
  CellXf other;
  EXPECT_FALSE(read_alignment_xml("<protection locked=\"0\"/>", &other));
  EXPECT_FALSE(other.has_alignment);
}

// An absent `apply*` on a named-style xf includes the group; on a cell xf it does not apply it.
TEST(StylesReader, AbsentApplyAttributesIncludeTheGroupOnAStyleXf) {
  std::string xml(kXmlDecl);
  xml.append("<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">");
  xml.append("<cellStyleXfs count=\"3\"><xf/><xf applyNumberFormat=\"0\" applyFill=\"0\"/><xf applyFont=\"1\"/>");
  xml.append("</cellStyleXfs><cellXfs count=\"1\"><xf/></cellXfs></styleSheet>");
  auto result_or = read_styles(Bytes(xml));
  ASSERT_TRUE(static_cast<bool>(result_or)) << result_or.error().message();
  const StylesTable& table = result_or.value();
  ASSERT_EQ(table.cell_style_xfs.size(), 3U);
  for (std::size_t i = 0; i < table.cell_style_xfs.size(); ++i) {
    SCOPED_TRACE(i);
    const CellXf& xf = table.cell_style_xfs[i];
    EXPECT_EQ(xf.apply_number_format, i != 1U);
    EXPECT_TRUE(xf.apply_font);
    EXPECT_EQ(xf.apply_fill, i != 1U);
    EXPECT_TRUE(xf.apply_border);
    EXPECT_TRUE(xf.apply_alignment);
    EXPECT_TRUE(xf.apply_protection);
  }
  ASSERT_EQ(table.cell_xfs.size(), 1U);
  EXPECT_FALSE(table.cell_xfs[0].apply_number_format);
  EXPECT_FALSE(table.cell_xfs[0].apply_font);
  EXPECT_FALSE(table.cell_xfs[0].apply_fill);
  EXPECT_FALSE(table.cell_xfs[0].apply_border);
  EXPECT_FALSE(table.cell_xfs[0].apply_alignment);
  EXPECT_FALSE(table.cell_xfs[0].apply_protection);
}

}  // namespace
}  // namespace io
}  // namespace formulon
