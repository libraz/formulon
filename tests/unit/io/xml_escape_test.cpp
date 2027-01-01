//
// Unit tests for the element-text vs. attribute-value XML escaping split.

#include "io/xml_escape.h"

#include <cstdint>
#include <string>
#include <string_view>
#include <vector>

#include "gtest/gtest.h"
#include "io/ooxml_reader.h"
#include "io/ooxml_writer.h"
#include "io/tables_reader.h"
#include "io/threaded_comments_io.h"
#include "io/xlsb/reader.h"
#include "io/xlsb/writer.h"
#include "io/xml_utils.h"
#include "io/zip_reader.h"
#include "passthrough_part.h"
#include "pugixml.hpp"
#include "sheet.h"
#include "support/roundtrip_symmetry.h"
#include "unknown_relationship.h"
#include "workbook.h"

namespace formulon::io {
namespace {

/// Escapes `value` into an attribute, parses the resulting element, and
/// returns what an attribute reader sees. Attribute readers take the
/// parser's output verbatim, so this composition is the round trip the
/// escaper has to be the inverse of.
std::string AttrRoundTrip(std::string_view value) {
  std::string xml = "<r name=\"";
  AppendXmlAttrEscaped(xml, value);
  xml += "\"/>";

  pugi::xml_document doc;
  EXPECT_TRUE(doc.load_buffer(xml.data(), xml.size())) << xml;
  return doc.child("r").attribute("name").value();
}

TEST(XmlEscape, ElementTextEscapesCriticalCharsAndControls) {
  // LF and TAB are legal XML characters that element text preserves, so
  // they go through verbatim. CR would be folded into LF by line-end
  // normalisation and U+0001 is illegal outright, so both take the OOXML
  // escape.
  std::string out;
  AppendXmlEscaped(out, "a&b<c>\"d'e\n\tf\r\x01");
  EXPECT_EQ(out, "a&amp;b&lt;c&gt;&quot;d&apos;e\n\tf_x000D__x0001_");
}

TEST(XmlEscape, AttrEscapesCriticalCharsAndWhitespaceControls) {
  // Attribute-value normalisation would turn a literal LF / TAB / CR into a
  // space, so each becomes a character reference the parser restores. An
  // XML-illegal control has no attribute representation at all and is
  // replaced, the same way an invalid UTF-8 byte is.
  std::string out;
  AppendXmlAttrEscaped(out, "a&b<c>\"d'e\n\tf\r\x01");
  EXPECT_EQ(out, "a&amp;b&lt;c>&quot;d'e&#10;&#9;f&#13;\xEF\xBF\xBD");
}

TEST(XmlEscape, AttrKeepsGreaterThanAndApostropheRaw) {
  std::string out;
  AppendXmlAttrEscaped(out, "IF(a>2,'x',\"y\")&<");
  EXPECT_EQ(out, "IF(a>2,'x',&quot;y&quot;)&amp;&lt;");
}

TEST(XmlEscape, RawTextEscapesGreaterThanAndApostrophe) {
  std::string out;
  AppendXmlRawTextEscaped(out, "a>'b\r");
  EXPECT_EQ(out, "a&gt;&apos;b&#13;");
}

TEST(XmlEscape, OoxmlControlAndLiteralEscapeRoundTrip) {
  const std::string original = "a\r\x01_x000D_\xF0\x9F\x98\x80";
  std::string escaped;
  AppendXmlEscaped(escaped, original);
  EXPECT_EQ(escaped, "a_x000D__x0001__x005F_x000D_\xF0\x9F\x98\x80");

  std::string unescaped;
  AppendOoxmlTextUnescaped(unescaped, escaped);
  EXPECT_EQ(unescaped, original);
}

TEST(XmlEscape, OoxmlTextEncoderLeavesMarkupForDomSerialization) {
  const std::string input = "literal _x0041_ _x005F_x0041_ & <猫>\r\x01";
  std::string encoded = "prefix:";
  AppendOoxmlTextEscaped(encoded, input);
  EXPECT_EQ(encoded, "prefix:literal _x005F_x0041_ _x005F_x005F_x005F_x0041_ & <猫>_x000D__x0001_");

  std::string decoded;
  AppendOoxmlTextUnescaped(decoded, encoded.substr(std::string("prefix:").size()));
  EXPECT_EQ(decoded, input);

  const std::string_view unchanged[] = {"plain text", "&<>\"'", "tab\there\n", "日本\xF0\x9F\x98\x80"};
  for (const std::string_view value : unchanged) {
    std::string out;
    AppendOoxmlTextEscaped(out, value);
    EXPECT_EQ(out, value);
  }

  std::string malformed;
  AppendOoxmlTextEscaped(malformed, "a\xC3\x28\x80");
  EXPECT_EQ(malformed, "a\xEF\xBF\xBD(\xEF\xBF\xBD");
}

TEST(XmlEscape, ReplacesInvalidUtf8BeforeWritingXml) {
  std::string escaped;
  AppendXmlEscaped(escaped, "a\xC3\x28\x80");
  EXPECT_EQ(escaped, "a\xEF\xBF\xBD(\xEF\xBF\xBD");

  pugi::xml_document doc;
  const std::string xml = "<t>" + escaped + "</t>";
  ASSERT_TRUE(doc.load_buffer(xml.data(), xml.size()));
  EXPECT_EQ(doc.child("t").text().get(), escaped);
}

TEST(XmlEscape, RichTextReaderDecodesOoxmlEscapes) {
  pugi::xml_document doc;
  ASSERT_TRUE(doc.load_string("<si><t>a_x000D__x005F_x000D_</t></si>"));

  std::string text;
  EXPECT_EQ(append_rich_text(doc.child("si"), text), 1U);
  EXPECT_EQ(text, "a\r_x000D_");
}

TEST(XmlEscape, AttrEscapedNewlineSurvivesPugixmlRoundtrip) {
  // Attribute-value normalisation (mandatory for any conforming XML
  // parser, including pugixml) replaces a *literal* newline inside an
  // attribute value with a space. Only a character reference for it
  // survives intact -- this is the whole point of AppendXmlAttrEscaped.
  std::string attr_value;
  AppendXmlAttrEscaped(attr_value, "line one\nline two\ttabbed");

  std::string xml = "<r name=\"";
  xml += attr_value;
  xml += "\"/>";

  pugi::xml_document doc;
  ASSERT_TRUE(doc.load_string(xml.c_str()));
  const std::string_view roundtripped = doc.child("r").attribute("name").value();
  EXPECT_EQ(roundtripped, "line one\nline two\ttabbed");
}

TEST(XmlEscape, PlainEscapeNewlineDoesNotSurviveAttributeRoundtrip) {
  // Contrast case: using the element-text escaper for an attribute value
  // loses the newline, because the literal character gets normalised
  // away by the XML parser instead of being preserved as `&#10;`.
  std::string attr_value;
  AppendXmlEscaped(attr_value, "line one\nline two");

  std::string xml = "<r name=\"";
  xml += attr_value;
  xml += "\"/>";

  pugi::xml_document doc;
  ASSERT_TRUE(doc.load_string(xml.c_str()));
  const std::string_view roundtripped = doc.child("r").attribute("name").value();
  EXPECT_NE(roundtripped, "line one\nline two");
}

TEST(XmlEscape, AttrEscapeNonAsciiPassesThroughVerbatim) {
  std::string out;
  AppendXmlAttrEscaped(out, "\xE6\x97\xA5\xE6\x9C\xAC");  // "日本" in UTF-8.
  EXPECT_EQ(out, "\xE6\x97\xA5\xE6\x9C\xAC");
}

TEST(XmlEscape, AttrEscapeLeavesOoxmlSpellingLiteral) {
  // An `_xHHHH_`-shaped run is ordinary text in an attribute: nothing on the
  // read path decodes it, so doubling the underscore would leave `_x005F_`
  // in the value on reload and add another six bytes on every later save.
  std::string out;
  AppendXmlAttrEscaped(out, "Data_x0041_Q1");
  EXPECT_EQ(out, "Data_x0041_Q1");
}

TEST(XmlEscape, AttrEscapeIsInverseOfRawAttributeRead) {
  // Every string an XML 1.0 attribute can carry survives escape -> parse ->
  // raw read unchanged.
  const std::string_view cases[] = {
      "Data_x0041_Q1",
      "_x005F_",
      "_x000D__x0001_",
      "a&b<c>\"d'e",
      "tab\there\nnewline\rcarriage",
      "\xE6\x97\xA5\xE6\x9C\xAC",
      "\xF0\x9F\x98\x80",
      "  leading and trailing  ",
      "",
  };
  for (const std::string_view value : cases) {
    EXPECT_EQ(AttrRoundTrip(value), value) << "value=" << value;
  }
}

TEST(XmlEscape, AttrEscapeIsFixedPointForUnrepresentableBytes) {
  // A C0 control and an invalid UTF-8 byte have no attribute spelling, so
  // the first escape replaces them. The replacement must then be stable:
  // repeated save/load cycles may not keep rewriting the value.
  const std::string_view cases[] = {"a\x01\x0Bb", "a\xC3\x28\x80"};
  for (const std::string_view value : cases) {
    const std::string once = AttrRoundTrip(value);
    EXPECT_NE(once, value) << "value=" << value;
    EXPECT_EQ(AttrRoundTrip(once), once) << "value=" << value;
  }
}

TEST(XmlEscape, SheetNameWithOoxmlSpellingSurvivesThreeSaveLoadCycles) {
  // A sheet name that merely looks like an OOXML escape is a legal name. It
  // is written protected as `_x005f_` and read back decoded; were the reader
  // to keep the protection, this 21-unit name would grow six units a save and
  // pass the 31-unit sheet-name limit within three cycles.
  const std::string kSheetName = "Sales_x0041_Q1_Report";

  Workbook current = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(current.rename_sheet(0U, kSheetName)));

  for (int cycle = 0; cycle < 3; ++cycle) {
    auto written = write_ooxml(current);
    ASSERT_TRUE(static_cast<bool>(written)) << "cycle " << cycle << ": " << written.error().message();
    const std::vector<std::uint8_t> package = std::move(written.value());

    auto read = read_ooxml(ByteSpan{package.data(), package.size()});
    ASSERT_TRUE(static_cast<bool>(read)) << "cycle " << cycle << ": " << read.error().message();
    current = std::move(read.value().workbook);
    ASSERT_EQ(current.sheet_count(), 1U);
    EXPECT_EQ(current.sheet(0U).name(), kSheetName) << "cycle " << cycle;
  }
}

TEST(XmlEscape, RelationshipTargetGetsNoOoxmlEscaping) {
  // `Relationship/@Target` is an `xsd:anyURI`. The rels reader takes it
  // straight off the parser, so an `_xHHHH_`-shaped run in a URL has to
  // reach the part verbatim: escaping the underscore would both corrupt the
  // URI and grow it by six bytes on every save.
  const std::string kTarget = "https://example.test/report_x0041_Q1?tab=_x000D_";

  Workbook current = Workbook::create();
  Hyperlink link;
  link.row = 0U;
  link.col = 0U;
  link.last_row = 0U;
  link.last_col = 0U;
  link.target = kTarget;
  current.sheet(0U).mutable_hyperlinks().push_back(link);

  for (int cycle = 0; cycle < 3; ++cycle) {
    auto written = write_ooxml(current);
    ASSERT_TRUE(static_cast<bool>(written)) << "cycle " << cycle << ": " << written.error().message();
    const std::vector<std::uint8_t> package = std::move(written.value());

    // The bytes actually written to the rels part carry the target as-is.
    ZipReader zip;
    ASSERT_TRUE(static_cast<bool>(zip.open(ByteSpan{package.data(), package.size()})));
    auto rels = zip.read_entry("xl/worksheets/_rels/sheet1.xml.rels");
    ASSERT_TRUE(static_cast<bool>(rels)) << "cycle " << cycle << ": " << rels.error().message();
    const std::string rels_text(rels.value().begin(), rels.value().end());
    EXPECT_NE(rels_text.find("Target=\"" + kTarget + "\""), std::string::npos) << rels_text;
    EXPECT_EQ(rels_text.find("_x005F_"), std::string::npos) << rels_text;

    auto read = read_ooxml(ByteSpan{package.data(), package.size()});
    ASSERT_TRUE(static_cast<bool>(read)) << "cycle " << cycle << ": " << read.error().message();
    current = std::move(read.value().workbook);
    ASSERT_EQ(current.sheet(0U).hyperlinks().size(), 1U);
    EXPECT_EQ(current.sheet(0U).hyperlinks()[0].target, kTarget) << "cycle " << cycle;
  }
}

TEST(XmlEscape, XlsbPackageEnvelopeAttributesSurviveThreeRoundTrips) {
  // The `.xlsb` package envelope is XML: the writer hand-builds
  // `[Content_Types].xml` and the rels parts. Their attribute values must
  // follow the attribute rule like every other writer's, or a part path
  // gains `_x005F_` per save until the relationship no longer names a part
  // that exists -- at which point the writer drops it rather than growing
  // the string further, so the loss is silent and permanent.
  const std::string kPartPath = "xl/media/logo_x0041_.png";
  const std::string kRelType = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image";
  const std::string kHyperlinkTarget = "https://example.test/a_x0041_b?q=x\ty";

  Workbook current = Workbook::create();
  {
    PassthroughPart part;
    part.path = kPartPath;
    part.content_type = "image/png";
    part.bytes = {0x89, 0x50, 0x4E, 0x47};
    current.set_passthrough_parts({part});

    UnknownRelationship rel;
    rel.id = "rId100";
    rel.type = kRelType;
    rel.target = kPartPath;
    current.set_unknown_workbook_rels({rel});

    Hyperlink link;
    link.target = kHyperlinkTarget;
    current.sheet(0U).mutable_hyperlinks().push_back(link);
  }

  for (int cycle = 0; cycle < 3; ++cycle) {
    auto written = xlsb::write_xlsb_with_result(current);
    ASSERT_TRUE(static_cast<bool>(written)) << "cycle " << cycle << ": " << written.error().message();
    // A relationship whose target no longer names a package part is dropped
    // outright, so this counter -- not a byte comparison -- is what a broken
    // escaper trips first.
    EXPECT_EQ(written.value().diagnostics.dropped_relationship_count, 0U) << "cycle " << cycle;
    const std::vector<std::uint8_t> package = std::move(written.value().bytes);

    ZipReader zip;
    ASSERT_TRUE(static_cast<bool>(zip.open(ByteSpan{package.data(), package.size()})));
    auto types = zip.read_entry("[Content_Types].xml");
    ASSERT_TRUE(static_cast<bool>(types)) << "cycle " << cycle << ": " << types.error().message();
    const std::string types_text(types.value().begin(), types.value().end());
    // The Override has to name the part under the path the archive actually
    // stores it at, or the part silently falls back to its Default type.
    EXPECT_NE(types_text.find("PartName=\"/" + kPartPath + "\""), std::string::npos) << types_text;
    EXPECT_EQ(types_text.find("_x005F_"), std::string::npos) << types_text;

    auto read = xlsb::read_xlsb(ByteSpan{package.data(), package.size()});
    ASSERT_TRUE(static_cast<bool>(read)) << "cycle " << cycle << ": " << read.error().message();
    current = std::move(read.value().workbook);

    // The writer also generates `xl/styles.bin`, which the reader captures
    // as a passthrough part of its own, so look the media part up by path.
    std::size_t media_parts = 0;
    for (const PassthroughPart& part : current.passthrough_parts()) {
      media_parts += static_cast<std::size_t>(part.path == kPartPath);
    }
    EXPECT_EQ(media_parts, 1U) << "cycle " << cycle;
    ASSERT_EQ(current.unknown_workbook_rels().size(), 1U) << "cycle " << cycle;
    EXPECT_EQ(current.unknown_workbook_rels()[0].target, kPartPath) << "cycle " << cycle;
    ASSERT_EQ(current.sheet(0U).hyperlinks().size(), 1U) << "cycle " << cycle;
    EXPECT_EQ(current.sheet(0U).hyperlinks()[0].target, kHyperlinkTarget) << "cycle " << cycle;
  }
}

TEST(XmlEscape, CapturedTableAttributeKeepsWhitespaceControls) {
  // Attributes the tables reader does not model are retained verbatim and
  // spliced back into the tag. They go through the shared attribute rule,
  // so TAB / LF / CR stay character references instead of collapsing to
  // spaces under attribute-value normalisation.
  std::string xml(kXmlDecl);
  xml.append(
      "<table xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" id=\"1\" name=\"T1\" "
      "displayName=\"T1\" ref=\"A1:B2\" note=\"a&#9;b&#10;c&#13;d\" tag=\"lit_x0041_eral\" ctl=\"p&#1;q\">");
  xml.append("<tableColumns count=\"1\"><tableColumn id=\"1\" name=\"A\"/></tableColumns>");
  xml.append("</table>");

  auto table_or = read_table(std::vector<std::uint8_t>(xml.begin(), xml.end()), 0U);
  ASSERT_TRUE(static_cast<bool>(table_or)) << table_or.error().message();
  const std::string& extras = table_or.value().root_extra_attrs;
  EXPECT_NE(extras.find(" note=\"a&#9;b&#10;c&#13;d\""), std::string::npos) << extras;
  EXPECT_NE(extras.find(" tag=\"lit_x0041_eral\""), std::string::npos) << extras;
  // `&#1;` is not a legal XML 1.0 character reference, but the parser hands
  // the byte over anyway. Re-emitting it raw would produce a part no reader
  // can reopen, so it is replaced rather than carried through.
  EXPECT_NE(extras.find(" ctl=\"p\xEF\xBF\xBDq\""), std::string::npos) << extras;
  EXPECT_EQ(extras.find('\x01'), std::string::npos) << extras;

  // Re-emitting the captured run and reading it again is a fixed point.
  std::string rewritten(kXmlDecl);
  rewritten.append(
      "<table xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" id=\"1\" name=\"T1\" "
      "displayName=\"T1\" ref=\"A1:B2\"");
  rewritten.append(extras);
  rewritten.append("><tableColumns count=\"1\"><tableColumn id=\"1\" name=\"A\"/></tableColumns></table>");

  auto reread = read_table(std::vector<std::uint8_t>(rewritten.begin(), rewritten.end()), 0U);
  ASSERT_TRUE(static_cast<bool>(reread)) << reread.error().message();
  EXPECT_EQ(reread.value().root_extra_attrs, extras);
}

TEST(XmlEscape, OoxmlUnescapeKeepsUnpairedSurrogates) {
  std::string out;
  AppendOoxmlTextUnescaped(out, "a_xD800_b_xDC00_c_xD83D__xDE00_");
  EXPECT_EQ(out,
            "a\xED\xA0\x80"
            "b\xED\xB0\x80"
            "c\xF0\x9F\x98\x80");
}

// A lone surrogate in element text is spelt `_xHHHH_` and reads back as
// itself; a high one followed by a low one is written as their character.
// An attribute has no `_x` decoding, so it still gets U+FFFD.
TEST(XmlEscape, LoneSurrogateElementTextRoundTrips) {
  const std::string text =
      "a\xED\xA0\xBD"
      "b\xED\xB8\x80"
      "c";
  std::string escaped;
  AppendXmlEscaped(escaped, text);
  EXPECT_EQ(escaped, "a_xD83D_b_xDE00_c");
  std::string back;
  AppendOoxmlTextUnescaped(back, escaped);
  EXPECT_EQ(back, text);

  std::string paired;
  AppendXmlEscaped(paired, "\xED\xA0\xBD\xED\xB8\x80");
  EXPECT_EQ(paired, "\xF0\x9F\x98\x80");

  std::string attr;
  AppendXmlAttrEscaped(attr, "\xED\xA0\xBD");
  EXPECT_EQ(attr, "\xEF\xBF\xBD\xEF\xBF\xBD\xEF\xBF\xBD");
}

// Cell text carrying lone surrogates survives an xlsx (DOM and SAX reader)
// and an xlsb save and load unchanged.
TEST(XmlEscape, LoneSurrogateCellTextSurvivesSaveAndLoad) {
  const std::string texts[] = {"\xED\xA0\xBD", "\xED\xB8\x80",
                               "a\xED\xA0\xBD"
                               "b",
                               "\xED\xB8\x80\xED\xA0\xBD"};
  Workbook wb = Workbook::create();
  for (std::uint32_t r = 0; r < 4U; ++r) {
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_text(0U, r, 0U, texts[r])));
  }
  auto check = [&texts](const Workbook& loaded, const char* route) {
    for (std::uint32_t r = 0; r < 4U; ++r) {
      const Value v = loaded.sheet(0U).resolve_cell_value(r, 0U);
      ASSERT_TRUE(v.is_text()) << route << " row " << r;
      EXPECT_EQ(std::string(v.as_text()), texts[r]) << route << " row " << r;
    }
  };

  auto xlsx = write_ooxml(wb);
  ASSERT_TRUE(static_cast<bool>(xlsx));
  const ByteSpan xlsx_span{xlsx.value().data(), xlsx.value().size()};
  auto dom = read_ooxml(xlsx_span);
  ASSERT_TRUE(static_cast<bool>(dom)) << dom.error().message();
  check(dom.value().workbook, "xlsx dom");
  auto sax = internal::ReadOoxmlWithSaxThresholdForTesting(xlsx_span, 0U);
  ASSERT_TRUE(static_cast<bool>(sax)) << sax.error().message();
  check(sax.value().workbook, "xlsx sax");

  auto xlsb_bytes = xlsb::write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(xlsb_bytes));
  auto xlsb_read = xlsb::read_xlsb(ByteSpan{xlsb_bytes.value().data(), xlsb_bytes.value().size()});
  ASSERT_TRUE(static_cast<bool>(xlsb_read)) << xlsb_read.error().message();
  check(xlsb_read.value().workbook, "xlsb");
}

// A string literal holding a lone surrogate keeps it through `<f>` and PtgStr.
TEST(XmlEscape, LoneSurrogateFormulaLiteralSurvivesSaveAndLoad) {
  const std::string formula =
      "=\"a\xED\xA0\xBD"
      "b\"";
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, formula)));
  auto check = [&formula](const Workbook& loaded, const char* route) {
    const Cell* cell = loaded.sheet(0U).cell_at(0U, 0U);
    ASSERT_NE(cell, nullptr) << route;
    EXPECT_EQ(cell->formula_text, formula) << route;
  };

  auto xlsx = write_ooxml(wb);
  ASSERT_TRUE(static_cast<bool>(xlsx));
  const ByteSpan xlsx_span{xlsx.value().data(), xlsx.value().size()};
  auto dom = read_ooxml(xlsx_span);
  ASSERT_TRUE(static_cast<bool>(dom)) << dom.error().message();
  check(dom.value().workbook, "xlsx dom");
  auto sax = internal::ReadOoxmlWithSaxThresholdForTesting(xlsx_span, 0U);
  ASSERT_TRUE(static_cast<bool>(sax)) << sax.error().message();
  check(sax.value().workbook, "xlsx sax");

  auto xlsb_bytes = xlsb::write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(xlsb_bytes));
  auto xlsb_read = xlsb::read_xlsb(ByteSpan{xlsb_bytes.value().data(), xlsb_bytes.value().size()});
  ASSERT_TRUE(static_cast<bool>(xlsb_read)) << xlsb_read.error().message();
  check(xlsb_read.value().workbook, "xlsb");
}

TEST(XmlEscape, AttrTextSpellsControlsAndNotationInLowerCase) {
  std::string out;
  AppendXmlAttrTextEscaped(out,
                           "a&b<c>\"d'e\n\tf\r\x01\xEF\xBF\xBF\xED\xA0\xBD_x0041_\xC3\xA9\xED\xA0\xBD\xED\xB8\x80");
  EXPECT_EQ(out,
            "a&amp;b&lt;c>&quot;d'e_x000a__x0009_f_x000d__x0001__xffff__xd83d__x005f_x0041_\xC3\xA9\xF0\x9F\x98\x80");
}

TEST(XmlEscape, AttrTextSpellsNulAndNoncharactersInLowerCase) {
  std::string out;
  AppendXmlAttrTextEscaped(out, std::string_view("a\0b\xEF\xBF\xBE", 6));
  EXPECT_EQ(out, "a_x0000_b_xfffe_");
}

TEST(XmlEscape, AttrTextReadDecodesEitherHexCase) {
  const std::string xml = "<r v=\"a_x0041_b_x004a__xD83D__x005F_x0041__xb&#10;\" w=\"\"/>";
  pugi::xml_document doc;
  ASSERT_TRUE(doc.load_buffer(xml.data(), xml.size()));
  EXPECT_EQ(attr_text(doc.child("r"), "v"), "aAbJ\xED\xA0\xBD_x0041__xb\n");
  EXPECT_EQ(attr_text(doc.child("r"), "w"), "");
  EXPECT_EQ(attr_text(doc.child("r"), "absent"), "");
}

TEST(XmlEscape, AttrTextWriteThenReadIsIdentity) {
  const std::string_view cases[] = {std::string_view("a\0b", 3),
                                    "\xED\xA0\xBDz",
                                    "\xEF\xBF\xBE",
                                    "plain",
                                    "a\tb\nc\rd\x01",
                                    "_x0041_",
                                    "_x005F_x0041_",
                                    "\xEF\xBF\xBF",
                                    "\xED\xB8\x80\xED\xA0\xBD",
                                    "x>'&<\"y",
                                    "_xb"};
  for (const std::string_view value : cases) {
    std::string xml = "<r v=\"";
    AppendXmlAttrTextEscaped(xml, value);
    xml += "\"/>";
    pugi::xml_document doc;
    ASSERT_TRUE(doc.load_buffer(xml.data(), xml.size())) << xml;
    EXPECT_EQ(attr_text(doc.child("r"), "v"), value) << xml;
  }
}

// The attributes Excel decodes `_xHHHH_` in carry the notation through xlsx;
// xlsb holds the same units raw.
TEST(XmlEscape, MeasuredAttributesCarryTheNotationThroughXlsxAndXlsb) {
  const std::string text = "a\tb_x0041_\xED\xA0\xBD";
  const std::string spelled = "a_x0009_b_x005f_x0041__xd83d_";
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("Foo", "Sheet1!$A$1")));
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name_comment("Foo", -1, text)));
  DataValidation validation;
  validation.ranges.push_back(MergeRange{0U, 3U, 0U, 3U});
  validation.type = 1;
  validation.formula1 = "0";
  validation.prompt_title = text;
  validation.prompt_message = text;
  validation.error_title = text;
  validation.error_message = text;
  wb.sheet(0U).mutable_validations().push_back(validation);
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_text(0U, 0U, 0U, "a_x0041_")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 1U, 0U, Value::number(1.0))));
  TableMetadata table;
  table.sheet_index = 0U;
  table.id = 1U;
  table.name = "T_x0041_";
  table.display_name = "T_x0041_";
  table.ref = "A1:A2";
  TableColumn column;
  column.id = 1U;
  column.name = "a_x0041_";
  table.columns.push_back(column);
  wb.set_tables({table});

  auto check = [&](const Workbook& loaded, const char* route) {
    ASSERT_EQ(loaded.defined_names().size(), 1U) << route;
    EXPECT_EQ(loaded.defined_names()[0].comment, text) << route;
    ASSERT_EQ(loaded.sheet(0U).validations().size(), 1U) << route;
    const DataValidation& v = loaded.sheet(0U).validations()[0];
    EXPECT_EQ(v.prompt_title, text) << route;
    EXPECT_EQ(v.prompt_message, text) << route;
    EXPECT_EQ(v.error_title, text) << route;
    EXPECT_EQ(v.error_message, text) << route;
    ASSERT_EQ(loaded.tables().size(), 1U) << route;
    EXPECT_EQ(loaded.tables()[0].name, "T_x0041_") << route;
    EXPECT_EQ(loaded.tables()[0].display_name, "T_x0041_") << route;
    ASSERT_EQ(loaded.tables()[0].columns.size(), 1U) << route;
    EXPECT_EQ(loaded.tables()[0].columns[0].name, "a_x0041_") << route;
  };

  auto xlsx = write_ooxml(wb);
  ASSERT_TRUE(static_cast<bool>(xlsx)) << xlsx.error().message();
  std::string workbook_xml;
  std::string sheet_xml;
  std::string table_xml;
  ASSERT_TRUE(test::extract_part(test::span_of(xlsx.value()), "xl/workbook.xml", &workbook_xml));
  ASSERT_TRUE(test::extract_part(test::span_of(xlsx.value()), "xl/worksheets/sheet1.xml", &sheet_xml));
  ASSERT_TRUE(test::extract_part(test::span_of(xlsx.value()), "xl/tables/table1.xml", &table_xml));
  EXPECT_NE(workbook_xml.find("comment=\"" + spelled + "\""), std::string::npos) << workbook_xml;
  EXPECT_NE(sheet_xml.find("promptTitle=\"" + spelled + "\""), std::string::npos) << sheet_xml;
  EXPECT_NE(table_xml.find("name=\"T_x005f_x0041_\" displayName=\"T_x005f_x0041_\""), std::string::npos) << table_xml;
  EXPECT_NE(table_xml.find("name=\"a_x005f_x0041_\""), std::string::npos) << table_xml;
  auto dom = read_ooxml(test::span_of(xlsx.value()));
  ASSERT_TRUE(static_cast<bool>(dom)) << dom.error().message();
  check(dom.value().workbook, "xlsx");

  auto xlsb_bytes = xlsb::write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(xlsb_bytes));
  auto xlsb_read = xlsb::read_xlsb(test::span_of(xlsb_bytes.value()));
  ASSERT_TRUE(static_cast<bool>(xlsb_read)) << xlsb_read.error().message();
  check(xlsb_read.value().workbook, "xlsb");
}

// Excel opens these attributes decoded, upper-case hex and a control
// included; the reader keeps what it decodes rather than refusing the file.
TEST(XmlEscape, ExcelSpelledAttributesDecodeOnLoad) {
  auto xlsx = write_ooxml(Workbook::create());
  ASSERT_TRUE(static_cast<bool>(xlsx)) << xlsx.error().message();
  std::string workbook_xml;
  ASSERT_TRUE(test::extract_part(test::span_of(xlsx.value()), "xl/workbook.xml", &workbook_xml));
  const std::string from = "name=\"Sheet1\"";
  ASSERT_EQ(workbook_xml.find(from), workbook_xml.rfind(from));
  workbook_xml.replace(workbook_xml.find(from), from.size(), "name=\"S_x0041__x0009__x005F_x0042_\"");
  const std::vector<std::uint8_t> patched =
      test::replace_part(test::span_of(xlsx.value()), "xl/workbook.xml", workbook_xml);
  auto read = read_ooxml(test::span_of(patched));
  ASSERT_TRUE(static_cast<bool>(read)) << read.error().message();
  EXPECT_EQ(read.value().workbook.sheet(0U).name(), "SA\t_x0042_");
}

// Excel decodes `_xHHHH_` in a threaded-comment person's display name too.
TEST(XmlEscape, PersonDisplayNameCarriesTheNotation) {
  Person person;
  person.id = "{00000000-0000-0000-0000-000000000001}";
  person.display_name = "a\tb_x0041_\xED\xA0\xBD";
  const std::string xml = write_persons({person});
  EXPECT_NE(xml.find("displayName=\"a_x0009_b_x005f_x0041__xd83d_\""), std::string::npos) << xml;
  auto read = read_persons(std::vector<std::uint8_t>(xml.begin(), xml.end()));
  ASSERT_TRUE(static_cast<bool>(read)) << read.error().message();
  ASSERT_EQ(read.value().size(), 1U);
  EXPECT_EQ(read.value()[0].display_name, person.display_name);
}

// Attributes Excel is not known to decode stay literal on both sides.
TEST(XmlEscape, UnmeasuredAttributeStaysLiteral) {
  TableMetadata table;
  table.sheet_index = 0U;
  table.id = 1U;
  table.name = "T1";
  table.display_name = "T1";
  table.ref = "A1:A3";
  table.totals_row = true;
  TableColumn column;
  column.id = 1U;
  column.name = "c";
  column.totals_label = "t_x0041_";
  table.columns.push_back(column);
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_text(0U, 0U, 0U, "c")));
  wb.set_tables({table});
  auto xlsx = write_ooxml(wb);
  ASSERT_TRUE(static_cast<bool>(xlsx)) << xlsx.error().message();
  std::string table_xml;
  ASSERT_TRUE(test::extract_part(test::span_of(xlsx.value()), "xl/tables/table1.xml", &table_xml));
  EXPECT_NE(table_xml.find("totalsRowLabel=\"t_x0041_\""), std::string::npos) << table_xml;
  auto read = read_ooxml(test::span_of(xlsx.value()));
  ASSERT_TRUE(static_cast<bool>(read)) << read.error().message();
  ASSERT_EQ(read.value().workbook.tables().size(), 1U);
  EXPECT_EQ(read.value().workbook.tables()[0].columns[0].totals_label, "t_x0041_");
}

}  // namespace
}  // namespace formulon::io
