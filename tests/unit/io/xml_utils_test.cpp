//
// Unit tests for the typed node-attribute accessors in `io/xml_utils.h`.
// The legacy `parse_xml_*_attr` helpers (which take a `pugi::xml_attribute`
// directly) are exercised indirectly by the reader unit tests; this file
// targets the newer `attr_*(node, name, def)` API the readers are
// migrating onto.

#include "io/xml_utils.h"

#include <cstdint>
#include <optional>
#include <string>
#include <string_view>
#include <vector>

#include "gtest/gtest.h"
#include "io/ooxml_defs.h"
#include "pugixml.hpp"

namespace formulon::io {
namespace {

pugi::xml_document Load(const char* xml) {
  pugi::xml_document doc;
  pugi::xml_parse_result rc = doc.load_string(xml);
  EXPECT_TRUE(rc) << rc.description();
  return doc;
}

// A part that finds no memory is not a malformed one. pugixml's allocator is global, so it is put back at once.
TEST(XmlUtilsLoad, AFailedAllocationIsNotAMalformedPart) {
  const std::string text = "<a><b/></a>";
  const std::vector<std::uint8_t> bytes(text.begin(), text.end());
  pugi::xml_document doc;
  const pugi::allocation_function allocate = pugi::get_memory_allocation_function();
  const pugi::deallocation_function release = pugi::get_memory_deallocation_function();
  pugi::set_memory_management_functions([](std::size_t) -> void* { return nullptr; }, release);
  const Expected<void, Error> starved = io::load_xml_buffer(doc, bytes, "test", "a.xml");
  pugi::set_memory_management_functions(allocate, release);
  ASSERT_FALSE(static_cast<bool>(starved));
  EXPECT_EQ(starved.error().code, FormulonErrorCode::kOutOfMemory);
  EXPECT_NE(starved.error().context().find("part=a.xml"), std::string::npos);

  EXPECT_TRUE(static_cast<bool>(io::load_xml_buffer(doc, bytes, "test", "a.xml")));
  const std::vector<std::uint8_t> broken(bytes.begin(), bytes.end() - 2);
  const Expected<void, Error> malformed = io::load_xml_buffer(doc, broken, "test", "a.xml");
  ASSERT_FALSE(static_cast<bool>(malformed));
  EXPECT_EQ(malformed.error().code, FormulonErrorCode::kIoXmlParse);
}

TEST(XmlUtilsText, SpaceMarkStandsOnlyOnTextWithLiteralWhitespaceAtAnEdge) {
  const auto element = [](std::string_view text) {
    std::string out;
    append_xml_text_element(out, "t", text);
    return out;
  };
  EXPECT_EQ(element("a b"), "<t>a b</t>");
  EXPECT_EQ(element(""), "<t></t>");
  EXPECT_EQ(element(" a"), "<t xml:space=\"preserve\"> a</t>");
  EXPECT_EQ(element("a\n"), "<t xml:space=\"preserve\">a\n</t>");
  EXPECT_EQ(element("a\r"), "<t>a_x000D_</t>");
}

TEST(XmlUtilsAttr, StrPresentReturnsAttributeValue) {
  pugi::xml_document doc = Load(R"(<r name="hello"/>)");
  EXPECT_EQ(attr_str(doc.child("r"), "name"), std::string_view("hello"));
}

TEST(XmlUtilsAttr, StrMissingReturnsDefault) {
  pugi::xml_document doc = Load(R"(<r/>)");
  EXPECT_EQ(attr_str(doc.child("r"), "name"), std::string_view());
  EXPECT_EQ(attr_str(doc.child("r"), "name", "fallback"), std::string_view("fallback"));
}

TEST(XmlUtilsAttr, StrEmptyValueReturnsDefault) {
  // An empty `name=""` attribute is treated as absent: callers that
  // care about presence-without-value should still go through
  // `node.attribute(name)` directly.
  pugi::xml_document doc = Load(R"(<r name=""/>)");
  EXPECT_EQ(attr_str(doc.child("r"), "name", "fallback"), std::string_view("fallback"));
}

TEST(XmlUtilsAttr, U32Roundtrip) {
  pugi::xml_document doc = Load(R"(<r id="42" zero="0" big="4294967290"/>)");
  pugi::xml_node n = doc.child("r");
  EXPECT_EQ(attr_u32(n, "id"), 42U);
  EXPECT_EQ(attr_u32(n, "zero"), 0U);
  EXPECT_EQ(attr_u32(n, "big"), 4294967290U);
  EXPECT_EQ(attr_u32(n, "missing"), 0U);
  EXPECT_EQ(attr_u32(n, "missing", 99U), 99U);
}

TEST(XmlUtilsAttr, U32MalformedFallsBackToDefault) {
  pugi::xml_document doc = Load(R"(<r empty="" junk="abc" neg="-1"/>)");
  pugi::xml_node n = doc.child("r");
  EXPECT_EQ(attr_u32(n, "empty", 7U), 7U);
  EXPECT_EQ(attr_u32(n, "junk", 7U), 7U);
  // pugi's as_uint() rejects negative input by returning the supplied
  // default — this matches the legacy `parse_xml_u32_attr` behaviour.
  EXPECT_EQ(attr_u32(n, "neg", 7U), 7U);
}

TEST(XmlUtilsAttr, U32StrictRejectsWhitespaceAndWrappedNegativeValues) {
  pugi::xml_document doc = Load("<r/>");
  pugi::xml_node node = doc.child("r");
  const std::vector<std::string> invalid = {"",           " ",
                                            " 0",         "0 ",
                                            "\t1",        " +1",
                                            " -0",        " -18446744073709551615",
                                            "+0",         "-0",
                                            "0junk",      "1.0",
                                            "4294967296", "18446744073709551616"};
  for (const std::string& value : invalid) {
    SCOPED_TRACE(value);
    node.append_attribute("index").set_value(value.c_str());
    EXPECT_FALSE(parse_xml_u32_attr_strict(node.attribute("index")).has_value());
    EXPECT_EQ(parse_xml_u32_attr(node.attribute("index"), 17U), 17U);
    EXPECT_EQ(attr_u32(node, "index", 17U), 17U);
    node.remove_attribute("index");
  }
  EXPECT_FALSE(parse_xml_u32_attr_strict(node.attribute("missing")).has_value());
}

TEST(XmlUtilsAttr, U32StrictPreservesDecimalBoundariesAndLeadingZeros) {
  pugi::xml_document doc = Load(R"(<r zero="0" padded="000001" max="4294967295"/>)");
  pugi::xml_node node = doc.child("r");
  EXPECT_EQ(parse_xml_u32_attr_strict(node.attribute("zero")), 0U);
  EXPECT_EQ(parse_xml_u32_attr_strict(node.attribute("padded")), 1U);
  EXPECT_EQ(parse_xml_u32_attr_strict(node.attribute("max")), UINT32_MAX);
}

TEST(XmlUtilsAttr, I32Roundtrip) {
  pugi::xml_document doc = Load(R"(<r a="42" b="-1" c="0" d="-2147483648"/>)");
  pugi::xml_node n = doc.child("r");
  EXPECT_EQ(attr_i32(n, "a"), 42);
  EXPECT_EQ(attr_i32(n, "b"), -1);
  EXPECT_EQ(attr_i32(n, "c"), 0);
  EXPECT_EQ(attr_i32(n, "d"), INT32_MIN);
  EXPECT_EQ(attr_i32(n, "missing", -42), -42);
}

// Excel reads an xsd:int as an optional sign and decimal digits; whitespace, hex, a junk suffix or overflow is absent.
TEST(XmlUtilsAttr, I32TakesExcelsSignedGrammar) {
  pugi::xml_document doc = Load(
      R"(<r plus="+2" zero="02" neg="-7" lead=" 2" trail="2 " tab="&#9;2" hex="0x2" junk="2abc" empty="" ovf="2147483648" sign="+"/>)");
  pugi::xml_node n = doc.child("r");
  EXPECT_EQ(attr_i32(n, "plus", -9), 2);
  EXPECT_EQ(attr_i32(n, "zero", -9), 2);
  EXPECT_EQ(attr_i32(n, "neg", -9), -7);
  for (const char* name : {"lead", "trail", "tab", "hex", "junk", "empty", "ovf", "sign"}) {
    EXPECT_EQ(attr_i32(n, name, -9), -9) << name;
  }
}

// xsd:long takes the same lexical form; the range is int64.
TEST(XmlUtilsAttr, I64TakesExcelsSignedGrammar) {
  pugi::xml_document doc =
      Load(R"(<r big="+4294967296" neg="-1016000" min="-9223372036854775808" lead=" 1" ovf="9223372036854775808"/>)");
  pugi::xml_node n = doc.child("r");
  EXPECT_EQ(attr_i64(n, "big", -9), 4294967296LL);
  EXPECT_EQ(attr_i64(n, "neg", -9), -1016000);
  EXPECT_EQ(attr_i64(n, "min", -9), INT64_MIN);
  EXPECT_EQ(attr_i64(n, "lead", -9), -9);
  EXPECT_EQ(attr_i64(n, "ovf", -9), -9);
  EXPECT_EQ(attr_i64(n, "missing", -9), -9);
}

// A DrawingML unsignedInt takes the signed form, `+N` included, then the uint32 range.
TEST(XmlUtilsAttr, DrawingUnsignedTakesTheSignedForm) {
  EXPECT_EQ(parse_dml_u32("+2"), std::optional<std::uint32_t>(2U));
  EXPECT_EQ(parse_dml_u32("02"), std::optional<std::uint32_t>(2U));
  EXPECT_EQ(parse_dml_u32("4294967295"), std::optional<std::uint32_t>(4294967295U));
  for (const char* bad : {"-2", "4294967296", " 2", "2 ", "2abc", "0x2", ""}) {
    EXPECT_EQ(parse_dml_u32(bad), std::nullopt) << bad;
  }
}

// A chart part also takes leading spaces, but not trailing ones.
TEST(XmlUtilsAttr, ChartIntegersTakeLeadingSpaces) {
  EXPECT_EQ(parse_chart_u32("  111"), std::optional<std::uint32_t>(111U));
  EXPECT_EQ(parse_chart_u32("+111"), std::optional<std::uint32_t>(111U));
  EXPECT_EQ(parse_chart_i32(" -5"), std::optional<std::int32_t>(-5));
  EXPECT_EQ(parse_chart_i64(" 4294967296"), std::optional<std::int64_t>(4294967296LL));
  for (const char* bad : {"111 ", "-111", "4294967296", "111abc", "", "  "}) {
    EXPECT_EQ(parse_chart_u32(bad), std::nullopt) << bad;
  }
  pugi::xml_document doc = Load(R"(<c:axId xmlns:c="urn:c" val=" 7" bad="7 "/>)");
  EXPECT_EQ(chart_attr_u32(doc.first_child().attribute("val")), 7U);
  EXPECT_EQ(chart_attr_u32(doc.first_child().attribute("bad")), 0U);
  EXPECT_EQ(chart_attr_u32(doc.first_child().attribute("missing")), 0U);
}

TEST(XmlUtilsAttr, F64Roundtrip) {
  pugi::xml_document doc = Load(R"(<r a="3.14" b="-2.5" c="0" d="1e3"/>)");
  pugi::xml_node n = doc.child("r");
  EXPECT_EQ(attr_f64(n, "a"), 3.14);
  EXPECT_EQ(attr_f64(n, "b"), -2.5);
  EXPECT_EQ(attr_f64(n, "c"), 0.0);
  EXPECT_EQ(attr_f64(n, "d"), 1000.0);
  EXPECT_EQ(attr_f64(n, "missing", 1.5), 1.5);
}

TEST(XmlUtilsAttr, EmptyNodeReturnsDefaults) {
  pugi::xml_node empty;
  EXPECT_EQ(attr_str(empty, "x", "fb"), std::string_view("fb"));
  EXPECT_EQ(attr_u32(empty, "x", 11U), 11U);
  EXPECT_EQ(attr_i32(empty, "x", -3), -3);
  EXPECT_EQ(attr_f64(empty, "x", 2.5), 2.5);
}

TEST(XmlUtilsAttr, RootExtraAttributesEscapeValuesForReEmission) {
  pugi::xml_document doc =
      Load(R"(<worksheet xmlns="urn:main" xmlns:r="urn:rel" custom="one &amp; two &quot;three&quot; &lt;four&gt;"/>)");

  EXPECT_EQ(capture_root_extra_ns_attrs(doc.document_element()),
            " custom=\"one &amp; two &quot;three&quot; &lt;four>\"");
}

TEST(XmlUtilsNamespaces, FindsDefaultAndNearestPrefixedBindings) {
  pugi::xml_document doc = Load(
      R"(<root xmlns="urn:default" xmlns:p="urn:root"><outer xmlns="urn:outer" xmlns:p="urn:outer-prefix"><inner/></outer></root>)");
  const pugi::xml_node inner = doc.child("root").child("outer").child("inner");

  EXPECT_EQ(find_namespace_binding(inner, ""), "urn:outer");
  EXPECT_EQ(find_namespace_binding(inner, "p"), "urn:outer-prefix");
  EXPECT_EQ(find_namespace_binding(doc.child("root"), ""), "urn:default");
  EXPECT_EQ(find_namespace_binding(doc.child("root"), "p"), "urn:root");
  EXPECT_TRUE(find_namespace_binding(inner, "missing").empty());
}

TEST(XmlUtilsNamespaces, CanonicalPrefixTableIsOneToOne) {
  for (const CanonicalPrefix& a : kCanonicalPrefixes) {
    std::string_view prefix;
    ASSERT_TRUE(find_canonical_prefix(a.uri, kNsSpreadsheetMl, &prefix)) << a.uri;
    EXPECT_EQ(prefix, a.prefix);
    EXPECT_TRUE(is_canonical_prefix(a.prefix));
    EXPECT_FALSE(a.prefix.empty());
    for (const CanonicalPrefix& b : kCanonicalPrefixes) {
      if (&a != &b) {
        EXPECT_NE(a.uri, b.uri);
        EXPECT_NE(a.prefix, b.prefix);
      }
    }
  }
  std::string_view prefix = "unchanged";
  ASSERT_TRUE(find_canonical_prefix(kNsSpreadsheetMl, kNsSpreadsheetMl, &prefix));
  EXPECT_TRUE(prefix.empty());
  EXPECT_FALSE(find_canonical_prefix(kNsSpreadsheetMl, "", &prefix));
  EXPECT_FALSE(find_canonical_prefix("urn:other", kNsSpreadsheetMl, &prefix));
  EXPECT_FALSE(is_canonical_prefix(""));
  EXPECT_FALSE(is_canonical_prefix("x"));
}

std::string Canonical(const char* xml, std::string_view default_uri = kNsSpreadsheetMl) {
  pugi::xml_document doc = Load(xml);
  canonicalize_namespace_prefixes(doc, default_uri);
  return raw_xml(doc.document_element());
}

constexpr const char* kMain = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

TEST(XmlUtilsNamespaces, ACanonicalPartIsLeftAsWritten) {
  const char* xml =
      R"(<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" )"
      R"(xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="urn:other">)"
      R"(<sheetData/><p:any r:id="rId1" a="1"/><drawing r:id="rId2"/></worksheet>)";
  EXPECT_EQ(Canonical(xml), xml);
}

TEST(XmlUtilsNamespaces, PrefixesFollowTheNamespaceNotTheSpelling) {
  EXPECT_EQ(Canonical(R"(<x:worksheet xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main" )"
                      R"(xmlns:rel="http://schemas.openxmlformats.org/officeDocument/2006/relationships">)"
                      R"(<x:sheetData><x:row r="1"/></x:sheetData><x:drawing rel:id="rId2"/></x:worksheet>)"),
            std::string(R"(<worksheet xmlns=")") + kMain +
                R"(" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">)"
                R"(<sheetData><row r="1"/></sheetData><drawing r:id="rId2"/></worksheet>)");
}

TEST(XmlUtilsNamespaces, ANestedDeclarationOfAKnownNamespaceIsRespelled) {
  // Excel declares x14 / xm on the ext element; here they arrive as q / zz.
  EXPECT_EQ(Canonical(R"(<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><extLst>)"
                      R"(<ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" )"
                      R"(xmlns:q="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">)"
                      R"(<q:conditionalFormattings><q:conditionalFormatting )"
                      R"(xmlns:zz="http://schemas.microsoft.com/office/excel/2006/main">)"
                      R"(<zz:sqref>A1</zz:sqref></q:conditionalFormatting></q:conditionalFormattings>)"
                      R"(</ext></extLst></worksheet>)"),
            std::string(R"(<worksheet xmlns=")") + kMain +
                R"("><extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" )"
                R"(xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">)"
                R"(<x14:conditionalFormattings><x14:conditionalFormatting )"
                R"(xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">)"
                R"(<xm:sqref>A1</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings>)"
                R"(</ext></extLst></worksheet>)");
}

TEST(XmlUtilsNamespaces, ACanonicalPrefixBoundElsewhereIsEscaped) {
  // `r` names another namespace, and the default is not the part's.
  EXPECT_EQ(Canonical(R"(<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" )"
                      R"(xmlns:r="urn:other"><sheets><sheet r:id="rId1"/></sheets>)"
                      R"(<foo xmlns="urn:foreign"><sheets/></foo></workbook>)"),
            std::string(R"(<workbook xmlns=")") + kMain +
                R"(" xmlns:_r="urn:other"><sheets><sheet _r:id="rId1"/></sheets>)"
                R"(<_:foo xmlns:_="urn:foreign"><_:sheets/></_:foo></workbook>)");
}

TEST(XmlUtilsNamespaces, AnEscapedSubtreeCapturedRawStaysWellFormed) {
  pugi::xml_document doc =
      Load(R"(<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><extLst>)"
           R"(<ext uri="{X}" xmlns:x14="urn:not-x14" xmlns:r="urn:not-r"><x14:list r:id="a"><x14:item/></x14:list>)"
           R"(<data xmlns="urn:foreign"><item/></data></ext></extLst></worksheet>)");
  canonicalize_namespace_prefixes(doc, kNsSpreadsheetMl);
  const std::string captured = raw_xml(doc.document_element().child("extLst").child("ext"));
  EXPECT_EQ(captured, R"(<ext uri="{X}" xmlns:_x14="urn:not-x14" xmlns:_r="urn:not-r">)"
                      R"(<_x14:list _r:id="a"><_x14:item/></_x14:list>)"
                      R"(<_:data xmlns:_="urn:foreign"><_:item/></_:data></ext>)");

  // Re-parsed on its own, every name still resolves to the namespace it had.
  pugi::xml_document again = Load(captured.c_str());
  const pugi::xml_node ext = again.child("ext");
  const pugi::xml_node item = ext.child("_x14:list").child("_x14:item");
  ASSERT_TRUE(item);
  EXPECT_EQ(find_namespace_binding(item, "_x14"), "urn:not-x14");
  EXPECT_EQ(find_namespace_binding(ext.child("_x14:list"), "_r"), "urn:not-r");
  EXPECT_EQ(find_namespace_binding(ext.child("_:data").child("_:item"), "_"), "urn:foreign");
}

TEST(XmlUtilsNamespaces, MarkupCompatibilityPrefixListsFollowTheirDeclarations) {
  EXPECT_EQ(
      Canonical(R"(<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" )"
                R"(xmlns:m="http://schemas.openxmlformats.org/markup-compatibility/2006" )"
                R"(xmlns:q="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" xmlns:x14="urn:not-x14" )"
                R"(m:Ignorable="q x14 p" m:ProcessContent="q:list x14:*" xmlns:p="urn:other">)"
                R"(<m:AlternateContent><m:Choice Requires="q"/><m:Fallback/></m:AlternateContent>)"
                R"(<foo Requires="q"/></worksheet>)"),
      std::string(R"(<worksheet xmlns=")") + kMain +
          R"(" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" )"
          R"(xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" xmlns:_x14="urn:not-x14" )"
          R"(mc:Ignorable="x14 _x14 p" mc:ProcessContent="x14:list _x14:*" xmlns:p="urn:other">)"
          R"(<mc:AlternateContent><mc:Choice Requires="x14"/><mc:Fallback/></mc:AlternateContent>)"
          R"(<foo Requires="q"/></worksheet>)");
}

TEST(XmlUtilsNamespaces, DetectionSeesEveryDeclarationItWouldRespell) {
  const std::string main = kMain;
  // Excel's spelling, declarations on the root and nested, is not respelled.
  EXPECT_FALSE(declares_respelled_namespace(
      R"(<worksheet xmlns=")" + main +
          R"(" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><extLst><ext )"
          R"(xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" uri="{X}"/></extLst>)"
          R"(<p:any xmlns:p="urn:other"/><t>xmlns:x="nothing"</t></worksheet>)",
      kNsSpreadsheetMl));
  EXPECT_FALSE(declares_respelled_namespace("<worksheet><sheetData/></worksheet>", kNsSpreadsheetMl));
  // A known namespace under another prefix, on the root or nested.
  EXPECT_TRUE(declares_respelled_namespace(R"(<x:worksheet xmlns:x=")" + main + R"("/>)", kNsSpreadsheetMl));
  EXPECT_TRUE(declares_respelled_namespace(
      R"(<worksheet xmlns=")" + main +
          R"("><extLst><ext xmlns:q = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main'/></extLst></worksheet>)",
      kNsSpreadsheetMl));
  // A canonical spelling bound elsewhere, and a foreign default.
  EXPECT_TRUE(declares_respelled_namespace(R"(<workbook xmlns:r="urn:other"/>)", kNsSpreadsheetMl));
  EXPECT_TRUE(declares_respelled_namespace(R"(<a><b xmlns="urn:foreign"/></a>)", kNsSpreadsheetMl));
  EXPECT_FALSE(declares_respelled_namespace(R"(<a><b xmlns="urn:foreign"/></a>)", ""));
  // A reference may spell a listed URI; the parsed value decides, so it counts.
  EXPECT_TRUE(declares_respelled_namespace(R"(<a xmlns:p="urn:a&amp;b"/>)", kNsSpreadsheetMl));
}

TEST(XmlUtilsNamespaces, APartLoadsInTheCanonicalSpelling) {
  const std::string text = std::string(R"(<x:worksheet xmlns:x=")") + kMain + R"("><x:sheetData/></x:worksheet>)";
  std::vector<std::uint8_t> bytes(text.begin(), text.end());
  pugi::xml_document doc;
  ASSERT_TRUE(static_cast<bool>(load_xml_part(doc, bytes, "test", "sheet1.xml", kNsSpreadsheetMl)));
  EXPECT_TRUE(doc.child("worksheet").child("sheetData"));
  pugi::xml_document inplace;
  ASSERT_TRUE(static_cast<bool>(load_xml_part_inplace(inplace, bytes, "test", "sheet1.xml", kNsSpreadsheetMl)));
  EXPECT_TRUE(inplace.child("worksheet").child("sheetData"));
}

TEST(XmlUtilsNamespaces, APartWithoutADefaultSpellsEveryNamespaceWithItsPrefix) {
  const char* theme_default = R"(<theme xmlns="urn:drawing"><themeElements/></theme>)";
  EXPECT_EQ(Canonical(theme_default, ""), theme_default);
  EXPECT_EQ(Canonical(R"(<p:theme xmlns:p="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"/>)", ""),
            R"(<x14:theme xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"/>)");
}

TEST(XmlUtilsNamespaces, UndeclaredNamesAreLeftAsWritten) {
  const char* bare = R"(<worksheet><sheetData/><x14:id/><q:any/></worksheet>)";
  EXPECT_EQ(Canonical(bare), bare);
  // Undeclared under a respelled scope too.
  EXPECT_EQ(Canonical(R"(<x:worksheet xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main">)"
                      R"(<q:any/><plain a:b="1"/></x:worksheet>)"),
            std::string(R"(<worksheet xmlns=")") + kMain + R"("><q:any/><plain a:b="1"/></worksheet>)");
}

TEST(XmlUtilsNamespaces, ASecondDeclarationOfOneNamespaceCollapses) {
  EXPECT_EQ(
      Canonical(R"(<a:worksheet xmlns:a="http://schemas.openxmlformats.org/spreadsheetml/2006/main" )"
                R"(xmlns:b="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><b:sheetData/></a:worksheet>)"),
      std::string(R"(<worksheet xmlns=")") + kMain + R"("><sheetData/></worksheet>)");
}

TEST(XmlUtilsNamespaces, ARedeclarationEndsWithItsElement) {
  // `x` is main inside the first child only; the sibling's `x` is undeclared again.
  EXPECT_EQ(Canonical(R"(<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">)"
                      R"(<x:sheetData xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main">)"
                      R"(<x:row/></x:sheetData><x:cols/></worksheet>)"),
            std::string(R"(<worksheet xmlns=")") + kMain + R"("><sheetData xmlns=")" + kMain +
                R"("><row/></sheetData><x:cols/></worksheet>)");
}

// ---------------------------------------------------------------------------
// Element-level passthrough
// ---------------------------------------------------------------------------
//
// A part the reader consumes drops out of the unknown-part sweep, so anything
// in it the model does not represent survives a save only if it was retained
// verbatim. These pin the retention format the writers re-emit.

TEST(XmlUtilsRawXml, SerialisesElementAndSubtreeWithoutIndentation) {
  pugi::xml_document doc = Load(R"(<ext uri="{X}">
      <inner a="1"><leaf/></inner>
    </ext>)");
  // No indentation and no added whitespace: the blob is re-emitted inside a
  // generated part, where pretty-printing would change the bytes Excel sees.
  EXPECT_EQ(raw_xml(doc.child("ext")), R"(<ext uri="{X}"><inner a="1"><leaf/></inner></ext>)");
}

TEST(XmlUtilsRawXml, EscapesMarkupInTextAndAttributes) {
  pugi::xml_document doc = Load(R"(<n v="a &amp; b">x &lt; y</n>)");
  EXPECT_EQ(raw_xml(doc.child("n")), R"(<n v="a &amp; b">x &lt; y</n>)");
}

TEST(XmlUtilsRawXml, PcdataCarriageReturnsKeepCharacterReferencesAcrossTwoCycles) {
  const std::string expected_text = "one\rtwo\r\nthree & < _x0041_";
  const std::string xml =
      R"(<root name="attr&#13;value"><outer><text>one&#13;two&#13;&#10;three &amp; &lt; _x0041_</text></outer></root>)";
  pugi::xml_document first;
  ASSERT_TRUE(first.load_string(xml.c_str()));
  const std::string first_serialized = raw_xml(first.child("root"));
  EXPECT_EQ(first_serialized,
            R"(<root name="attr&#13;value"><outer><text>one&#13;two&#13;
three &amp; &lt; _x0041_</text></outer></root>)");
  EXPECT_EQ(first.child("root").child("outer").child("text").child_value(), expected_text);

  pugi::xml_document second;
  ASSERT_TRUE(second.load_string(first_serialized.c_str()));
  EXPECT_STREQ(second.child("root").attribute("name").value(), "attr\rvalue");
  EXPECT_EQ(second.child("root").child("outer").child("text").child_value(), expected_text);
  const std::string second_serialized = raw_xml(second.child("root"));
  EXPECT_EQ(second_serialized, first_serialized);

  pugi::xml_document third;
  ASSERT_TRUE(third.load_string(second_serialized.c_str()));
  EXPECT_EQ(third.child("root").child("outer").child("text").child_value(), expected_text);
  EXPECT_EQ(raw_xml(third.child("root")), first_serialized);

  pugi::xml_document ordinary = Load(R"(<plain id="7">a &amp; b &lt; c _x0041_</plain>)");
  EXPECT_EQ(raw_xml(ordinary.child("plain")), R"(<plain id="7">a &amp; b &lt; c _x0041_</plain>)");
}

TEST(XmlUtilsRawXml, LeavesCommentsCdataAndProcessingInstructionsUnchanged) {
  pugi::xml_document doc;
  pugi::xml_node root = doc.append_child("root");
  root.append_child(pugi::node_comment).set_value("comment\rtext");
  root.append_child(pugi::node_cdata).set_value("cdata\rtext");
  pugi::xml_node pi = root.append_child(pugi::node_pi);
  ASSERT_TRUE(pi.set_name("probe"));
  ASSERT_TRUE(pi.set_value("value\rtext"));

  EXPECT_EQ(raw_xml(root), "<root><!--comment\rtext--><![CDATA[cdata\rtext]]><?probe value\rtext?></root>");
}

TEST(XmlUtilsRawXml, MixedTextKeepsNonPcdataNodesAndPugiEscaping) {
  pugi::xml_document doc;
  pugi::xml_node root = doc.append_child("root");
  pugi::xml_node text = root.append_child("text");
  text.append_child(pugi::node_pcdata).set_value("A\rB \"_x0041_'");
  text.append_child(pugi::node_cdata).set_value("cdata\rtext");
  text.append_child(pugi::node_comment).set_value("comment\rtext");
  pugi::xml_node pi = text.append_child(pugi::node_pi);
  ASSERT_TRUE(pi.set_name("probe"));
  ASSERT_TRUE(pi.set_value("value\rtext"));

  EXPECT_EQ(
      raw_xml(root),
      "<root><text>A&#13;B \"_x0041_'<![CDATA[cdata\rtext]]><!--comment\rtext--><?probe value\rtext?></text></root>");
}

TEST(XmlUtilsRawXml, PCDATAAndDocumentRootsKeepBoundariesAndPrefixes) {
  pugi::xml_document doc;
  pugi::xml_node first = doc.append_child("first");
  first.text().set("A\rB");
  pugi::xml_node second = doc.append_child("second");
  second.text().set("C\rD");

  EXPECT_EQ(raw_xml(first.first_child()), "A&#13;B");
  EXPECT_EQ(raw_xml(doc), "<first>A&#13;B</first><second>C&#13;D</second>");

  std::string prefixed = "prefix\r";
  append_raw_xml(prefixed, first);
  EXPECT_EQ(prefixed, "prefix\r<first>A&#13;B</first>");
}

TEST(XmlUtilsRawXml, EmbeddedPCDATAKeepsCarriageReturnsAndEntities) {
  pugi::xml_document doc;
  ASSERT_TRUE(doc.load_string("<root>A&amp;B&#13;_x0041_</root>", pugi::parse_default | pugi::parse_embed_pcdata));
  const pugi::xml_node root = doc.child("root");
  ASSERT_FALSE(root.first_child());
  EXPECT_STREQ(root.value(), "A&B\r_x0041_");

  const std::string serialized = raw_xml(root);
  EXPECT_EQ(serialized, "<root>A&amp;B&#13;_x0041_</root>");

  pugi::xml_document second;
  ASSERT_TRUE(second.load_string(serialized.c_str(), pugi::parse_default | pugi::parse_embed_pcdata));
  EXPECT_STREQ(second.child("root").value(), "A&B\r_x0041_");
}

TEST(XmlUtilsRawXml, LongTextAndSubtreeSerializationRemainStable) {
  pugi::xml_document doc;
  pugi::xml_node root = doc.append_child("root");
  pugi::xml_node target = root.append_child("target");
  const std::string text_payload = std::string(12U * 1024U, 'x') + "\r_end";
  const std::string expected_payload = std::string(12U * 1024U, 'x') + "&#13;_end";
  target.text().set(text_payload.c_str());
  root.append_child("sibling").text().set("outside\rsubtree");

  const std::string serialized = raw_xml(target);
  EXPECT_EQ(serialized, "<target>" + expected_payload + "</target>");
  EXPECT_EQ(raw_xml(root),
            "<root><target>" + expected_payload + "</target><sibling>outside&#13;subtree</sibling></root>");
}

TEST(XmlUtilsRawXml, DeepCarriageReturnSubtreeUsesIterativeFallback) {
  constexpr std::size_t kDepth = 5000U;
  pugi::xml_document doc;
  pugi::xml_node root = doc.append_child("level");
  pugi::xml_node leaf = root;
  for (std::size_t depth = 1U; depth < kDepth; ++depth) {
    leaf = leaf.append_child("level");
  }
  ASSERT_TRUE(leaf);
  leaf.append_child(pugi::node_pcdata).set_value("deep\rvalue");

  const std::string serialized = raw_xml(root);
  EXPECT_EQ(serialized.find("&#13;"), 7U * kDepth + 4U);
  EXPECT_EQ(serialized.find('\r'), std::string::npos);

  pugi::xml_document reparsed;
  ASSERT_TRUE(reparsed.load_string(serialized.c_str()));
  std::size_t observed_depth = 0;
  pugi::xml_node current = reparsed.document_element();
  while (current) {
    ++observed_depth;
    pugi::xml_node child = current.first_child();
    if (child.type() != pugi::node_element) {
      ASSERT_EQ(child.type(), pugi::node_pcdata);
      EXPECT_STREQ(child.value(), "deep\rvalue");
      break;
    }
    current = child;
  }
  EXPECT_EQ(observed_depth, kDepth);
}

TEST(XmlUtilsRawXml, AppendVariantDoesNotClearTheTarget) {
  pugi::xml_document doc = Load(R"(<a/>)");
  std::string out = "<pre/>";
  append_raw_xml(out, doc.child("a"));
  EXPECT_EQ(out, "<pre/><a/>");
}

TEST(XmlUtilsRawXml, EmptyNodeAppendsNothing) {
  pugi::xml_node empty;
  std::string out;
  append_raw_xml(out, empty);
  EXPECT_TRUE(out.empty());
}

TEST(XmlUtilsUnknownChildren, RetainsUnmodelledChildrenInDocumentOrder) {
  pugi::xml_document doc = Load(R"(<ws><known/><alpha a="1"/><other/><beta/></ws>)");
  std::string out;
  capture_unknown_children(doc.child("ws"), {"known", "other"}, out);
  // Document order matters: OOXML content models are ordered sequences, so
  // the blob is only valid re-emitted at the position it was read from.
  EXPECT_EQ(out, R"(<alpha a="1"/><beta/>)");
}

TEST(XmlUtilsUnknownChildren, SkipsTextCommentAndProcessingInstructionChildren) {
  pugi::xml_document doc = Load("<ws>text<!--c--><?pi?><alpha/></ws>");
  std::string out;
  capture_unknown_children(doc.child("ws"), {}, out);
  EXPECT_EQ(out, "<alpha/>");
}

TEST(XmlUtilsUnknownChildren, EverythingKnownProducesNothing) {
  pugi::xml_document doc = Load(R"(<ws><a/><b/></ws>)");
  std::string out;
  capture_unknown_children(doc.child("ws"), {"a", "b"}, out);
  EXPECT_TRUE(out.empty());
}

TEST(XmlUtilsUnknownChildren, VectorOverloadKeepsPerChildBoundaries) {
  pugi::xml_document doc = Load(R"(<styleSheet><fonts/><alpha/><beta><g/></beta></styleSheet>)");
  std::vector<std::string> out;
  capture_unknown_children(doc.child("styleSheet"), {"fonts"}, out);
  ASSERT_EQ(out.size(), 2U);
  EXPECT_EQ(out[0], "<alpha/>");
  EXPECT_EQ(out[1], "<beta><g/></beta>");
}

TEST(XmlUtilsUnknownChildren, VectorOverloadAppendsToExistingContent) {
  pugi::xml_document doc = Load(R"(<ws><alpha/></ws>)");
  std::vector<std::string> out{"<kept/>"};
  capture_unknown_children(doc.child("ws"), {}, out);
  ASSERT_EQ(out.size(), 2U);
  EXPECT_EQ(out[0], "<kept/>");
  EXPECT_EQ(out[1], "<alpha/>");
}

// ---------------------------------------------------------------------------
// Part loaders. The copying and in-place variants must be
// indistinguishable in what they produce — same tree, same whitespace
// policy, same error envelope — and differ only in whether the DOM owns
// its text or aliases the caller's buffer.
// ---------------------------------------------------------------------------

std::vector<std::uint8_t> Bytes(std::string_view xml) {
  return std::vector<std::uint8_t>(xml.begin(), xml.end());
}

constexpr std::string_view kSamplePart =
    R"(<sst count="2"><si><t>alpha</t></si><si><t> </t></si><si><t>&amp;&lt;</t></si></sst>)";

TEST(XmlUtilsLoadPart, InPlaceProducesTheSameTreeAsTheCopyingLoader) {
  std::vector<std::uint8_t> copied = Bytes(kSamplePart);
  std::vector<std::uint8_t> aliased = Bytes(kSamplePart);

  pugi::xml_document copy_doc;
  ASSERT_TRUE(static_cast<bool>(load_xml_buffer(copy_doc, copied, "test", "part.xml")));
  pugi::xml_document inplace_doc;
  ASSERT_TRUE(static_cast<bool>(load_xml_buffer_inplace(inplace_doc, aliased, "test", "part.xml")));

  auto texts = [](const pugi::xml_document& doc) {
    std::vector<std::string> out;
    for (pugi::xml_node si = doc.child("sst").child("si"); si; si = si.next_sibling("si")) {
      out.emplace_back(si.child("t").text().get());
    }
    return out;
  };
  const std::vector<std::string> expected{"alpha", " ", "&<"};
  EXPECT_EQ(texts(copy_doc), expected);
  EXPECT_EQ(texts(inplace_doc), expected);
  EXPECT_EQ(attr_u32(copy_doc.child("sst"), "count", 0U), attr_u32(inplace_doc.child("sst"), "count", 0U));
}

TEST(XmlUtilsLoadPart, InPlaceTextAliasesTheCallerBuffer) {
  // The whole point of the in-place loader: the DOM's payloads live in
  // the caller's storage rather than in a second copy inside pugixml.
  // Any node text must therefore fall inside `bytes`, and the copying
  // loader's must not.
  std::vector<std::uint8_t> aliased = Bytes(kSamplePart);
  const char* const begin = reinterpret_cast<const char*>(aliased.data());
  const char* const end = begin + aliased.size();

  pugi::xml_document inplace_doc;
  ASSERT_TRUE(static_cast<bool>(load_xml_buffer_inplace(inplace_doc, aliased, "test", "part.xml")));
  const char* const inplace_text = inplace_doc.child("sst").child("si").child("t").text().get();
  EXPECT_GE(inplace_text, begin);
  EXPECT_LT(inplace_text, end);

  std::vector<std::uint8_t> copied = Bytes(kSamplePart);
  const char* const copy_begin = reinterpret_cast<const char*>(copied.data());
  pugi::xml_document copy_doc;
  ASSERT_TRUE(static_cast<bool>(load_xml_buffer(copy_doc, copied, "test", "part.xml")));
  const char* const copy_text = copy_doc.child("sst").child("si").child("t").text().get();
  EXPECT_TRUE(copy_text < copy_begin || copy_text >= copy_begin + copied.size());
}

TEST(XmlUtilsLoadPart, BothLoadersKeepWhitespaceOnlyLeafText) {
  // `parse_ws_pcdata_single` is what makes `<t> </t>` read back as a
  // space instead of an empty string; the in-place path must not lose it.
  std::vector<std::uint8_t> bytes = Bytes(R"(<si><t> </t></si>)");
  pugi::xml_document doc;
  ASSERT_TRUE(static_cast<bool>(load_xml_buffer_inplace(doc, bytes, "test", "part.xml")));
  EXPECT_EQ(std::string_view(doc.child("si").child("t").text().get()), std::string_view(" "));
}

TEST(XmlUtilsLoadPart, BothLoadersReportTheSameParseFailureEnvelope) {
  std::vector<std::uint8_t> copied = Bytes("<sst><si></sst>");
  std::vector<std::uint8_t> aliased = Bytes("<sst><si></sst>");

  pugi::xml_document copy_doc;
  auto copy_status = load_xml_buffer(copy_doc, copied, "sst_reader", "sharedStrings.xml");
  pugi::xml_document inplace_doc;
  auto inplace_status = load_xml_buffer_inplace(inplace_doc, aliased, "sst_reader", "sharedStrings.xml");

  ASSERT_FALSE(static_cast<bool>(copy_status));
  ASSERT_FALSE(static_cast<bool>(inplace_status));
  EXPECT_EQ(copy_status.error().code, FormulonErrorCode::kIoXmlParse);
  EXPECT_EQ(inplace_status.error().code, copy_status.error().code);
  EXPECT_EQ(inplace_status.error().message(), copy_status.error().message());
  EXPECT_EQ(inplace_status.error().context(), copy_status.error().context());
}

// ---------------------------------------------------------------------------
// `capture_unknown_attrs` and namespace bindings
//
// Excel writes `mc:Ignorable` and `xr:uid` on the pivot parts, and the
// model represents neither, so they travel as captured attributes. Re-
// emitting one without the binding for its prefix does not merely lose
// metadata: it produces XML no parser will accept, which is why the
// binding travels with the attribute rather than being left to the writer.
// ---------------------------------------------------------------------------

TEST(XmlUtilsCaptureAttrs, PrefixedAttributeCarriesItsNamespaceBinding) {
  pugi::xml_document doc = Load(
      "<root xmlns=\"urn:main\" xmlns:mc=\"urn:mce\" xmlns:xr=\"urn:rev\""
      " mc:Ignorable=\"xr\" xr:uid=\"{ABC}\" recordCount=\"4\"/>");

  std::vector<std::pair<std::string, std::string>> captured;
  capture_unknown_attrs(doc.child("root"), {"recordCount"}, captured);

  std::string rendered;
  append_raw_attrs(rendered, captured);
  EXPECT_NE(rendered.find("xmlns:mc=\"urn:mce\""), std::string::npos) << rendered;
  EXPECT_NE(rendered.find("xmlns:xr=\"urn:rev\""), std::string::npos) << rendered;
  EXPECT_NE(rendered.find("mc:Ignorable=\"xr\""), std::string::npos) << rendered;
  EXPECT_NE(rendered.find("xr:uid=\"{ABC}\""), std::string::npos) << rendered;
  EXPECT_EQ(rendered.find("recordCount"), std::string::npos) << rendered;

  // The real test: what the writer emits has to parse.
  pugi::xml_document reparsed;
  const std::string element = "<e" + rendered + "/>";
  EXPECT_TRUE(reparsed.load_string(element.c_str())) << element;
}

TEST(XmlUtilsCaptureAttrs, BindingIsFoundOnAnAncestor) {
  // Excel declares the prefixes once on the part root; a captured
  // attribute deeper in the tree still needs one emitted next to it.
  pugi::xml_document doc = Load("<root xmlns:xr=\"urn:rev\"><pivotField xr:uid=\"{DEF}\" compact=\"0\"/></root>");

  std::vector<std::pair<std::string, std::string>> captured;
  capture_unknown_attrs(doc.child("root").child("pivotField"), {}, captured);

  std::string rendered;
  append_raw_attrs(rendered, captured);
  EXPECT_NE(rendered.find("xmlns:xr=\"urn:rev\""), std::string::npos) << rendered;
  EXPECT_NE(rendered.find("compact=\"0\""), std::string::npos) << rendered;

  pugi::xml_document reparsed;
  const std::string element = "<e" + rendered + "/>";
  EXPECT_TRUE(reparsed.load_string(element.c_str())) << element;
}

TEST(XmlUtilsCaptureAttrs, UnprefixedAttributesAddNoBindings) {
  pugi::xml_document doc = Load("<root xmlns=\"urn:main\" compact=\"0\" outline=\"1\"/>");

  std::vector<std::pair<std::string, std::string>> captured;
  capture_unknown_attrs(doc.child("root"), {}, captured);

  ASSERT_EQ(captured.size(), 2U);
  std::string rendered;
  append_raw_attrs(rendered, captured);
  EXPECT_EQ(rendered.find("xmlns"), std::string::npos) << rendered;
}

TEST(XmlUtilsCaptureAttrs, UnbindablePrefixIsCapturedWithoutInventingABinding) {
  // Nothing declares `zz`. Emitting a made-up URI would be worse than the
  // loss it hides, so only the attribute travels -- and the document it
  // came from was already malformed.
  pugi::xml_document doc = Load("<root zz:thing=\"1\" xmlns:zz=\"urn:zz\"/>");
  pugi::xml_document orphan;
  orphan.load_string("<root/>");
  orphan.child("root").append_attribute("zz:thing") = "1";

  std::vector<std::pair<std::string, std::string>> captured;
  capture_unknown_attrs(orphan.child("root"), {}, captured);

  ASSERT_EQ(captured.size(), 1U);
  EXPECT_EQ(captured[0].first, "zz:thing");
}

std::string Num(double v) {
  std::string s;
  append_xml_number(s, v);
  return s;
}

TEST(XmlUtilsNumber, ExcelSpelling) {
  EXPECT_EQ(Num(0.0), "0");
  EXPECT_EQ(Num(-0.0), "0");
  EXPECT_EQ(Num(5E-324), "0");
  EXPECT_EQ(Num(0.1), "0.1");
  EXPECT_EQ(Num(1.0 / 3.0), "0.33333333333333331");
  EXPECT_EQ(Num(1000000000000000.0), "1000000000000000");
  EXPECT_EQ(Num(123456789012345.59), "123456789012345.59");
  EXPECT_EQ(Num(12345.678901234567), "12345.678901234567");
  EXPECT_EQ(Num(1428571428.5714285), "1428571428.5714285");
  EXPECT_EQ(Num(100.0), "100");
  EXPECT_EQ(Num(-2.5), "-2.5");
  EXPECT_EQ(Num(0.01), "0.01");
  EXPECT_EQ(Num(0.05), "0.05");
  EXPECT_EQ(Num(-0.06), "-0.06");
  EXPECT_EQ(Num(0.07), "7.0000000000000007E-2");
  EXPECT_EQ(Num(0.08), "0.08");
  EXPECT_EQ(Num(0.234), "0.23400000000000001");
  EXPECT_EQ(Num(1.1), "1.1000000000000001");
  EXPECT_EQ(Num(1.4), "1.4");
  EXPECT_EQ(Num(1.4000000000000001), "1.4000000000000001");
  EXPECT_EQ(Num(1.745), "1.7450000000000001");
  EXPECT_EQ(Num(2.8), "2.8");
  EXPECT_EQ(Num(8.8), "8.8000000000000007");
  EXPECT_EQ(Num(19.99), "19.989999999999998");
  EXPECT_EQ(Num(189.05), "189.05");
  EXPECT_EQ(Num(45355.5627), "45355.562700000002");
  EXPECT_EQ(Num(2040004.08), "2040004.08");
  EXPECT_EQ(Num(5502845662755.76), "5502845662755.7598");
  EXPECT_EQ(Num(0.0123), "1.23E-2");
  EXPECT_EQ(Num(1E-3), "1E-3");
  EXPECT_EQ(Num(1E-4), "1E-4");
  EXPECT_EQ(Num(1E-5), "1.0000000000000001E-5");
  EXPECT_EQ(Num(1.5E-5), "1.5E-5");
  EXPECT_EQ(Num(1E-6), "9.9999999999999995E-7");
  EXPECT_EQ(Num(1.2345678901234499E-4), "1.2345678901234499E-4");
  EXPECT_EQ(Num(1E16), "1E+16");
  EXPECT_EQ(Num(1.2345678901234568E+17), "1.2345678901234568E+17");
  EXPECT_EQ(Num(-1E-20), "-9.9999999999999995E-21");
  EXPECT_EQ(Num(1E-300), "1E-300");
  EXPECT_EQ(Num(1.7976931348623157E+308), "1.7976931348623157E+308");
  EXPECT_EQ(Num(1E21), "1E+21");
}

TEST(XmlUtilsPrefix, BoundPrefixIsReturnedWithoutDeclaring) {
  pugi::xml_document doc = Load(R"(<r xmlns:x="urn:a"><k/></r>)");
  const pugi::xml_node leaf = doc.child("r").child("k");
  EXPECT_EQ(prefix_for(leaf, "urn:a", "a"), "x:");
  EXPECT_EQ(bound_prefix(leaf, "urn:a"), std::optional<std::string>("x:"));
  EXPECT_EQ(bound_prefix(leaf, "urn:b"), std::nullopt);
  EXPECT_FALSE(doc.child("r").attribute("xmlns:a"));
}

TEST(XmlUtilsPrefix, DefaultNamespaceYieldsEmptyPrefix) {
  pugi::xml_document doc = Load(R"(<r xmlns="urn:a"><k/></r>)");
  EXPECT_EQ(prefix_for(doc.child("r").child("k"), "urn:a", "a"), "");
}

TEST(XmlUtilsPrefix, UnboundNamespaceIsDeclaredOnTheRootUnderTheHousePrefix) {
  pugi::xml_document doc = Load(R"(<r><k/></r>)");
  EXPECT_EQ(prefix_for(doc.child("r").child("k"), "urn:a", "a"), "a:");
  EXPECT_STREQ(doc.child("r").attribute("xmlns:a").value(), "urn:a");
  EXPECT_EQ(prefix_for(doc.child("r").child("k"), "urn:a", "a"), "a:");
}

TEST(XmlUtilsPrefix, HousePrefixBoundElsewhereTakesTheNextFreeVariant) {
  pugi::xml_document doc = Load(R"(<r xmlns:c="urn:foreign" xmlns:c1="urn:other"><k/></r>)");
  EXPECT_EQ(prefix_for(doc.child("r").child("k"), "urn:c", "c"), "c2:");
  EXPECT_STREQ(doc.child("r").attribute("xmlns:c2").value(), "urn:c");
}

TEST(XmlUtilsPrefix, HousePrefixShadowedBelowTheRootIsNotReused) {
  pugi::xml_document doc = Load(R"(<r><k xmlns:c="urn:foreign"/></r>)");
  EXPECT_EQ(prefix_for(doc.child("r").child("k"), "urn:c", "c"), "c1:");
  EXPECT_STREQ(doc.child("r").attribute("xmlns:c1").value(), "urn:c");
}

TEST(XmlUtilsPrefix, APrefixReboundNearerTheNodeIsNotTheBinding) {
  pugi::xml_document doc = Load(R"(<r xmlns:c="urn:c"><k xmlns:c="urn:foreign"><m/></k></r>)");
  const pugi::xml_node leaf = doc.child("r").child("k").child("m");
  EXPECT_EQ(bound_prefix(leaf, "urn:c"), std::nullopt);
  EXPECT_EQ(bound_prefix(leaf, "urn:foreign"), std::optional<std::string>("c:"));
  EXPECT_EQ(prefix_for(leaf, "urn:c", "c"), "c1:");
  EXPECT_STREQ(doc.child("r").attribute("xmlns:c1").value(), "urn:c");
}

// DrawingML ST_HexColorRGB, as Excel 16.118 re-saves each `a:srgbClr val`; nullopt where Excel refuses the file.
TEST(XmlUtilsColor, HexColorRgbReadsAsExcelDoes) {
  const struct {
    const char* text;
    std::optional<std::uint32_t> rgb;
  } rows[] = {
      {"F", 0x0F0000U},        {"FF", 0xFF0000U},       {"FFF", 0x0FFF00U},       {"F00", 0x0F0000U},
      {"FFFF", 0xFFFF00U},     {"FFFFF", 0x0FFFFFU},    {"12345", 0x012345U},     {"ff0000", 0xFF0000U},
      {"", 0x000000U},         {"FF0000", 0xFF0000U},   {"GG0000", std::nullopt}, {"FF00001", std::nullopt},
      {" FF0000", 0xFF0000U},  {"FF0000 ", 0xFF0000U},  {"F0000", 0x0F0000U},     {"FF0000FF", std::nullopt},
      {"\tFF0000", 0xFF0000U}, {"\rFF0000", 0xFF0000U}, {"FF0000\n", 0xFF0000U},  {"FF\t0000", std::nullopt},
  };
  for (const auto& row : rows) {
    SCOPED_TRACE(row.text);
    const std::optional<std::uint32_t> read = parse_hex_color_rgb(row.text);
    ASSERT_EQ(read.has_value(), row.rgb.has_value());
    if (read) {
      EXPECT_EQ(*read, 0xFF000000U | *row.rgb);
    }
  }
}

// SpreadsheetML ST_UnsignedIntHex keeps its own grammar: 8 digits ARGB or 6 digits opaque, else the fallback.
TEST(XmlUtilsColor, ArgbHexIsNotTheDrawingGrammar) {
  EXPECT_EQ(parse_argb_hex("80FF0000", 0U), 0x80FF0000U);
  EXPECT_EQ(parse_argb_hex("FF0000", 0U), 0xFFFF0000U);
  for (const char* text : {"F", "FFF", "12345", "", "FF00001"}) {
    EXPECT_EQ(parse_argb_hex(text, 7U), 7U) << text;
  }
}

}  // namespace
}  // namespace formulon::io
