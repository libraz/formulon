//
// The boolean lexicon against the spellings measured in Excel: SpreadsheetML attributes read exactly four
// literals and fall back to the schema default, CT_Boolean elements read a bare element as true.

#include "io/xsd_bool.h"

#include <optional>
#include <string>

#include "gtest/gtest.h"
#include "pugixml.hpp"

namespace formulon {
namespace io {
namespace {

struct Spelling {
  const char* text;
  std::optional<bool> value;  // nullopt: not a boolean, the schema default applies
};

// Every spelling the Excel probe tried; only the four literals carry a value.
constexpr Spelling kSpellings[] = {
    {"1", true},           {"true", true},         {"0", false},
    {"false", false},      {"TRUE", std::nullopt}, {"False", std::nullopt},
    {"yes", std::nullopt}, {"no", std::nullopt},   {"t", std::nullopt},
    {"T", std::nullopt},   {"f", std::nullopt},    {"on", std::nullopt},
    {"off", std::nullopt}, {" 1", std::nullopt},   {"1 ", std::nullopt},
    {"\t1", std::nullopt}, {"1\n", std::nullopt},  {"01", std::nullopt},
    {"00", std::nullopt},  {"2", std::nullopt},    {"-1", std::nullopt},
    {"+1", std::nullopt},  {"", std::nullopt},
};

class XsdBoolSpelling : public ::testing::TestWithParam<Spelling> {};

TEST_P(XsdBoolSpelling, ParsesOnlyTheFourLiterals) {
  EXPECT_EQ(parse_xsd_bool(GetParam().text), GetParam().value);
}

TEST_P(XsdBoolSpelling, MalformedTakesTheSchemaDefault) {
  const Spelling& s = GetParam();
  pugi::xml_document doc;
  pugi::xml_node e = doc.append_child("e");
  e.append_attribute("a").set_value(s.text);
  for (const bool schema_default : {false, true}) {
    const bool expected = s.value.value_or(schema_default);
    EXPECT_EQ(parse_xsd_bool(s.text, schema_default), expected);
    EXPECT_EQ(read_xsd_bool(e, "a", schema_default), expected);
    EXPECT_EQ(read_xsd_bool(e.attribute("a"), schema_default), expected);
  }
}

TEST_P(XsdBoolSpelling, CtBooleanMalformedReadsTrue) {
  pugi::xml_document doc;
  pugi::xml_node e = doc.append_child("c:delete");
  e.append_attribute("val").set_value(GetParam().text);
  EXPECT_EQ(read_ct_boolean(e), GetParam().value.value_or(true));
}

INSTANTIATE_TEST_SUITE_P(Excel, XsdBoolSpelling, ::testing::ValuesIn(kSpellings));

TEST(XsdBool, AbsentAttributeTakesTheSchemaDefault) {
  pugi::xml_document doc;
  const pugi::xml_node e = doc.append_child("e");
  EXPECT_TRUE(read_xsd_bool(e, "missing", true));
  EXPECT_FALSE(read_xsd_bool(e, "missing", false));
  EXPECT_TRUE(read_xsd_bool(e.attribute("missing"), true));
}

TEST(XsdBool, CtBooleanAbsentIsTheCallersAndBareIsTrue) {
  pugi::xml_document doc;
  const pugi::xml_node bare = doc.append_child("c:autoTitleDeleted");
  EXPECT_EQ(read_ct_boolean(bare), true);
  EXPECT_EQ(read_ct_boolean(doc.child("c:missing")), std::nullopt);
}

TEST(XsdBool, WritersSpellOneAndZero) {
  std::string out;
  emit_xsd_bool_attr(out, "lockStructure", true);
  emit_xsd_bool_attr(out, "lockWindows", false);
  EXPECT_EQ(out, " lockStructure=\"1\" lockWindows=\"0\"");
  EXPECT_STREQ(xsd_bool_text(true), "1");
  EXPECT_STREQ(xsd_bool_text(false), "0");

  pugi::xml_document doc;
  pugi::xml_node e = doc.append_child("e");
  set_xsd_bool_attr(e, "a", false);
  set_xsd_bool_attr(e, "a", true);
  EXPECT_STREQ(e.attribute("a").value(), "1");
  set_xsd_bool_or_remove(e, "b", true);
  EXPECT_STREQ(e.attribute("b").value(), "1");
  set_xsd_bool_or_remove(e, "b", false);
  EXPECT_FALSE(e.attribute("b"));
}

}  // namespace
}  // namespace io
}  // namespace formulon
