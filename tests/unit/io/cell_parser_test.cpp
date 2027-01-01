//
// Unit tests for `formulon::io::parse_cell_element` and `parse_a1`. The
// tests construct `<c>` elements via pugixml `load_string` so they
// exercise the same code path the OOXML reader uses on real workbook
// archives.
//
// `parse_cell_element` takes a `std::deque<std::string>&` for inline
// text storage; each test owns its own deque on the stack so the
// `Value::text` views remain valid for the assertions below.

#include "io/cell_parser.h"

#include <cstdint>
#include <deque>
#include <limits>
#include <sstream>
#include <string>
#include <string_view>
#include <utility>

#include "eval/eval_state.h"
#include "eval/function_registry.h"
#include "eval/tree_walker.h"
#include "gtest/gtest.h"
#include "io/ooxml_writer_cell.h"
#include "io/sheet_reader.h"
#include "io/sqref_text.h"
#include "parser/ast.h"
#include "parser/parser.h"
#include "pugixml.hpp"
#include "sheet.h"
#include "test_eval_helpers.h"
#include "utils/arena.h"
#include "utils/error.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace io {
namespace {

// `ASSERT_PARSE_OK(VAR, XML, DOC, STORAGE)` loads `XML` into `DOC`,
// parses its first child as a `<c>` element using `STORAGE` as the
// caller-owned text-storage buffer, and binds the resulting
// `ParsedCell` to `VAR` by const reference.
#define ASSERT_PARSE_OK(VAR, XML, DOC, STORAGE)                                                  \
  ASSERT_TRUE((DOC).load_string((XML))) << "load_string failed for: " << (XML);                  \
  auto VAR##_or = parse_cell_element((DOC).first_child(), (STORAGE));                            \
  ASSERT_TRUE(static_cast<bool>(VAR##_or))                                                       \
      << "parse error: " << (VAR##_or.has_value() ? std::string{} : VAR##_or.error().message()); \
  const ParsedCell& VAR = VAR##_or.value()

// ---------------------------------------------------------------------------
// parse_a1 helper coverage
// ---------------------------------------------------------------------------

TEST(CellParser_A1, BasicAndUpperCorner) {
  auto a1 = parse_a1("A1");
  ASSERT_TRUE(static_cast<bool>(a1));
  EXPECT_EQ(a1.value().first, 0U);
  EXPECT_EQ(a1.value().second, 0U);

  auto z1 = parse_a1("Z1");
  ASSERT_TRUE(static_cast<bool>(z1));
  EXPECT_EQ(z1.value().first, 0U);
  EXPECT_EQ(z1.value().second, 25U);

  auto aa1 = parse_a1("AA1");
  ASSERT_TRUE(static_cast<bool>(aa1));
  EXPECT_EQ(aa1.value().first, 0U);
  EXPECT_EQ(aa1.value().second, 26U);

  auto ab1 = parse_a1("AB1");
  ASSERT_TRUE(static_cast<bool>(ab1));
  EXPECT_EQ(ab1.value().first, 0U);
  EXPECT_EQ(ab1.value().second, 27U);

  auto last = parse_a1("XFD1048576");
  ASSERT_TRUE(static_cast<bool>(last));
  EXPECT_EQ(last.value().first, 1048575U);
  EXPECT_EQ(last.value().second, 16383U);
}

TEST(CellParser_A1, RejectsInvalidShapes) {
  EXPECT_FALSE(static_cast<bool>(parse_a1("")));
  EXPECT_FALSE(static_cast<bool>(parse_a1("A")));          // column only
  EXPECT_FALSE(static_cast<bool>(parse_a1("1")));          // row only
  EXPECT_FALSE(static_cast<bool>(parse_a1("A1B")));        // trailing chars
  EXPECT_FALSE(static_cast<bool>(parse_a1("A1:B2")));      // range
  EXPECT_FALSE(static_cast<bool>(parse_a1("Sheet1!A1")));  // sheet-qualified
  EXPECT_FALSE(static_cast<bool>(parse_a1("XFE1")));       // out-of-range column
  EXPECT_FALSE(static_cast<bool>(parse_a1("ABCD1")));      // too many letters
}

TEST(CellParser_A1, FoldsCaseAndAbsoluteMarkers) {
  for (const char* text : {"$A$1", "a1", "$a1", "A$1"}) {
    const auto cell = parse_a1(text);
    ASSERT_TRUE(static_cast<bool>(cell)) << text;
    EXPECT_EQ(cell.value().first, 0U) << text;
    EXPECT_EQ(cell.value().second, 0U) << text;
  }
}

TEST(CellParser_A1, RejectsRowOutOfRange) {
  // Excel max row is 1,048,576. parse_a1 rejects 1,048,577.
  auto over = parse_a1("A1048577");
  EXPECT_FALSE(static_cast<bool>(over));
  EXPECT_EQ(over.error().code, FormulonErrorCode::kIoSheetCorrupt);
}

// ---------------------------------------------------------------------------
// parse_cell_element coverage
// ---------------------------------------------------------------------------

TEST(CellParser, NumberLiteral) {
  pugi::xml_document doc;
  std::deque<std::string> storage;
  ASSERT_PARSE_OK(parsed, "<c r=\"A1\"><v>42</v></c>", doc, storage);
  EXPECT_EQ(parsed.row, 0U);
  EXPECT_EQ(parsed.col, 0U);
  EXPECT_TRUE(parsed.formula.empty());
  ASSERT_TRUE(parsed.value.is_number());
  EXPECT_EQ(parsed.value.as_number(), 42.0);
  EXPECT_FALSE(parsed.is_sst_index);
}

// A stored number past the double range opens as #NULL!, whichever reader met it.
TEST(CellParser, StoredNonFiniteNumberIsNull) {
  EXPECT_EQ(stored_cell_number(2.5), Value::number(2.5));
  EXPECT_EQ(stored_cell_number(std::numeric_limits<double>::infinity()), Value::error(ErrorCode::Null));
  EXPECT_EQ(stored_cell_number(-std::numeric_limits<double>::infinity()), Value::error(ErrorCode::Null));
  EXPECT_EQ(stored_cell_number(std::numeric_limits<double>::quiet_NaN()), Value::error(ErrorCode::Null));
}

TEST(CellParser, NumberLiteralExplicitTypeN) {
  pugi::xml_document doc;
  std::deque<std::string> storage;
  ASSERT_PARSE_OK(parsed, "<c r=\"B2\" t=\"n\"><v>3.14</v></c>", doc, storage);
  EXPECT_EQ(parsed.row, 1U);
  EXPECT_EQ(parsed.col, 1U);
  ASSERT_TRUE(parsed.value.is_number());
  EXPECT_EQ(parsed.value.as_number(), 3.14);
}

TEST(CellParser, BooleanTrueFalse) {
  pugi::xml_document doc;
  std::deque<std::string> storage;
  ASSERT_PARSE_OK(t_cell, "<c r=\"B3\" t=\"b\"><v>1</v></c>", doc, storage);
  EXPECT_EQ(t_cell.row, 2U);
  EXPECT_EQ(t_cell.col, 1U);
  ASSERT_TRUE(t_cell.value.is_boolean());
  EXPECT_TRUE(t_cell.value.as_boolean());

  pugi::xml_document doc2;
  std::deque<std::string> storage2;
  ASSERT_PARSE_OK(f_cell, "<c r=\"C5\" t=\"b\"><v>0</v></c>", doc2, storage2);
  EXPECT_EQ(f_cell.row, 4U);
  EXPECT_EQ(f_cell.col, 2U);
  ASSERT_TRUE(f_cell.value.is_boolean());
  EXPECT_FALSE(f_cell.value.as_boolean());
}

TEST(CellParser, ErrorDiv0AndName) {
  pugi::xml_document doc;
  std::deque<std::string> storage;
  ASSERT_PARSE_OK(div0, "<c r=\"D7\" t=\"e\"><v>#DIV/0!</v></c>", doc, storage);
  EXPECT_EQ(div0.row, 6U);
  EXPECT_EQ(div0.col, 3U);
  ASSERT_TRUE(div0.value.is_error());
  EXPECT_EQ(div0.value.as_error(), ErrorCode::Div0);

  pugi::xml_document doc2;
  std::deque<std::string> storage2;
  ASSERT_PARSE_OK(name_err, "<c r=\"E9\" t=\"e\"><v>#NAME?</v></c>", doc2, storage2);
  EXPECT_EQ(name_err.row, 8U);
  EXPECT_EQ(name_err.col, 4U);
  ASSERT_TRUE(name_err.value.is_error());
  EXPECT_EQ(name_err.value.as_error(), ErrorCode::Name);
}

TEST(CellParser, InlineStringSimple) {
  pugi::xml_document doc;
  std::deque<std::string> storage;
  ASSERT_PARSE_OK(parsed, "<c r=\"F11\" t=\"inlineStr\"><is><t>hello</t></is></c>", doc, storage);
  EXPECT_EQ(parsed.row, 10U);
  EXPECT_EQ(parsed.col, 5U);
  ASSERT_TRUE(parsed.value.is_text());
  EXPECT_EQ(parsed.value.as_text(), "hello");
  // Verifies the storage actually backs the view (lifetime contract).
  ASSERT_EQ(storage.size(), 1U);
  EXPECT_EQ(storage.front(), "hello");
}

TEST(CellParser, InlineStringRichTextConcatenated) {
  pugi::xml_document doc;
  std::deque<std::string> storage;
  ASSERT_PARSE_OK(parsed, "<c r=\"G13\" t=\"inlineStr\"><is><r><t>foo</t></r><r><t>bar</t></r></is></c>", doc, storage);
  EXPECT_EQ(parsed.row, 12U);
  EXPECT_EQ(parsed.col, 6U);
  ASSERT_TRUE(parsed.value.is_text());
  EXPECT_EQ(parsed.value.as_text(), "foobar");
}

TEST(CellParser, SharedStringSurfacesIndex) {
  pugi::xml_document doc;
  std::deque<std::string> storage;
  ASSERT_PARSE_OK(parsed, "<c r=\"H15\" t=\"s\"><v>3</v></c>", doc, storage);
  EXPECT_EQ(parsed.row, 14U);
  EXPECT_EQ(parsed.col, 7U);
  EXPECT_TRUE(parsed.is_sst_index);
  EXPECT_EQ(parsed.sst_index, 3U);
  ASSERT_TRUE(parsed.value.is_text());
  EXPECT_EQ(parsed.value.as_text(), "");
  // SST cells must not append to text_storage; their backing comes
  // from the shared-strings table at resolve time.
  EXPECT_EQ(storage.size(), 0U);
}

TEST(CellParser, FormulaWithCachedValue) {
  pugi::xml_document doc;
  std::deque<std::string> storage;
  ASSERT_PARSE_OK(parsed, "<c r=\"I1\"><f>SUM(A1:A10)</f><v>55</v></c>", doc, storage);
  EXPECT_EQ(parsed.row, 0U);
  EXPECT_EQ(parsed.col, 8U);
  EXPECT_EQ(parsed.formula, "SUM(A1:A10)");
  ASSERT_TRUE(parsed.value.is_number());
  EXPECT_EQ(parsed.value.as_number(), 55.0);
}

TEST(CellParser, FormulaWithoutCachedValue) {
  pugi::xml_document doc;
  std::deque<std::string> storage;
  ASSERT_PARSE_OK(parsed, "<c r=\"J1\"><f>SUM(A1:A10)</f></c>", doc, storage);
  EXPECT_EQ(parsed.row, 0U);
  EXPECT_EQ(parsed.col, 9U);
  EXPECT_EQ(parsed.formula, "SUM(A1:A10)");
  EXPECT_TRUE(parsed.value.is_blank());
}

TEST(CellParser, FormulaStripsLeadingEquals) {
  // Defensive: most writers omit '=', but the parser strips it if present.
  pugi::xml_document doc;
  std::deque<std::string> storage;
  ASSERT_PARSE_OK(parsed, "<c r=\"A1\"><f>=A2+1</f></c>", doc, storage);
  EXPECT_EQ(parsed.formula, "A2+1");
}

TEST(CellParser, FormulaTextDecodesOoxmlEscapes) {
  pugi::xml_document doc;
  std::deque<std::string> storage;
  ASSERT_PARSE_OK(parsed, "<c r=\"A1\"><f>SUM(&quot;_x005F_x0041_ &amp; &lt;猫&gt;&quot;)</f></c>", doc, storage);
  EXPECT_EQ(parsed.formula, "SUM(\"_x0041_ & <猫>\")");
}

TEST(CellParser, EmptyCellIsBlank) {
  pugi::xml_document doc;
  std::deque<std::string> storage;
  ASSERT_PARSE_OK(parsed, "<c r=\"A1\"></c>", doc, storage);
  EXPECT_EQ(parsed.row, 0U);
  EXPECT_EQ(parsed.col, 0U);
  EXPECT_TRUE(parsed.value.is_blank());
  EXPECT_TRUE(parsed.formula.empty());
}

TEST(CellParser, ExplicitZeroStyleWithoutAnAxisFormatLeavesNothingThroughDomAndSax) {
  const std::string xml = "<worksheet><sheetData><row r=\"1\"><c r=\"A1\" s=\"0\"/></row></sheetData></worksheet>";

  pugi::xml_document doc;
  ASSERT_TRUE(doc.load_string(xml.c_str()));
  Workbook dom_workbook = Workbook::create();
  SheetReadContext dom_ctx;
  std::deque<std::string> dom_storage;
  ASSERT_TRUE(static_cast<bool>(read_sheet_data(doc, 0U, dom_workbook, dom_ctx, dom_storage)));
  dom_workbook.sheet(0).apply_blank_slot_rule();
  EXPECT_FALSE(dom_workbook.sheet(0).has_cell_or_style(0U, 0U));
  std::string dom_xml;
  AppendSheetDataXml(dom_xml, dom_workbook.sheet(0), {}, dom_workbook.excel_profile().host);
  EXPECT_EQ(dom_xml.find("<c r=\"A1\""), std::string::npos);

  Workbook sax_workbook = Workbook::create();
  SheetReadContext sax_ctx;
  std::deque<std::string> sax_storage;
  const ByteSpan bytes{reinterpret_cast<const std::uint8_t*>(xml.data()), xml.size()};
  ASSERT_TRUE(static_cast<bool>(read_sheet_data_sax(bytes, 0U, sax_workbook, sax_ctx, sax_storage)));
  sax_workbook.sheet(0).apply_blank_slot_rule();
  EXPECT_FALSE(sax_workbook.sheet(0).has_cell_or_style(0U, 0U));
  std::string sax_xml;
  AppendSheetDataXml(sax_xml, sax_workbook.sheet(0), {}, sax_workbook.excel_profile().host);
  EXPECT_EQ(sax_xml.find("<c r=\"A1\""), std::string::npos);
}

TEST(CellParser, RejectsMissingRefAttribute) {
  pugi::xml_document doc;
  ASSERT_TRUE(doc.load_string("<c><v>1</v></c>"));
  std::deque<std::string> storage;
  auto result = parse_cell_element(doc.first_child(), storage);
  ASSERT_FALSE(static_cast<bool>(result));
  EXPECT_EQ(result.error().code, FormulonErrorCode::kIoSheetCorrupt);
}

TEST(CellParser, RejectsInvalidRef) {
  // "A0" — row 0 is invalid in Excel.
  pugi::xml_document doc;
  ASSERT_TRUE(doc.load_string("<c r=\"A0\"><v>1</v></c>"));
  std::deque<std::string> storage;
  auto result = parse_cell_element(doc.first_child(), storage);
  ASSERT_FALSE(static_cast<bool>(result));
  EXPECT_EQ(result.error().code, FormulonErrorCode::kIoSheetCorrupt);
}

TEST(CellParser, SharedStringIndexLargeIsExact) {
  // Regression: SST indices >= 2^24 + 1 used to be parsed via `double`
  // and silently rounded onto an even neighbour, surfacing the wrong
  // shared string. Verify the boundary value 16777217 (= 2^24 + 1)
  // round-trips exactly.
  pugi::xml_document doc;
  std::deque<std::string> storage;
  ASSERT_PARSE_OK(parsed, "<c r=\"A1\" t=\"s\"><v>16777217</v></c>", doc, storage);
  EXPECT_TRUE(parsed.is_sst_index);
  EXPECT_EQ(parsed.sst_index, 16777217U);
}

// The cached `<v>` as Mac Excel 16.118 reads it. A value Excel refuses the file over loads blank; `measured`
// false marks a row with no Excel observation, kept at today's value or, where today refused, blank.
struct CachedValueRow {
  const char* t;
  const char* v;  // nullptr: no <v>
  const char* expected;
  bool measured;
};

constexpr CachedValueRow kCachedValueRows[] = {
    {"b", "1", "b:1", true},
    {"b", " 1", "b:1", true},
    {"b", "1 ", "b:1", true},
    {"b", "\t1", "b:1", true},
    {"b", " true", "b:1", true},
    {"b", " 0", "b:0", true},
    {"b", "false", "b:0", true},
    {"b", " false", "b:0", true},
    {"b", "", "blank", true},
    {"b", "TRUE", "blank", true},
    {"b", "2", "blank", true},
    {"b", "yes", "blank", true},
    {"b", nullptr, "blank", false},
    {"n", " 1", "n:1", true},
    {"n", "1 ", "n:1", true},
    {"n", "\t1", "n:1", true},
    {"n", "1\n", "n:1", true},
    {"n", "", "blank", true},
    {"n", ".5", "n:0.5", true},
    {"n", "5.", "n:5", true},
    {"n", "1E5", "n:100000", true},
    {"n", "1e+5", "n:100000", true},
    {"n", "1e400", "e:#NULL!", true},
    {"n", "-1e400", "e:#NULL!", true},
    {"n", "1.7976931348623159e308", "e:#NULL!", true},
    {"n", "1e-400", "n:0", true},
    {"n", "4.9e-324", "n:0", true},
    {"n", "+1", "blank", true},
    {"n", "abc", "blank", true},
    {"n", "1,5", "blank", true},
    {"n", "INF", "blank", true},
    {"n", "NaN", "blank", true},
    {"n", "0x10", "blank", true},
    {"n", "1d5", "blank", true},
    {"n", "\xd9\xa1", "blank", true},
    {"n", nullptr, "blank", false},
    {"x", "1", "n:1", true},
    {"totally-bogus", "x", "blank", false},
    {"e", "#name?", "e:#NAME?", true},
    {"e", "#DIV/0!", "e:#DIV/0!", true},
    {"e", nullptr, "blank", true},
    {"e", "#FOO!", "blank", true},
    {"s", "3", "sst:3", true},
    {"s", nullptr, "blank", true},
    {"s", "-1", "blank", true},
    {"s", "abc", "blank", true},
    {"s", "4294967296", "blank", false},
    {"str", nullptr, "blank", true},
};

std::string ShowParsed(const ParsedCell& cell) {
  if (cell.is_sst_index) {
    return "sst:" + std::to_string(cell.sst_index);
  }
  const Value& v = cell.value;
  if (v.is_boolean()) {
    return v.as_boolean() ? "b:1" : "b:0";
  }
  if (v.is_number()) {
    std::ostringstream out;
    out.precision(17);
    out << "n:" << v.as_number();
    return out.str();
  }
  if (v.is_error()) {
    return "e:" + std::string(display_name(v.as_error()));
  }
  return v.is_blank() ? "blank" : "other";
}

TEST(CellParser, CachedValuesReadAsExcelDoes) {
  for (const CachedValueRow& row : kCachedValueRows) {
    std::string xml = std::string("<c r=\"A1\" s=\"2\" t=\"") + row.t + "\"><f>B1</f>";
    if (row.v != nullptr) {
      xml.append("<v>").append(row.v).append("</v>");
    }
    xml.append("</c>");
    pugi::xml_document doc;
    ASSERT_TRUE(doc.load_string(xml.c_str())) << xml;
    std::deque<std::string> storage;
    const auto parsed = parse_cell_element(doc.first_child(), storage);
    ASSERT_TRUE(parsed.has_value()) << xml;
    EXPECT_EQ(ShowParsed(parsed.value()), row.expected) << xml << (row.measured ? "" : " (unmeasured)");
    // A refused value keeps the cell's formula and style.
    EXPECT_EQ(parsed.value().formula, "B1") << xml;
    EXPECT_EQ(parsed.value().xf_index, 2U) << xml;
  }
}

TEST(CellParser, InlineStringWithoutPayloadIsBlank) {
  pugi::xml_document doc;
  std::deque<std::string> storage;
  ASSERT_PARSE_OK(parsed, "<c r=\"A1\" t=\"inlineStr\"/>", doc, storage);
  EXPECT_TRUE(parsed.value.is_blank());
}

TEST(CellParser, LegacyStrTypeIsTextFromValue) {
  // t="str" is the legacy formula-result-as-string shape. The cached
  // text lives in <v> rather than <is>.
  pugi::xml_document doc;
  std::deque<std::string> storage;
  ASSERT_PARSE_OK(parsed, "<c r=\"A1\" t=\"str\"><f>UPPER(\"hi\")</f><v>HI</v></c>", doc, storage);
  EXPECT_EQ(parsed.formula, "UPPER(\"hi\")");
  ASSERT_TRUE(parsed.value.is_text());
  EXPECT_EQ(parsed.value.as_text(), "HI");
}

TEST(CellParser, LegacyStrValueDecodesOoxmlEscapes) {
  pugi::xml_document doc;
  std::deque<std::string> storage;
  ASSERT_PARSE_OK(parsed,
                  "<c r=\"A1\" t=\"str\"><f>UPPER(\"x\")</f>"
                  "<v>literal _x005F_x0041_ &amp; &lt;猫&gt; _x000D_control _x0001_ 🙂</v></c>",
                  doc, storage);
  ASSERT_TRUE(parsed.value.is_text());
  EXPECT_EQ(parsed.value.as_text(), "literal _x0041_ & <猫> \rcontrol \x01 🙂");
}

// ---------------------------------------------------------------------------
// t="d" (ISO 8601 date, strict OOXML) -> Excel serial number
// ---------------------------------------------------------------------------

TEST(CellParser, IsoDateTypeBecomesSerialNumber) {
  // A strict OOXML date cell must surface as a number serial so date
  // arithmetic (A1+1, YEAR(A1)) matches Excel rather than a text body.
  pugi::xml_document doc;
  std::deque<std::string> storage;
  ASSERT_PARSE_OK(parsed, "<c r=\"A1\" t=\"d\"><v>1976-11-22</v></c>", doc, storage);
  ASSERT_TRUE(parsed.value.is_number());
  EXPECT_EQ(parsed.value.as_number(), 28086.0);
  EXPECT_TRUE(parsed.is_iso_date);
}

TEST(CellParser, IsoDateTimeTypeIncludesTimeFraction) {
  pugi::xml_document doc;
  std::deque<std::string> storage;
  ASSERT_PARSE_OK(parsed, "<c r=\"A1\" t=\"d\"><v>2024-03-15T12:30:00</v></c>", doc, storage);
  ASSERT_TRUE(parsed.value.is_number());
  EXPECT_NEAR(parsed.value.as_number(), 45366.520833, 1e-6);
}

TEST(CellParser, IsoDateTimeWithZuluOffsetParses) {
  // A trailing Z (or numeric offset) is accepted and ignored: Excel
  // stores a wall-clock serial.
  pugi::xml_document doc;
  std::deque<std::string> storage;
  ASSERT_PARSE_OK(parsed, "<c r=\"A1\" t=\"d\"><v>2024-03-15T12:30:00Z</v></c>", doc, storage);
  ASSERT_TRUE(parsed.value.is_number());
  EXPECT_NEAR(parsed.value.as_number(), 45366.520833, 1e-6);
}

TEST(CellParser, IsoDateExcelRefusesLoadsBlank) {
  // Excel refuses the file over a body it cannot read as a date; the cell loads blank.
  for (const char* body : {"not-a-date", "2023-02-30", "10000-01-01", ""}) {
    pugi::xml_document doc;
    std::deque<std::string> storage;
    const std::string xml = std::string("<c r=\"A1\" t=\"d\"><v>") + body + "</v></c>";
    ASSERT_PARSE_OK(parsed, xml.c_str(), doc, storage);
    EXPECT_TRUE(parsed.value.is_blank()) << body;
    EXPECT_FALSE(parsed.is_iso_date) << body;
  }
}

TEST(CellParser, IsoDateReadsTheCellForm) {
  pugi::xml_document doc;
  std::deque<std::string> storage;
  ASSERT_PARSE_OK(parsed, "<c r=\"A1\" t=\"d\"><v>1900-02-29</v></c>", doc, storage);
  ASSERT_TRUE(parsed.value.is_number());
  EXPECT_EQ(parsed.value.as_number(), 60.0);
  EXPECT_TRUE(parsed.is_iso_date);
}

TEST(CellParser, NumericSerialIsNotAnIsoDate) {
  pugi::xml_document doc;
  std::deque<std::string> storage;
  ASSERT_PARSE_OK(parsed, "<c r=\"A1\"><v>1462</v></c>", doc, storage);
  ASSERT_TRUE(parsed.value.is_number());
  EXPECT_EQ(parsed.value.as_number(), 1462.0);
  EXPECT_FALSE(parsed.is_iso_date);
}

// Evaluates `src` against the default registry under the Mac profile.
Value EvalSource(std::string_view src) {
  static thread_local Arena parse_arena;
  static thread_local Arena eval_arena;
  parse_arena.reset();
  eval_arena.reset();
  parser::Parser p(src, parse_arena);
  parser::AstNode* root = p.parse();
  EXPECT_NE(root, nullptr) << "parse failed for: " << src;
  if (root == nullptr) {
    return Value::error(ErrorCode::Name);
  }
  return eval::evaluate(*root, eval_arena, eval::default_registry(), eval::test::mac_context());
}

TEST(CellParser, IsoDateSerialFeedsDateArithmetic) {
  // End-to-end: a `t="d"` cell parsed to a serial must behave like a date
  // in the evaluator (YEAR / arithmetic), not like an opaque text body.
  pugi::xml_document doc;
  std::deque<std::string> storage;
  ASSERT_PARSE_OK(parsed, "<c r=\"A1\" t=\"d\"><v>1976-11-22</v></c>", doc, storage);
  ASSERT_TRUE(parsed.value.is_number());
  const double serial = parsed.value.as_number();
  EXPECT_EQ(serial, 28086.0);

  const Value year = EvalSource("=YEAR(" + std::to_string(static_cast<long long>(serial)) + ")");
  ASSERT_TRUE(year.is_number());
  EXPECT_EQ(year.as_number(), 1976.0);

  const Value next_day = EvalSource("=DAY(" + std::to_string(static_cast<long long>(serial)) + "+1)");
  ASSERT_TRUE(next_day.is_number());
  EXPECT_EQ(next_day.as_number(), 23.0);
}

// ---------------------------------------------------------------------------
// parse_sqref_token / parse_sqref_text: the sqref grammar every reader shares.

TEST(ParseSqrefToken, EveryShapeReadsToItsRectangle) {
  struct Case {
    const char* token;
    MergeRange expected;
  };
  const Case cases[] = {
      {"B2", {1U, 1U, 1U, 1U}},
      {"b2:c3", {1U, 1U, 2U, 2U}},
      {"$C$3:B2", {1U, 1U, 2U, 2U}},
      {"B:B", {0U, 1U, Sheet::kMaxRows - 1U, 1U}},
      {"$D:$c", {0U, 2U, Sheet::kMaxRows - 1U, 3U}},
      {"$3:2", {1U, 0U, 2U, Sheet::kMaxCols - 1U}},
      {"A:XFD", {0U, 0U, Sheet::kMaxRows - 1U, Sheet::kMaxCols - 1U}},
      {"XFD:A", {0U, 0U, Sheet::kMaxRows - 1U, Sheet::kMaxCols - 1U}},
      {"1048576:1048576", {Sheet::kMaxRows - 1U, 0U, Sheet::kMaxRows - 1U, Sheet::kMaxCols - 1U}},
  };
  for (const Case& c : cases) {
    MergeRange got;
    ASSERT_TRUE(parse_sqref_token(c.token, &got)) << c.token;
    EXPECT_EQ(got, c.expected) << c.token;
  }
}

TEST(ParseSqrefToken, MalformedOrOffGridTokensFail) {
  for (const char* token : {"", "A", "1", "A:3", "3:A", "XFE:XFE", "0:2", "1048577:1048577", "A0", "B2:", ":B2",
                            "B2:C3:D4", "!!", "$$A1", "B:B:B", "A$1:B"}) {
    MergeRange got;
    EXPECT_FALSE(parse_sqref_token(token, &got)) << token;
  }
}

TEST(ParseSqrefText, SplitsOnXmlSpaceAndFailsOnAnyBadToken) {
  std::vector<MergeRange> ranges;
  ASSERT_TRUE(parse_sqref_text(" B:B\t2:3\nA1 ", ranges));
  ASSERT_EQ(ranges.size(), 3U);
  EXPECT_EQ(ranges[2], (MergeRange{0U, 0U, 0U, 0U}));
  std::vector<MergeRange> bad;
  EXPECT_FALSE(parse_sqref_text("A1 nope", bad));
  std::vector<MergeRange> none;
  EXPECT_FALSE(parse_sqref_text("  ", none));
}

TEST(ParseSelectionSqrefText, SkipsInvertedAndBadTokens) {
  std::vector<MergeRange> ranges;
  parse_selection_sqref_text("C3:B2 B2 D:C 2:2 nope", ranges);
  ASSERT_EQ(ranges.size(), 2U);
  EXPECT_EQ(ranges[0], (MergeRange{1U, 1U, 1U, 1U}));
  EXPECT_EQ(ranges[1], (MergeRange{1U, 0U, 1U, Sheet::kMaxCols - 1U}));
}

}  // namespace
}  // namespace io
}  // namespace formulon
