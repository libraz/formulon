//
// DOM / SAX parity over attribute lexing and document node shape.
//
// `read_ooxml` chooses between `read_sheet_data` (pugixml DOM) and
// `read_sheet_data_sax` (streaming) by sheet size alone, so the two must
// turn any byte sequence — including values no producer should have
// written — into the same workbook and the same success / failure. The
// corpus parity gate covers well-formed input; the fixtures here pin the
// attribute values whose lexing used to differ between the paths, plus the
// document shapes -- quoted attribute delimiters, CDATA / comments /
// processing instructions in a text body, stray character data, the root
// element's name -- where the two used to disagree on the node tree. So a
// sheet crossing `kSaxThresholdBytes` cannot change what it means.
//
// Each test asserts the concrete decoded result as well as the equality,
// so the chosen disposition per attribute (`si=` hard error, `s=`
// degrades to 0, `<row r=>` drops the override) is pinned rather than
// merely shared.

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <deque>
#include <optional>
#include <string>
#include <string_view>
#include <vector>

#include "cell.h"
#include "gtest/gtest.h"
#include "io/ooxml_reader.h"
#include "io/ooxml_writer.h"
#include "io/ooxml_writer_cell.h"
#include "io/sheet_layout_reader.h"
#include "io/sheet_reader.h"
#include "io/xml_escape.h"
#include "io/xml_utils.h"
#include "pugixml.hpp"
#include "sheet.h"
#include "support/roundtrip_symmetry.h"
#include "utils/error.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace io {
namespace {

/// Everything a sheet read observably produces, flattened so the two
/// paths can be compared without keeping either workbook alive (text
/// payloads are copied out of the reader's storage).
struct CellSnapshot {
  std::uint32_t row = 0;
  std::uint32_t col = 0;
  std::string formula;
  ValueKind kind = ValueKind::Blank;
  double number = 0.0;
  std::string text;
  ErrorCode error{};
  std::uint32_t xf_index = 0;
  std::vector<PhoneticRun> phonetic_runs;
  PhoneticProperties phonetic_props;
};

struct LoadResult {
  bool ok = false;
  FormulonErrorCode code = FormulonErrorCode::kInternalError;
  std::vector<CellSnapshot> cells;
  std::vector<RowLayout> rows;
  std::string serialized;
};

void SnapshotSheet(const Sheet& sheet, LoadResult* out) {
  for (const auto& [row, cells] : sheet.rows()) {
    for (const auto& [col, cell] : cells) {
      if (cell.formula_text.empty() && cell.cached_value.is_blank() && cell.xf_index == 0U) {
        continue;
      }
      CellSnapshot snap;
      snap.row = row;
      snap.col = col;
      snap.formula = cell.formula_text;
      snap.kind = cell.cached_value.kind();
      if (snap.kind == ValueKind::Number) {
        snap.number = cell.cached_value.as_number();
      } else if (snap.kind == ValueKind::Text) {
        snap.text = std::string(cell.cached_value.as_text());
      } else if (snap.kind == ValueKind::Error) {
        snap.error = cell.cached_value.as_error();
      }
      snap.xf_index = cell.xf_index;
      snap.phonetic_runs = cell.phonetic_runs();
      snap.phonetic_props = cell.phonetic_props;
      out->cells.push_back(std::move(snap));
    }
  }
  out->rows = sheet.layout().row_overrides;
}

/// Reads `sheet_xml` through the DOM path. Row overrides live in
/// `read_sheet_view_and_layout` on this path, which the OOXML reader
/// calls over the same document, so both are run here.
/// A one-sheet workbook with no style table.
///
/// These fixtures feed a bare `<sheetData>` fragment to the sheet readers
/// with no `xl/styles.xml` alongside it, which is the case `ApplyParsedCell`
/// exempts from its dangling-`s=` clamp. Both factories seed the
/// Excel-canonical minimum style table, so the host has to be emptied the
/// way the OOXML reader empties it; leaving the seed in place would clamp
/// `s="5"` to 0 and pin the wrong disposition here.
Workbook MakeStylelessHost(bool date1904 = false) {
  Workbook wb = Workbook::create_empty();
  wb.set_styles(StylesTable{});
  wb.set_date1904(date1904);
  wb.add_sheet("Sheet1");
  return wb;
}

std::string SerializeSheet(const Sheet& sheet) {
  std::string out = "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">";
  EXPECT_TRUE(static_cast<bool>(AppendSheetDataXml(out, sheet, {}, default_excel_profile().host)));
  out.append("</worksheet>");
  return out;
}

LoadResult LoadDom(std::string_view sheet_xml, bool date1904 = false) {
  LoadResult result;
  pugi::xml_document doc;
  // `load_xml_buffer` is the loader every part reader goes through, and it
  // adds `parse_ws_pcdata_single` to the defaults. Parsing these fixtures
  // any other way would compare the streaming path against a parser
  // configuration that never runs.
  const std::vector<std::uint8_t> bytes(sheet_xml.begin(), sheet_xml.end());
  if (!load_xml_buffer(doc, bytes, "sheet_reader_parity", "sheet.xml")) {
    result.code = FormulonErrorCode::kIoXmlParse;
    return result;
  }
  Workbook wb = MakeStylelessHost(date1904);
  SheetReadContext ctx;
  std::deque<std::string>& text_storage = wb.mutable_text_storage();
  auto rs = read_sheet_data(doc, 0U, wb, ctx, text_storage);
  if (!rs) {
    result.code = rs.error().code;
    return result;
  }
  auto vl = read_sheet_view_and_layout(doc, 0U, wb, nullptr);
  if (!vl) {
    result.code = vl.error().code;
    return result;
  }
  result.ok = true;
  SnapshotSheet(wb.sheet(0), &result);
  result.serialized = SerializeSheet(wb.sheet(0));
  return result;
}

/// Reads `sheet_xml` through the streaming path, which reports cells and
/// row overrides from the one scan.
LoadResult LoadSax(std::string_view sheet_xml, bool date1904 = false) {
  LoadResult result;
  Workbook wb = MakeStylelessHost(date1904);
  SheetReadContext ctx;
  std::deque<std::string>& text_storage = wb.mutable_text_storage();
  const ByteSpan span{reinterpret_cast<const std::uint8_t*>(sheet_xml.data()), sheet_xml.size()};
  auto rs = read_sheet_data_sax(span, 0U, wb, ctx, text_storage);
  if (!rs) {
    result.code = rs.error().code;
    return result;
  }
  result.ok = true;
  SnapshotSheet(wb.sheet(0), &result);
  result.serialized = SerializeSheet(wb.sheet(0));
  return result;
}

::testing::AssertionResult SameOutcome(const LoadResult& dom, const LoadResult& sax) {
  if (dom.ok != sax.ok) {
    return ::testing::AssertionFailure() << "dom ok=" << dom.ok << " but sax ok=" << sax.ok;
  }
  if (!dom.ok) {
    return ::testing::AssertionSuccess();
  }
  if (dom.cells.size() != sax.cells.size()) {
    return ::testing::AssertionFailure() << "cell count differs: " << dom.cells.size() << " vs " << sax.cells.size();
  }
  for (std::size_t i = 0; i < dom.cells.size(); ++i) {
    const CellSnapshot& a = dom.cells[i];
    const CellSnapshot& b = sax.cells[i];
    if (a.row != b.row || a.col != b.col) {
      return ::testing::AssertionFailure() << "cell " << i << " address differs";
    }
    if (a.formula != b.formula) {
      return ::testing::AssertionFailure()
             << "cell " << i << " formula differs: '" << a.formula << "' vs '" << b.formula << "'";
    }
    if (a.kind != b.kind || a.number != b.number || a.text != b.text || a.error != b.error) {
      return ::testing::AssertionFailure() << "cell " << i << " value differs";
    }
    if (a.xf_index != b.xf_index) {
      return ::testing::AssertionFailure()
             << "cell " << i << " xf index differs: " << a.xf_index << " vs " << b.xf_index;
    }
    if (a.phonetic_runs.size() != b.phonetic_runs.size()) {
      return ::testing::AssertionFailure() << "cell " << i << " phonetic run count differs: " << a.phonetic_runs.size()
                                           << " vs " << b.phonetic_runs.size();
    }
    for (std::size_t run = 0; run < a.phonetic_runs.size(); ++run) {
      const PhoneticRun& expected = a.phonetic_runs[run];
      const PhoneticRun& actual = b.phonetic_runs[run];
      if (expected.sb != actual.sb || expected.eb != actual.eb || expected.text != actual.text) {
        return ::testing::AssertionFailure() << "cell " << i << " phonetic run " << run << " differs";
      }
    }
    if (a.phonetic_props.font_id != b.phonetic_props.font_id || a.phonetic_props.type != b.phonetic_props.type ||
        a.phonetic_props.alignment != b.phonetic_props.alignment) {
      return ::testing::AssertionFailure() << "cell " << i << " phonetic properties differ";
    }
  }
  if (dom.rows.size() != sax.rows.size()) {
    return ::testing::AssertionFailure() << "row override count differs: " << dom.rows.size() << " vs "
                                         << sax.rows.size();
  }
  for (std::size_t i = 0; i < dom.rows.size(); ++i) {
    const RowLayout& a = dom.rows[i];
    const RowLayout& b = sax.rows[i];
    if (a.row != b.row || a.height != b.height || a.hidden != b.hidden || a.outline_level != b.outline_level ||
        a.has_height != b.has_height || a.custom_height != b.custom_height) {
      return ::testing::AssertionFailure() << "row override " << i << " differs (row " << a.row << " vs " << b.row
                                           << ", hidden " << a.hidden << " vs " << b.hidden << ")";
    }
  }
  return ::testing::AssertionSuccess();
}

std::string WrapSheet(std::string_view body) {
  return std::string("<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetData>")
      .append(body)
      .append("</sheetData></worksheet>");
}

void ExpectInlineStringParity(std::string_view inline_body, std::string_view expected_text,
                              const std::vector<PhoneticRun>& expected_runs = {},
                              PhoneticProperties expected_props = {}) {
  const std::string xml = WrapSheet(
      std::string("<row r=\"1\"><c r=\"A1\" t=\"inlineStr\"><is>").append(inline_body).append("</is></c></row>"));
  const LoadResult dom = LoadDom(xml);
  const LoadResult sax = LoadSax(xml);
  ASSERT_TRUE(dom.ok);
  ASSERT_TRUE(sax.ok);
  EXPECT_TRUE(SameOutcome(dom, sax));
  EXPECT_EQ(dom.serialized, sax.serialized);
  ASSERT_EQ(dom.cells.size(), 1U);
  ASSERT_EQ(sax.cells.size(), 1U);
  EXPECT_EQ(dom.cells[0].kind, ValueKind::Text);
  EXPECT_EQ(dom.cells[0].text, expected_text);
  ASSERT_EQ(dom.cells[0].phonetic_runs.size(), expected_runs.size());
  for (std::size_t i = 0; i < expected_runs.size(); ++i) {
    EXPECT_EQ(dom.cells[0].phonetic_runs[i].sb, expected_runs[i].sb);
    EXPECT_EQ(dom.cells[0].phonetic_runs[i].eb, expected_runs[i].eb);
    EXPECT_EQ(dom.cells[0].phonetic_runs[i].text, expected_runs[i].text);
  }
  EXPECT_EQ(dom.cells[0].phonetic_props.font_id, expected_props.font_id);
  EXPECT_EQ(dom.cells[0].phonetic_props.type, expected_props.type);
  EXPECT_EQ(dom.cells[0].phonetic_props.alignment, expected_props.alignment);
}

std::string MakeInlinePhoneticNumericBody(std::string_view attribute, std::string_view value) {
  const std::string_view sb = attribute == "sb" ? value : "7";
  const std::string_view eb = attribute == "eb" ? value : "8";
  const std::string_view font_id = attribute == "fontId" ? value : "9";
  std::string body = "<t>surface</t><rPh sb=\"";
  body.append(sb);
  body.append("\" eb=\"");
  body.append(eb);
  body.append("\"><t>kana</t></rPh><phoneticPr fontId=\"");
  body.append(font_id);
  body.append("\" type=\"Hiragana\" alignment=\"center\"/>");
  return body;
}

void ExpectInlinePhoneticNumericValues(const LoadResult& result, std::uint32_t expected_sb, std::uint32_t expected_eb,
                                       std::uint16_t expected_font_id) {
  ASSERT_TRUE(result.ok);
  ASSERT_EQ(result.cells.size(), 1U);
  EXPECT_EQ(result.cells[0].text, "surface");
  ASSERT_EQ(result.cells[0].phonetic_runs.size(), 1U);
  EXPECT_EQ(result.cells[0].phonetic_runs[0].sb, expected_sb);
  EXPECT_EQ(result.cells[0].phonetic_runs[0].eb, expected_eb);
  EXPECT_EQ(result.cells[0].phonetic_runs[0].text, "kana");
  EXPECT_EQ(result.cells[0].phonetic_props.font_id, expected_font_id);
  EXPECT_EQ(result.cells[0].phonetic_props.type, 2U);
  EXPECT_EQ(result.cells[0].phonetic_props.alignment, 2U);
}

void ExpectInlinePhoneticNumericParity(std::string_view attribute, std::string_view lexical_value,
                                       std::uint32_t expected_value) {
  std::uint32_t expected_sb = 7U;
  std::uint32_t expected_eb = 8U;
  std::uint32_t expected_font_id = 9U;
  if (attribute == "sb") {
    expected_sb = expected_value;
  } else if (attribute == "eb") {
    expected_eb = expected_value;
  } else {
    expected_font_id = expected_value > 0xFFFFU ? 0U : expected_value;
  }

  const std::string xml = WrapSheet(std::string("<row r=\"1\"><c r=\"A1\" t=\"inlineStr\"><is>")
                                        .append(MakeInlinePhoneticNumericBody(attribute, lexical_value))
                                        .append("</is></c></row>"));
  const LoadResult dom = LoadDom(xml);
  const LoadResult sax = LoadSax(xml);
  ExpectInlinePhoneticNumericValues(dom, expected_sb, expected_eb, static_cast<std::uint16_t>(expected_font_id));
  ExpectInlinePhoneticNumericValues(sax, expected_sb, expected_eb, static_cast<std::uint16_t>(expected_font_id));
  EXPECT_TRUE(SameOutcome(dom, sax));
  EXPECT_EQ(dom.serialized, sax.serialized);

  // The serializer writes normalized decimal indices. Reading that output
  // again must preserve both the non-empty phonetic text and its attributes.
  const LoadResult dom_roundtrip = LoadDom(dom.serialized);
  const LoadResult sax_roundtrip = LoadSax(sax.serialized);
  ExpectInlinePhoneticNumericValues(dom_roundtrip, expected_sb, expected_eb,
                                    static_cast<std::uint16_t>(expected_font_id));
  ExpectInlinePhoneticNumericValues(sax_roundtrip, expected_sb, expected_eb,
                                    static_cast<std::uint16_t>(expected_font_id));
  EXPECT_TRUE(SameOutcome(dom_roundtrip, sax_roundtrip));
  EXPECT_EQ(dom_roundtrip.serialized, sax_roundtrip.serialized);
}

TEST(SheetReaderLexingParity, WellFormedStyleAndRowOverrideAgree) {
  const std::string xml = WrapSheet("<row r=\"5\" ht=\"20\"><c r=\"A5\" s=\"5\"><v>1</v></c></row>");
  const LoadResult dom = LoadDom(xml);
  const LoadResult sax = LoadSax(xml);
  ASSERT_TRUE(dom.ok);
  EXPECT_TRUE(SameOutcome(dom, sax));
  ASSERT_EQ(dom.cells.size(), 1U);
  EXPECT_EQ(dom.cells[0].xf_index, 5U);
  ASSERT_EQ(dom.rows.size(), 1U);
  EXPECT_EQ(dom.rows[0].row, 4U);
  EXPECT_EQ(dom.rows[0].height, 20.0);
}

TEST(SheetReaderDateSystem, IsoDatesMatchBetweenDomAndSaxAndRebase1904Values) {
  const std::string xml = WrapSheet(
      "<row r=\"1\">"
      "<c r=\"A1\" t=\"d\"><v>1904-01-01</v></c>"
      "<c r=\"B1\" t=\"d\"><f>A1+1</f><v>1904-01-02</v></c>"
      "<c r=\"C1\"><v>1462</v></c>"
      "</row>");
  const LoadResult dom = LoadDom(xml, /*date1904=*/true);
  const LoadResult sax = LoadSax(xml, /*date1904=*/true);
  ASSERT_TRUE(dom.ok);
  ASSERT_TRUE(sax.ok);
  EXPECT_TRUE(SameOutcome(dom, sax));
  ASSERT_EQ(dom.cells.size(), 3U);

  EXPECT_EQ(dom.cells[0].kind, ValueKind::Number);
  EXPECT_EQ(dom.cells[0].number, 0.0);
  EXPECT_EQ(dom.cells[1].formula, "=A1+1");
  EXPECT_EQ(dom.cells[1].kind, ValueKind::Number);
  EXPECT_EQ(dom.cells[1].number, 1.0);
  EXPECT_EQ(dom.cells[2].kind, ValueKind::Number);
  EXPECT_EQ(dom.cells[2].number, 1462.0);
}

TEST(SheetReaderDateSystem, IsoDatesBeforeThe1904EpochReadAsValueErrors) {
  // Excel 16.118 reads a date that parses but precedes the workbook's epoch as #VALUE!.
  const std::string xml = WrapSheet(
      "<row r=\"1\">"
      "<c r=\"A1\" t=\"d\"><v>1903-12-31</v></c>"
      "<c r=\"B1\" t=\"d\"><v>1900-02-29</v></c>"
      "<c r=\"C1\" t=\"d\"><v>1900-01-01T12:00:00</v></c>"
      "<c r=\"D1\" t=\"d\"><v>1904-01-02</v></c>"
      "</row>");
  const LoadResult dom = LoadDom(xml, /*date1904=*/true);
  const LoadResult sax = LoadSax(xml, /*date1904=*/true);
  ASSERT_TRUE(dom.ok);
  EXPECT_TRUE(SameOutcome(dom, sax));
  ASSERT_EQ(dom.cells.size(), 4U);
  for (std::size_t i = 0; i < 3U; ++i) {
    EXPECT_EQ(dom.cells[i].kind, ValueKind::Error) << i;
    EXPECT_EQ(dom.cells[i].error, ErrorCode::Value) << i;
  }
  EXPECT_EQ(dom.cells[3].kind, ValueKind::Number);
  EXPECT_EQ(dom.cells[3].number, 1.0);
}

TEST(SheetReaderDateSystem, IsoDatesBeforeThe1900EpochReadAsValueErrors) {
  // Excel 16.118 reads every parsed date before 1900-01-01 in a 1900-system book as #VALUE!.
  const std::string xml = WrapSheet(
      "<row r=\"1\">"
      "<c r=\"A1\" t=\"d\"><v>1899-12-31</v></c>"
      "<c r=\"B1\" t=\"d\"><v>1899-12-30</v></c>"
      "<c r=\"C1\" t=\"d\"><v>0001-01-01</v></c>"
      "<c r=\"D1\" t=\"d\"><v>1899-12-31T12:00:00</v></c>"
      "<c r=\"E1\" t=\"d\"><v>1900-01-01</v></c>"
      "</row>");
  const LoadResult dom = LoadDom(xml);
  const LoadResult sax = LoadSax(xml);
  ASSERT_TRUE(dom.ok);
  EXPECT_TRUE(SameOutcome(dom, sax));
  ASSERT_EQ(dom.cells.size(), 5U);
  for (std::size_t i = 0; i < 4U; ++i) {
    EXPECT_EQ(dom.cells[i].kind, ValueKind::Error) << i;
    EXPECT_EQ(dom.cells[i].error, ErrorCode::Value) << i;
  }
  EXPECT_EQ(dom.cells[4].kind, ValueKind::Number);
  EXPECT_EQ(dom.cells[4].number, 1.0);
}

TEST(SheetReaderLexingParity, EntityDecodedFormulaAndRowAttributesAgree) {
  const std::string xml = WrapSheet(
      "<row r=\"&#53;\" ht=\"&#50;&#48;\" hidden=\"&#116;&#114;&#117;&#101;\" "
      "customHeight=\"&#116;&#114;&#117;&#101;\" outlineLevel=\"&#50;\">"
      "<c r=\"A5\" s=\"&#53;\"><f t=\"shar&#101;d\" si=\"&#49;\" ref=\"A5&#58;A6\">&#61;A4+1</f></c>"
      "</row>"
      "<row r=\"6\"><c r=\"A6\"><f t=\"shar&#101;d\" si=\"&#49;\"/></c></row>");
  const LoadResult dom = LoadDom(xml);
  const LoadResult sax = LoadSax(xml);
  ASSERT_TRUE(dom.ok);
  ASSERT_TRUE(sax.ok);
  EXPECT_TRUE(SameOutcome(dom, sax));
  ASSERT_EQ(dom.cells.size(), 2U);
  const auto master = std::find_if(dom.cells.begin(), dom.cells.end(),
                                   [](const CellSnapshot& cell) { return cell.row == 4U && cell.col == 0U; });
  const auto follower = std::find_if(dom.cells.begin(), dom.cells.end(),
                                     [](const CellSnapshot& cell) { return cell.row == 5U && cell.col == 0U; });
  ASSERT_NE(master, dom.cells.end());
  ASSERT_NE(follower, dom.cells.end());
  EXPECT_EQ(master->formula, "=A4+1");
  EXPECT_EQ(follower->formula, "=A5+1");
  ASSERT_EQ(master->xf_index, 5U);
  ASSERT_EQ(dom.rows.size(), 1U);
  EXPECT_EQ(dom.rows[0].row, 4U);
  EXPECT_EQ(dom.rows[0].height, 20.0);
  EXPECT_TRUE(dom.rows[0].hidden);
  EXPECT_EQ(dom.rows[0].outline_level, 2U);
}

TEST(SheetReaderLexingParity, OoxmlTextEscapesSurviveDomAndSaxTwoCycles) {
  const std::string formula = "=N(\"literal _x0041_ & <猫> 🙂\")";
  const std::string cached_text = "literal _x0041_ & <猫> \rcontrol \x01 🙂";
  std::string encoded_formula;
  std::string encoded_cached_text;
  AppendXmlEscaped(encoded_formula, std::string_view(formula).substr(1U));
  AppendXmlEscaped(encoded_cached_text, cached_text);
  std::string xml = WrapSheet(std::string("<row r=\"1\"><c r=\"A1\" t=\"str\"><f>")
                                  .append(encoded_formula)
                                  .append("</f><v>")
                                  .append(encoded_cached_text)
                                  .append("</v></c></row>"));

  for (int cycle = 0; cycle < 2; ++cycle) {
    const LoadResult dom = LoadDom(xml);
    const LoadResult sax = LoadSax(xml);
    ASSERT_TRUE(dom.ok);
    ASSERT_TRUE(sax.ok);
    EXPECT_TRUE(SameOutcome(dom, sax));
    EXPECT_EQ(dom.serialized, sax.serialized);
    ASSERT_EQ(dom.cells.size(), 1U);
    EXPECT_EQ(dom.cells[0].formula, formula);
    ASSERT_EQ(dom.cells[0].kind, ValueKind::Text);
    EXPECT_EQ(dom.cells[0].text, cached_text);
    xml = dom.serialized;
  }
}

TEST(SheetReaderLexingParity, EntityDecodedMalformedValuesKeepDispositions) {
  const std::string xml = WrapSheet("<row r=\"&#53;x\" ht=\"20\"><c r=\"A5\" s=\"&#53;x\"><v>1</v></c></row>");
  const LoadResult dom = LoadDom(xml);
  const LoadResult sax = LoadSax(xml);
  ASSERT_TRUE(dom.ok);
  EXPECT_TRUE(SameOutcome(dom, sax));
  ASSERT_EQ(dom.cells.size(), 1U);
  EXPECT_EQ(dom.cells[0].xf_index, 0U);
  EXPECT_TRUE(dom.rows.empty());
}

TEST(SheetReaderLexingParity, EntityDecodedOutlinePrefixAgrees) {
  const std::string xml = WrapSheet("<row r=\"1\" outlineLevel=\"&#53;x\"><c r=\"A1\"><v>1</v></c></row>");
  const LoadResult dom = LoadDom(xml);
  const LoadResult sax = LoadSax(xml);
  ASSERT_TRUE(dom.ok);
  ASSERT_TRUE(sax.ok);
  EXPECT_TRUE(SameOutcome(dom, sax));
  ASSERT_EQ(dom.rows.size(), 1U);
  EXPECT_EQ(dom.rows[0].row, 0U);
  EXPECT_EQ(dom.rows[0].outline_level, 5U);
}

TEST(SheetReaderLexingParity, LiteralAttributeWhitespaceAgrees) {
  const std::string xml =
      WrapSheet("<row r=\"5\" ht=\"20\t\" hidden=\"true\r\n\"><c r=\"A5\" s=\"5\r\n\"><v>1</v></c></row>");
  const LoadResult dom = LoadDom(xml);
  const LoadResult sax = LoadSax(xml);
  ASSERT_TRUE(dom.ok);
  EXPECT_TRUE(SameOutcome(dom, sax));
  ASSERT_EQ(dom.cells.size(), 1U);
  EXPECT_EQ(dom.cells[0].xf_index, 0U);
  ASSERT_EQ(dom.rows.size(), 1U);
  EXPECT_EQ(dom.rows[0].height, 20.0);
  EXPECT_FALSE(dom.rows[0].hidden);
}

TEST(SheetReaderLexingParity, LeadingSpaceInStyleIndexDegradesToDefault) {
  // Used to read as xf=5 under the DOM path (pugixml `as_uint` skips
  // leading whitespace) and xf=0 under the streaming path, so the same
  // cell was formatted differently depending on the sheet's size.
  const std::string xml = WrapSheet("<row r=\"1\"><c r=\"A1\" s=\" 5\"><v>1</v></c></row>");
  const LoadResult dom = LoadDom(xml);
  const LoadResult sax = LoadSax(xml);
  ASSERT_TRUE(dom.ok);
  EXPECT_TRUE(SameOutcome(dom, sax));
  ASSERT_EQ(dom.cells.size(), 1U);
  EXPECT_EQ(dom.cells[0].xf_index, 0U);
}

TEST(SheetReaderLexingParity, TrailingGarbageInStyleIndexDegradesToDefault) {
  const std::string xml = WrapSheet("<row r=\"1\"><c r=\"A1\" s=\"5x\"><v>1</v></c></row>");
  const LoadResult dom = LoadDom(xml);
  const LoadResult sax = LoadSax(xml);
  ASSERT_TRUE(dom.ok);
  EXPECT_TRUE(SameOutcome(dom, sax));
  ASSERT_EQ(dom.cells.size(), 1U);
  EXPECT_EQ(dom.cells[0].xf_index, 0U);
}

TEST(SheetReaderLexingParity, OverflowingStyleIndexDegradesToDefault) {
  // Past UINT32_MAX. The streaming path used to wrap this into a small
  // plausible index; both paths now fall back to the schema default.
  const std::string xml = WrapSheet("<row r=\"1\"><c r=\"A1\" s=\"4294967296\"><v>1</v></c></row>");
  const LoadResult dom = LoadDom(xml);
  const LoadResult sax = LoadSax(xml);
  ASSERT_TRUE(dom.ok);
  EXPECT_TRUE(SameOutcome(dom, sax));
  ASSERT_EQ(dom.cells.size(), 1U);
  EXPECT_EQ(dom.cells[0].xf_index, 0U);
}

// A master whose `si` does not lex (no prefix is taken) keeps its body as a plain formula; a follower naming that
// `si` finds no master and keeps its cached value, on both paths.
TEST(SheetReaderLexingParity, MalformedSharedFormulaIndexAgrees) {
  const std::string xml = WrapSheet(
      "<row r=\"1\"><c r=\"A1\"><f t=\"shared\" si=\"1x\">1+1</f><v>2</v></c>"
      "<c r=\"B1\"><f t=\"shared\" si=\"1\"/><v>5</v></c></row>");
  const LoadResult dom = LoadDom(xml);
  const LoadResult sax = LoadSax(xml);
  ASSERT_TRUE(dom.ok);
  ASSERT_TRUE(sax.ok);
  ASSERT_EQ(dom.cells.size(), 2U);
  EXPECT_EQ(dom.cells[0].formula, "=1+1");
  EXPECT_TRUE(dom.cells[1].formula.empty());
  EXPECT_EQ(dom.cells[1].number, 5.0);
  EXPECT_TRUE(SameOutcome(dom, sax));
}

TEST(SheetReaderLexingParity, OverflowingSharedFormulaIndexAgrees) {
  const std::string xml =
      WrapSheet("<row r=\"1\"><c r=\"A1\"><f t=\"shared\" si=\"4294967296\">1+1</f><v>2</v></c></row>");
  const LoadResult dom = LoadDom(xml);
  const LoadResult sax = LoadSax(xml);
  ASSERT_TRUE(dom.ok);
  ASSERT_TRUE(sax.ok);
  ASSERT_EQ(dom.cells.size(), 1U);
  EXPECT_EQ(dom.cells[0].formula, "=1+1");
  EXPECT_TRUE(SameOutcome(dom, sax));
}

TEST(SheetReaderLexingParity, MalformedRowNumberDropsTheOverride) {
  // Used to drop the override under the DOM path and apply it to row 4
  // (the `5` prefix, minus one) under the streaming path.
  const std::string xml = WrapSheet("<row r=\"5x\" ht=\"20\"><c r=\"A5\"><v>1</v></c></row>");
  const LoadResult dom = LoadDom(xml);
  const LoadResult sax = LoadSax(xml);
  ASSERT_TRUE(dom.ok);
  EXPECT_TRUE(SameOutcome(dom, sax));
  EXPECT_TRUE(dom.rows.empty());
  // The cell itself is addressed by `<c r=>`, not by the row number, so
  // it still lands at A5 on both paths.
  ASSERT_EQ(dom.cells.size(), 1U);
  EXPECT_EQ(dom.cells[0].row, 4U);
}

TEST(SheetReaderLexingParity, LeadingSpaceInRowNumberDropsTheOverride) {
  const std::string xml = WrapSheet("<row r=\" 5\" ht=\"20\"><c r=\"A5\"><v>1</v></c></row>");
  const LoadResult dom = LoadDom(xml);
  const LoadResult sax = LoadSax(xml);
  ASSERT_TRUE(dom.ok);
  EXPECT_TRUE(SameOutcome(dom, sax));
  EXPECT_TRUE(dom.rows.empty());
}

TEST(SheetReaderLexingParity, UppercaseHiddenBooleanAgrees) {
  // `hidden` reads exactly `1` / `true` / `0` / `false`; Excel takes `TRUE` as absent, so the row stays shown on
  // both paths.
  const std::string xml =
      WrapSheet("<row r=\"3\" hidden=\"TRUE\" ht=\"20\" customHeight=\"1\"><c r=\"A3\"><v>1</v></c></row>");
  const LoadResult dom = LoadDom(xml);
  const LoadResult sax = LoadSax(xml);
  ASSERT_TRUE(dom.ok);
  EXPECT_TRUE(SameOutcome(dom, sax));
  ASSERT_EQ(dom.rows.size(), 1U);
  EXPECT_FALSE(dom.rows[0].hidden);
}

TEST(SheetReaderLexingParity, NonFiniteRowHeightDropsTheHeightOnBothPaths) {
  // `strtod` turns these four spellings into +inf, a quiet NaN, 16, and 0
  // respectively. An infinite or NaN track height reaches the paginator,
  // which then breaks a page at every row or none at all, so a height
  // outside the shared lexical space is treated as absent instead.
  for (const char* spelling : {"INF", "NaN", "0x10", "abc"}) {
    const std::string xml =
        WrapSheet(std::string("<row r=\"1\" ht=\"").append(spelling).append("\"><c r=\"A1\"><v>1</v></c></row>"));
    const LoadResult dom = LoadDom(xml);
    const LoadResult sax = LoadSax(xml);
    ASSERT_TRUE(dom.ok) << spelling;
    ASSERT_TRUE(sax.ok) << spelling;
    EXPECT_TRUE(SameOutcome(dom, sax)) << spelling;
    // The row carried nothing but the bad height, so it contributes no
    // override at all rather than an all-defaults one.
    EXPECT_TRUE(dom.rows.empty()) << spelling;
  }
}

TEST(SheetReaderLexingParity, OverflowingRowHeightDropsTheHeightOnBothPaths) {
  const std::string xml = WrapSheet("<row r=\"1\" ht=\"1e999\"><c r=\"A1\"><v>1</v></c></row>");
  const LoadResult dom = LoadDom(xml);
  const LoadResult sax = LoadSax(xml);
  ASSERT_TRUE(dom.ok);
  EXPECT_TRUE(SameOutcome(dom, sax));
  EXPECT_TRUE(dom.rows.empty());
}

TEST(SheetReaderLexingParity, NegativeRowHeightDropsTheHeightOnBothPaths) {
  // A track cannot be shorter than nothing; a negative height subtracts
  // from the running page extent instead of adding to it.
  const std::string xml = WrapSheet("<row r=\"1\" ht=\"-20\"><c r=\"A1\"><v>1</v></c></row>");
  const LoadResult dom = LoadDom(xml);
  const LoadResult sax = LoadSax(xml);
  ASSERT_TRUE(dom.ok);
  EXPECT_TRUE(SameOutcome(dom, sax));
  EXPECT_TRUE(dom.rows.empty());
}

TEST(SheetReaderLexingParity, RowWithBadHeightKeepsItsOtherOverridesOnBothPaths) {
  // Dropping the height must not drop the row: `hidden` still applies,
  // and the entry reports no height so the paginator uses the default.
  const std::string xml = WrapSheet("<row r=\"3\" ht=\"NaN\" hidden=\"1\"><c r=\"A3\"><v>1</v></c></row>");
  const LoadResult dom = LoadDom(xml);
  const LoadResult sax = LoadSax(xml);
  ASSERT_TRUE(dom.ok);
  EXPECT_TRUE(SameOutcome(dom, sax));
  ASSERT_EQ(dom.rows.size(), 1U);
  EXPECT_EQ(dom.rows[0].row, 2U);
  EXPECT_TRUE(dom.rows[0].hidden);
  EXPECT_FALSE(dom.rows[0].has_height);
}

TEST(SheetReaderLexingParity, ZeroRowHeightIsKeptOnBothPaths) {
  // Zero is a legitimate height Excel writes for a collapsed row, so the
  // non-negative gate must not swallow it.
  const std::string xml = WrapSheet("<row r=\"1\" ht=\"0\"><c r=\"A1\"><v>1</v></c></row>");
  const LoadResult dom = LoadDom(xml);
  const LoadResult sax = LoadSax(xml);
  ASSERT_TRUE(dom.ok);
  EXPECT_TRUE(SameOutcome(dom, sax));
  ASSERT_EQ(dom.rows.size(), 1U);
  EXPECT_TRUE(dom.rows[0].has_height);
  EXPECT_EQ(dom.rows[0].height, 0.0);
}

TEST(SheetReaderLexingParity, OverflowingCellValueReadsAsNullOnBothPaths) {
  // Excel reads a magnitude IEEE 754 cannot hold as #NULL! rather than
  // refusing the sheet or storing an infinity.
  const std::string xml = WrapSheet("<row r=\"1\"><c r=\"A1\"><v>1e999</v></c></row>");
  const LoadResult dom = LoadDom(xml);
  const LoadResult sax = LoadSax(xml);
  ASSERT_TRUE(dom.ok);
  EXPECT_TRUE(SameOutcome(dom, sax));
  ASSERT_EQ(dom.cells.size(), 1U);
  EXPECT_EQ(dom.cells[0].kind, ValueKind::Error);
}

// An empty `<v>` is a value on both paths: `t="str"` reads it as "", the form the writer gives a formula whose
// result is "", while `t="n"` reads it blank, as Excel does, so no cell loads. Every other type reads an empty
// `<v>` as the DOM path does.
TEST(SheetReaderLexingParity, EmptyValueElementAgrees) {
  struct Case {
    const char* cell;
    std::optional<ValueKind> kind;
  };
  const Case cases[] = {
      {"<c r=\"A1\" t=\"str\"><f>\"\"&amp;\"\"</f><v></v></c>", ValueKind::Text},
      {"<c r=\"A1\" t=\"str\"><f>\"\"&amp;\"\"</f><v/></c>", ValueKind::Text},
      {"<c r=\"A1\" t=\"str\"><v></v></c>", ValueKind::Text},
      {"<c r=\"A1\" t=\"str\"><f>\"\"&amp;\"\"</f></c>", ValueKind::Blank},
      {"<c r=\"A1\" s=\"1\"><v></v></c>", std::nullopt},
      {"<c r=\"A1\" t=\"b\"><v/></c>", std::nullopt},
      {"<c r=\"A1\" t=\"e\"><v/></c>", std::nullopt},
      {"<c r=\"A1\" t=\"s\"><v/></c>", std::nullopt},
      {"<c r=\"A1\" t=\"d\"><v/></c>", std::nullopt},
      {"<c r=\"A1\" t=\"inlineStr\"><v/></c>", ValueKind::Text},
  };
  for (const Case& c : cases) {
    const std::string xml = WrapSheet(std::string("<row r=\"1\">").append(c.cell).append("</row>"));
    const LoadResult dom = LoadDom(xml);
    const LoadResult sax = LoadSax(xml);
    ASSERT_TRUE(dom.ok) << c.cell;
    ASSERT_TRUE(sax.ok) << c.cell;
    EXPECT_TRUE(SameOutcome(dom, sax)) << c.cell;
    if (!c.kind.has_value()) {
      EXPECT_TRUE(sax.cells.empty()) << c.cell;
      continue;
    }
    ASSERT_EQ(sax.cells.size(), 1U) << c.cell;
    EXPECT_EQ(sax.cells[0].kind, *c.kind) << c.cell;
  }
}

// A formula whose cached result is "" keeps it through a save and a streaming reload.
TEST(SheetReaderLexingParity, EmptyTextResultSurvivesSaveAndStreamingReload) {
  Workbook wb = Workbook::create_empty();
  Sheet& sheet = wb.sheet(wb.add_sheet("Sheet1"));
  sheet.set_cell_formula(0U, 0U, "=\"\"&\"\"");
  sheet.set_cell_cached_value(0U, 0U, Value::text(std::string_view{}));
  auto saved = write_ooxml(wb);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
  for (const std::size_t threshold : {static_cast<std::size_t>(-1), std::size_t{0}}) {
    auto read = internal::ReadOoxmlWithSaxThresholdForTesting(test::span_of(saved.value()), threshold);
    ASSERT_TRUE(static_cast<bool>(read)) << read.error().message();
    const Cell* cell = read.value().workbook.sheet(0).cell_at(0U, 0U);
    ASSERT_NE(cell, nullptr) << threshold;
    EXPECT_EQ(cell->cached_value.kind(), ValueKind::Text) << threshold;
  }
}

// ---------------------------------------------------------------------------
// Node shape. The cases above vary the *bytes* of an attribute value; these
// vary the *structure* of the document, which the lexing fixtures never
// reach. XML 1.0 permits a literal `>` inside an attribute value (only `<`
// and `&` are forbidden there), and permits CDATA / comments / processing
// instructions wherever character data may appear.
// ---------------------------------------------------------------------------

/// Wraps `body` in a worksheet whose root carries `extra_root_markup`
/// before `<sheetData>`, so a start tag ahead of the cell data can be
/// varied independently of the cells themselves.
std::string WrapSheetWithPrefix(std::string_view extra_root_markup, std::string_view body) {
  return std::string("<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">")
      .append(extra_root_markup)
      .append("<sheetData>")
      .append(body)
      .append("</sheetData></worksheet>");
}

TEST(SheetReaderNodeShapeParity, GreaterThanInAttributeBeforeSheetDataKeepsTheCells) {
  // A literal `>` is legal in an attribute value. Treating it as the end of
  // the start tag makes the rest of `<sheetPr .../>` look like character
  // data, and the recovery scan then swallows `<sheetData>` whole -- so the
  // sheet reads as empty and still reports success.
  const std::string xml =
      WrapSheetWithPrefix("<sheetPr codeName=\"a&gt;b\"/>", "<row r=\"1\"><c r=\"A1\"><v>1</v></c></row>");
  const std::string literal =
      WrapSheetWithPrefix("<sheetPr codeName=\"a>b\"/>", "<row r=\"1\"><c r=\"A1\"><v>1</v></c></row>");
  const LoadResult dom = LoadDom(literal);
  const LoadResult sax = LoadSax(literal);
  ASSERT_TRUE(dom.ok);
  EXPECT_TRUE(SameOutcome(dom, sax));
  // The escaped spelling is the same document; both must agree with it too.
  ASSERT_EQ(dom.cells.size(), 1U);
  EXPECT_EQ(LoadDom(xml).cells.size(), 1U);
  EXPECT_EQ(dom.cells[0].number, 1.0);
}

TEST(SheetReaderNodeShapeParity, GreaterThanInAttributeInsideSheetDataKeepsTheCells) {
  const std::string xml = WrapSheet("<row r=\"1\" spans=\"1:2>\"><c r=\"A1\"><v>7</v></c></row>");
  const LoadResult dom = LoadDom(xml);
  const LoadResult sax = LoadSax(xml);
  ASSERT_TRUE(dom.ok);
  EXPECT_TRUE(SameOutcome(dom, sax));
  ASSERT_EQ(dom.cells.size(), 1U);
  EXPECT_EQ(dom.cells[0].number, 7.0);
}

TEST(SheetReaderNodeShapeParity, GreaterThanInSingleQuotedAttributeKeepsTheCells) {
  // Both quote characters delimit an attribute value, so tracking only the
  // double quote would leave this shape truncating the tag.
  const std::string xml = WrapSheet("<row r='1' spans='1:2>'><c r='A1'><v>9</v></c></row>");
  const LoadResult dom = LoadDom(xml);
  const LoadResult sax = LoadSax(xml);
  ASSERT_TRUE(dom.ok);
  EXPECT_TRUE(SameOutcome(dom, sax));
  ASSERT_EQ(dom.cells.size(), 1U);
  EXPECT_EQ(dom.cells[0].number, 9.0);
}

TEST(SheetReaderNodeShapeParity, SlashInsideAttributeDoesNotSelfCloseTheTag) {
  // `/` only closes a tag as `/>` outside a quoted value; inside one it is
  // an ordinary character, as in a path or URL.
  const std::string xml = WrapSheet("<row r=\"1\" spans=\"a/>b\"><c r=\"A1\"><v>3</v></c></row>");
  const LoadResult dom = LoadDom(xml);
  const LoadResult sax = LoadSax(xml);
  ASSERT_TRUE(dom.ok);
  EXPECT_TRUE(SameOutcome(dom, sax));
  ASSERT_EQ(dom.cells.size(), 1U);
  EXPECT_EQ(dom.cells[0].number, 3.0);
}

TEST(SheetReaderNodeShapeParity, UnterminatedAttributeQuoteFailsBothPaths) {
  const std::string xml = WrapSheet("<row r=\"1\"><c r=\"A1\" s=\"0><v>1</v></c></row>");
  const LoadResult dom = LoadDom(xml);
  const LoadResult sax = LoadSax(xml);
  EXPECT_FALSE(dom.ok);
  EXPECT_FALSE(sax.ok);
  EXPECT_TRUE(SameOutcome(dom, sax));
}

TEST(SheetReaderNodeShapeParity, CdataInsideValueAgrees) {
  const std::string xml = WrapSheet("<row r=\"1\"><c r=\"A1\"><v><![CDATA[42]]></v></c></row>");
  const LoadResult dom = LoadDom(xml);
  const LoadResult sax = LoadSax(xml);
  ASSERT_TRUE(dom.ok);
  EXPECT_TRUE(SameOutcome(dom, sax));
  ASSERT_EQ(dom.cells.size(), 1U);
  EXPECT_EQ(dom.cells[0].number, 42.0);
}

TEST(SheetReaderNodeShapeParity, CommentAndProcessingInstructionInsideValueAgree) {
  // `parse_default` keeps neither node type, so the surviving character
  // data is the whole value.
  for (const char* markup : {"<!--note-->", "<?php echo 1;?>"}) {
    const std::string xml =
        WrapSheet(std::string("<row r=\"1\"><c r=\"A1\"><v>").append(markup).append("42</v></c></row>"));
    const LoadResult dom = LoadDom(xml);
    const LoadResult sax = LoadSax(xml);
    ASSERT_TRUE(dom.ok) << markup;
    EXPECT_TRUE(SameOutcome(dom, sax)) << markup;
    ASSERT_EQ(dom.cells.size(), 1U) << markup;
    EXPECT_EQ(dom.cells[0].number, 42.0) << markup;
  }
}

TEST(SheetReaderNodeShapeParity, CdataInsideInlineStringAgrees) {
  const std::string xml =
      WrapSheet("<row r=\"1\"><c r=\"A1\" t=\"inlineStr\"><is><t><![CDATA[a<b&c]]></t></is></c></row>");
  const LoadResult dom = LoadDom(xml);
  const LoadResult sax = LoadSax(xml);
  ASSERT_TRUE(dom.ok);
  EXPECT_TRUE(SameOutcome(dom, sax));
  ASSERT_EQ(dom.cells.size(), 1U);
  // CDATA content is not entity-decoded and may carry XML-critical bytes.
  EXPECT_EQ(dom.cells[0].text, "a<b&c");
}

TEST(SheetReaderNodeShapeParity, CommentAndProcessingInstructionInsideInlineStringAgree) {
  for (const char* markup : {"<!--note-->", "<?php echo 1;?>"}) {
    const std::string xml = WrapSheet(std::string("<row r=\"1\"><c r=\"A1\" t=\"inlineStr\"><is><t>")
                                          .append(markup)
                                          .append("hello</t></is></c></row>"));
    const LoadResult dom = LoadDom(xml);
    const LoadResult sax = LoadSax(xml);
    ASSERT_TRUE(dom.ok) << markup;
    EXPECT_TRUE(SameOutcome(dom, sax)) << markup;
    ASSERT_EQ(dom.cells.size(), 1U) << markup;
    EXPECT_EQ(dom.cells[0].text, "hello") << markup;
  }
}

TEST(SheetReaderNodeShapeParity, InlinePhoneticAttributesDecodeEntities) {
  PhoneticProperties expected_props;
  expected_props.font_id = 3U;
  expected_props.type = 2U;
  expected_props.alignment = 2U;
  ExpectInlineStringParity(
      "<t>AB</t><rPh sb=\"&#49;\" eb=\"&#50;\"><t>ka&#110;a</t></rPh>"
      "<phoneticPr fontId=\"&#51;\" type=\"Hir&#97;gana\" alignment=\"c&#101;nter\"/>",
      "AB", {PhoneticRun{1U, 2U, "kana"}}, expected_props);
}

// Both readers record which attributes a stored element spelled out, and the writer keeps that spelling.
TEST(SheetReaderNodeShapeParity, InlinePhoneticPrKeepsItsSpelling) {
  const std::string body =
      "<t>東京</t><rPh sb=\"0\" eb=\"2\"><t>トウキョウ</t></rPh><phoneticPr fontId=\"1\" alignment=\"center\"/>";
  ExpectInlineStringParity(body, "東京", {PhoneticRun{0U, 2U, "トウキョウ"}}, PhoneticProperties{1U, 1U, 2U});
  const LoadResult dom = LoadDom(
      WrapSheet(std::string("<row r=\"1\"><c r=\"A1\" t=\"inlineStr\"><is>").append(body).append("</is></c></row>")));
  EXPECT_NE(dom.serialized.find("</rPh><phoneticPr fontId=\"1\" alignment=\"center\"/>"), std::string::npos)
      << dom.serialized;
}

TEST(SheetReaderNodeShapeParity, InlinePhoneticNumericAttributesRejectNonDecimalForms) {
  constexpr std::string_view invalid_values[] = {"+1", " 1", "1 ", "-1", "0x10", "1tail", "4294967296"};
  for (std::string_view attribute : {"sb", "eb", "fontId"}) {
    for (std::string_view value : invalid_values) {
      SCOPED_TRACE(attribute);
      SCOPED_TRACE(value);
      ExpectInlinePhoneticNumericParity(attribute, value, 0U);
    }
  }
}

TEST(SheetReaderNodeShapeParity, InlinePhoneticNumericAttributesPreserveValidValuesOnRoundTrip) {
  struct ValidIndex {
    std::string_view lexical_value;
    std::uint32_t expected_value;
  };
  constexpr ValidIndex valid_values[] = {{"0", 0U}, {"0007", 7U}, {"4294967295", 0xFFFFFFFFU}, {"&#49;", 1U}};
  for (std::string_view attribute : {"sb", "eb", "fontId"}) {
    for (const ValidIndex& value : valid_values) {
      SCOPED_TRACE(attribute);
      SCOPED_TRACE(value.lexical_value);
      ExpectInlinePhoneticNumericParity(attribute, value.lexical_value, value.expected_value);
    }
  }
}

TEST(SheetReaderNodeShapeParity, InlineStringSkipsUnknownSubtrees) {
  ExpectInlineStringParity(
      "<ext><t>hidden</t><rPh sb=\"0\" eb=\"1\"><t>hidden-kana</t></rPh>"
      "<phoneticPr fontId=\"9\" type=\"noConversion\" alignment=\"distributed\"/></ext><t>visible</t>",
      "visible");
}

TEST(SheetReaderNodeShapeParity, InlineRichAndPhoneticRunsSkipNestedForeignSubtrees) {
  PhoneticProperties expected_props;
  expected_props.font_id = 4U;
  expected_props.type = 3U;
  expected_props.alignment = 3U;
  ExpectInlineStringParity(
      "<r><rPr><ext><t>hidden-format</t></ext></rPr><ext><t>hidden-rich</t></ext><t>富士</t></r>"
      "<rPh sb=\"0\" eb=\"2\"><ext><t>hidden-kana</t></ext><t>ふじ</t></rPh>"
      "<phoneticPr fontId=\"4\" type=\"noConversion\" alignment=\"distributed\"/>",
      "富士", {PhoneticRun{0U, 2U, "ふじ"}}, expected_props);
}

TEST(SheetReaderNodeShapeParity, InlineDirectTextPrecedesRichRunsRegardlessOfSourceOrder) {
  ExpectInlineStringParity("<r><t>R1</t></r><t>D1</t><r><t>R2</t></r><t>D2</t>", "D1D2R1R2");
}

TEST(SheetReaderNodeShapeParity, InlineSelfClosingPhoneticRunIsPreserved) {
  PhoneticProperties expected_props;
  expected_props.font_id = 2U;
  expected_props.type = 2U;
  expected_props.alignment = 2U;
  ExpectInlineStringParity(
      "<t>A</t><rPh sb=\"0\" eb=\"1\"/><phoneticPr fontId=\"2\" type=\"Hiragana\" alignment=\"center\"/>", "A",
      {PhoneticRun{0U, 1U, ""}}, expected_props);
}

TEST(SheetReaderNodeShapeParity, InlineStringUsesTheFirstPhoneticProperties) {
  PhoneticProperties expected_props;
  expected_props.font_id = 1U;
  expected_props.type = 2U;
  expected_props.alignment = 2U;
  ExpectInlineStringParity(
      "<t>A</t><rPh sb=\"0\" eb=\"1\"><t>あ</t></rPh>"
      "<phoneticPr fontId=\"1\" type=\"Hiragana\" alignment=\"center\"/>"
      "<phoneticPr fontId=\"9\" type=\"noConversion\" alignment=\"distributed\"/>",
      "A", {PhoneticRun{0U, 1U, "あ"}}, expected_props);
}

TEST(SheetReaderNodeShapeParity, LegitimateInlineRichTextStillConcatenates) {
  ExpectInlineStringParity("<r><rPr><b/></rPr><t>富士</t></r><r><rPr><i/></rPr><t>山</t></r>", "富士山");
}

TEST(SheetReaderNodeShapeParity, TextRunEndsAtTheFirstNonCharacterNode) {
  // pugixml exposes the first PCDATA-or-CDATA child, and a comment, a
  // processing instruction or a CDATA section all end the run that precedes
  // them. So the contribution here is "4", not "42" -- the streaming path
  // has to reproduce that, not the concatenation the spec might suggest.
  for (const char* markup : {"<!--x-->", "<?pi x?>", "<![CDATA[2]]>"}) {
    const std::string xml =
        WrapSheet(std::string("<row r=\"1\"><c r=\"A1\"><v>4").append(markup).append("2</v></c></row>"));
    const LoadResult dom = LoadDom(xml);
    const LoadResult sax = LoadSax(xml);
    ASSERT_TRUE(dom.ok) << markup;
    EXPECT_TRUE(SameOutcome(dom, sax)) << markup;
    ASSERT_EQ(dom.cells.size(), 1U) << markup;
    EXPECT_EQ(dom.cells[0].number, 4.0) << markup;
  }
}

TEST(SheetReaderNodeShapeParity, WhitespaceOnlyRunBeforeCdataIsDropped) {
  // Whitespace-only character data forms no node under `parse_default`, so
  // the CDATA section that follows it is still the first one.
  const std::string xml = WrapSheet("<row r=\"1\"><c r=\"A1\"><v>\n  <![CDATA[42]]>\n</v></c></row>");
  const LoadResult dom = LoadDom(xml);
  const LoadResult sax = LoadSax(xml);
  ASSERT_TRUE(dom.ok);
  EXPECT_TRUE(SameOutcome(dom, sax));
  ASSERT_EQ(dom.cells.size(), 1U);
  EXPECT_EQ(dom.cells[0].number, 42.0);
}

TEST(SheetReaderNodeShapeParity, ChildElementInsideValueAgrees) {
  // An element child is not part of the OOXML vocabulary here, but pugixml
  // accepts it and still reports the first character-data node, so the
  // streaming path may not reject the sheet over it.
  const std::string xml = WrapSheet("<row r=\"1\"><c r=\"A1\"><v><b/>42</v></c></row>");
  const LoadResult dom = LoadDom(xml);
  const LoadResult sax = LoadSax(xml);
  ASSERT_TRUE(dom.ok);
  EXPECT_TRUE(SameOutcome(dom, sax));
  ASSERT_EQ(dom.cells.size(), 1U);
  EXPECT_EQ(dom.cells[0].number, 42.0);
}

TEST(SheetReaderNodeShapeParity, WhitespaceOnlyRunSurvivesOnlyAsTheSoleChild) {
  // `parse_ws_pcdata_single` keeps a whitespace-only run when it is the
  // element's only child and drops it otherwise, so an inline string reads
  // as a space in the first shape and as empty in the second.
  const std::string alone = WrapSheet("<row r=\"1\"><c r=\"A1\" t=\"inlineStr\"><is><t> </t></is></c></row>");
  const LoadResult alone_dom = LoadDom(alone);
  ASSERT_TRUE(alone_dom.ok);
  EXPECT_TRUE(SameOutcome(alone_dom, LoadSax(alone)));
  ASSERT_EQ(alone_dom.cells.size(), 1U);
  EXPECT_EQ(alone_dom.cells[0].text, " ");

  const std::string with_sibling =
      WrapSheet("<row r=\"1\"><c r=\"A1\" t=\"inlineStr\"><is><t> <!--x--></t></is></c></row>");
  const LoadResult sibling_dom = LoadDom(with_sibling);
  ASSERT_TRUE(sibling_dom.ok);
  EXPECT_TRUE(SameOutcome(sibling_dom, LoadSax(with_sibling)));
  ASSERT_EQ(sibling_dom.cells.size(), 1U);
  EXPECT_EQ(sibling_dom.cells[0].text, "");
}

TEST(SheetReaderNodeShapeParity, CdataTakesEolConversionButNotEntityDecoding) {
  // Inside a CDATA section `&amp;` is five characters, while the
  // end-of-line conversion still applies to the raw bytes.
  const std::string xml =
      WrapSheet("<row r=\"1\"><c r=\"A1\" t=\"inlineStr\"><is><t><![CDATA[&amp;\r\nx]]></t></is></c></row>");
  const LoadResult dom = LoadDom(xml);
  const LoadResult sax = LoadSax(xml);
  ASSERT_TRUE(dom.ok);
  EXPECT_TRUE(SameOutcome(dom, sax));
  ASSERT_EQ(dom.cells.size(), 1U);
  EXPECT_EQ(dom.cells[0].text, "&amp;\nx");
}

TEST(SheetReaderNodeShapeParity, CdataInsideFormulaAgrees) {
  const std::string xml = WrapSheet("<row r=\"1\"><c r=\"A1\"><f><![CDATA[1+1]]></f><v>2</v></c></row>");
  const LoadResult dom = LoadDom(xml);
  const LoadResult sax = LoadSax(xml);
  ASSERT_TRUE(dom.ok);
  EXPECT_TRUE(SameOutcome(dom, sax));
  ASSERT_EQ(dom.cells.size(), 1U);
  EXPECT_EQ(dom.cells[0].formula, "=1+1");
}

TEST(SheetReaderNodeShapeParity, UnterminatedCdataFailsBothPaths) {
  const std::string xml = WrapSheet("<row r=\"1\"><c r=\"A1\"><v><![CDATA[42</v></c></row>");
  const LoadResult dom = LoadDom(xml);
  const LoadResult sax = LoadSax(xml);
  EXPECT_FALSE(dom.ok);
  EXPECT_FALSE(sax.ok);
  EXPECT_TRUE(SameOutcome(dom, sax));
}

TEST(SheetReaderNodeShapeParity, GreaterThanInAttributeAfterSheetDataKeepsTheCells) {
  // The same truncation one element later: here it is `</sheetData>` that
  // has already closed, so the damage lands on the metadata sibling rather
  // than on the cells -- both paths must still read the row.
  const std::string xml =
      std::string("<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetData>")
          .append("<row r=\"1\"><c r=\"A1\"><v>1</v></c></row>")
          .append("</sheetData><mergeCells count=\"1>\"><mergeCell ref=\"B1:C1\"/></mergeCells></worksheet>");
  const LoadResult dom = LoadDom(xml);
  const LoadResult sax = LoadSax(xml);
  ASSERT_TRUE(dom.ok);
  EXPECT_TRUE(SameOutcome(dom, sax));
  ASSERT_EQ(dom.cells.size(), 1U);
  EXPECT_EQ(dom.cells[0].number, 1.0);
}

TEST(SheetReaderNodeShapeParity, GreaterThanInRootAttributeKeepsTheCells) {
  const std::string xml =
      "<worksheet codeName=\"a>b\"><sheetData><row r=\"1\"><c r=\"A1\"><v>1</v></c></row></sheetData></worksheet>";
  const LoadResult dom = LoadDom(xml);
  const LoadResult sax = LoadSax(xml);
  ASSERT_TRUE(dom.ok);
  EXPECT_TRUE(SameOutcome(dom, sax));
  ASSERT_EQ(dom.cells.size(), 1U);
  EXPECT_EQ(dom.cells[0].number, 1.0);
}

TEST(SheetReaderNodeShapeParity, StrayCharacterDataBetweenChildrenIsIgnored) {
  // The DOM path reaches `<row>`, `<c>` and `<v>` by name, so a text node
  // sitting between them contributes nothing there. Rejecting it on the
  // streaming path would fail a workbook the DOM path opens.
  const struct {
    const char* label;
    const char* body;
  } kCases[] = {
      {"under sheetData", "junk<row r=\"1\"><c r=\"A1\"><v>1</v></c></row>"},
      {"under row", "<row r=\"1\">junk<c r=\"A1\"><v>1</v></c></row>"},
      {"under c", "<row r=\"1\"><c r=\"A1\">junk<v>1</v></c></row>"},
  };
  for (const auto& c : kCases) {
    const std::string xml = WrapSheet(c.body);
    const LoadResult dom = LoadDom(xml);
    const LoadResult sax = LoadSax(xml);
    ASSERT_TRUE(dom.ok) << c.label;
    EXPECT_TRUE(SameOutcome(dom, sax)) << c.label;
    ASSERT_EQ(dom.cells.size(), 1U) << c.label;
    EXPECT_EQ(dom.cells[0].number, 1.0) << c.label;
  }
}

TEST(SheetReaderNodeShapeParity, CellsUnderAForeignRootAreNotRead) {
  // `read_sheet_data` resolves the cells through the document's
  // `<worksheet>` child, so a differently named root is a corrupt sheet
  // there. The streaming path used to stream the grid out of it anyway.
  const std::string xml = "<foo><sheetData><row r=\"1\"><c r=\"A1\"><v>1</v></c></row></sheetData></foo>";
  const LoadResult dom = LoadDom(xml);
  const LoadResult sax = LoadSax(xml);
  EXPECT_FALSE(dom.ok);
  EXPECT_TRUE(SameOutcome(dom, sax));
  EXPECT_EQ(dom.code, FormulonErrorCode::kIoSheetCorrupt);
  EXPECT_EQ(sax.code, FormulonErrorCode::kIoSheetCorrupt);
}

}  // namespace
}  // namespace io
}  // namespace formulon
