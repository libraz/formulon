//
// Unit tests for the OOXML cell/row/sheetData builder. These exercise the
// pure helper surface (`EncodeA1`, `AppendSheetDataXml`) directly and pin
// the substring-level shape of the emitted markup. Higher-level integration
// of the builder with the zip orchestration is covered by
// tests/integration/ooxml_minimal_writer_test.cpp.

#include "io/ooxml_writer_cell.h"

#include <cmath>
#include <cstdint>
#include <limits>
#include <string>
#include <utility>
#include <vector>

#include "gtest/gtest.h"
#include "pugixml.hpp"
#include "sheet.h"
#include "utils/a1_ref.h"
#include "value.h"

namespace formulon {
namespace io {
namespace {

std::string SheetDataXml(const Sheet& sheet, const SharedStrings* shared_strings = nullptr,
                         std::uint32_t dynamic_array_cm_index = 0U) {
  std::string out;
  EXPECT_TRUE(static_cast<bool>(
      AppendSheetDataXml(out, sheet, {}, default_excel_profile().host, shared_strings, dynamic_array_cm_index)));
  return out;
}

// ---------------------------------------------------------------------------
// EncodeA1
// ---------------------------------------------------------------------------

TEST(EncodeA1, FirstCell) {
  EXPECT_EQ(a1::encode_a1(0U, 0U), "A1");
}

TEST(EncodeA1, ColumnZ) {
  EXPECT_EQ(a1::encode_a1(0U, 25U), "Z1");
}

TEST(EncodeA1, ColumnAA) {
  EXPECT_EQ(a1::encode_a1(0U, 26U), "AA1");
}

TEST(EncodeA1, ColumnXFD) {
  EXPECT_EQ(a1::encode_a1(0U, 16383U), "XFD1");
}

TEST(EncodeA1, MaxCell) {
  EXPECT_EQ(a1::encode_a1(1048575U, 16383U), "XFD1048576");
}

TEST(EncodeA1, RejectsColumnOutsideExcelGrid) {
  EXPECT_EQ(a1::encode_a1(0U, 16384U), "");
}

// ---------------------------------------------------------------------------
// AppendSheetDataXml: scalar cell shapes
// ---------------------------------------------------------------------------

// An empty sheet collapses to the self-closing form. Documented choice;
// integration tests pin this so a future `<sheetData></sheetData>` switch
// would be a deliberate, intentional change.
TEST(BuildSheetDataXml, EmptySheet) {
  Sheet s("Sheet1");
  EXPECT_EQ(SheetDataXml(s), "<sheetData/>");
}

TEST(BuildSheetDataXml, NumberCell) {
  Sheet s("Sheet1");
  s.set_cell_value(0U, 0U, Value::number(42.5));
  const std::string xml = SheetDataXml(s);
  EXPECT_NE(xml.find("<c r=\"A1\"><v>42.5</v></c>"), std::string::npos) << xml;
}

TEST(BuildSheetDataXml, IntegerNumberCell) {
  Sheet s("Sheet1");
  s.set_cell_value(0U, 0U, Value::number(42.0));
  const std::string xml = SheetDataXml(s);
  // %.17g elides the trailing ".0" for whole-number doubles, so the wire
  // form is "42" not "42.0".
  EXPECT_NE(xml.find("<v>42</v>"), std::string::npos) << xml;
  EXPECT_EQ(xml.find("<v>42.0</v>"), std::string::npos) << xml;
}

TEST(BuildSheetDataXml, BoolTrueCell) {
  Sheet s("Sheet1");
  s.set_cell_value(1U, 1U, Value::boolean(true));
  const std::string xml = SheetDataXml(s);
  EXPECT_NE(xml.find("<c r=\"B2\" t=\"b\"><v>1</v></c>"), std::string::npos) << xml;
}

TEST(BuildSheetDataXml, BoolFalseCell) {
  Sheet s("Sheet1");
  s.set_cell_value(0U, 0U, Value::boolean(false));
  const std::string xml = SheetDataXml(s);
  EXPECT_NE(xml.find("<c r=\"A1\" t=\"b\"><v>0</v></c>"), std::string::npos) << xml;
}

TEST(BuildSheetDataXml, TextCell) {
  Sheet s("Sheet1");
  s.set_cell_value(2U, 2U, Value::text("hello"));
  const std::string xml = SheetDataXml(s);
  EXPECT_NE(xml.find("<c r=\"C3\" t=\"inlineStr\"><is><t xml:space=\"preserve\">hello</t></is></c>"), std::string::npos)
      << xml;
}

// Text <t> elements must carry xml:space="preserve" so Excel does not strip
// significant leading/trailing/whitespace-only content on load. The reader is
// whitespace-lenient, so a missing attribute would only ever surface in real
// Excel; this pins the writer-side byte shape directly.
TEST(BuildSheetDataXml, TextCellPreservesWhitespace) {
  Sheet s("Sheet1");
  s.set_cell_value(0U, 0U, Value::text(" 100"));
  const std::string xml = SheetDataXml(s);
  EXPECT_NE(xml.find("<t xml:space=\"preserve\"> 100</t>"), std::string::npos) << xml;
}

TEST(BuildSheetDataXml, FormulaKeepsItsLeadingSpace) {
  Sheet s("Sheet1");
  s.set_cell_formula(0U, 0U, "= NORM.DIST(1.5, 0, 1, TRUE)");
  s.set_cell_formula(0U, 1U, "=A2 + 1");
  const std::string xml = SheetDataXml(s);
  EXPECT_NE(xml.find("<f xml:space=\"preserve\"> _xlfn.NORM.DIST(1.5, 0, 1, TRUE)</f>"), std::string::npos) << xml;
  EXPECT_NE(xml.find("<f>A2 + 1</f>"), std::string::npos) << xml;
}

TEST(BuildSheetDataXml, WhitespaceOnlyTextCellPreservesBody) {
  Sheet s("Sheet1");
  s.set_cell_value(0U, 0U, Value::text("   "));
  const std::string xml = SheetDataXml(s);
  EXPECT_NE(xml.find("<t xml:space=\"preserve\">   </t>"), std::string::npos) << xml;
}

TEST(BuildSheetDataXml, EscapedText) {
  Sheet s("Sheet1");
  s.set_cell_value(0U, 0U, Value::text("a&b<c>"));
  const std::string xml = SheetDataXml(s);
  EXPECT_NE(xml.find("a&amp;b&lt;c&gt;"), std::string::npos) << xml;
}

TEST(BuildSheetDataXml, UnicodeText) {
  Sheet s("Sheet1");
  // "日本" in UTF-8: E6 97 A5 E6 9C AC.
  s.set_cell_value(0U, 0U, Value::text("\xE6\x97\xA5\xE6\x9C\xAC"));
  const std::string xml = SheetDataXml(s);
  EXPECT_NE(xml.find("\xE6\x97\xA5\xE6\x9C\xAC"), std::string::npos) << xml;
}

TEST(BuildSheetDataXml, ErrorCell) {
  Sheet s("Sheet1");
  s.set_cell_value(0U, 0U, Value::error(ErrorCode::Div0));
  const std::string xml = SheetDataXml(s);
  EXPECT_NE(xml.find("<c r=\"A1\" t=\"e\"><v>#DIV/0!</v></c>"), std::string::npos) << xml;
}

TEST(BuildSheetDataXml, BlankCellOmitted) {
  Sheet s("Sheet1");
  s.set_cell_value(0U, 0U, Value::blank());
  // The cell exists in storage but holds Blank; no <c> should be emitted.
  EXPECT_EQ(SheetDataXml(s), "<sheetData/>");
}

// ---------------------------------------------------------------------------
// Number normalisations
// ---------------------------------------------------------------------------

TEST(BuildSheetDataXml, NaNDowngradesToNum) {
  Sheet s("Sheet1");
  s.set_cell_value(0U, 0U, Value::number(std::numeric_limits<double>::quiet_NaN()));
  const std::string xml = SheetDataXml(s);
  EXPECT_NE(xml.find("t=\"e\""), std::string::npos) << xml;
  EXPECT_NE(xml.find("#NUM!"), std::string::npos) << xml;
}

TEST(BuildSheetDataXml, InfDowngradesToNum) {
  Sheet s("Sheet1");
  s.set_cell_value(0U, 0U, Value::number(std::numeric_limits<double>::infinity()));
  const std::string xml = SheetDataXml(s);
  EXPECT_NE(xml.find("t=\"e\""), std::string::npos) << xml;
  EXPECT_NE(xml.find("#NUM!"), std::string::npos) << xml;
}

TEST(BuildSheetDataXml, StyledNaNDowngradesToNum) {
  // Regression: a styled (xf_index != 0) cell holding NaN took the
  // inline-style branch in AppendCellXml that bypasses the pre-screen
  // and emitted "<v>nan</v>" verbatim. The branch now downgrades to
  // an error cell, matching the unstyled path.
  Sheet s("Sheet1");
  s.set_cell_value(0U, 0U, Value::number(std::numeric_limits<double>::quiet_NaN()));
  s.set_cell_xf_index(0U, 0U, 7U);
  const std::string xml = SheetDataXml(s);
  EXPECT_NE(xml.find("t=\"e\""), std::string::npos) << xml;
  EXPECT_NE(xml.find("#NUM!"), std::string::npos) << xml;
  EXPECT_EQ(xml.find("nan"), std::string::npos) << xml;
  EXPECT_EQ(xml.find("inf"), std::string::npos) << xml;
}

TEST(BuildSheetDataXml, StyledInfDowngradesToNum) {
  Sheet s("Sheet1");
  s.set_cell_value(0U, 0U, Value::number(-std::numeric_limits<double>::infinity()));
  s.set_cell_xf_index(0U, 0U, 4U);
  const std::string xml = SheetDataXml(s);
  EXPECT_NE(xml.find("t=\"e\""), std::string::npos) << xml;
  EXPECT_NE(xml.find("#NUM!"), std::string::npos) << xml;
  EXPECT_EQ(xml.find("inf"), std::string::npos) << xml;
}

TEST(BuildSheetDataXml, ControlCharacterEscapedInText) {
  // U+0001..U+001F (excluding TAB/LF/CR) are forbidden in XML 1.0 content,
  // so the raw byte can never appear. Excel's OOXML `_xHHHH_` notation
  // carries it losslessly instead of dropping the character.
  Sheet s("Sheet1");
  // "ab\x01cd\x0Bef" — \x01 (SOH) and \x0B (VT) take the OOXML escape.
  s.set_cell_text(0U, 0U,
                  "ab\x01"
                  "cd\x0B"
                  "ef");
  const std::string xml = SheetDataXml(s);
  EXPECT_EQ(xml.find('\x01'), std::string::npos) << xml;
  EXPECT_EQ(xml.find('\x0B'), std::string::npos) << xml;
  EXPECT_NE(xml.find("ab_x0001_cd_x000B_ef"), std::string::npos) << xml;

  // Re-parse the produced XML to confirm it is well-formed.
  pugi::xml_document doc;
  pugi::xml_parse_result rc = doc.load_buffer(xml.data(), xml.size());
  EXPECT_TRUE(rc) << rc.description();
}

TEST(BuildSheetDataXml, NegZeroNormalized) {
  Sheet s("Sheet1");
  s.set_cell_value(0U, 0U, Value::number(-0.0));
  const std::string xml = SheetDataXml(s);
  EXPECT_NE(xml.find("<v>0</v>"), std::string::npos) << xml;
  EXPECT_EQ(xml.find("<v>-0</v>"), std::string::npos) << xml;
}

// ---------------------------------------------------------------------------
// Row ordering
// ---------------------------------------------------------------------------

TEST(BuildSheetDataXml, RowsSortedAscending) {
  Sheet s("Sheet1");
  // Insert in reverse order; output must still be ascending.
  s.set_cell_value(4U, 0U, Value::number(50.0));
  s.set_cell_value(0U, 0U, Value::number(10.0));
  s.set_cell_value(2U, 0U, Value::number(30.0));
  const std::string xml = SheetDataXml(s);

  const std::size_t r1 = xml.find("r=\"1\"");
  const std::size_t r3 = xml.find("r=\"3\"");
  const std::size_t r5 = xml.find("r=\"5\"");
  ASSERT_NE(r1, std::string::npos);
  ASSERT_NE(r3, std::string::npos);
  ASSERT_NE(r5, std::string::npos);
  EXPECT_LT(r1, r3);
  EXPECT_LT(r3, r5);
}

// ---------------------------------------------------------------------------
// Formula cell shapes
// ---------------------------------------------------------------------------

TEST(BuildSheetDataXml, FormulaCell) {
  Sheet s("Sheet1");
  s.set_cell_formula(0U, 0U, "=SUM(A1:B2)");
  const std::string xml = SheetDataXml(s);
  // The leading '=' must be stripped; the formula body follows. The Sheet
  // API only exposes formula cells with blank cached_value, so the
  // <v>-shape variant is covered by the spill-anchor tests below (where
  // commit_spill sets the anchor's cached_value to cells[0]).
  EXPECT_NE(xml.find("<f>SUM(A1:B2)</f>"), std::string::npos) << xml;
}

TEST(BuildSheetDataXml, FormulaCellBlankCachedValueOmitsV) {
  Sheet s("Sheet1");
  s.set_cell_formula(0U, 0U, "=1+2");
  const std::string xml = SheetDataXml(s);
  EXPECT_NE(xml.find("<f>1+2</f>"), std::string::npos) << xml;
  // The cell tag must NOT contain <v> when cached_value is blank.
  const std::size_t cell_start = xml.find("<c r=\"A1\"");
  ASSERT_NE(cell_start, std::string::npos);
  const std::size_t cell_end = xml.find("</c>", cell_start);
  ASSERT_NE(cell_end, std::string::npos);
  const std::string cell_xml = xml.substr(cell_start, cell_end - cell_start);
  EXPECT_EQ(cell_xml.find("<v>"), std::string::npos) << cell_xml;
}

TEST(BuildSheetDataXml, FormulaCellTextResultPreservesWhitespace) {
  // Regression: a formula's cached string result is inlined directly in
  // <v> (not the <is><t xml:space="preserve"> shape literal-text cells
  // use), but Excel applies the same leading/trailing-whitespace-trim
  // heuristic on reload to any cached string value -- the <v> needs the
  // same `xml:space="preserve"` hint literal text cells already carry.
  Sheet s("Sheet1");
  s.set_cell_formula(0U, 0U, "=A2");
  std::vector<Value> cells = {Value::text(" abc ")};
  ASSERT_TRUE(s.commit_spill(0U, 0U, 1U, 1U, std::move(cells)));
  const std::string xml = SheetDataXml(s);
  EXPECT_NE(xml.find("<v xml:space=\"preserve\"> abc </v>"), std::string::npos) << xml;
}

TEST(BuildSheetDataXml, FormulaCellSpillRefStoresAsAnchorarrayCall) {
  // Excel's file-format spelling of the postfix `#` spill operator is a
  // call to the hidden `_xlfn.ANCHORARRAY` name, not the bare `A1#` the
  // formula bar shows -- see eval/dynamic_array/anchor.h.
  Sheet s("Sheet1");
  s.set_cell_formula(0U, 0U, "=SUM(A1#)");
  const std::string xml = SheetDataXml(s);
  EXPECT_NE(xml.find("<f>SUM(_xlfn.ANCHORARRAY(A1))</f>"), std::string::npos) << xml;
}

TEST(BuildSheetDataXml, FormulaCellWrittenAtStoresAsSingleCall) {
  // Excel stores a written `@` as a call to `_xlfn.SINGLE`.
  Sheet s("Sheet1");
  s.set_cell_formula(0U, 0U, "=@A2+1");
  const std::string xml = SheetDataXml(s);
  EXPECT_NE(xml.find("<f>_xlfn.SINGLE(A2)+1</f>"), std::string::npos) << xml;
}

TEST(BuildSheetDataXml, WrittenParenthesesAreStoredAsWritten) {
  // A formula stored verbatim keeps its text; one re-serialised for a
  // storage prefix keeps its written parentheses too.
  Sheet s("Sheet1");
  s.set_cell_formula(0U, 0U, "=(A2)+1");
  s.set_cell_formula(1U, 0U, "=(SEQUENCE(2))+1");
  const std::string xml = SheetDataXml(s);
  EXPECT_NE(xml.find("<f>(A2)+1</f>"), std::string::npos) << xml;
  EXPECT_NE(xml.find("<f>(_xlfn.SEQUENCE(2))+1</f>"), std::string::npos) << xml;
}

TEST(BuildSheetDataXml, PrefixedFormulaKeepsItsWhitespace) {
  // Excel keeps a formula's spaces and line breaks; storage adds only the prefixes.
  Sheet s("Sheet1");
  s.set_cell_formula(0U, 0U, "=MINIFS(A2:A3, A2:A3,\n1)");
  s.set_cell_formula(1U, 0U, "=LET(x, 1,\tx + 1)");
  const std::string xml = SheetDataXml(s);
  EXPECT_NE(xml.find("<f>_xlfn.MINIFS(A2:A3, A2:A3,\n1)</f>"), std::string::npos) << xml;
  EXPECT_NE(xml.find("<f>_xlfn.LET(_xlpm.x, 1,\t_xlpm.x + 1)</f>"), std::string::npos) << xml;
}

TEST(BuildSheetDataXml, FormulaCellLetParameterPrefixedCaseInsensitively) {
  // LET/LAMBDA parameters resolve case-insensitively at eval time, so a
  // reference spelled in a different case than its binding must still get
  // the `_xlpm.` storage prefix, not be written as a free name.
  Sheet s("Sheet1");
  s.set_cell_formula(0U, 0U, "=LET(x,1,X+1)");
  const std::string xml = SheetDataXml(s);
  EXPECT_NE(xml.find("<f>_xlfn.LET(_xlpm.x,1,_xlpm.X+1)</f>"), std::string::npos) << xml;
}

TEST(BuildSheetDataXml, FormulaXmlEscaped) {
  Sheet s("Sheet1");
  // Both '&' and '<' must be XML-escaped inside <f>.
  s.set_cell_formula(0U, 0U, "=SUM(A1) & \"<x>\"");
  const std::string xml = SheetDataXml(s);
  EXPECT_NE(xml.find("&amp;"), std::string::npos) << xml;
  EXPECT_NE(xml.find("&lt;x&gt;"), std::string::npos) << xml;
}

// ---------------------------------------------------------------------------
// Spill anchor / phantom suppression
// ---------------------------------------------------------------------------

TEST(BuildSheetDataXml, SpillAnchorHasArrayType) {
  Sheet s("Sheet1");
  s.set_cell_formula(0U, 0U, "=SEQUENCE(3)");
  std::vector<Value> cells = {Value::number(1.0), Value::number(2.0), Value::number(3.0)};
  ASSERT_TRUE(s.commit_spill(0U, 0U, 3U, 1U, std::move(cells)));

  const std::string xml = SheetDataXml(s);
  // Anchor at A1 carries t="array" plus a ref covering the spill footprint
  // (A1:A3). Modern Excel needs the ref to recognise the dynamic array and
  // re-spill on open; a bare t="array" reads back as a legacy single-cell
  // CSE array. (The SEQUENCE body picks up the `_xlfn.` storage prefix; we
  // assert the opening tag and the function name separately so this stays
  // decoupled from prefix formatting.)
  EXPECT_NE(xml.find("<f t=\"array\" ref=\"A1:A3\">"), std::string::npos) << xml;
  EXPECT_NE(xml.find("SEQUENCE(3)</f>"), std::string::npos) << xml;
}

TEST(BuildSheetDataXml, SpillAnchorOmitsCmWithNoResolvedMetadataIndex) {
  // The default (no XLDAPR entry resolved in the saved package) must not
  // emit `cm=` at all: an unresolved index would either dangle or, worse,
  // point at metadata the file doesn't carry.
  Sheet s("Sheet1");
  s.set_cell_formula(0U, 0U, "=SEQUENCE(3)");
  std::vector<Value> cells = {Value::number(1.0), Value::number(2.0), Value::number(3.0)};
  ASSERT_TRUE(s.commit_spill(0U, 0U, 3U, 1U, std::move(cells)));

  const std::string xml = SheetDataXml(s);
  EXPECT_EQ(xml.find("cm="), std::string::npos) << xml;
}

TEST(BuildSheetDataXml, SpillAnchorCarriesCmWhenAMetadataIndexIsResolved) {
  // `cm=` links the spill anchor to the package's XLDAPR entry so Excel
  // treats `t="array"` as a modern spill rather than a legacy CSE array
  // on reopen. Phantom cells (which carry no formula) never get one.
  Sheet s("Sheet1");
  s.set_cell_formula(0U, 0U, "=SEQUENCE(3)");
  s.set_cell_dynamic_array(0U, 0U, true);
  std::vector<Value> cells = {Value::number(1.0), Value::number(2.0), Value::number(3.0)};
  ASSERT_TRUE(s.commit_spill(0U, 0U, 3U, 1U, std::move(cells)));

  const std::string xml = SheetDataXml(s, /*shared_strings=*/nullptr, /*dynamic_array_cm_index=*/1U);
  EXPECT_NE(xml.find("<c r=\"A1\" cm=\"1\""), std::string::npos) << xml;
}

// Spilled cells are written as Excel writes them: the cached value alone,
// typed as a formula result's, with the cell's own style.
TEST(BuildSheetDataXml, SpillPhantomsCarryTheirValues) {
  Sheet s("Sheet1");
  s.set_cell_formula(0U, 0U, "=SEQUENCE(2,2)");
  s.set_cell_value(1U, 1U, Value::blank());
  s.set_cell_xf_index(1U, 1U, 3U);
  std::vector<Value> cells = {Value::number(1.0), Value::text("x"), Value::boolean(true), Value::number(4.0)};
  ASSERT_TRUE(s.commit_spill(0U, 0U, 2U, 2U, std::move(cells)));

  const std::string xml = SheetDataXml(s);
  EXPECT_NE(xml.find("<c r=\"A1\"><f t=\"array\" ref=\"A1:B2\">"), std::string::npos) << xml;
  EXPECT_NE(xml.find("<c r=\"B1\" t=\"str\"><v xml:space=\"preserve\">x</v></c>"), std::string::npos) << xml;
  EXPECT_NE(xml.find("<c r=\"A2\" t=\"b\"><v>1</v></c>"), std::string::npos) << xml;
  EXPECT_NE(xml.find("<c r=\"B2\" s=\"3\"><v>4</v></c>"), std::string::npos) << xml;
}

TEST(BuildSheetDataXml, SpillCollisionStoresTheLegacyFallback) {
  Sheet s("Sheet1");
  // Pre-populate B1 so the 2x2 spill collides.
  s.set_cell_value(0U, 1U, Value::number(99.0));
  s.set_cell_formula(0U, 0U, "=SEQUENCE(2,2)");
  std::vector<Value> cells = {Value::number(1.0), Value::number(2.0), Value::number(3.0), Value::number(4.0)};
  ASSERT_FALSE(s.commit_spill(0U, 0U, 2U, 2U, std::move(cells)));

  // The anchor's cached value is now #SPILL!, which a cell value cannot
  // hold; Excel stores it as #VALUE! (see `io::stored_cell_error`).
  const std::string xml = SheetDataXml(s);
  const std::size_t a1_start = xml.find("<c r=\"A1\"");
  ASSERT_NE(a1_start, std::string::npos);
  const std::size_t a1_end = xml.find("</c>", a1_start);
  ASSERT_NE(a1_end, std::string::npos);
  const std::string a1_xml = xml.substr(a1_start, a1_end - a1_start);
  EXPECT_NE(a1_xml.find("t=\"e\""), std::string::npos) << a1_xml;
  EXPECT_EQ(a1_xml.find("#SPILL!"), std::string::npos) << a1_xml;
  EXPECT_NE(a1_xml.find("<v>#VALUE!</v>"), std::string::npos) << a1_xml;
  // The formula itself is preserved.
  EXPECT_NE(a1_xml.find("<f"), std::string::npos) << a1_xml;

  // B1 should still be present and carry its literal 99.
  EXPECT_NE(xml.find("r=\"B1\""), std::string::npos) << xml;
  EXPECT_NE(xml.find("<v>99</v>"), std::string::npos) << xml;
}

TEST(BuildSheetDataXml, LegacyErrorStillEmitsCachedValue) {
  // Legacy errors remain writable as `t="e"` + `<v>` (they round-trip and
  // Excel accepts them).
  Sheet s("Sheet1");
  s.set_cell_formula(0U, 0U, "=1/0");
  s.set_cell_cached_value(0U, 0U, Value::error(ErrorCode::Div0));
  const std::string xml = SheetDataXml(s);
  EXPECT_NE(xml.find("t=\"e\""), std::string::npos) << xml;
  EXPECT_NE(xml.find("#DIV/0!"), std::string::npos) << xml;
}

// A marked dynamic-array formula keeps that form even when it is one value
// written plainly, Excel shows it as =@...
// and intersects.
TEST(BuildSheetDataXml, DynamicArrayFormulaKeepsItsFormWithoutSpilling) {
  Sheet s("Sheet1");
  s.set_cell_formula(0U, 0U, "=SUM(A5:A6*2)");
  s.set_cell_dynamic_array(0U, 0U, true);
  s.set_cell_formula(1U, 0U, "=A5+1");
  s.set_cell_formula(2U, 0U, "=MyFn(1)");
  s.set_cell_dynamic_array(2U, 0U, true);
  // Unmarked, a loaded implicit-intersection formula stays plain.
  s.set_cell_formula(3U, 0U, "=SUM(A5:A6*2)");
  const std::string xml = SheetDataXml(s, nullptr, /*dynamic_array_cm_index=*/1U);
  EXPECT_NE(xml.find("<c r=\"A1\" cm=\"1\"><f t=\"array\" ref=\"A1\">SUM(A5:A6*2)</f>"), std::string::npos) << xml;
  EXPECT_NE(xml.find("<c r=\"A2\"><f>A5+1</f>"), std::string::npos) << xml;
  // MyFn is neither built in nor defined here, so Excel recalculates it always.
  EXPECT_NE(xml.find("<c r=\"A3\" cm=\"1\"><f t=\"array\" aca=\"1\" ref=\"A3\" ca=\"1\">MyFn(1)</f>"),
            std::string::npos)
      << xml;
  EXPECT_NE(xml.find("<c r=\"A4\"><f>SUM(A5:A6*2)</f>"), std::string::npos) << xml;
  // Without an XLDAPR entry to name, the plain form stays.
  EXPECT_NE(SheetDataXml(s).find("<c r=\"A1\"><f>SUM(A5:A6*2)</f>"), std::string::npos);
}

TEST(BuildSheetDataXml, NewerErrorsAreStoredAsTheirLegacyFallback) {
  // Excel 365 caches #SPILL! and #CALC! as <v>#VALUE!</v>, the real error
  // living in the rich value the cell's `vm=` names, and #GETTING_DATA as
  // <v>#N/A</v>. Without a rich value the cell is the plain #VALUE!.
  Sheet s("Sheet1");
  s.set_cell_value(0U, 0U, Value::error(ErrorCode::Calc));
  s.set_cell_formula(1U, 0U, "=A1:A2");
  s.set_cell_cached_value(1U, 0U, Value::error(ErrorCode::Spill));
  s.set_cell_value(2U, 0U, Value::error(ErrorCode::GettingData));
  const std::string xml = SheetDataXml(s);
  EXPECT_NE(xml.find("<c r=\"A1\" t=\"e\"><v>#VALUE!</v></c>"), std::string::npos) << xml;
  EXPECT_NE(xml.find("<c r=\"A2\" t=\"e\"><f>A1:A2</f><v>#VALUE!</v></c>"), std::string::npos) << xml;
  EXPECT_NE(xml.find("<c r=\"A3\" t=\"e\"><v>#N/A</v></c>"), std::string::npos) << xml;
  EXPECT_EQ(xml.find("#CALC!"), std::string::npos) << xml;
  EXPECT_EQ(xml.find("#SPILL!"), std::string::npos) << xml;

  const RichErrorVmMap vm = {{rich_error_cell_key(0U, 0U), 2U}, {rich_error_cell_key(1U, 0U), 1U}};
  std::string rich;
  ASSERT_TRUE(static_cast<bool>(
      AppendSheetDataXml(rich, s, {}, default_excel_profile().host, nullptr, 0U, xlsb::NameShapes(), nullptr, &vm)));
  EXPECT_NE(rich.find("<c r=\"A1\" t=\"e\" vm=\"2\"><v>#VALUE!</v></c>"), std::string::npos) << rich;
  EXPECT_NE(rich.find("<c r=\"A2\" t=\"e\" vm=\"1\"><f>A1:A2</f><v>#VALUE!</v></c>"), std::string::npos) << rich;
  EXPECT_NE(rich.find("<c r=\"A3\" t=\"e\"><v>#N/A</v></c>"), std::string::npos) << rich;
}

// A rich error's `vm=` follows Excel's attribute order, `s t cm vm`, and only
// an error cell carries one.
TEST(BuildSheetDataXml, RichErrorValueMetadataFollowsCellMetadata) {
  Sheet s("Sheet1");
  s.set_cell_formula(0U, 0U, "=SEQUENCE(3)");
  s.set_cell_dynamic_array(0U, 0U, true);
  s.set_cell_cached_value(0U, 0U, Value::error(ErrorCode::Spill));
  s.set_cell_xf_index(0U, 0U, 3U);
  s.set_cell_value(0U, 1U, Value::number(1.0));
  const RichErrorVmMap vm = {{rich_error_cell_key(0U, 0U), 4U}, {rich_error_cell_key(0U, 1U), 1U}};
  std::string xml;
  ASSERT_TRUE(static_cast<bool>(
      AppendSheetDataXml(xml, s, {}, default_excel_profile().host, nullptr, 1U, xlsb::NameShapes(), nullptr, &vm)));
  EXPECT_NE(xml.find("<c r=\"A1\" s=\"3\" t=\"e\" cm=\"1\" vm=\"4\"><f t=\"array\""), std::string::npos) << xml;
  EXPECT_NE(xml.find("<c r=\"B1\"><v>1</v></c>"), std::string::npos) << xml;
}

// Literal cell bodies used to be written twice — once by the helper and
// once inline for the `s=` case — so a new value type could get its type
// attribute or `<v>` encoding right in only one of the two. The two now
// share a single code path; this pins that by asserting the styled form
// is the unstyled form with `s="N"` spliced in, for every value type.
TEST(BuildSheetDataXml, StyledLiteralCellDiffersFromUnstyledOnlyByTheStyleAttribute) {
  struct Case {
    const char* label;
    Value value;
    const char* phonetic;
  };
  const std::vector<Case> cases = {
      {"number", Value::number(1.5), ""},
      {"boolean", Value::boolean(true), ""},
      {"text", Value::text("hi"), ""},
      {"phonetic text", Value::text("漢字"), "カンジ"},
      {"legacy error", Value::error(ErrorCode::Div0), ""},
      {"rich error", Value::error(ErrorCode::Calc), ""},
  };
  for (const Case& c : cases) {
    Sheet plain("Sheet1");
    plain.set_cell_value(0U, 0U, c.value);
    Sheet styled("Sheet1");
    styled.set_cell_value(0U, 0U, c.value);
    styled.set_cell_xf_index(0U, 0U, 3U);
    if (c.phonetic[0] != '\0') {
      plain.set_cell_phonetic(0U, 0U, c.phonetic);
      styled.set_cell_phonetic(0U, 0U, c.phonetic);
    }

    const std::string plain_xml = SheetDataXml(plain);
    const std::string styled_xml = SheetDataXml(styled);
    const std::size_t at = plain_xml.find("<c r=\"A1\"");
    ASSERT_NE(at, std::string::npos) << c.label << ": " << plain_xml;
    std::string expected = plain_xml;
    expected.insert(at + std::string("<c r=\"A1\"").size(), " s=\"3\"");
    EXPECT_EQ(styled_xml, expected) << c.label;
  }
}

}  // namespace
}  // namespace io
}  // namespace formulon
