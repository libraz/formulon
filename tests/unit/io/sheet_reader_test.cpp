//
// Unit tests for `formulon::io::read_sheet_data`. Each test feeds the
// reader a tiny synthetic `<worksheet>` document and asserts the
// resulting `Workbook` state. Recalc is invoked where the test wants to
// verify formulas evaluate end-to-end.

#include "io/sheet_reader.h"

#include <cstdint>
#include <deque>
#include <iterator>
#include <string>
#include <tuple>
#include <utility>
#include <vector>

#include "cell.h"
#include "eval/function_registry.h"
#include "eval/recalc_engine.h"
#include "gtest/gtest.h"
#include "io/sheet_layout_reader.h"
#include "io/zip_reader.h"
#include "phonetic.h"
#include "pugixml.hpp"
#include "sheet.h"
#include "styles.h"
#include "text_run.h"
#include "utils/error.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace io {
namespace {

/// Returns the cached value stored at (row, col), or Blank when no cell
/// is present. Mirrors the helper used by workbook_recalc_test.cpp.
Value StoredValue(const Workbook& wb, std::size_t sheet_index, std::uint32_t row, std::uint32_t col) {
  const Sheet& s = wb.sheet(sheet_index);
  if (const Cell* c = s.cell_at(row, col); c != nullptr) {
    return c->cached_value;
  }
  return Value::blank();
}

/// Returns the formula text stored at (row, col), or empty when no cell.
std::string StoredFormula(const Workbook& wb, std::size_t sheet_index, std::uint32_t row, std::uint32_t col) {
  const Sheet& s = wb.sheet(sheet_index);
  if (const Cell* c = s.cell_at(row, col); c != nullptr) {
    return c->formula_text;
  }
  return {};
}

TEST(SheetReader, EmptySheetDataNoCells) {
  pugi::xml_document doc;
  ASSERT_TRUE(doc.load_string("<worksheet><sheetData/></worksheet>"));
  Workbook wb = Workbook::create();
  ASSERT_EQ(wb.sheet_count(), 1U);

  SheetReadContext ctx;
  std::deque<std::string> text_storage;
  auto rs = read_sheet_data(doc, 0U, wb, ctx, text_storage);
  ASSERT_TRUE(static_cast<bool>(rs));
  EXPECT_EQ(wb.sheet(0).cell_count(), 0U);
  EXPECT_EQ(ctx.pending_sst_cells.size(), 0U);
}

// Excel's open stores a cell formula's area tokens top-left corner first, a shared master's included; a follower is
// the ordered master shifted, even where that reverses a mixed-`$` area.
TEST(SheetReader, LoadedAreaTokensAreStoredTopLeftFirst) {
  const char* xml =
      "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetData>"
      "<row r=\"1\"><c r=\"B1\"><f t=\"shared\" ref=\"B1:B3\" si=\"0\">SUM(D$2:F1)</f></c>"
      "<c r=\"C1\"><f>SUM(F3:D1)</f></c><c r=\"E1\"><f>SUM(D1:F3)</f></c></row>"
      "<row r=\"2\"><c r=\"B2\"><f t=\"shared\" si=\"0\"/></c></row>"
      "<row r=\"3\"><c r=\"B3\"><f t=\"shared\" si=\"0\"/></c></row>"
      "</sheetData></worksheet>";
  pugi::xml_document doc;
  ASSERT_TRUE(doc.load_string(xml));
  Workbook wb = Workbook::create();
  SheetReadContext ctx;
  std::deque<std::string> text_storage;
  ASSERT_TRUE(static_cast<bool>(read_sheet_data(doc, 0U, wb, ctx, text_storage)));
  const Sheet& sheet = wb.sheet(0);
  EXPECT_EQ(sheet.cell_at(0U, 2U)->formula_text, "=SUM(D1:F3)");
  EXPECT_EQ(sheet.cell_at(0U, 4U)->formula_text, "=SUM(D1:F3)");
  EXPECT_EQ(sheet.cell_at(0U, 1U)->formula_text, "=SUM(D1:F$2)");
  EXPECT_EQ(sheet.cell_at(1U, 1U)->formula_text, "=SUM(D2:F$2)");
  EXPECT_EQ(sheet.cell_at(2U, 1U)->formula_text, "=SUM(D3:F$2)");
}

// Mac Excel 365 keeps the leading space of a formula only under xml:space="preserve".
TEST(SheetReader, LeadingSpaceOfAFormulaNeedsXmlSpace) {
  const std::string xml =
      "<worksheet><sheetData><row r=\"1\"><c r=\"A1\"><f> SUM(B1,1)</f></c>"
      "<c r=\"C1\"><f xml:space=\"preserve\"> SUM(B1,1)</f></c></row></sheetData></worksheet>";
  for (const bool sax : {false, true}) {
    SCOPED_TRACE(sax ? "sax" : "dom");
    Workbook wb = Workbook::create();
    SheetReadContext ctx;
    std::deque<std::string> text_storage;
    if (sax) {
      const ByteSpan span{reinterpret_cast<const std::uint8_t*>(xml.data()), xml.size()};
      ASSERT_TRUE(static_cast<bool>(read_sheet_data_sax(span, 0U, wb, ctx, text_storage)));
    } else {
      pugi::xml_document doc;
      ASSERT_TRUE(doc.load_string(xml.c_str()));
      ASSERT_TRUE(static_cast<bool>(read_sheet_data(doc, 0U, wb, ctx, text_storage)));
    }
    EXPECT_EQ(StoredFormula(wb, 0U, 0U, 0U), "=SUM(B1,1)");
    EXPECT_EQ(StoredFormula(wb, 0U, 0U, 2U), "= SUM(B1,1)");
  }
}

// Mac Excel 365 drops a space or line feed at the end of a cell formula, marked xml:space="preserve" or not.
TEST(SheetReader, TrailingSpaceOfAFormulaIsDropped) {
  const std::string xml =
      "<worksheet><sheetData><row r=\"1\"><c r=\"A1\"><f>1+2 </f></c>"
      "<c r=\"B1\"><f xml:space=\"preserve\">1+2 </f></c><c r=\"C1\"><f xml:space=\"preserve\">1+2\n</f></c>"
      "<c r=\"D1\"><f xml:space=\"preserve\">\n1+2</f></c></row></sheetData></worksheet>";
  for (const bool sax : {false, true}) {
    SCOPED_TRACE(sax ? "sax" : "dom");
    Workbook wb = Workbook::create();
    SheetReadContext ctx;
    std::deque<std::string> text_storage;
    if (sax) {
      const ByteSpan span{reinterpret_cast<const std::uint8_t*>(xml.data()), xml.size()};
      ASSERT_TRUE(static_cast<bool>(read_sheet_data_sax(span, 0U, wb, ctx, text_storage)));
    } else {
      pugi::xml_document doc;
      ASSERT_TRUE(doc.load_string(xml.c_str()));
      ASSERT_TRUE(static_cast<bool>(read_sheet_data(doc, 0U, wb, ctx, text_storage)));
    }
    EXPECT_EQ(StoredFormula(wb, 0U, 0U, 0U), "=1+2");
    EXPECT_EQ(StoredFormula(wb, 0U, 0U, 1U), "=1+2");
    EXPECT_EQ(StoredFormula(wb, 0U, 0U, 2U), "=1+2");
    EXPECT_EQ(StoredFormula(wb, 0U, 0U, 3U), "=\n1+2");
  }
}

TEST(SheetReader, SimpleLiteralsAndFormulaRecalc) {
  // A1=1, A2=2, A3==A1+A2 ; after recalc, A3=3.
  const char* xml =
      "<worksheet><sheetData>"
      "<row r=\"1\"><c r=\"A1\"><v>1</v></c></row>"
      "<row r=\"2\"><c r=\"A2\"><v>2</v></c></row>"
      "<row r=\"3\"><c r=\"A3\"><f>A1+A2</f></c></row>"
      "</sheetData></worksheet>";
  pugi::xml_document doc;
  ASSERT_TRUE(doc.load_string(xml));

  Workbook wb = Workbook::create();
  SheetReadContext ctx;
  std::deque<std::string> text_storage;
  ASSERT_TRUE(static_cast<bool>(read_sheet_data(doc, 0U, wb, ctx, text_storage)));

  ASSERT_TRUE(StoredValue(wb, 0U, 0U, 0U).is_number());
  EXPECT_EQ(StoredValue(wb, 0U, 0U, 0U).as_number(), 1.0);
  ASSERT_TRUE(StoredValue(wb, 0U, 1U, 0U).is_number());
  EXPECT_EQ(StoredValue(wb, 0U, 1U, 0U).as_number(), 2.0);
  // Before recalc: formula stored, cached value is blank.
  EXPECT_EQ(StoredFormula(wb, 0U, 2U, 0U), "=A1+A2");
  EXPECT_TRUE(StoredValue(wb, 0U, 2U, 0U).is_blank());

  // After recalc: A3 = 3.
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  ASSERT_TRUE(StoredValue(wb, 0U, 2U, 0U).is_number());
  EXPECT_EQ(StoredValue(wb, 0U, 2U, 0U).as_number(), 3.0);
}

// Excel saves an R1C1-shaped callee as the reference it reads (`R(1)` -> `1:1(1)`); a whole row, whole column or
// area callee loads as typed and evaluates to #REF!.
TEST(SheetReader, WholeAxisAndAreaCalleesLoadAndEvaluateToRef) {
  const char* formulas[] = {"1:1(1)",   "$1:$1(1)", "B:B(1)",   "Sheet1!B:B(1)", "$A$1:$B$2(1)",
                            "LE:NA(1)", "LE:NA()",  "A:ABS(1)", "NA:NA(1)",      "LOG:LOG(1)"};
  std::string xml = "<worksheet><sheetData>";
  for (std::uint32_t i = 0; i < std::size(formulas); ++i) {
    const std::string r = std::to_string(10U + i);
    xml += "<row r=\"" + r + "\"><c r=\"D" + r + "\"><f>" + formulas[i] + "</f></c></row>";
  }
  xml += "</sheetData></worksheet>";
  pugi::xml_document doc;
  ASSERT_TRUE(doc.load_string(xml.c_str()));
  Workbook wb = Workbook::create();
  SheetReadContext ctx;
  std::deque<std::string> text_storage;
  ASSERT_TRUE(static_cast<bool>(read_sheet_data(doc, 0U, wb, ctx, text_storage)));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  for (std::uint32_t i = 0; i < std::size(formulas); ++i) {
    EXPECT_EQ(StoredFormula(wb, 0U, 9U + i, 3U), std::string("=") + formulas[i]);
    EXPECT_EQ(StoredValue(wb, 0U, 9U + i, 3U), Value::error(ErrorCode::Ref)) << formulas[i];
  }
}

// Excel 365 saves a bound name left of `:` with `_xlpm.`; it loads as the same range.
TEST(SheetReader, BoundNameLeftOfColonLoadsAsARange) {
  struct Row {
    const char* saved;
    const char* display;
    ErrorCode value;
  };
  const Row rows[] = {
      {"_xlfn.LET(_xlpm.LE,5,_xlpm.LE:_xlpm.LE)", "=LET(LE,5,LE:LE)", ErrorCode::Value},
      {"_xlfn.LET(_xlpm.B,5,_xlpm.B:_xlpm.B(1))", "=LET(B,5,B:B(1))", ErrorCode::Value},
      {"_xlfn.LET(_xlpm.LE,5,_xlpm.LE:B(1))", "=LET(LE,5,LE:B(1))", ErrorCode::Name},
  };
  std::string xml = "<worksheet><sheetData>";
  for (std::uint32_t i = 0; i < std::size(rows); ++i) {
    const std::string r = std::to_string(10U + i);
    xml += "<row r=\"" + r + "\"><c r=\"F" + r + "\"><f>" + rows[i].saved + "</f></c></row>";
  }
  xml += "</sheetData></worksheet>";
  pugi::xml_document doc;
  ASSERT_TRUE(doc.load_string(xml.c_str()));
  Workbook wb = Workbook::create();
  SheetReadContext ctx;
  std::deque<std::string> text_storage;
  ASSERT_TRUE(static_cast<bool>(read_sheet_data(doc, 0U, wb, ctx, text_storage)));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  for (std::uint32_t i = 0; i < std::size(rows); ++i) {
    EXPECT_EQ(StoredFormula(wb, 0U, 9U + i, 5U), rows[i].display);
    EXPECT_EQ(StoredValue(wb, 0U, 9U + i, 5U), Value::error(rows[i].value)) << rows[i].saved;
  }
}

TEST(SheetReader, DuplicateLiteralCellDropsTheEarlierFormulaDependencies) {
  // Literals bypass the workbook's dirty marking on load; a duplicate `<c>`
  // replacing a formula must still unregister that formula's reads.
  pugi::xml_document doc;
  ASSERT_TRUE(
      doc.load_string("<worksheet><sheetData><row r=\"1\"><c r=\"A1\"><f>B1+SUM(C:C)</f></c><c r=\"A1\"><v>5</v></c>"
                      "<c r=\"C1\"><v>7</v></c></row>"
                      "</sheetData></worksheet>"));

  Workbook wb = Workbook::create();
  SheetReadContext ctx;
  std::deque<std::string> text_storage;
  ASSERT_TRUE(static_cast<bool>(read_sheet_data(doc, 0U, wb, ctx, text_storage)));

  EXPECT_TRUE(StoredFormula(wb, 0U, 0U, 0U).empty());
  ASSERT_TRUE(StoredValue(wb, 0U, 0U, 0U).is_number());
  EXPECT_EQ(StoredValue(wb, 0U, 0U, 0U).as_number(), 5.0);
  const eval::CellNodeId a1{0U, 0U, 0U};
  EXPECT_TRUE(wb.recalc_engine().dep_graph().dependencies_of(a1).empty());
  EXPECT_TRUE(wb.recalc_engine().compact_range_precedents_of(a1, wb).empty());
}

TEST(SheetReader, EmptyNumericValueElementIsBlank) {
  pugi::xml_document doc;
  ASSERT_TRUE(doc.load_string("<worksheet><sheetData><row r=\"1\"><c r=\"A1\"><v/></c></row></sheetData></worksheet>"));

  Workbook wb = Workbook::create();
  SheetReadContext ctx;
  std::deque<std::string> text_storage;
  ASSERT_TRUE(static_cast<bool>(read_sheet_data(doc, 0U, wb, ctx, text_storage)));
  EXPECT_TRUE(StoredValue(wb, 0U, 0U, 0U).is_blank());
}

TEST(SheetReader, FormulaCachedValueSurvivesLoadBeforeRecalc) {
  pugi::xml_document doc;
  ASSERT_TRUE(doc.load_string(
      "<worksheet><sheetData><row r=\"1\"><c r=\"A1\"><f>UNIMPLEMENTED(1)</f><v>42</v></c>"
      "<c r=\"B1\" t=\"str\"><f>UNIMPLEMENTED_TEXT()</f><v>Excel cache</v></c></row></sheetData></worksheet>"));

  Workbook wb = Workbook::create();
  SheetReadContext ctx;
  std::deque<std::string> text_storage;
  ASSERT_TRUE(static_cast<bool>(read_sheet_data(doc, 0U, wb, ctx, text_storage)));

  EXPECT_EQ(StoredFormula(wb, 0U, 0U, 0U), "=UNIMPLEMENTED(1)");
  ASSERT_TRUE(StoredValue(wb, 0U, 0U, 0U).is_number());
  EXPECT_EQ(StoredValue(wb, 0U, 0U, 0U).as_number(), 42.0);
  EXPECT_EQ(StoredFormula(wb, 0U, 0U, 1U), "=UNIMPLEMENTED_TEXT()");
  ASSERT_TRUE(StoredValue(wb, 0U, 0U, 1U).is_text());
  EXPECT_EQ(StoredValue(wb, 0U, 0U, 1U).as_text(), "Excel cache");
}

// A What-If data table's `<f t="dataTable" .../>` carries no body: the
// anchor keeps its cached `<v>` and the table is modelled on the sheet.
TEST(SheetReader, DataTableFormulaKeepsCachedValueAndModelsTheTable) {
  pugi::xml_document doc;
  ASSERT_TRUE(doc.load_string(
      "<worksheet><sheetData><row r=\"1\">"
      "<c r=\"A1\"><f t=\"dataTable\" ref=\"A1:B2\" dt2D=\"1\" dtr=\"0\" r1=\"C1\" r2=\"C2\"/><v>42</v></c>"
      "</row></sheetData></worksheet>"));

  Workbook wb = Workbook::create();
  SheetReadContext ctx;
  std::deque<std::string> text_storage;
  ReadDiagnostics diagnostics;
  ASSERT_TRUE(static_cast<bool>(read_sheet_data(doc, 0U, wb, ctx, text_storage, &diagnostics)));

  EXPECT_EQ(StoredFormula(wb, 0U, 0U, 0U), "");
  ASSERT_TRUE(StoredValue(wb, 0U, 0U, 0U).is_number());
  EXPECT_EQ(StoredValue(wb, 0U, 0U, 0U).as_number(), 42.0);
  EXPECT_EQ(diagnostics.skipped_feature_count, 0U);
  ASSERT_EQ(wb.sheet(0).data_tables().size(), 1U);
  const DataTable& table = wb.sheet(0).data_tables()[0];
  EXPECT_EQ(table.ref, (MergeRange{0U, 0U, 1U, 1U}));
  EXPECT_TRUE(table.two_dimensional);
  EXPECT_FALSE(table.row_oriented);
  EXPECT_EQ(table.r1.row, 0U);
  EXPECT_EQ(table.r1.col, 2U);
  EXPECT_EQ(table.r2.row, 1U);
  EXPECT_EQ(table.r2.col, 2U);
}

// A `ref` that does not parse leaves bare cached values, counted in the diagnostics; a null
// `diagnostics` (the default) must not crash.
TEST(SheetReader, DataTableFormulaWithUnparseableRefIsCounted) {
  pugi::xml_document doc;
  ASSERT_TRUE(
      doc.load_string("<worksheet><sheetData><row r=\"1\">"
                      "<c r=\"A1\"><f t=\"dataTable\" ref=\"not-a-range\"/><v>7</v></c>"
                      "</row></sheetData></worksheet>"));

  Workbook counted = Workbook::create();
  SheetReadContext counted_ctx;
  std::deque<std::string> counted_storage;
  ReadDiagnostics diagnostics;
  ASSERT_TRUE(static_cast<bool>(read_sheet_data(doc, 0U, counted, counted_ctx, counted_storage, &diagnostics)));
  EXPECT_EQ(diagnostics.skipped_feature_count, 1U);
  EXPECT_TRUE(counted.sheet(0).data_tables().empty());

  Workbook wb = Workbook::create();
  SheetReadContext ctx;
  std::deque<std::string> text_storage;
  ASSERT_TRUE(static_cast<bool>(read_sheet_data(doc, 0U, wb, ctx, text_storage)));
  ASSERT_TRUE(StoredValue(wb, 0U, 0U, 0U).is_number());
  EXPECT_EQ(StoredValue(wb, 0U, 0U, 0U).as_number(), 7.0);
}

TEST(SheetReader, InlineStringCell) {
  const char* xml =
      "<worksheet><sheetData>"
      "<row r=\"1\"><c r=\"A1\" t=\"inlineStr\"><is><t>Hello</t></is></c></row>"
      "</sheetData></worksheet>";
  pugi::xml_document doc;
  ASSERT_TRUE(doc.load_string(xml));

  Workbook wb = Workbook::create();
  SheetReadContext ctx;
  std::deque<std::string> text_storage;
  ASSERT_TRUE(static_cast<bool>(read_sheet_data(doc, 0U, wb, ctx, text_storage)));
  Value v = StoredValue(wb, 0U, 0U, 0U);
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "Hello");
}

TEST(SheetReader, ErrorCellRoundTrips) {
  const char* xml =
      "<worksheet><sheetData>"
      "<row r=\"1\"><c r=\"A1\" t=\"e\"><v>#DIV/0!</v></c></row>"
      "</sheetData></worksheet>";
  pugi::xml_document doc;
  ASSERT_TRUE(doc.load_string(xml));

  Workbook wb = Workbook::create();
  SheetReadContext ctx;
  std::deque<std::string> text_storage;
  ASSERT_TRUE(static_cast<bool>(read_sheet_data(doc, 0U, wb, ctx, text_storage)));
  Value v = StoredValue(wb, 0U, 0U, 0U);
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Div0);
}

TEST(SheetReader, SharedFormulaSlaveShiftsRelativeReferences) {
  // si=0 master at E3 with formula "C3*D3"; slave at E4 with no body.
  // Excel applies the slave's row/column offset to relative references,
  // so E4 must become "C4*D4" and recalc against row 4 inputs.
  const char* xml =
      "<worksheet><sheetData>"
      "<row r=\"3\"><c r=\"C3\"><v>10</v></c><c r=\"D3\"><v>20</v></c>"
      "<c r=\"E3\"><f t=\"shared\" si=\"0\" ref=\"E3:E4\">C3*D3</f></c></row>"
      "<row r=\"4\"><c r=\"C4\"><v>100</v></c><c r=\"D4\"><v>500</v></c>"
      "<c r=\"E4\"><f t=\"shared\" si=\"0\"/></c></row>"
      "</sheetData></worksheet>";
  pugi::xml_document doc;
  ASSERT_TRUE(doc.load_string(xml));

  Workbook wb = Workbook::create();
  SheetReadContext ctx;
  std::deque<std::string> text_storage;
  ASSERT_TRUE(static_cast<bool>(read_sheet_data(doc, 0U, wb, ctx, text_storage)));
  EXPECT_EQ(StoredFormula(wb, 0U, 2U, 4U), "=C3*D3");
  EXPECT_EQ(StoredFormula(wb, 0U, 3U, 4U), "=C4*D4");

  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  ASSERT_TRUE(StoredValue(wb, 0U, 3U, 4U).is_number());
  EXPECT_EQ(StoredValue(wb, 0U, 3U, 4U).as_number(), 50000.0);
}

TEST(SheetReader, FormulaLiteralsAreRespelledOnLoad) {
  // Plain, shared (master and slave) and array formulas all store their
  // number literals respelled; an already respelled formula is unchanged.
  const char* xml =
      "<worksheet><sheetData>"
      "<row r=\"1\"><c r=\"A1\"><f>-1E-309+01.50</f></c>"
      "<c r=\"B1\"><f t=\"shared\" si=\"0\" ref=\"B1:B2\">C1*1E3-+2</f></c>"
      "<c r=\"D1\"><f t=\"array\" ref=\"D1:E1\">{+5,-0,1.50}</f></c>"
      "<c r=\"F1\"><f>1E+21+ 5-0.0000000000000000025</f></c></row>"
      "<row r=\"2\"><c r=\"B2\"><f t=\"shared\" si=\"0\"/></c></row>"
      "</sheetData></worksheet>";
  pugi::xml_document doc;
  ASSERT_TRUE(doc.load_string(xml));

  Workbook wb = Workbook::create();
  SheetReadContext ctx;
  std::deque<std::string> text_storage;
  ASSERT_TRUE(static_cast<bool>(read_sheet_data(doc, 0U, wb, ctx, text_storage)));
  EXPECT_EQ(StoredFormula(wb, 0U, 0U, 0U), "=0+1.5");
  EXPECT_EQ(StoredFormula(wb, 0U, 0U, 1U), "=C1*1000-2");
  EXPECT_EQ(StoredFormula(wb, 0U, 1U, 1U), "=C2*1000-2");
  EXPECT_EQ(StoredFormula(wb, 0U, 0U, 3U), "={5,0,1.5}");
  EXPECT_EQ(StoredFormula(wb, 0U, 0U, 5U), "=1E+21+ 5-0.0000000000000000025");
}

TEST(SheetReader, SharedFormulaSlaveWithoutMasterKeepsItsValueAndIsCounted) {
  const char* xml =
      "<worksheet><sheetData>"
      "<row r=\"1\"><c r=\"A1\"><f t=\"shared\" si=\"7\"/><v>3</v></c>"
      "<c r=\"B1\"><f t=\"shared\"/><v>4</v></c></row>"
      "</sheetData></worksheet>";
  pugi::xml_document doc;
  ASSERT_TRUE(doc.load_string(xml));

  Workbook wb = Workbook::create();
  SheetReadContext ctx;
  std::deque<std::string> text_storage;
  ReadDiagnostics diagnostics;
  auto rs = read_sheet_data(doc, 0U, wb, ctx, text_storage, &diagnostics);
  ASSERT_TRUE(static_cast<bool>(rs)) << rs.error().message();
  EXPECT_EQ(diagnostics.skipped_feature_count, 2U);
  for (std::uint32_t col = 0; col < 2U; ++col) {
    const Cell* cell = wb.sheet(0).cell_at(0, col);
    ASSERT_NE(cell, nullptr);
    EXPECT_TRUE(cell->formula_text.empty());
    EXPECT_EQ(cell->cached_value.as_number(), 3.0 + col);
  }
}

TEST(SheetReader, IgnoresArrayFormulaWhoseRefDoesNotStartAtItsAnchor) {
  // The ref's last column lies before C1. Previously this was recorded as a
  // spill beginning at C1, so `last_col - anchor_col + 1` underflowed during
  // registration and attempted a huge allocation.
  const char* xml =
      "<worksheet><sheetData>"
      "<row r=\"1\"><c r=\"C1\"><f t=\"array\" ref=\"A1:B2\">1</f></c></row>"
      "</sheetData></worksheet>";
  pugi::xml_document doc;
  ASSERT_TRUE(doc.load_string(xml));

  Workbook wb = Workbook::create();
  SheetReadContext ctx;
  std::deque<std::string> text_storage;
  ASSERT_TRUE(static_cast<bool>(read_sheet_data(doc, 0U, wb, ctx, text_storage)));

  EXPECT_TRUE(ctx.array_anchors.empty());
  EXPECT_EQ(StoredFormula(wb, 0U, 0U, 2U), "=1");
}

TEST(SheetReader, RetainsSingleCellArrayFormulaAnchor) {
  pugi::xml_document doc;
  ASSERT_TRUE(
      doc.load_string("<worksheet><sheetData><row r=\"1\"><c r=\"A1\"><f t=\"array\" ref=\"A1\">_xlfn.IFS(TRUE,1)</f>"
                      "<v>1</v></c></row></sheetData></worksheet>"));
  Workbook wb = Workbook::create();
  SheetReadContext ctx;
  std::deque<std::string> text_storage;
  ASSERT_TRUE(static_cast<bool>(read_sheet_data(doc, 0U, wb, ctx, text_storage)));
  // Spill registration is the caller's job, run after SST resolution --
  // see `SheetReadContext::array_anchors`.
  ASSERT_TRUE(static_cast<bool>(RegisterArraySpills(wb.sheet(0), ctx.array_anchors)));
  const SpillRegion* region = wb.sheet(0).spill_region_at_anchor(0U, 0U);
  ASSERT_NE(region, nullptr);
  EXPECT_EQ(region->rows, 1U);
  EXPECT_EQ(region->cols, 1U);
}

TEST(SheetReader, RejectsFullGridArrayAnchorBeforeSpillWalk) {
  pugi::xml_document doc;
  ASSERT_TRUE(
      doc.load_string("<worksheet><sheetData><row r=\"1\"><c r=\"A1\"><f t=\"array\" ref=\"A1:XFD1048576\">1</f>"
                      "</c></row></sheetData></worksheet>"));
  Workbook wb = Workbook::create();
  SheetReadContext ctx;
  std::deque<std::string> text_storage;

  ASSERT_TRUE(static_cast<bool>(read_sheet_data(doc, 0U, wb, ctx, text_storage)));
  // The budget/validation check lives in `RegisterArraySpills`, which the
  // caller now runs separately after SST resolution.
  auto result = RegisterArraySpills(wb.sheet(0), ctx.array_anchors);
  ASSERT_FALSE(static_cast<bool>(result));
  EXPECT_EQ(result.error().code, FormulonErrorCode::kSecurityResourceLimit);
  EXPECT_EQ(wb.sheet(0).spill_region_at_anchor(0U, 0U), nullptr);
}

TEST(SheetReader, RejectsCumulativeArrayAnchorsOverSheetBudget) {
  pugi::xml_document doc;
  ASSERT_TRUE(
      doc.load_string("<worksheet><sheetData><row r=\"1\">"
                      "<c r=\"A1\"><f t=\"array\" ref=\"A1:A600000\">1</f></c>"
                      "<c r=\"B1\"><f t=\"array\" ref=\"B1:B600000\">1</f></c>"
                      "</row></sheetData></worksheet>"));
  Workbook wb = Workbook::create();
  SheetReadContext ctx;
  std::deque<std::string> text_storage;

  ASSERT_TRUE(static_cast<bool>(read_sheet_data(doc, 0U, wb, ctx, text_storage)));
  auto result = RegisterArraySpills(wb.sheet(0), ctx.array_anchors);
  ASSERT_FALSE(static_cast<bool>(result));
  EXPECT_EQ(result.error().code, FormulonErrorCode::kSecurityResourceLimit);
  EXPECT_NE(result.error().context().find("format=ooxml"), std::string::npos);
  EXPECT_NE(result.error().context().find("anchor_row=0 anchor_col=1"), std::string::npos);
  EXPECT_NE(
      result.error().context().find("part=dynamic_array_cells requested=600000 limit=1048576 used=600000 context="),
      std::string::npos);
  EXPECT_EQ(wb.sheet(0).spill_region_at_anchor(0U, 0U), nullptr);
  EXPECT_EQ(wb.sheet(0).spill_region_at_anchor(0U, 1U), nullptr);
}

TEST(SheetReader, PendingSstCellsCollected) {
  const char* xml =
      "<worksheet><sheetData>"
      "<row r=\"1\"><c r=\"A1\" t=\"s\"><v>0</v></c><c r=\"B1\" t=\"s\"><v>2</v></c></row>"
      "<row r=\"2\"><c r=\"A2\"><v>42</v></c></row>"
      "</sheetData></worksheet>";
  pugi::xml_document doc;
  ASSERT_TRUE(doc.load_string(xml));

  Workbook wb = Workbook::create();
  SheetReadContext ctx;
  std::deque<std::string> text_storage;
  ASSERT_TRUE(static_cast<bool>(read_sheet_data(doc, 0U, wb, ctx, text_storage)));

  ASSERT_EQ(ctx.pending_sst_cells.size(), 2U);
  EXPECT_EQ(std::get<0>(ctx.pending_sst_cells[0]), 0U);
  EXPECT_EQ(std::get<1>(ctx.pending_sst_cells[0]), 0U);
  EXPECT_EQ(std::get<2>(ctx.pending_sst_cells[0]), 0U);
  EXPECT_EQ(std::get<0>(ctx.pending_sst_cells[1]), 0U);
  EXPECT_EQ(std::get<1>(ctx.pending_sst_cells[1]), 1U);
  EXPECT_EQ(std::get<2>(ctx.pending_sst_cells[1]), 2U);

  // Placeholders are written as Text("").
  Value a1 = StoredValue(wb, 0U, 0U, 0U);
  ASSERT_TRUE(a1.is_text());
  EXPECT_EQ(a1.as_text(), "");
  Value b1 = StoredValue(wb, 0U, 0U, 1U);
  ASSERT_TRUE(b1.is_text());
  EXPECT_EQ(b1.as_text(), "");
  // The non-shared-string cell is unaffected.
  Value a2 = StoredValue(wb, 0U, 1U, 0U);
  ASSERT_TRUE(a2.is_number());
  EXPECT_EQ(a2.as_number(), 42.0);
}

// Mirrors the real read pipeline's order (ooxml_reader.cpp resolves
// `ctx.pending_sst_cells` in its own step 6, then registers spills in
// step 6b): an SST-typed phantom cell inside a spill footprint must
// capture its fully-resolved text, not the unresolved `Text("")`
// placeholder `read_sheet_data` writes while SST resolution is still
// pending. Registering spills before resolving SST would freeze that
// placeholder into the region permanently.
TEST(SheetReader, SpillPhantomCapturesTheSstResolvedValueNotThePlaceholder) {
  const char* xml =
      "<worksheet><sheetData>"
      "<row r=\"1\"><c r=\"A1\"><f t=\"array\" ref=\"A1:B1\">1</f><v>1</v></c>"
      "<c r=\"B1\" t=\"s\"><v>0</v></c></row>"
      "</sheetData></worksheet>";
  pugi::xml_document doc;
  ASSERT_TRUE(doc.load_string(xml));

  Workbook wb = Workbook::create();
  SheetReadContext ctx;
  std::deque<std::string> text_storage;
  ASSERT_TRUE(static_cast<bool>(read_sheet_data(doc, 0U, wb, ctx, text_storage)));

  ASSERT_EQ(ctx.pending_sst_cells.size(), 1U);
  const std::vector<std::string_view> sst_entries = {"resolved"};
  for (const auto& triple : ctx.pending_sst_cells) {
    wb.sheet(0).set_cell_cached_value_borrowed(std::get<0>(triple), std::get<1>(triple),
                                               Value::text(sst_entries.at(std::get<2>(triple))));
  }
  ASSERT_TRUE(static_cast<bool>(RegisterArraySpills(wb.sheet(0), ctx.array_anchors)));

  const SpillRegion* region = wb.sheet(0).spill_region_at_anchor(0U, 0U);
  ASSERT_NE(region, nullptr);
  ASSERT_EQ(region->cells.size(), 2U);
  ASSERT_TRUE(region->cells[1].is_text());
  EXPECT_EQ(region->cells[1].as_text(), "resolved");
}

TEST(SheetReader, RejectsOutOfRangeSheetIndex) {
  pugi::xml_document doc;
  ASSERT_TRUE(doc.load_string("<worksheet><sheetData/></worksheet>"));
  Workbook wb = Workbook::create();
  SheetReadContext ctx;
  std::deque<std::string> text_storage;
  auto rs = read_sheet_data(doc, /*sheet_index=*/5U, wb, ctx, text_storage);
  ASSERT_FALSE(static_cast<bool>(rs));
  EXPECT_EQ(rs.error().code, FormulonErrorCode::kInvalidArgument);
}

TEST(SheetReader, MalformedCellPropagates) {
  // <c r="A0"> — row 0 is invalid.
  const char* xml =
      "<worksheet><sheetData>"
      "<row r=\"1\"><c r=\"A0\"><v>1</v></c></row>"
      "</sheetData></worksheet>";
  pugi::xml_document doc;
  ASSERT_TRUE(doc.load_string(xml));

  Workbook wb = Workbook::create();
  SheetReadContext ctx;
  std::deque<std::string> text_storage;
  auto rs = read_sheet_data(doc, 0U, wb, ctx, text_storage);
  ASSERT_FALSE(static_cast<bool>(rs));
  EXPECT_EQ(rs.error().code, FormulonErrorCode::kIoSheetCorrupt);
}

// `ST_PaneState` has three values and two of them freeze. A sheet saved
// with a movable split position spells its frozen pane `frozenSplit`;
// reading it as unfrozen would scroll the header rows away in a host UI.
TEST(SheetReader, FrozenSplitPaneIsFrozen) {
  const char* xml =
      "<worksheet><sheetViews><sheetView workbookViewId=\"0\">"
      "<pane xSplit=\"2\" ySplit=\"1\" topLeftCell=\"C2\" activePane=\"bottomRight\" state=\"frozenSplit\"/>"
      "</sheetView></sheetViews><sheetData/></worksheet>";
  pugi::xml_document doc;
  ASSERT_TRUE(doc.load_string(xml));

  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(read_sheet_view_and_layout(doc, 0U, wb, nullptr)));
  EXPECT_EQ(wb.sheet(0).view().freeze_rows, 1U);
  EXPECT_EQ(wb.sheet(0).view().freeze_cols, 2U);
}

// The third `ST_PaneState` value is a plain split, which freezes nothing.
TEST(SheetReader, SplitPaneIsNotFrozen) {
  const char* xml =
      "<worksheet><sheetViews><sheetView workbookViewId=\"0\">"
      "<pane xSplit=\"2000\" ySplit=\"1000\" state=\"split\"/>"
      "</sheetView></sheetViews><sheetData/></worksheet>";
  pugi::xml_document doc;
  ASSERT_TRUE(doc.load_string(xml));

  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(read_sheet_view_and_layout(doc, 0U, wb, nullptr)));
  EXPECT_EQ(wb.sheet(0).view().freeze_rows, 0U);
  EXPECT_EQ(wb.sheet(0).view().freeze_cols, 0U);
}

// A `<c s="...">` naming an xf the styles part does not define resolves
// to the default record, so every cell of a workbook that loaded can be
// looked up in `cell_xfs` and a save re-emits nothing dangling.
TEST(SheetReader, CellStyleIndexPastCellXfsFallsBackToDefault) {
  const char* xml =
      "<worksheet><sheetData>"
      "<row r=\"1\"><c r=\"A1\" s=\"1\"><v>1</v></c><c r=\"B1\" s=\"900\"><v>2</v></c></row>"
      "</sheetData></worksheet>";
  pugi::xml_document doc;
  ASSERT_TRUE(doc.load_string(xml));

  Workbook wb = Workbook::create();
  StylesTable styles;
  styles.cell_xfs.resize(2);  // valid indices are 0 and 1
  wb.set_styles(std::move(styles));

  SheetReadContext ctx;
  std::deque<std::string> text_storage;
  ASSERT_TRUE(static_cast<bool>(read_sheet_data(doc, 0U, wb, ctx, text_storage)));

  const Sheet& sheet = wb.sheet(0);
  ASSERT_NE(sheet.cell_at(0U, 0U), nullptr);
  ASSERT_NE(sheet.cell_at(0U, 1U), nullptr);
  EXPECT_EQ(sheet.cell_at(0U, 0U)->xf_index, 1U);
  EXPECT_LT(sheet.cell_at(0U, 1U)->xf_index, wb.styles().cell_xfs.size());
  EXPECT_EQ(sheet.cell_at(0U, 1U)->xf_index, 0U);
}

// A row holding only its two far-apart ends stores two cells, not the span
// between them.
TEST(SheetReader, WideSparseStyledRowStoresOnlyWrittenCells) {
  const char* xml =
      "<worksheet><sheetData>"
      "<row r=\"1\"><c r=\"A1\" s=\"1\"><v>1</v></c><c r=\"XFD1\" s=\"1\"><v>2</v></c></row>"
      "</sheetData></worksheet>";
  pugi::xml_document doc;
  ASSERT_TRUE(doc.load_string(xml));

  Workbook wb = Workbook::create();
  SheetReadContext ctx;
  std::deque<std::string> text_storage;
  ReadDiagnostics diagnostics;
  auto rs = read_sheet_data(doc, 0U, wb, ctx, text_storage, &diagnostics, /*max_cell_bytes=*/1000U);
  ASSERT_TRUE(static_cast<bool>(rs)) << rs.error().message();
  EXPECT_EQ(wb.sheet(0).cell_count(), 2U);
}

// The budget bounds real cells: 12 distinct coordinates exceed 1000 bytes.
TEST(SheetReader, ManyRealCellsRejectedOverCellBudget) {
  std::string xml = "<worksheet><sheetData><row r=\"1\">";
  for (char col = 'A'; col < 'A' + 12; ++col) {
    xml += "<c r=\"";
    xml += col;
    xml += "1\"><v>1</v></c>";
  }
  xml += "</row></sheetData></worksheet>";
  pugi::xml_document doc;
  ASSERT_TRUE(doc.load_string(xml.c_str()));

  Workbook wb = Workbook::create();
  SheetReadContext ctx;
  std::deque<std::string> text_storage;
  ReadDiagnostics diagnostics;
  auto rs = read_sheet_data(doc, 0U, wb, ctx, text_storage, &diagnostics, /*max_cell_bytes=*/1000U);
  ASSERT_FALSE(static_cast<bool>(rs));
  EXPECT_EQ(rs.error().code, FormulonErrorCode::kSecurityResourceLimit);
}

// One row of 11 numbers costs the row node and 11 cells exactly; a byte less
// refuses the last cell with the per-coordinate context.
TEST(SheetReader, RowNodeAndCellsChargeTheBudgetExactly) {
  std::string xml = "<worksheet><sheetData><row r=\"1\">";
  for (char col = 'A'; col < 'A' + 11; ++col) {
    xml += "<c r=\"";
    xml += col;
    xml += "1\"><v>1</v></c>";
  }
  xml += "</row></sheetData></worksheet>";
  pugi::xml_document doc;
  ASSERT_TRUE(doc.load_string(xml.c_str()));
  const std::uint64_t exact = kSheetLoadRowBytes + 11U * kSheetLoadCellBytes;

  Workbook fits = Workbook::create();
  SheetReadContext fits_ctx;
  std::deque<std::string> fits_storage;
  ASSERT_TRUE(static_cast<bool>(read_sheet_data(doc, 0U, fits, fits_ctx, fits_storage, nullptr, exact)));
  EXPECT_EQ(fits.sheet(0).cell_count(), 11U);

  Workbook over = Workbook::create();
  SheetReadContext over_ctx;
  std::deque<std::string> over_storage;
  auto rs = read_sheet_data(doc, 0U, over, over_ctx, over_storage, nullptr, exact - 1U);
  ASSERT_FALSE(static_cast<bool>(rs));
  EXPECT_EQ(rs.error().code, FormulonErrorCode::kSecurityResourceLimit);
  EXPECT_EQ(rs.error().context().rfind("part=sheet_load_bytes requested=", 0), 0U) << rs.error().context();
  EXPECT_NE(rs.error().context().find(" context=sheet_reader row=0 col=10"), std::string::npos) << rs.error().context();
}

// An inline string's kana and formatted runs are charged with the cell that holds them, on both parse paths.
TEST(SheetReader, InlineStringRunsAreCharged) {
  const std::string xml =
      "<worksheet><sheetData><row r=\"1\"><c r=\"A1\" t=\"inlineStr\"><is><r><t>a</t></r>"
      "<r><rPr><b/><sz val=\"11\"/><rFont val=\"Arial\"/></rPr><t>b</t></r>"
      "<rPh sb=\"0\" eb=\"1\"><t>kana</t></rPh></is></c></row></sheetData></worksheet>";
  pugi::xml_document doc;
  ASSERT_TRUE(doc.load_string(xml.c_str()));
  const std::uint64_t runs = sizeof(CellTextRuns) + sizeof(PhoneticRun) + std::string("kana").size() +
                             2U * sizeof(TextRun) + std::string("ab").size() + std::string("Arial").size();
  const std::uint64_t exact = kSheetLoadRowBytes + kSheetLoadCellBytes + runs;
  for (const bool sax : {false, true}) {
    SCOPED_TRACE(sax ? "sax" : "dom");
    const auto read = [&](Workbook& wb, std::uint64_t max_cell_bytes) {
      SheetReadContext ctx;
      if (sax) {
        const ByteSpan bytes{reinterpret_cast<const std::uint8_t*>(xml.data()), xml.size()};
        return read_sheet_data_sax(bytes, 0U, wb, ctx, wb.mutable_text_storage(), nullptr, max_cell_bytes);
      }
      return read_sheet_data(doc, 0U, wb, ctx, wb.mutable_text_storage(), nullptr, max_cell_bytes);
    };
    Workbook fits = Workbook::create();
    ASSERT_TRUE(static_cast<bool>(read(fits, exact)));
    const Cell* cell = fits.sheet(0).cell_at(0U, 0U);
    ASSERT_NE(cell, nullptr);
    EXPECT_EQ(cell->phonetic_runs().size(), 1U);
    EXPECT_EQ(cell->format_runs().size(), 2U);

    Workbook over = Workbook::create();
    auto refused = read(over, exact - 1U);
    ASSERT_FALSE(static_cast<bool>(refused));
    EXPECT_EQ(refused.error().code, FormulonErrorCode::kSecurityResourceLimit);
  }
}

// A shared-formula follower's text is not in the file, so each copy is charged; the master's is not.
TEST(SheetReader, SharedFormulaFollowerTextIsCharged) {
  const std::string xml =
      "<worksheet><sheetData>"
      "<row r=\"1\"><c r=\"B1\"><f t=\"shared\" ref=\"B1:B3\" si=\"0\">SUM(D1:F1)</f></c></row>"
      "<row r=\"2\"><c r=\"B2\"><f t=\"shared\" si=\"0\"/></c></row>"
      "<row r=\"3\"><c r=\"B3\"><f t=\"shared\" si=\"0\"/></c></row>"
      "</sheetData></worksheet>";
  pugi::xml_document doc;
  ASSERT_TRUE(doc.load_string(xml.c_str()));
  const std::uint64_t exact = 3U * (kSheetLoadRowBytes + kSheetLoadCellBytes) + 2U * std::string("=SUM(D2:F2)").size();
  for (const bool sax : {false, true}) {
    SCOPED_TRACE(sax ? "sax" : "dom");
    const auto read = [&](Workbook& wb, std::uint64_t max_cell_bytes) {
      SheetReadContext ctx;
      if (sax) {
        const ByteSpan bytes{reinterpret_cast<const std::uint8_t*>(xml.data()), xml.size()};
        return read_sheet_data_sax(bytes, 0U, wb, ctx, wb.mutable_text_storage(), nullptr, max_cell_bytes);
      }
      return read_sheet_data(doc, 0U, wb, ctx, wb.mutable_text_storage(), nullptr, max_cell_bytes);
    };
    Workbook fits = Workbook::create();
    ASSERT_TRUE(static_cast<bool>(read(fits, exact)));
    const Cell* cell = fits.sheet(0).cell_at(2U, 1U);
    ASSERT_NE(cell, nullptr);
    EXPECT_EQ(cell->formula_text, "=SUM(D3:F3)");

    Workbook over = Workbook::create();
    auto refused = read(over, exact - 1U);
    ASSERT_FALSE(static_cast<bool>(refused));
    EXPECT_EQ(refused.error().code, FormulonErrorCode::kSecurityResourceLimit);
    EXPECT_NE(refused.error().context().find(" row=2 col=1"), std::string::npos) << refused.error().context();
  }
}

// Formatted blanks are style runs, never cells: two non-adjacent ones cost the
// row node and two runs.
TEST(SheetReader, FormattedBlanksChargeTheRowNodeAndEachRun) {
  const char* xml =
      "<worksheet><sheetData>"
      "<row r=\"1\"><c r=\"A1\" s=\"1\"/><c r=\"C1\" s=\"1\"/></row>"
      "</sheetData></worksheet>";
  pugi::xml_document doc;
  ASSERT_TRUE(doc.load_string(xml));
  const std::uint64_t exact = kSheetLoadRowBytes + 2U * kSheetLoadRunBytes;

  Workbook fits = Workbook::create();
  fits.mutable_styles().cell_xfs.resize(2U);
  SheetReadContext fits_ctx;
  std::deque<std::string> fits_storage;
  ASSERT_TRUE(static_cast<bool>(read_sheet_data(doc, 0U, fits, fits_ctx, fits_storage, nullptr, exact)));
  EXPECT_EQ(fits.sheet(0).cell_at(0U, 2U), nullptr);
  ASSERT_TRUE(fits.sheet(0).cell_style_at(0U, 2U).has_value());
  EXPECT_EQ(fits.sheet(0).cell_style_at(0U, 2U)->xf, 1U);

  Workbook over = Workbook::create();
  over.mutable_styles().cell_xfs.resize(2U);
  SheetReadContext over_ctx;
  std::deque<std::string> over_storage;
  auto rs = read_sheet_data(doc, 0U, over, over_ctx, over_storage, nullptr, exact - 1U);
  ASSERT_FALSE(static_cast<bool>(rs));
  EXPECT_EQ(rs.error().code, FormulonErrorCode::kSecurityResourceLimit);
  EXPECT_EQ(rs.error().context().rfind("part=sheet_load_bytes requested=", 0), 0U) << rs.error().context();
  EXPECT_NE(rs.error().context().find(" context=sheet_reader row=0 col=2"), std::string::npos) << rs.error().context();
}

// Bare `<c>` elements load as explicit-default style runs, charged as one row
// node and two runs; with no row or column format the blank-slot rule then
// leaves nothing, not even the row node.
TEST(SheetReader, BareCellsFitTheBudgetAndLeaveNothingWithoutAnAxisFormat) {
  const char* xml =
      "<worksheet><sheetData>"
      "<row r=\"1\"><c r=\"A1\"/><c r=\"XFD1\"/></row>"
      "</sheetData></worksheet>";
  pugi::xml_document doc;
  ASSERT_TRUE(doc.load_string(xml));

  Workbook wb = Workbook::create();
  SheetReadContext ctx;
  std::deque<std::string> text_storage;
  auto rs = read_sheet_data(doc, 0U, wb, ctx, text_storage, /*diagnostics=*/nullptr, /*max_cell_bytes=*/1000U);
  ASSERT_TRUE(static_cast<bool>(rs)) << rs.error().message();
  wb.sheet(0).apply_blank_slot_rule();
  EXPECT_EQ(wb.sheet(0).cell_count(), 0U);
  EXPECT_TRUE(wb.sheet(0).rows().empty());
}

/// The stored columns of `row`, ascending.
std::vector<std::uint32_t> StoredColumns(const Sheet& sheet, std::uint32_t row) {
  std::vector<std::uint32_t> cols;
  if (const auto it = sheet.rows().find(row); it != sheet.rows().end()) {
    for (const auto& [col, cell] : it->second) {
      (void)cell;
      cols.push_back(col);
    }
  }
  return cols;
}

// Literals written straight into the row store keep every outcome of the general writes: a duplicate `<c>`, a
// formatted blank over a literal, a literal over a style run, out-of-order cells and rows, and an explicit `s="0"`.
TEST(SheetReader, LiteralCellsKeepColumnOrderStylesAndDuplicates) {
  const std::string xml =
      "<worksheet><sheetData><row r=\"1\">"
      "<c r=\"C1\" s=\"1\"><v>3</v></c><c r=\"A1\"><v>1</v></c><c r=\"B1\" s=\"2\"><v>2</v></c>"
      "<c r=\"A1\" s=\"3\"><v>9</v></c><c r=\"B1\"><v>8</v></c><c r=\"C1\" s=\"2\"/>"
      "<c r=\"E1\" s=\"3\"/><c r=\"E1\"><v>5</v></c><c r=\"F1\" s=\"1\"/><c r=\"F1\" s=\"2\"><v>6</v></c>"
      "<c r=\"G1\" s=\"0\"><v>7</v></c></row>"
      "<row r=\"3\"><c r=\"B3\"><v>30</v></c><c r=\"A3\"><v>31</v></c></row>"
      "<row r=\"2\"><c r=\"A2\" s=\"1\"><v>20</v></c></row>"
      "</sheetData></worksheet>";
  struct Expect {
    std::uint32_t row;
    std::uint32_t col;
    double value;
    std::uint32_t xf;
    bool explicit_xf;
  };
  const Expect cells[] = {{0, 0, 9, 3, true},   {0, 1, 8, 2, true},   {0, 2, 3, 2, true},
                          {0, 4, 5, 3, true},   {0, 5, 6, 2, true},   {0, 6, 7, 0, true},
                          {2, 0, 31, 0, false}, {2, 1, 30, 0, false}, {1, 0, 20, 1, true}};
  for (const bool sax : {false, true}) {
    SCOPED_TRACE(sax ? "sax" : "dom");
    Workbook wb = Workbook::create();
    wb.mutable_styles().cell_xfs.resize(4U);
    SheetReadContext ctx;
    std::deque<std::string> text_storage;
    if (sax) {
      const ByteSpan span{reinterpret_cast<const std::uint8_t*>(xml.data()), xml.size()};
      ASSERT_TRUE(static_cast<bool>(read_sheet_data_sax(span, 0U, wb, ctx, text_storage)));
    } else {
      pugi::xml_document doc;
      ASSERT_TRUE(doc.load_string(xml.c_str()));
      ASSERT_TRUE(static_cast<bool>(read_sheet_data(doc, 0U, wb, ctx, text_storage)));
    }
    const Sheet& sheet = wb.sheet(0);
    EXPECT_EQ(StoredColumns(sheet, 0U), (std::vector<std::uint32_t>{0, 1, 2, 4, 5, 6}));
    EXPECT_EQ(StoredColumns(sheet, 1U), (std::vector<std::uint32_t>{0}));
    EXPECT_EQ(StoredColumns(sheet, 2U), (std::vector<std::uint32_t>{0, 1}));
    for (const Expect& e : cells) {
      const Cell* cell = sheet.cell_at(e.row, e.col);
      ASSERT_NE(cell, nullptr) << e.row << "," << e.col;
      EXPECT_EQ(cell->cached_value, Value::number(e.value)) << e.row << "," << e.col;
      EXPECT_EQ(cell->xf_index, e.xf) << e.row << "," << e.col;
      EXPECT_EQ(cell->has_explicit_xf, e.explicit_xf) << e.row << "," << e.col;
    }
    EXPECT_TRUE(sheet.rows().find(0U)->second.runs().empty());
  }
}

}  // namespace
}  // namespace io
}  // namespace formulon
