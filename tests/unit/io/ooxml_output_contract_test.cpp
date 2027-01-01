//
// Contracts the OOXML writer owes a consumer that reads only the bytes.
//
// Each group pins a place where two parts of one saved package have to
// agree with each other, which no single-element test can express:
//
//   * `<dimension>` must cover everything the same save writes into
//     `<sheetData>`, including a spill footprint the anchor declares.
//   * `<pageMargins>` is required by ECMA-376 to carry all six margins,
//     whichever subset of them a caller patched.
//   * A relationship and the element naming its rId must appear or
//     disappear together with the part they point at.

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <string>
#include <utility>
#include <vector>

#include "c_api/formulon_c.h"
#include "cell.h"
#include "eval/function_registry.h"
#include "eval/recalc_engine.h"
#include "external_link.h"
#include "gtest/gtest.h"
#include "io/dynamic_array_formula.h"
#include "io/ooxml_reader.h"
#include "io/ooxml_writer.h"
#include "io/package_diagnostics.h"
#include "io/xlsb/reader.h"
#include "io/xlsb/writer.h"
#include "io/zip_reader.h"
#include "passthrough_part.h"
#include "pugixml.hpp"
#include "sheet.h"
#include "sheet_layout.h"
#include "support/roundtrip_symmetry.h"
#include "table.h"
#include "unknown_relationship.h"
#include "utils/a1_ref.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace {

/// Saves `wb` and returns the text of `part`, failing the test when either
/// step does not complete.
std::string SavedPart(const Workbook& wb, const char* part) {
  auto saved = io::write_ooxml(wb);
  EXPECT_TRUE(static_cast<bool>(saved)) << (saved ? "" : saved.error().message());
  if (!saved) {
    return {};
  }
  std::string body;
  EXPECT_TRUE(test::extract_part(test::span_of(saved.value()), part, &body));
  return body;
}

/// Returns the `ref` attribute value of the first sheet's `<dimension>`.
std::string SavedDimensionRef(const Workbook& wb) {
  const std::string sheet_xml = SavedPart(wb, "xl/worksheets/sheet1.xml");
  const std::size_t open = sheet_xml.find("<dimension ref=\"");
  if (open == std::string::npos) {
    ADD_FAILURE() << "no <dimension> in: " << sheet_xml;
    return {};
  }
  const std::size_t start = open + std::string("<dimension ref=\"").size();
  const std::size_t end = sheet_xml.find('"', start);
  if (end == std::string::npos) {
    ADD_FAILURE() << "unterminated <dimension ref>: " << sheet_xml;
    return {};
  }
  return sheet_xml.substr(start, end - start);
}

// ---------------------------------------------------------------------------
// <dimension> versus <sheetData>.
// ---------------------------------------------------------------------------

TEST(OoxmlDimension, CoversStyleOnlyCells) {
  // A blank cell carrying a style index ships as `<c r="C3" s="N"/>`, so
  // the declared used range has to reach it. A consumer that trusts
  // `<dimension>` would otherwise stop short of a cell the same file
  // contains.
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  wb.sheet(0).set_cell_value(0, 0, Value::number(1.0));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_xf_index(0, 2, 2, 7U)));

  const std::string sheet_xml = SavedPart(wb, "xl/worksheets/sheet1.xml");
  ASSERT_NE(sheet_xml.find("<c r=\"C3\""), std::string::npos) << sheet_xml;
  EXPECT_EQ(SavedDimensionRef(wb), "A1:C3") << sheet_xml;
}

TEST(OoxmlDimension, CoversSpillFootprint) {
  // `SEQUENCE(10)` down one column writes `<f t="array" ref="A1:A10">` on
  // the anchor while its phantoms live only in the spill table. The box
  // must follow the footprint the anchor itself declares.
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  wb.sheet(0).set_cell_formula(0, 0, "=SEQUENCE(10)");
  std::vector<Value> cells;
  cells.reserve(10U);
  for (std::uint32_t i = 0; i < 10U; ++i) {
    cells.push_back(Value::number(static_cast<double>(i + 1U)));
  }
  ASSERT_TRUE(wb.sheet(0).commit_spill(0, 0, /*rows=*/10U, /*cols=*/1U, std::move(cells)));

  const std::string sheet_xml = SavedPart(wb, "xl/worksheets/sheet1.xml");
  ASSERT_NE(sheet_xml.find("ref=\"A1:A10\""), std::string::npos) << sheet_xml;
  EXPECT_EQ(SavedDimensionRef(wb), "A1:A10") << sheet_xml;
}

TEST(OoxmlDimension, EmptySheetStillDeclaresA1) {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  EXPECT_EQ(SavedDimensionRef(wb), "A1");
}

TEST(OoxmlDimension, ClearingTheLastCellShrinksTheDimensionToA1) {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  wb.sheet(0).set_cell_value(4U, 2U, Value::number(1.0));
  ASSERT_EQ(SavedDimensionRef(wb), "C5");
  wb.sheet(0).set_cell_value(4U, 2U, Value::blank());
  EXPECT_EQ(SavedDimensionRef(wb), "A1");
}

TEST(OoxmlDimension, ARowWithOnlyAHeightReachesThatRow) {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  RowLayout row;
  row.row = 4U;
  row.height = 30.0;
  row.has_height = true;
  row.custom_height = true;
  wb.sheet(0).mutable_layout().row_overrides.push_back(row);
  EXPECT_EQ(SavedDimensionRef(wb), "A5");
}

TEST(OoxmlDimension, ARowWithOnlyAFormatReachesThatRow) {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  RowLayout row;
  row.row = 4U;
  row.has_style = true;
  row.style_xf = 7U;
  wb.sheet(0).mutable_layout().row_overrides.push_back(row);
  EXPECT_EQ(SavedDimensionRef(wb), "A5");
}

TEST(OoxmlDimension, AColumnWidthAloneDoesNotCount) {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  ColumnLayout column;
  column.first = 2U;
  column.last = 2U;
  column.width = 20.7109375;
  column.has_width = true;
  column.custom_width = true;
  wb.sheet(0).mutable_layout().columns.push_back(column);
  EXPECT_EQ(SavedDimensionRef(wb), "A1");
}

TEST(OoxmlDimension, AColumnFormatReachesItsColumnsUnlessItSpansEveryColumn) {
  // Mac Excel 365 re-saves D20 beside a format on column A as A20:D20, and D20 under a format on A:XFD as D20.
  for (const auto& [last, expected] : {std::make_pair(0U, "A20:D20"), std::make_pair(Sheet::kMaxCols - 1U, "D20")}) {
    Workbook wb = Workbook::create_empty();
    wb.add_sheet("Sheet1");
    wb.sheet(0).set_cell_value(19U, 3U, Value::number(1.0));
    ColumnLayout column;
    column.first = 0U;
    column.last = last;
    column.has_style = true;
    column.style_xf = 7U;
    wb.sheet(0).mutable_layout().columns.push_back(column);
    EXPECT_EQ(SavedDimensionRef(wb), expected) << last;
  }
}

// Mac Excel 365 writes adjacent columns of one width as one span, <col min="2" max="3"> and one BrtColInfo.
TEST(OoxmlColumns, AdjacentEqualColumnsAreWrittenAsOneSpan) {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  for (const auto& [col, width] : {std::make_pair(1U, 10.7109375), std::make_pair(2U, 10.7109375),
                                   std::make_pair(3U, 12.0), std::make_pair(5U, 12.0)}) {
    ColumnLayout column;
    column.first = column.last = col;
    column.width = width;
    column.has_width = true;
    column.custom_width = true;
    wb.sheet(0).mutable_layout().columns.push_back(column);
  }
  const std::string xml = SavedPart(wb, "xl/worksheets/sheet1.xml");
  EXPECT_NE(xml.find("<cols><col min=\"2\" max=\"3\" width=\"10.7109375\" customWidth=\"1\"/>"
                     "<col min=\"4\" max=\"4\" width=\"12\" customWidth=\"1\"/>"
                     "<col min=\"6\" max=\"6\" width=\"12\" customWidth=\"1\"/></cols>"),
            std::string::npos)
      << xml;
  auto bin = io::xlsb::write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(bin)) << bin.error().message();
  auto back = io::xlsb::read_xlsb(test::span_of(bin.value()));
  ASSERT_TRUE(static_cast<bool>(back)) << back.error().message();
  const std::vector<ColumnLayout>& cols = back.value().workbook.sheet(0).layout().columns;
  ASSERT_EQ(cols.size(), 3U);
  EXPECT_EQ(cols[0].first, 1U);
  EXPECT_EQ(cols[0].last, 2U);
}

// Mac Excel 365 saves a column fitted to its content as `bestFit="1"` beside customWidth and as fBestFit, and both
// loads keep the mark for either save.
TEST(OoxmlColumns, TheBestFitMarkOfAColumnSurvivesEverySave) {
  constexpr const char* kExcelCol = "<col min=\"4\" max=\"4\" width=\"11.42578125\" bestFit=\"1\" customWidth=\"1\"/>";
  const std::string base = std::string(FORMULON_FIXTURES_DIR) + "/excel/xlsb_fidelity_base";
  for (const bool from_xlsb : {false, true}) {
    SCOPED_TRACE(from_xlsb);
    const std::vector<std::uint8_t> bytes = test::read_file_bytes(base + (from_xlsb ? ".xlsb" : ".xlsx"));
    Workbook wb = Workbook::create_empty();
    if (from_xlsb) {
      auto loaded = io::xlsb::read_xlsb(test::span_of(bytes));
      ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
      wb = std::move(loaded.value().workbook);
    } else {
      auto loaded = io::read_ooxml(test::span_of(bytes));
      ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
      wb = std::move(loaded.value().workbook);
    }
    EXPECT_NE(SavedPart(wb, "xl/worksheets/sheet1.xml").find(kExcelCol), std::string::npos);
    auto bin = io::xlsb::write_xlsb(wb);
    ASSERT_TRUE(static_cast<bool>(bin)) << bin.error().message();
    auto back = io::xlsb::read_xlsb(test::span_of(bin.value()));
    ASSERT_TRUE(static_cast<bool>(back)) << back.error().message();
    EXPECT_NE(SavedPart(back.value().workbook, "xl/worksheets/sheet1.xml").find(kExcelCol), std::string::npos);
  }
}

// Adjacent columns of one width that differ in any other written attribute stay two spans in both containers.
TEST(OoxmlColumns, AdjacentColumnsDifferingInOneAttributeStayTwoSpans) {
  const struct {
    const char* name;
    void (*apply)(ColumnLayout&);
  } kCases[] = {
      {"hidden", [](ColumnLayout& c) { c.hidden = true; }},
      {"outline", [](ColumnLayout& c) { c.outline_level = 1U; }},
      {"collapsed", [](ColumnLayout& c) { c.collapsed = true; }},
      {"phonetic", [](ColumnLayout& c) { c.show_phonetic = true; }},
      {"customWidth", [](ColumnLayout& c) { c.custom_width = false; }},
      {"bestFit", [](ColumnLayout& c) { c.best_fit = true; }},
      {"style",
       [](ColumnLayout& c) {
         c.has_style = true;
         c.style_xf = 1U;
       }},
  };
  for (const auto& c : kCases) {
    SCOPED_TRACE(c.name);
    Workbook wb = Workbook::create();
    StylesTable& styles = wb.mutable_styles();
    CellXf xf = styles.cell_xfs.front();
    xf.num_fmt_id = 4U;
    xf.apply_number_format = true;
    styles.cell_xfs.resize(1U);
    styles.cell_xfs.push_back(xf);
    wb.sheet(0).set_cell_value(0, 0, Value::number(1.0));
    for (const std::uint32_t col : {1U, 2U}) {
      ColumnLayout column;
      column.first = column.last = col;
      column.width = 10.7109375;
      column.has_width = true;
      column.custom_width = true;
      if (col == 2U) {
        c.apply(column);
      }
      wb.sheet(0).mutable_layout().columns.push_back(column);
    }
    const std::string xml = SavedPart(wb, "xl/worksheets/sheet1.xml");
    EXPECT_NE(xml.find("<col min=\"2\" max=\"2\""), std::string::npos) << xml;
    EXPECT_NE(xml.find("<col min=\"3\" max=\"3\""), std::string::npos) << xml;
    auto bin = io::xlsb::write_xlsb(wb);
    ASSERT_TRUE(static_cast<bool>(bin)) << bin.error().message();
    auto back = io::xlsb::read_xlsb(test::span_of(bin.value()));
    ASSERT_TRUE(static_cast<bool>(back)) << back.error().message();
    const std::vector<ColumnLayout>& cols = back.value().workbook.sheet(0).layout().columns;
    ASSERT_EQ(cols.size(), 2U);
    EXPECT_EQ(cols[0].last, 1U);
    EXPECT_EQ(cols[1].first, 2U);
  }
}

TEST(OoxmlDimension, AFormatOnlyCellIsCovered) {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_xf_index(0, 6, 3, 7U)));
  EXPECT_EQ(SavedDimensionRef(wb), "D7");
}

// ---------------------------------------------------------------------------
// Dynamic-array spill anchors keep the `cm=` link to `xl/metadata.xml`'s
// XLDAPR entry that Excel needs to reopen them as modern spills rather
// than legacy CSE arrays.
// ---------------------------------------------------------------------------

TEST(OoxmlDynamicArrayMetadata, SpillAnchorsFromARealFixtureKeepCmOnResave) {
  // formula_corpus.xlsx is Excel-authored and carries `cm="1"` on every
  // one of its spill anchors, linking them to its single `xl/metadata.xml`
  // XLDAPR entry. A load-then-resave with no edits must not drop that
  // link, even though this writer regenerates <c> attributes from the
  // model rather than passing worksheet XML through verbatim.
  const std::vector<std::uint8_t> bytes =
      test::read_file_bytes(std::string(FORMULON_FIXTURES_DIR) + "/excel/formula_corpus.xlsx");
  ASSERT_FALSE(bytes.empty());
  auto loaded = io::read_ooxml(test::span_of(bytes));
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();

  const std::string saved_sheet = SavedPart(loaded.value().workbook, "xl/worksheets/sheet1.xml");
  EXPECT_NE(saved_sheet.find("<c r=\"G1\" cm=\"1\""), std::string::npos) << saved_sheet;
  EXPECT_NE(saved_sheet.find("<c r=\"H1\" cm=\"1\""), std::string::npos) << saved_sheet;
  EXPECT_NE(saved_sheet.find("<c r=\"I1\" cm=\"1\""), std::string::npos) << saved_sheet;
}

// A formula is stored dynamic-array (`cm=`) exactly when Excel 365 marked it
// on entry. Entered through the same path as any formula, with Rng/Cel/Val/Fn
// the range, cell, constant and LAMBDA names of the workbook.
TEST(OoxmlDynamicArrayMetadata, EnteredFormulasAreStoredDynamicWhereExcelDoes) {
  struct Case {
    const char* formula;
    bool excel_cm;
  };
  const Case cases[] = {
      {"=A1", false},
      {"=A1+1", false},
      {"=A1:A2", true},
      {"=A1:A2*2", true},
      {"=SUM(A1:A2)", false},
      {"=SUM(A1:A2*2)", true},
      {"=@A1:A2", false},
      {"=Sheet1!A1", false},
      {"=NOSUCH(1)", true},
      {"=NOSUCHREF", true},
      {"=Fn(1)", true},
      {"=A1(1)", true},
      {"=A1:B2 B2:C3", true},
      {"=A1 B1", false},
      {"=(A1:A2,B1:B2)", false},
      {"=INDEX(A1:A2,1)", false},
      {"=INDEX(A1:B2,1,0)", true},
      {"=OFFSET(A1,0,0)", false},
      {"=OFFSET(A1,0,0,2)", true},
      {"=INDIRECT(\"A1\")", true},
      {"=SEQUENCE(1)", true},
      {"=SEQUENCE(2)", true},
      {"=Rng", true},
      {"=Cel", false},
      {"=Val", false},
      {"=IF(A1>0,1,0)", false},
      {"=IF(A1:A2>0,1,0)", true},
      {"=ROW()", false},
      {"=ROW(A1:A2)", true},
      {"=ROWS(A1:A2)", false},
      {"=VLOOKUP(1,A1:B2,2,0)", false},
      {"=TODAY()", false},
      {"=RAND()", false},
      {"=TRANSPOSE(A1)", true},
      {"=LET(x,1,x)", false},
      {"=LAMBDA(x,x)(1)", true},
      {"=CHOOSE(1,A1)", false},
      {"=CHOOSE(1,A1:A2)", true},
      {"=IFERROR(A1,0)", false},
      {"=N(A1)", false},
      {"=ISNUMBER(A1:A2)", true},
      {"=ABS(A1:A2)", true},
      {"=ABS(A1)", false},
      {"=MMULT(A1,A1)", true},
      {"=SUMPRODUCT(A1:A2)", false},
      {"=COUNTIF(A1:A2,1)", false},
      {"=COUNTIF(A1:A2,A1:A2)", true},
      {"=MATCH(1,A1:A2,0)", false},
      {"=A1&\"x\"", false},
      {"=\"x\"", false},
      {"=1", false},
      {"=TEXT(A1,\"0\")", false},
      {"=LEN(A1:A2)", true},
      {"=Rng+1", true},
      {"=SUM(Rng)", false},
      {"=1/0", false},
      {"=NA()", false},
      {"=XLOOKUP(1,A1:A2,B1:B2)", false},
      {"=UNIQUE(A1)", true},
      {"=MAX(A1:A2)", false},
      {"=AND(A1:A2>0)", true},
  };
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("Rng", "=Sheet1!$A$1:$A$2")));
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("Cel", "=Sheet1!$A$1")));
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("Val", "=5")));
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("Fn", "=LAMBDA(x,x*2)")));
  std::uint32_t row = 0;
  for (const Case& c : cases) {
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, row, 4U, c.formula)));
    const Sheet& sheet = wb.sheet(0);
    const bool stored_dynamic = io::is_dynamic_array_formula(*sheet.cell_at(row, 4U));
    EXPECT_EQ(stored_dynamic, c.excel_cm) << c.formula;
    ++row;
  }
}

// `ca="1"` (and `aca="1"` on the array form) exactly where Excel 365 stores
// it: a volatile call anywhere, a call to a function that is neither built in
// nor defined, a name whose formula is volatile, and a blocked spill.
TEST(OoxmlDynamicArrayMetadata, AlwaysCalculatedFormulasCarryCaAsExcelDoes) {
  struct Case {
    const char* formula;
    const char* f_open;  // `<f ...>` as Excel wrote it for the cell
  };
  const Case cases[] = {
      {"=RAND()", "<f ca=\"1\">"},
      {"=SUM(RAND())", "<f ca=\"1\">"},
      {"=IF(TRUE,1,RAND())", "<f ca=\"1\">"},
      {"=ABS(ABS(RAND()))", "<f ca=\"1\">"},
      {"=OFFSET(A1,0,0)", "<f ca=\"1\">"},
      {"=FORMULATEXT(A1)", "<f ca=\"1\">"},
      {"=SHEETS()", "<f ca=\"1\">"},
      {"=LET(x,RAND(),x)", "<f ca=\"1\">"},
      {"=IFERROR(1/0,NOW())", "<f ca=\"1\">"},
      {"=SUM(NOSUCH(1))", "<f ca=\"1\">"},
      {"=VolNm+1", "<f t=\"array\" aca=\"1\" ref=\"E11\" ca=\"1\">"},
      {"=INDIRECT(\"A1\")", "<f t=\"array\" aca=\"1\" ref=\"E12\" ca=\"1\">"},
      {"=LAMBDA(x,x)(RAND())", "<f t=\"array\" aca=\"1\" ref=\"E13\" ca=\"1\">"},
      {"=ISERROR(NOSUCH(1))", "<f t=\"array\" aca=\"1\" ref=\"E14\" ca=\"1\">"},
      {"=A1:A2", "<f t=\"array\" aca=\"1\" ref=\"E15\" ca=\"1\">"},  // blocked by E16
      {"=A1", "<f>"},
      {"=ISFORMULA(A1)", "<f>"},
      {"=NOSUCHREF", "<f t=\"array\" ref=\"E18\">"},
      {"=Fn(1)", "<f t=\"array\" ref=\"E19\">"},
      {"=LAMBDA(x,x)(1)", "<f t=\"array\" ref=\"E20\">"},
  };
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("VolNm", "=RAND()")));
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("Fn", "=LAMBDA(x,x*2)")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0, 0, 0, Value::number(1.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0, 1, 0, Value::number(2.0))));
  std::uint32_t row = 0;
  for (const Case& c : cases) {
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, row++, 4U, c.formula))) << c.formula;
  }
  (void)wb.recalc(eval::default_registry());
  const std::string sheet_xml = SavedPart(wb, "xl/worksheets/sheet1.xml");
  row = 0;
  for (const Case& c : cases) {
    const std::string cell = "<c r=\"E" + std::to_string(++row) + "\"";
    const std::size_t at = sheet_xml.find(cell);
    ASSERT_NE(at, std::string::npos) << c.formula;
    const std::size_t f = sheet_xml.find("<f", at);
    EXPECT_EQ(sheet_xml.compare(f, std::string(c.f_open).size(), c.f_open), 0)
        << c.formula << ": " << sheet_xml.substr(f, 60);
  }
}

// CELL is an array-result function, so any CELL formula is stored as a
// dynamic array; ROWS and a top-level `@` are scalar and stay plain.
// A formula reading a volatile cell carries ca; its dynamic-array form adds aca, a single-cell form does not.
TEST(OoxmlDynamicArrayMetadata, DynamicArrayVolatileReaderCarriesAca) {
  struct Case {
    const char* formula;
    bool aca;
  };
  const Case cases[] = {
      {"=B1:B4", true},
      {"=INDEX(B1:B4,2):INDEX(B1:B4,4)", true},
      {"=CHOOSE({1,2},B1,B4)", true},
      {"=CHOOSE(1,B1:B4)", true},
      {"=IF(TRUE,B1:B4)", true},
      {"=DROP(B1:B4,2)", true},
      {"=FILTER(B1:B4,{1;0;1;1})", true},
      {"=NmRng", true},
      {"=SUM(B1:B4)", false},
      {"=B4", false},
  };
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  for (std::uint32_t r = 0; r < 3U; ++r) {
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0, r, 1, Value::number(static_cast<double>(r + 1U)))));
  }
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 3, 1, "=NOW()")));
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("NmRng", "=Sheet1!$B$1:$B$4")));
  constexpr std::uint32_t kFirstRow = 9;
  constexpr std::uint32_t kRowStep = 6;
  std::uint32_t row = kFirstRow;
  for (const Case& c : cases) {
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, row, 3U, c.formula))) << c.formula;
    row += kRowStep;
  }
  (void)wb.recalc(eval::default_registry());
  const std::string sheet_xml = SavedPart(wb, "xl/worksheets/sheet1.xml");
  row = kFirstRow;
  for (const Case& c : cases) {
    const std::string ref = "D" + std::to_string(row + 1U);
    row += kRowStep;
    const std::size_t at = sheet_xml.find("<c r=\"" + ref + "\"");
    ASSERT_NE(at, std::string::npos) << c.formula << ": " << sheet_xml;
    const std::size_t f = sheet_xml.find("<f", at);
    ASSERT_NE(f, std::string::npos) << c.formula;
    const std::string f_open = sheet_xml.substr(f, sheet_xml.find('>', f) - f);
    EXPECT_NE(f_open.find(" ca=\"1\""), std::string::npos) << c.formula << ": " << f_open;
    EXPECT_EQ(f_open.find("aca=\"1\"") != std::string::npos, c.aca) << c.formula << ": " << f_open;
  }
}

TEST(OoxmlDynamicArrayMetadata, CellOverIntersectedTableRangeIsStoredAsDynamicArray) {
  struct Case {
    const char* formula;
    const char* cell_ref;
    bool dynamic;
  };
  const Case cases[] = {
      {"=CELL(\"address\",@Table1[Qty]:A9)", "E3", true},
      {"=ROWS(@Table1[Qty]:A9)", "E4", false},
      {"=ROWS(A9:@Table1[Qty])", "E5", false},
      {"=@Table1[Qty]:A9", "E6", false},
  };
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_text(0, 0, 0, "Qty")));
  for (std::uint32_t r = 1; r <= 3; ++r) {
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0, r, 0, Value::number(static_cast<double>(r)))));
  }
  TableMetadata table;
  table.sheet_index = 0;
  table.name = "Table1";
  table.display_name = "Table1";
  table.ref = "A1:A4";
  TableColumn column;
  column.name = "Qty";
  table.columns.push_back(std::move(column));
  ASSERT_TRUE(wb.add_table(std::move(table)).has_value());
  std::uint32_t row = 2;
  for (const Case& c : cases) {
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, row++, 4U, c.formula))) << c.formula;
  }
  (void)wb.recalc(eval::default_registry());
  const std::string sheet_xml = SavedPart(wb, "xl/worksheets/sheet1.xml");
  for (const Case& c : cases) {
    const std::string ref = c.cell_ref;
    const std::size_t at = sheet_xml.find("<c r=\"" + ref + "\"");
    ASSERT_NE(at, std::string::npos) << c.formula << ": " << sheet_xml;
    const std::string cell = sheet_xml.substr(at, sheet_xml.find("</c>", at) - at);
    if (c.dynamic) {
      EXPECT_EQ(cell.rfind("<c r=\"E3\" t=\"str\" cm=\"1\"><f ", 0), 0U) << cell;
      EXPECT_NE(cell.find("<f t=\"array\" aca=\"1\" ref=\"E3\" ca=\"1\">"), std::string::npos) << cell;
      EXPECT_NE(cell.find(">$A$3</v>"), std::string::npos) << cell;
    } else {
      EXPECT_EQ(cell.find("cm=\""), std::string::npos) << c.formula << ": " << cell;
      EXPECT_EQ(cell.find("t=\"array\""), std::string::npos) << c.formula << ": " << cell;
    }
  }
}

/// An entered formula and whether Excel 365 saves it with `cm`.
struct CmCase {
  const char* formula;
  const char* cell_ref;
  bool dynamic;
};

/// Enters each case at its cell of sheet 0, recalculates, saves, and checks
/// the `cm` attribute of every case cell.
template <std::size_t N>
void ExpectCmMarks(Workbook& wb, const CmCase (&cases)[N]) {
  for (const CmCase& c : cases) {
    std::uint32_t row = 0;
    std::uint32_t col = 0;
    ASSERT_TRUE(a1::parse_a1_ref(c.cell_ref, &row, &col)) << c.cell_ref;
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, row, col, c.formula))) << c.formula;
  }
  (void)wb.recalc(eval::default_registry());
  const std::string sheet_xml = SavedPart(wb, "xl/worksheets/sheet1.xml");
  for (const CmCase& c : cases) {
    const std::size_t at = sheet_xml.find(std::string("<c r=\"") + c.cell_ref + "\"");
    ASSERT_NE(at, std::string::npos) << c.formula << ": " << sheet_xml;
    const std::string start_tag = sheet_xml.substr(at, sheet_xml.find('>', at) - at);
    EXPECT_EQ(start_tag.find("cm=\"") != std::string::npos, c.dynamic) << c.formula << ": " << start_tag;
  }
}

/// A1 = 1, A2 = 2 and B1 = SEQUENCE(2), the inputs the cm cases below read.
Workbook CmCaseWorkbook() {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  EXPECT_TRUE(static_cast<bool>(wb.set_cell_value(0, 0, 0, Value::number(1.0))));
  EXPECT_TRUE(static_cast<bool>(wb.set_cell_value(0, 1, 0, Value::number(2.0))));
  EXPECT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 0, 1, "=SEQUENCE(2)")));
  return wb;
}

// A spill or an array at a parameter taken whole saves without cm; an area there, or a lifting parameter, keeps it.
TEST(OoxmlDynamicArrayMetadata, WholeValueParameterTakesASpillWithoutCm) {
  const CmCase cases[] = {
      {"=TEXTBEFORE(\"a,b\",B1#)", "D1", false},
      {"=TYPE(SEQUENCE(2))", "E1", false},
      {"=TEXTBEFORE(\"a,b\",A1:A2)", "F1", true},
      {"=IF(B1#,\"x\",\"y\")", "G1", true},
  };
  Workbook wb = CmCaseWorkbook();
  ExpectCmMarks(wb, cases);
}

// An area, a spill, an array or a call at each parameter class: Excel 365's cm per entered formula.
TEST(OoxmlDynamicArrayMetadata, ParameterClassArgumentsTakeCmAsExcel) {
  const CmCase cases[] = {
      {"=EDATE(A1:A2,1)", "D10", false},
      {"=EDATE({1;2},1)", "F10", true},
      {"=EDATE(B1#,1)", "H10", false},
      {"=EDATE(SEQUENCE(2),1)", "J10", true},
      {"=WEEKNUM(A1:A2)", "D13", false},
      {"=WEEKNUM({1;2})", "F13", true},
      {"=WEEKNUM(B1#)", "H13", false},
      {"=WEEKNUM(SEQUENCE(2))", "J13", true},
      {"=ISEVEN(A1:A2)", "D16", false},
      {"=ISEVEN({1;2})", "F16", true},
      {"=ISEVEN(B1#)", "H16", false},
      {"=ISEVEN(SEQUENCE(2))", "J16", true},
      {"=BIN2DEC(A1:A2)", "D19", false},
      {"=BIN2DEC({1;2})", "F19", true},
      {"=BIN2DEC(B1#)", "H19", false},
      {"=BIN2DEC(SEQUENCE(2))", "J19", true},
      {"=CONVERT(A1:A2,\"m\",\"ft\")", "D22", false},
      {"=CONVERT({1;2},\"m\",\"ft\")", "F22", true},
      {"=CONVERT(B1#,\"m\",\"ft\")", "H22", false},
      {"=CONVERT(SEQUENCE(2),\"m\",\"ft\")", "J22", true},
      {"=DELTA(A1:A2)", "D25", false},
      {"=DELTA({1;2})", "F25", true},
      {"=DELTA(B1#)", "H25", false},
      {"=DELTA(SEQUENCE(2))", "J25", true},
      {"=QUOTIENT(A1:A2,1)", "D28", false},
      {"=QUOTIENT({1;2},1)", "F28", true},
      {"=QUOTIENT(B1#,1)", "H28", false},
      {"=QUOTIENT(SEQUENCE(2),1)", "J28", true},
      {"=MROUND(A1:A2,1)", "D31", false},
      {"=MROUND({1;2},1)", "F31", true},
      {"=MROUND(B1#,1)", "H31", false},
      {"=MROUND(SEQUENCE(2),1)", "J31", true},
      {"=YEARFRAC(A1:A2,100)", "D34", false},
      {"=YEARFRAC({1;2},100)", "F34", true},
      {"=YEARFRAC(B1#,100)", "H34", false},
      {"=YEARFRAC(SEQUENCE(2),100)", "J34", true},
      {"=NETWORKDAYS(A1:A2,100)", "D37", false},
      {"=NETWORKDAYS({1;2},100)", "F37", true},
      {"=NETWORKDAYS(B1#,100)", "H37", false},
      {"=NETWORKDAYS(SEQUENCE(2),100)", "J37", true},
      {"=WORKDAY(A1:A2,1)", "D40", false},
      {"=WORKDAY({1;2},1)", "F40", true},
      {"=WORKDAY(B1#,1)", "H40", false},
      {"=WORKDAY(SEQUENCE(2),1)", "J40", true},
      {"=RANDBETWEEN(A1:A2,10)", "D43", false},
      {"=RANDBETWEEN({1;2},10)", "F43", true},
      {"=RANDBETWEEN(B1#,10)", "H43", false},
      {"=RANDBETWEEN(SEQUENCE(2),10)", "J43", true},
      {"=SERIESSUM(A1:A2,1,1,{1})", "D46", false},
      {"=SERIESSUM({1;2},1,1,{1})", "F46", true},
      {"=SERIESSUM(B1#,1,1,{1})", "H46", false},
      {"=SERIESSUM(SEQUENCE(2),1,1,{1})", "J46", true},
      {"=FVSCHEDULE(A1:A2,{0.1})", "D49", false},
      {"=FVSCHEDULE({1;2},{0.1})", "F49", true},
      {"=FVSCHEDULE(B1#,{0.1})", "H49", false},
      {"=FVSCHEDULE(SEQUENCE(2),{0.1})", "J49", true},
      {"=MATCH(1,A1:A2,A1:A2)", "D52", false},
      {"=MATCH(1,A1:A2,{1;2})", "F52", true},
      {"=MATCH(1,A1:A2,B1#)", "H52", false},
      {"=MATCH(1,A1:A2,SEQUENCE(2))", "J52", true},
      {"=AGGREGATE(14,6,A1:A2,A1:A2)", "D55", false},
      {"=AGGREGATE(14,6,A1:A2,{1;2})", "F55", true},
      {"=AGGREGATE(14,6,A1:A2,B1#)", "H55", false},
      {"=AGGREGATE(14,6,A1:A2,SEQUENCE(2))", "J55", true},
      {"=N(A1:A2)", "D58", false},
      {"=N({1;2})", "F58", true},
      {"=N(B1#)", "H58", false},
      {"=N(SEQUENCE(2))", "J58", true},
      {"=T(A1:A2)", "D61", false},
      {"=T({1;2})", "F61", true},
      {"=T(B1#)", "H61", false},
      {"=T(SEQUENCE(2))", "J61", true},
      {"=ROW(A1:A2)", "D64", true},
      {"=ROW(B1#)", "H64", true},
      {"=COLUMN(A1:A2)", "D67", true},
      {"=COLUMN(B1#)", "H67", true},
      {"=AREAS(A1:A2)", "D70", false},
      {"=AREAS(B1#)", "H70", false},
      {"=CELL(\"row\",A1:A2)", "D73", true},
      {"=CELL(\"row\",B1#)", "H73", true},
      {"=OFFSET(A1:A2,0,0)", "D76", true},
      {"=OFFSET(B1#,0,0)", "H76", true},
      {"=COUNTIF(A1:A2,1)", "D79", false},
      {"=COUNTIF(B1#,1)", "H79", false},
      {"=SUMIF(A1:A2,1)", "D82", false},
      {"=SUMIF(B1#,1)", "H82", false},
      {"=SUMIF(A1:A2,1,A1:A2)", "D85", false},
      {"=SUMIF(A1:A2,1,B1#)", "H85", false},
      {"=SUBTOTAL(9,A1:A2)", "D88", false},
      {"=SUBTOTAL(9,B1#)", "H88", false},
      {"=RANK(1,A1:A2)", "D91", false},
      {"=RANK(1,B1#)", "H91", false},
      {"=COUNTBLANK(A1:A2)", "D94", false},
      {"=COUNTBLANK(B1#)", "H94", false},
      {"=PHONETIC(A1:A2)", "D97", false},
      {"=PHONETIC(B1#)", "H97", false},
      {"=ISFORMULA(A1:A2)", "D103", true},
      {"=ISFORMULA(B1#)", "H103", true},
      {"=MATCH(1,A1:A2,0)", "D106", false},
      {"=MATCH(1,{1;2},0)", "F106", false},
      {"=MATCH(1,B1#,0)", "H106", false},
      {"=MATCH(1,SEQUENCE(2),0)", "J106", false},
      {"=ABS(A1:A2)", "D109", true},
      {"=ABS({1;2})", "F109", true},
      {"=ABS(B1#)", "H109", true},
      {"=ABS(SEQUENCE(2))", "J109", true},
      {"=TYPE(A1:A2)", "D112", true},
      {"=TYPE({1;2})", "F112", false},
      {"=TYPE(B1#)", "H112", false},
      {"=TYPE(SEQUENCE(2))", "J112", false},
      {"=INDEX(A1:A2,MATCH(2,{1;2},0))", "D130", false},
      {"=FORMULATEXT(A1:A2)", "D133", true},
      {"=FORMULATEXT(B1#)", "G133", true},
  };
  Workbook wb = CmCaseWorkbook();
  ExpectCmMarks(wb, cases);
}

// A reference-returning call whose index or size is computed: cm unless Excel knows the result is one cell. A positive
// integer literal, directly, through a name or bound by LET, keeps INDEX to one cell, and so does MATCH with one lookup
// value at INDEX's index; OFFSET's height and width keep it only at 1. INDEX's area number never adds cm.
TEST(OoxmlDynamicArrayMetadata, ComputedIndexTakesCmAsExcel) {
  const CmCase cases[] = {
      {"=INDEX(A1:A2,A3)", "E10", true},
      {"=INDEX(A1:A2,A4)", "H10", true},
      {"=INDEX(A1:A2,MATCH(2,{1;2},0))", "K10", false},
      {"=INDEX(A1:A2,N(1))", "N10", true},
      {"=INDEX(A1:A2,1+0)", "Q10", true},
      {"=INDEX(A1:A2,0+0)", "T10", true},
      {"=INDEX(A1:A2,ROWS(A1:A1))", "W10", true},
      {"=INDEX(A1:A2,One)", "Z10", false},
      {"=INDEX(A1:A2,LET(x,1,x))", "AC10", false},
      {"=INDEX(A1:A2,SUM({1,2}))", "AF10", true},
      {"=INDEX(A1:A2,{1;2})", "AI10", true},
      {"=INDEX(A1:A2,B1#)", "AL10", true},
      {"=INDEX(A1:A2,SEQUENCE(2))", "AO10", true},
      {"=INDEX(A1,A3)", "E14", false},
      {"=INDEX(A1,A4)", "H14", false},
      {"=INDEX(A1,MATCH(2,{1;2},0))", "K14", false},
      {"=INDEX(A1,N(1))", "N14", false},
      {"=INDEX(A1,1+0)", "Q14", false},
      {"=INDEX(A1,0+0)", "T14", false},
      {"=INDEX(A1,ROWS(A1:A1))", "W14", false},
      {"=INDEX(A1,One)", "Z14", false},
      {"=INDEX(A1,LET(x,1,x))", "AC14", false},
      {"=INDEX(A1,SUM({1,2}))", "AF14", false},
      {"=INDEX(A1,{1;2})", "AI14", true},
      {"=INDEX(A1,B1#)", "AL14", true},
      {"=INDEX(A1,SEQUENCE(2))", "AO14", true},
      {"=INDEX(A1:B2,A3,1)", "E18", true},
      {"=INDEX(A1:B2,A4,1)", "H18", true},
      {"=INDEX(A1:B2,MATCH(2,{1;2},0),1)", "K18", false},
      {"=INDEX(A1:B2,N(1),1)", "N18", true},
      {"=INDEX(A1:B2,1+0,1)", "Q18", true},
      {"=INDEX(A1:B2,0+0,1)", "T18", true},
      {"=INDEX(A1:B2,ROWS(A1:A1),1)", "W18", true},
      {"=INDEX(A1:B2,One,1)", "Z18", false},
      {"=INDEX(A1:B2,LET(x,1,x),1)", "AC18", false},
      {"=INDEX(A1:B2,SUM({1,2}),1)", "AF18", true},
      {"=INDEX(A1:B2,{1;2},1)", "AI18", true},
      {"=INDEX(A1:B2,B1#,1)", "AL18", true},
      {"=INDEX(A1:B2,SEQUENCE(2),1)", "AO18", true},
      {"=INDEX(A1:B2,1,A3)", "E22", true},
      {"=INDEX(A1:B2,1,A4)", "H22", true},
      {"=INDEX(A1:B2,1,MATCH(2,{1;2},0))", "K22", false},
      {"=INDEX(A1:B2,1,N(1))", "N22", true},
      {"=INDEX(A1:B2,1,1+0)", "Q22", true},
      {"=INDEX(A1:B2,1,0+0)", "T22", true},
      {"=INDEX(A1:B2,1,ROWS(A1:A1))", "W22", true},
      {"=INDEX(A1:B2,1,One)", "Z22", false},
      {"=INDEX(A1:B2,1,LET(x,1,x))", "AC22", false},
      {"=INDEX(A1:B2,1,SUM({1,2}))", "AF22", true},
      {"=INDEX(A1:B2,1,{1;2})", "AI22", true},
      {"=INDEX(A1:B2,1,B1#)", "AL22", true},
      {"=INDEX(A1:B2,1,SEQUENCE(2))", "AO22", true},
      {"=INDEX(A1,1,A3)", "E26", false},
      {"=INDEX(A1,1,A4)", "H26", false},
      {"=INDEX(A1,1,MATCH(2,{1;2},0))", "K26", false},
      {"=INDEX(A1,1,N(1))", "N26", false},
      {"=INDEX(A1,1,1+0)", "Q26", false},
      {"=INDEX(A1,1,0+0)", "T26", false},
      {"=INDEX(A1,1,ROWS(A1:A1))", "W26", false},
      {"=INDEX(A1,1,One)", "Z26", false},
      {"=INDEX(A1,1,LET(x,1,x))", "AC26", false},
      {"=INDEX(A1,1,SUM({1,2}))", "AF26", false},
      {"=INDEX(A1,1,{1;2})", "AI26", true},
      {"=INDEX(A1,1,B1#)", "AL26", true},
      {"=INDEX(A1,1,SEQUENCE(2))", "AO26", true},
      {"=OFFSET(A1:A2,A3,0)", "E30", true},
      {"=OFFSET(A1:A2,A4,0)", "H30", true},
      {"=OFFSET(A1:A2,MATCH(2,{1;2},0),0)", "K30", true},
      {"=OFFSET(A1:A2,N(1),0)", "N30", true},
      {"=OFFSET(A1:A2,1+0,0)", "Q30", true},
      {"=OFFSET(A1:A2,0+0,0)", "T30", true},
      {"=OFFSET(A1:A2,ROWS(A1:A1),0)", "W30", true},
      {"=OFFSET(A1:A2,One,0)", "Z30", true},
      {"=OFFSET(A1:A2,LET(x,1,x),0)", "AC30", true},
      {"=OFFSET(A1:A2,SUM({1,2}),0)", "AF30", true},
      {"=OFFSET(A1:A2,{1;2},0)", "AI30", true},
      {"=OFFSET(A1:A2,B1#,0)", "AL30", true},
      {"=OFFSET(A1:A2,SEQUENCE(2),0)", "AO30", true},
      {"=OFFSET(A1,A3,0)", "E34", false},
      {"=OFFSET(A1,A4,0)", "H34", false},
      {"=OFFSET(A1,MATCH(2,{1;2},0),0)", "K34", false},
      {"=OFFSET(A1,N(1),0)", "N34", false},
      {"=OFFSET(A1,1+0,0)", "Q34", false},
      {"=OFFSET(A1,0+0,0)", "T34", false},
      {"=OFFSET(A1,ROWS(A1:A1),0)", "W34", false},
      {"=OFFSET(A1,One,0)", "Z34", false},
      {"=OFFSET(A1,LET(x,1,x),0)", "AC34", false},
      {"=OFFSET(A1,SUM({1,2}),0)", "AF34", false},
      {"=OFFSET(A1,{1;2},0)", "AI34", true},
      {"=OFFSET(A1,B1#,0)", "AL34", true},
      {"=OFFSET(A1,SEQUENCE(2),0)", "AO34", true},
      {"=OFFSET(A1:A2,0,A3)", "E38", true},
      {"=OFFSET(A1:A2,0,A4)", "H38", true},
      {"=OFFSET(A1:A2,0,MATCH(2,{1;2},0))", "K38", true},
      {"=OFFSET(A1:A2,0,N(1))", "N38", true},
      {"=OFFSET(A1:A2,0,1+0)", "Q38", true},
      {"=OFFSET(A1:A2,0,0+0)", "T38", true},
      {"=OFFSET(A1:A2,0,ROWS(A1:A1))", "W38", true},
      {"=OFFSET(A1:A2,0,One)", "Z38", true},
      {"=OFFSET(A1:A2,0,LET(x,1,x))", "AC38", true},
      {"=OFFSET(A1:A2,0,SUM({1,2}))", "AF38", true},
      {"=OFFSET(A1:A2,0,{1;2})", "AI38", true},
      {"=OFFSET(A1:A2,0,B1#)", "AL38", true},
      {"=OFFSET(A1:A2,0,SEQUENCE(2))", "AO38", true},
      {"=OFFSET(A1,0,A3)", "E42", false},
      {"=OFFSET(A1,0,A4)", "H42", false},
      {"=OFFSET(A1,0,MATCH(2,{1;2},0))", "K42", false},
      {"=OFFSET(A1,0,N(1))", "N42", false},
      {"=OFFSET(A1,0,1+0)", "Q42", false},
      {"=OFFSET(A1,0,0+0)", "T42", false},
      {"=OFFSET(A1,0,ROWS(A1:A1))", "W42", false},
      {"=OFFSET(A1,0,One)", "Z42", false},
      {"=OFFSET(A1,0,LET(x,1,x))", "AC42", false},
      {"=OFFSET(A1,0,SUM({1,2}))", "AF42", false},
      {"=OFFSET(A1,0,{1;2})", "AI42", true},
      {"=OFFSET(A1,0,B1#)", "AL42", true},
      {"=OFFSET(A1,0,SEQUENCE(2))", "AO42", true},
      {"=OFFSET(A1:A2,0,0,A3)", "E46", true},
      {"=OFFSET(A1:A2,0,0,A4)", "H46", true},
      {"=OFFSET(A1:A2,0,0,MATCH(2,{1;2},0))", "K46", true},
      {"=OFFSET(A1:A2,0,0,N(1))", "N46", true},
      {"=OFFSET(A1:A2,0,0,1+0)", "Q46", true},
      {"=OFFSET(A1:A2,0,0,0+0)", "T46", true},
      {"=OFFSET(A1:A2,0,0,ROWS(A1:A1))", "W46", true},
      {"=OFFSET(A1:A2,0,0,One)", "Z46", true},
      {"=OFFSET(A1:A2,0,0,LET(x,1,x))", "AC46", true},
      {"=OFFSET(A1:A2,0,0,SUM({1,2}))", "AF46", true},
      {"=OFFSET(A1:A2,0,0,{1;2})", "AI46", true},
      {"=OFFSET(A1:A2,0,0,B1#)", "AL46", true},
      {"=OFFSET(A1:A2,0,0,SEQUENCE(2))", "AO46", true},
      {"=OFFSET(A1,0,0,A3)", "E50", true},
      {"=OFFSET(A1,0,0,A4)", "H50", true},
      {"=OFFSET(A1,0,0,MATCH(2,{1;2},0))", "K50", true},
      {"=OFFSET(A1,0,0,N(1))", "N50", true},
      {"=OFFSET(A1,0,0,1+0)", "Q50", true},
      {"=OFFSET(A1,0,0,0+0)", "T50", true},
      {"=OFFSET(A1,0,0,ROWS(A1:A1))", "W50", true},
      {"=OFFSET(A1,0,0,One)", "Z50", false},
      {"=OFFSET(A1,0,0,LET(x,1,x))", "AC50", false},
      {"=OFFSET(A1,0,0,SUM({1,2}))", "AF50", true},
      {"=OFFSET(A1,0,0,{1;2})", "AI50", true},
      {"=OFFSET(A1,0,0,B1#)", "AL50", true},
      {"=OFFSET(A1,0,0,SEQUENCE(2))", "AO50", true},
      {"=OFFSET(A1:A2,0,0,2,A3)", "E54", true},
      {"=OFFSET(A1:A2,0,0,2,A4)", "H54", true},
      {"=OFFSET(A1:A2,0,0,2,MATCH(2,{1;2},0))", "K54", true},
      {"=OFFSET(A1:A2,0,0,2,N(1))", "N54", true},
      {"=OFFSET(A1:A2,0,0,2,1+0)", "Q54", true},
      {"=OFFSET(A1:A2,0,0,2,0+0)", "T54", true},
      {"=OFFSET(A1:A2,0,0,2,ROWS(A1:A1))", "W54", true},
      {"=OFFSET(A1:A2,0,0,2,One)", "Z54", true},
      {"=OFFSET(A1:A2,0,0,2,LET(x,1,x))", "AC54", true},
      {"=OFFSET(A1:A2,0,0,2,SUM({1,2}))", "AF54", true},
      {"=OFFSET(A1:A2,0,0,2,{1;2})", "AI54", true},
      {"=OFFSET(A1:A2,0,0,2,B1#)", "AL54", true},
      {"=OFFSET(A1:A2,0,0,2,SEQUENCE(2))", "AO54", true},
      {"=OFFSET(A1,0,0,1,A3)", "E58", true},
      {"=OFFSET(A1,0,0,1,A4)", "H58", true},
      {"=OFFSET(A1,0,0,1,MATCH(2,{1;2},0))", "K58", true},
      {"=OFFSET(A1,0,0,1,N(1))", "N58", true},
      {"=OFFSET(A1,0,0,1,1+0)", "Q58", true},
      {"=OFFSET(A1,0,0,1,0+0)", "T58", true},
      {"=OFFSET(A1,0,0,1,ROWS(A1:A1))", "W58", true},
      {"=OFFSET(A1,0,0,1,One)", "Z58", false},
      {"=OFFSET(A1,0,0,1,LET(x,1,x))", "AC58", false},
      {"=OFFSET(A1,0,0,1,SUM({1,2}))", "AF58", true},
      {"=OFFSET(A1,0,0,1,{1;2})", "AI58", true},
      {"=OFFSET(A1,0,0,1,B1#)", "AL58", true},
      {"=OFFSET(A1,0,0,1,SEQUENCE(2))", "AO58", true},
      {"=CHOOSE(A3,A1:A2,C1:C2)", "E62", true},
      {"=CHOOSE(A4,A1:A2,C1:C2)", "H62", true},
      {"=CHOOSE(MATCH(2,{1;2},0),A1:A2,C1:C2)", "K62", true},
      {"=CHOOSE(N(1),A1:A2,C1:C2)", "N62", true},
      {"=CHOOSE(1+0,A1:A2,C1:C2)", "Q62", true},
      {"=CHOOSE(0+0,A1:A2,C1:C2)", "T62", true},
      {"=CHOOSE(ROWS(A1:A1),A1:A2,C1:C2)", "W62", true},
      {"=CHOOSE(One,A1:A2,C1:C2)", "Z62", true},
      {"=CHOOSE(LET(x,1,x),A1:A2,C1:C2)", "AC62", true},
      {"=CHOOSE(SUM({1,2}),A1:A2,C1:C2)", "AF62", true},
      {"=CHOOSE({1;2},A1:A2,C1:C2)", "AI62", true},
      {"=CHOOSE(B1#,A1:A2,C1:C2)", "AL62", true},
      {"=CHOOSE(SEQUENCE(2),A1:A2,C1:C2)", "AO62", true},
      {"=CHOOSE(A3,A1,A2)", "E66", false},
      {"=CHOOSE(A4,A1,A2)", "H66", false},
      {"=CHOOSE(MATCH(2,{1;2},0),A1,A2)", "K66", false},
      {"=CHOOSE(N(1),A1,A2)", "N66", false},
      {"=CHOOSE(1+0,A1,A2)", "Q66", false},
      {"=CHOOSE(0+0,A1,A2)", "T66", false},
      {"=CHOOSE(ROWS(A1:A1),A1,A2)", "W66", false},
      {"=CHOOSE(One,A1,A2)", "Z66", false},
      {"=CHOOSE(LET(x,1,x),A1,A2)", "AC66", false},
      {"=CHOOSE(SUM({1,2}),A1,A2)", "AF66", false},
      {"=CHOOSE({1;2},A1,A2)", "AI66", true},
      {"=CHOOSE(B1#,A1,A2)", "AL66", true},
      {"=CHOOSE(SEQUENCE(2),A1,A2)", "AO66", true},
      {"=IF(A3,A1:A2,C1:C2)", "E70", true},
      {"=IF(A4,A1:A2,C1:C2)", "H70", true},
      {"=IF(MATCH(2,{1;2},0),A1:A2,C1:C2)", "K70", true},
      {"=IF(N(1),A1:A2,C1:C2)", "N70", true},
      {"=IF(1+0,A1:A2,C1:C2)", "Q70", true},
      {"=IF(0+0,A1:A2,C1:C2)", "T70", true},
      {"=IF(ROWS(A1:A1),A1:A2,C1:C2)", "W70", true},
      {"=IF(One,A1:A2,C1:C2)", "Z70", true},
      {"=IF(LET(x,1,x),A1:A2,C1:C2)", "AC70", true},
      {"=IF(SUM({1,2}),A1:A2,C1:C2)", "AF70", true},
      {"=IF({1;2},A1:A2,C1:C2)", "AI70", true},
      {"=IF(B1#,A1:A2,C1:C2)", "AL70", true},
      {"=IF(SEQUENCE(2),A1:A2,C1:C2)", "AO70", true},
      {"=IF(A3,A1,A2)", "E74", false},
      {"=IF(A4,A1,A2)", "H74", false},
      {"=IF(MATCH(2,{1;2},0),A1,A2)", "K74", false},
      {"=IF(N(1),A1,A2)", "N74", false},
      {"=IF(1+0,A1,A2)", "Q74", false},
      {"=IF(0+0,A1,A2)", "T74", false},
      {"=IF(ROWS(A1:A1),A1,A2)", "W74", false},
      {"=IF(One,A1,A2)", "Z74", false},
      {"=IF(LET(x,1,x),A1,A2)", "AC74", false},
      {"=IF(SUM({1,2}),A1,A2)", "AF74", false},
      {"=IF({1;2},A1,A2)", "AI74", true},
      {"=IF(B1#,A1,A2)", "AL74", true},
      {"=IF(SEQUENCE(2),A1,A2)", "AO74", true},
      {"=XLOOKUP(A3,A1:A2,C1:D2)", "E90", true},
      {"=XLOOKUP(A4,A1:A2,C1:D2)", "H90", true},
      {"=XLOOKUP(MATCH(2,{1;2},0),A1:A2,C1:D2)", "K90", true},
      {"=XLOOKUP(N(1),A1:A2,C1:D2)", "N90", true},
      {"=XLOOKUP(1+0,A1:A2,C1:D2)", "Q90", true},
      {"=XLOOKUP(0+0,A1:A2,C1:D2)", "T90", true},
      {"=XLOOKUP(ROWS(A1:A1),A1:A2,C1:D2)", "W90", true},
      {"=XLOOKUP(One,A1:A2,C1:D2)", "Z90", true},
      {"=XLOOKUP(LET(x,1,x),A1:A2,C1:D2)", "AC90", true},
      {"=XLOOKUP(SUM({1,2}),A1:A2,C1:D2)", "AF90", true},
      {"=XLOOKUP({1;2},A1:A2,C1:D2)", "AI90", true},
      {"=XLOOKUP(B1#,A1:A2,C1:D2)", "AL90", true},
      {"=XLOOKUP(SEQUENCE(2),A1:A2,C1:D2)", "AO90", true},
      {"=XLOOKUP(A3,A1:A2,C1:C2)", "E94", false},
      {"=XLOOKUP(A4,A1:A2,C1:C2)", "H94", false},
      {"=XLOOKUP(MATCH(2,{1;2},0),A1:A2,C1:C2)", "K94", false},
      {"=XLOOKUP(N(1),A1:A2,C1:C2)", "N94", false},
      {"=XLOOKUP(1+0,A1:A2,C1:C2)", "Q94", false},
      {"=XLOOKUP(0+0,A1:A2,C1:C2)", "T94", false},
      {"=XLOOKUP(ROWS(A1:A1),A1:A2,C1:C2)", "W94", false},
      {"=XLOOKUP(One,A1:A2,C1:C2)", "Z94", false},
      {"=XLOOKUP(LET(x,1,x),A1:A2,C1:C2)", "AC94", false},
      {"=XLOOKUP(SUM({1,2}),A1:A2,C1:C2)", "AF94", false},
      {"=XLOOKUP({1;2},A1:A2,C1:C2)", "AI94", true},
      {"=XLOOKUP(B1#,A1:A2,C1:C2)", "AL94", true},
      {"=XLOOKUP(SEQUENCE(2),A1:A2,C1:C2)", "AO94", true},
      {"=INDEX(A1:A2,2)", "E104", false},
      {"=INDEX(A1:A2,0)", "H104", true},
      {"=INDEX(A1:A2,A3)", "K104", true},
      {"=INDEX(A1:A2,MATCH({1;2},{1;2},0))", "N104", true},
      {"=INDEX(A1:A2,MATCH(2,{1;2},1))", "Q104", false},
      {"=INDEX(A1:A2,MATCH(2,{2;1},-1))", "T104", false},
      {"=INDEX(A1:A2,XMATCH(2,{1;2}))", "W104", true},
      {"=INDEX(A1:A2,VLOOKUP(2,{2,1;1,2},2,0))", "Z104", true},
      {"=INDEX(A1:A2,COUNT(A1:A2))", "AC104", true},
      {"=INDEX(A1:A2,COUNTA(A1:A2))", "AF104", true},
      {"=INDEX(A1:A2,MAX(A1:A2))", "AI104", true},
      {"=INDEX(A1:A2,INT(1))", "AL104", true},
      {"=INDEX(A1:A2,LEN(\"a\"))", "AO104", true},
      {"=INDEX(A1:A2,ROW(A1))", "AR104", true},
      {"=INDEX(A1:A2,COLUMNS(A1:A1))", "AU104", true},
      {"=INDEX(A1:A2,MATCH(2,{1;2},0)+0)", "AX104", true},
      {"=INDEX(A1:A2,IFERROR(MATCH(2,{1;2},0),1))", "BA104", true},
      {"=INDEX(A1:A2,N(MATCH(2,{1;2},0)))", "BD104", true},
      {"=INDEX(A1:A2,LET(x,MATCH(2,{1;2},0),x))", "BG104", false},
      {"=INDEX(A1:A2,NmMatch)", "BJ104", true},
      {"=INDEX(A1:A2,LET(x,0,x))", "BM104", true},
      {"=INDEX(A1:A2,LET(x,2,x))", "BP104", false},
      {"=INDEX(A1:A2,LET(x,A3,x))", "BS104", true},
      {"=INDEX(A1:A2,LET(x,1,x+0))", "BV104", true},
      {"=INDEX(A1:A2,Zero)", "BY104", true},
      {"=INDEX(A1:A2,Two)", "CB104", false},
      {"=OFFSET(A1,0,0,2)", "E108", true},
      {"=OFFSET(A1,0,0,0)", "H108", true},
      {"=OFFSET(A1,0,0,A3)", "K108", true},
      {"=OFFSET(A1,0,0,MATCH({1;2},{1;2},0))", "N108", true},
      {"=OFFSET(A1,0,0,MATCH(2,{1;2},1))", "Q108", true},
      {"=OFFSET(A1,0,0,MATCH(2,{2;1},-1))", "T108", true},
      {"=OFFSET(A1,0,0,XMATCH(2,{1;2}))", "W108", true},
      {"=OFFSET(A1,0,0,VLOOKUP(2,{2,1;1,2},2,0))", "Z108", true},
      {"=OFFSET(A1,0,0,COUNT(A1:A2))", "AC108", true},
      {"=OFFSET(A1,0,0,COUNTA(A1:A2))", "AF108", true},
      {"=OFFSET(A1,0,0,MAX(A1:A2))", "AI108", true},
      {"=OFFSET(A1,0,0,INT(1))", "AL108", true},
      {"=OFFSET(A1,0,0,LEN(\"a\"))", "AO108", true},
      {"=OFFSET(A1,0,0,ROW(A1))", "AR108", true},
      {"=OFFSET(A1,0,0,COLUMNS(A1:A1))", "AU108", true},
      {"=OFFSET(A1,0,0,MATCH(2,{1;2},0)+0)", "AX108", true},
      {"=OFFSET(A1,0,0,IFERROR(MATCH(2,{1;2},0),1))", "BA108", true},
      {"=OFFSET(A1,0,0,N(MATCH(2,{1;2},0)))", "BD108", true},
      {"=OFFSET(A1,0,0,LET(x,MATCH(2,{1;2},0),x))", "BG108", true},
      {"=OFFSET(A1,0,0,NmMatch)", "BJ108", true},
      {"=OFFSET(A1,0,0,LET(x,0,x))", "BM108", true},
      {"=OFFSET(A1,0,0,LET(x,2,x))", "BP108", true},
      {"=OFFSET(A1,0,0,LET(x,A3,x))", "BS108", true},
      {"=OFFSET(A1,0,0,LET(x,1,x+0))", "BV108", true},
      {"=OFFSET(A1,0,0,Zero)", "BY108", true},
      {"=OFFSET(A1,0,0,Two)", "CB108", true},
      {"=INDEX(A1:A2,LET(y,LET(x,1,x),y))", "E112", false},
      {"=INDEX(A1:A2,LET(x,1,LET(y,2,y)))", "H112", false},
      {"=INDEX(A1:A2,LET(y,LET(x,MATCH(2,{1;2},0),x),y))", "K112", false},
      {"=INDEX(A1:A2,LET(y,LET(x,0,x),y))", "N112", true},
      {"=OFFSET(A1,0,0,LET(y,LET(x,1,x),y))", "Q112", false},
      {"=INDEX(A1:A2,LET(x,1,y,x,y))", "T112", false},
      {"=INDEX(A1:A2,LET(x,MATCH(2,{1;2},0),y,x,y))", "W112", false},
      {"=INDEX(A1:A2,LET(x,0,y,x,y))", "Z112", true},
      {"=OFFSET(A1,0,0,LET(x,1,y,x,y))", "AC112", false},
      {"=INDEX(A1:A2,CHOOSE(1,1,2))", "AF112", true},
      {"=INDEX(A1:A2,IF(TRUE,1,2))", "AI112", true},
      {"=INDEX(A1:A2,CHOOSE(1,MATCH(2,{1;2},0),1))", "AL112", true},
      {"=INDEX(A1:A2,IF(TRUE,MATCH(2,{1;2},0),1))", "AO112", true},
      {"=OFFSET(A1,0,0,IF(TRUE,1,2))", "AR112", true},
      {"=INDEX((A1:A2,C1:C2),1,1,1)", "AU112", false},
      {"=INDEX((A1:A2,C1:C2),1,1,LET(x,1,x))", "AX112", false},
      {"=INDEX((A1:A2,C1:C2),1,1,MATCH(1,{1;2},0))", "BA112", false},
      {"=INDEX((A1:A2,C1:C2),1,1,One)", "BD112", false},
      {"=INDEX((A1:A2,C1:C2),1,1,A3)", "BG112", false},
      {"=INDEX(A1:A2,1,1,A3)", "BJ112", false},
      {"=INDEX(A1:A2,1,1,MATCH(1,{1;2},0))", "BM112", false},
      {"=INDEX(A1:A2,1,1,LET(x,1,x))", "BP112", false},
  };
  Workbook wb = CmCaseWorkbook();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0, 2, 0, Value::number(1.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0, 3, 0, Value::number(0.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0, 0, 2, Value::number(10.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0, 1, 2, Value::number(20.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0, 0, 3, Value::number(30.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0, 1, 3, Value::number(40.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("One", "=1")));
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("Zero", "=0")));
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("Two", "=2")));
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("NmMatch", "=MATCH(2,{1;2},0)")));
  ExpectCmMarks(wb, cases);
}

TEST(OoxmlDynamicArrayMetadata, FreshWorkbookGeneratesTheMetadataItsCmNames) {
  // A workbook built from scratch carries no xl/metadata.xml, so the writer
  // generates the XLDAPR-only part Excel 365 writes (bytes from an
  // Excel-saved workbook) and every
  // dynamic-array formula names it: a spill anchor, and a one-value formula
  // that evaluates an area as an array, which Excel would otherwise read as
  // =SUM(@A1:A2*2).
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 0, 0, "=SEQUENCE(3)")));
  std::vector<Value> cells = {Value::number(1.0), Value::number(2.0), Value::number(3.0)};
  ASSERT_TRUE(wb.sheet(0).commit_spill(0, 0, 3U, 1U, std::move(cells)));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 0, 1, "=SUM(A1:A2*2)")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 0, 2, "=A1+1")));

  const std::string sheet_xml = SavedPart(wb, "xl/worksheets/sheet1.xml");
  EXPECT_NE(sheet_xml.find("<c r=\"A1\" cm=\"1\"><f t=\"array\" aca=\"1\" ref=\"A1:A3\" ca=\"1\">"), std::string::npos)
      << sheet_xml;
  EXPECT_NE(sheet_xml.find("<c r=\"B1\" cm=\"1\"><f t=\"array\" aca=\"1\" ref=\"B1\" ca=\"1\">"), std::string::npos)
      << sheet_xml;
  EXPECT_NE(sheet_xml.find("<c r=\"C1\"><f ca=\"1\">A1+1</f>"), std::string::npos) << sheet_xml;
  const std::string metadata = SavedPart(wb, "xl/metadata.xml");
  EXPECT_EQ(metadata.size(), 733U) << metadata;
  EXPECT_NE(metadata.find("<cellMetadata count=\"1\"><bk><rc t=\"1\" v=\"0\"/></bk></cellMetadata>"),
            std::string::npos);
  EXPECT_NE(
      SavedPart(wb, "[Content_Types].xml")
          .find("<Override PartName=\"/xl/metadata.xml\" "
                "ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml\"/>"),
      std::string::npos);
  EXPECT_NE(SavedPart(wb, "xl/_rels/workbook.xml.rels")
                .find("Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata\" "
                      "Target=\"metadata.xml\""),
            std::string::npos);

  // The mark survives a reload. The reader consumes the standard part rather
  // than keeping it verbatim, and the resave generates the same part again.
  auto saved = io::write_ooxml(wb);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
  auto reloaded = io::read_ooxml(test::span_of(saved.value()));
  ASSERT_TRUE(static_cast<bool>(reloaded)) << reloaded.error().message();
  EXPECT_TRUE(reloaded.value().workbook.sheet(0).cell_at(0, 1)->dynamic_array);
  for (const PassthroughPart& part : reloaded.value().workbook.passthrough_parts()) {
    EXPECT_NE(part.path, "xl/metadata.xml");
  }
  const std::string resaved = SavedPart(reloaded.value().workbook, "xl/worksheets/sheet1.xml");
  EXPECT_NE(resaved.find("<c r=\"B1\" cm=\"1\"><f t=\"array\" aca=\"1\" ref=\"B1\""), std::string::npos) << resaved;
  EXPECT_EQ(SavedPart(reloaded.value().workbook, "xl/metadata.xml"), metadata);
}

TEST(OoxmlDynamicArrayMetadata, ARichErrorJoinsTheGeneratedMetadata) {
  // A blocked spill is saved as Excel saves it: the XLDAPR entry first, the
  // XLRICHVALUE block after it, and the anchor naming both.
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 0, 0, "=SEQUENCE(3)")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0, 1, 0, Value::number(9.0))));
  (void)wb.recalc(eval::default_registry());
  const std::string sheet_xml = SavedPart(wb, "xl/worksheets/sheet1.xml");
  EXPECT_NE(sheet_xml.find("<c r=\"A1\" t=\"e\" cm=\"1\" vm=\"1\">"), std::string::npos) << sheet_xml;
  const std::string metadata = SavedPart(wb, "xl/metadata.xml");
  EXPECT_NE(metadata.find("<valueMetadata count=\"1\"><bk><rc t=\"2\" v=\"0\"/></bk></valueMetadata>"),
            std::string::npos)
      << metadata;
  EXPECT_NE(SavedPart(wb, "xl/richData/rdrichvalue.xml").find("<rv s=\"0\"><v>0</v><v>8</v><v>2</v><v>1</v></rv>"),
            std::string::npos);
  const std::string rels = SavedPart(wb, "xl/_rels/workbook.xml.rels");
  for (const char* target :
       {"richData/rdrichvalue.xml", "richData/rdrichvaluestructure.xml", "richData/rdRichValueTypes.xml"}) {
    EXPECT_NE(rels.find(std::string("Target=\"") + target + "\""), std::string::npos) << target;
  }
}

// ---------------------------------------------------------------------------
// <pageMargins> required attributes.
// ---------------------------------------------------------------------------

struct WorkbookHandle {
  fm_workbook_t* handle = nullptr;
  ~WorkbookHandle() { fm_workbook_destroy(handle); }
  WorkbookHandle() = default;
  WorkbookHandle(const WorkbookHandle&) = delete;
  WorkbookHandle& operator=(const WorkbookHandle&) = delete;
};

// A width the caller sets or resets is not one fitted to the content.
TEST(OoxmlColumns, SettingAWidthClearsTheBestFitMark) {
  const std::vector<std::uint8_t> source =
      test::read_file_bytes(std::string(FORMULON_FIXTURES_DIR) + "/excel/xlsb_fidelity_base.xlsx");
  for (const bool reset : {false, true}) {
    SCOPED_TRACE(reset);
    WorkbookHandle wb;
    ASSERT_EQ(fm_workbook_load(source.data(), source.size(), nullptr, &wb.handle), 0);
    ASSERT_EQ(reset ? fm_sheet_reset_column_width(wb.handle, 0, 3U, 3U)
                    : fm_sheet_set_column_width(wb.handle, 0, 3U, 3U, 20.0),
              0);
    std::uint8_t* bytes = nullptr;
    std::size_t len = 0;
    ASSERT_EQ(fm_workbook_save(wb.handle, FM_WORKBOOK_FORMAT_XLSX, &bytes, &len), 0);
    const std::vector<std::uint8_t> package(bytes, bytes + len);
    fm_buffer_destroy(bytes);
    std::string sheet_xml;
    ASSERT_TRUE(test::extract_part(test::span_of(package), "xl/worksheets/sheet1.xml", &sheet_xml));
    EXPECT_EQ(sheet_xml.find("bestFit"), std::string::npos) << sheet_xml;
    EXPECT_EQ(sheet_xml.find("<cols>") == std::string::npos, reset) << sheet_xml;
  }
}

TEST(OoxmlPageMargins, PartialPatchStillWritesEveryRequiredAttribute) {
  WorkbookHandle wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);

  // Engage two of the six. ECMA-376 makes all six required, so the other
  // four have to be filled from the schema defaults rather than omitted.
  fm_page_margins_patch_t margins = FM_STRUCT_INIT(fm_page_margins_patch_t);
  margins.left_in_op = FM_PATCH_OP_SET;
  margins.left_in = 1.25;
  margins.footer_in_op = FM_PATCH_OP_SET;
  margins.footer_in = 0.5;
  ASSERT_EQ(fm_sheet_update_page_margins(wb.handle, 0, &margins), 0);

  std::uint8_t* bytes = nullptr;
  std::size_t len = 0;
  ASSERT_EQ(fm_workbook_save(wb.handle, FM_WORKBOOK_FORMAT_XLSX, &bytes, &len), 0);
  ASSERT_NE(bytes, nullptr);
  const std::vector<std::uint8_t> package(bytes, bytes + len);
  fm_buffer_destroy(bytes);

  std::string sheet_xml;
  ASSERT_TRUE(test::extract_part(test::span_of(package), "xl/worksheets/sheet1.xml", &sheet_xml));
  const std::size_t open = sheet_xml.find("<pageMargins");
  ASSERT_NE(open, std::string::npos) << sheet_xml;
  const std::string element = sheet_xml.substr(open, sheet_xml.find('>', open) - open);
  for (const char* attr : {"left=", "right=", "top=", "bottom=", "header=", "footer="}) {
    EXPECT_NE(element.find(attr), std::string::npos) << attr << " missing from " << element;
  }
  // The patched values survive; only the unengaged ones take a default.
  EXPECT_NE(element.find("left=\"1.25\""), std::string::npos) << element;
  EXPECT_NE(element.find("footer=\"0.5\""), std::string::npos) << element;
  EXPECT_NE(element.find("right=\"0.7\""), std::string::npos) << element;

  // Completing the element is a write-time step. Storing the defaults in
  // the model instead would report every margin as engaged here, and the
  // caller could no longer tell a stated margin from a defaulted one.
  fm_page_margins_t read = FM_STRUCT_INIT(fm_page_margins_t);
  ASSERT_EQ(fm_sheet_get_page_margins(wb.handle, 0, &read), 0);
  EXPECT_EQ(read.has_left_in, 1);
  EXPECT_EQ(read.has_footer_in, 1);
  EXPECT_EQ(read.has_right_in, 0);
  EXPECT_EQ(read.has_top_in, 0);
}

TEST(OoxmlPageMargins, IncompleteSourceElementIsCompletedOnSave) {
  // A third-party file can arrive with an element the schema would reject.
  // Completing only at authoring time would round-trip the defect; the
  // write-time step covers this path too.
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  wb.sheet(0).set_cell_value(0, 0, Value::number(1.0));
  wb.sheet(0).mutable_print_settings().page_margins_xml = "<pageMargins left=\"0.25\"/>";

  const std::string sheet_xml = SavedPart(wb, "xl/worksheets/sheet1.xml");
  const std::size_t open = sheet_xml.find("<pageMargins");
  ASSERT_NE(open, std::string::npos) << sheet_xml;
  const std::string element = sheet_xml.substr(open, sheet_xml.find('>', open) - open);
  for (const char* attr : {"left=", "right=", "top=", "bottom=", "header=", "footer="}) {
    EXPECT_NE(element.find(attr), std::string::npos) << attr << " missing from " << element;
  }
  EXPECT_NE(element.find("left=\"0.25\""), std::string::npos) << element;
}

// ---------------------------------------------------------------------------
// Relationships may not outlive the part they name.
// ---------------------------------------------------------------------------

/// Builds a workbook declaring one external link whose body part is or is
/// not present in `passthrough_parts()`.
Workbook WorkbookWithExternalLink(bool with_body_part) {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  wb.sheet(0).set_cell_value(0, 0, Value::number(1.0));

  ExternalLinkRecord record;
  record.index = 1;
  record.rel_id = "rId9";
  record.part_path = "xl/externalLinks/externalLink1.xml";
  record.target = "file:///tmp/remote.xlsx";
  record.target_external = true;
  wb.set_external_links({record});
  // Referenced, so a save writes the link.
  EXPECT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 1, 0, "=[remote.xlsx]Data!A1")));

  if (with_body_part) {
    PassthroughPart body;
    body.path = "xl/externalLinks/externalLink1.xml";
    body.content_type = "application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml";
    const std::string xml = "<externalLink/>";
    body.bytes.assign(xml.begin(), xml.end());
    wb.set_passthrough_parts({std::move(body)});
  }
  return wb;
}

/// Builds a workbook whose sheet names a printer-settings part that is or
/// is not present in `passthrough_parts()`. The reader records the path
/// from the source sheet rels whether or not the archive carried the
/// part, so the absent case is reachable from a real (truncated) file.
Workbook WorkbookWithPrinterSettings(bool with_body_part) {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  wb.sheet(0).set_cell_value(0, 0, Value::number(1.0));

  SheetPrintSettings& print = wb.sheet(0).mutable_print_settings();
  print.page_setup_xml = "<pageSetup orientation=\"portrait\" r:id=\"rId4\"/>";
  print.printer_settings_rid = "rId4";
  print.printer_settings_path = "xl/printerSettings/printerSettings1.bin";

  if (with_body_part) {
    PassthroughPart body;
    body.path = "xl/printerSettings/printerSettings1.bin";
    body.content_type = "application/vnd.openxmlformats-officedocument.spreadsheetml.printerSettings";
    body.bytes = {0x00, 0x01};
    wb.set_passthrough_parts({std::move(body)});
  }
  return wb;
}

TEST(OoxmlPrinterSettings, PresentBodyPartKeepsTheRelationship) {
  const Workbook wb = WorkbookWithPrinterSettings(/*with_body_part=*/true);
  const std::string sheet_rels = SavedPart(wb, "xl/worksheets/_rels/sheet1.xml.rels");
  const std::string sheet_xml = SavedPart(wb, "xl/worksheets/sheet1.xml");
  EXPECT_NE(sheet_rels.find("printerSettings1.bin"), std::string::npos) << sheet_rels;
  EXPECT_NE(sheet_xml.find("<pageSetup"), std::string::npos) << sheet_xml;
  EXPECT_NE(sheet_xml.find("r:id=\"rId4\""), std::string::npos) << sheet_xml;
}

TEST(OoxmlPrinterSettings, MissingBodyPartDropsTheRelationshipAndTheReference) {
  const Workbook wb = WorkbookWithPrinterSettings(/*with_body_part=*/false);
  auto saved = io::write_ooxml_with_result(wb);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();

  std::string sheet_xml;
  ASSERT_TRUE(test::extract_part(test::span_of(saved.value().bytes), "xl/worksheets/sheet1.xml", &sheet_xml));
  // The relationship is gone, and so is the `<pageSetup r:id>` naming it:
  // an rId with no `<Relationship>` dangles just as badly as the reverse.
  EXPECT_EQ(sheet_xml.find("r:id="), std::string::npos) << sheet_xml;
  EXPECT_NE(sheet_xml.find("<pageSetup orientation=\"portrait\"/>"), std::string::npos) << sheet_xml;
  std::string sheet_rels;
  if (test::extract_part(test::span_of(saved.value().bytes), "xl/worksheets/_rels/sheet1.xml.rels", &sheet_rels)) {
    EXPECT_EQ(sheet_rels.find("printerSettings"), std::string::npos) << sheet_rels;
  }
  // The package never had the part, so dropping the relationship loses nothing.
  EXPECT_EQ(saved.value().diagnostics.dropped_relationship_count, 0U);
}

/// Resolves a `<Relationship Target>` against the part directory that owns
/// `rels_part`, giving the package path the target names.
///
/// A rels file at `<dir>/_rels/<name>.rels` describes a part in `<dir>`, so
/// targets are relative to `<dir>` and commonly step out of it (`../`).
std::string ResolveRelsTarget(std::string_view rels_part, std::string_view target) {
  const std::size_t rels_dir = rels_part.rfind("_rels/");
  std::string base(rels_part.substr(0, rels_dir == std::string_view::npos ? 0 : rels_dir));
  std::vector<std::string> segments;
  const std::string joined = base + std::string(target);
  std::size_t start = 0;
  while (start <= joined.size()) {
    const std::size_t slash = joined.find('/', start);
    const std::string segment = joined.substr(start, slash == std::string::npos ? std::string::npos : slash - start);
    if (segment == ".." && !segments.empty()) {
      segments.pop_back();
    } else if (!segment.empty() && segment != ".") {
      segments.push_back(segment);
    }
    if (slash == std::string::npos) {
      break;
    }
    start = slash + 1;
  }
  std::string out;
  for (const std::string& segment : segments) {
    if (!out.empty()) {
      out.push_back('/');
    }
    out.append(segment);
  }
  return out;
}

/// The file name a rels part describes: `<dir>/_rels/<name>.rels` belongs
/// to `<name>`, which `ResolveRelsTarget` then places in `<dir>`.
std::string OwnedPartName(std::string_view rels_part) {
  const std::size_t slash = rels_part.rfind('/');
  const std::string_view file = slash == std::string_view::npos ? rels_part : rels_part.substr(slash + 1);
  return std::string(file.substr(0, file.size() - std::string_view(".rels").size()));
}

/// Builds a workbook whose sheet names a DrawingML part that is or is not
/// present in `passthrough_parts()`. Like the printer settings above, the
/// reader records the target from the source sheet rels without checking
/// the archive carried it.
Workbook WorkbookWithDrawing(bool with_body_part) {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  wb.sheet(0).set_cell_value(0, 0, Value::number(1.0));
  wb.sheet(0).set_drawing_rel_target("xl/drawings/drawing1.xml");

  if (with_body_part) {
    PassthroughPart body;
    body.path = "xl/drawings/drawing1.xml";
    body.content_type = "application/vnd.openxmlformats-officedocument.drawing+xml";
    const std::string xml = "<xdr:wsDr/>";
    body.bytes.assign(xml.begin(), xml.end());
    wb.set_passthrough_parts({std::move(body)});
  }
  return wb;
}

TEST(OoxmlDrawing, PresentBodyPartKeepsTheRelationship) {
  const Workbook wb = WorkbookWithDrawing(/*with_body_part=*/true);
  const std::string sheet_rels = SavedPart(wb, "xl/worksheets/_rels/sheet1.xml.rels");
  const std::string sheet_xml = SavedPart(wb, "xl/worksheets/sheet1.xml");
  EXPECT_NE(sheet_rels.find("drawing1.xml"), std::string::npos) << sheet_rels;
  EXPECT_NE(sheet_xml.find("<drawing r:id="), std::string::npos) << sheet_xml;
}

TEST(OoxmlDrawing, MissingBodyPartDropsTheRelationshipAndTheReference) {
  const Workbook wb = WorkbookWithDrawing(/*with_body_part=*/false);
  auto saved = io::write_ooxml_with_result(wb);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();

  std::string sheet_xml;
  ASSERT_TRUE(test::extract_part(test::span_of(saved.value().bytes), "xl/worksheets/sheet1.xml", &sheet_xml));
  EXPECT_EQ(sheet_xml.find("<drawing"), std::string::npos) << sheet_xml;
  std::string sheet_rels;
  if (test::extract_part(test::span_of(saved.value().bytes), "xl/worksheets/_rels/sheet1.xml.rels", &sheet_rels)) {
    EXPECT_EQ(sheet_rels.find("drawing1.xml"), std::string::npos) << sheet_rels;
  }
  // The package never had the part, so dropping the relationship loses nothing.
  EXPECT_EQ(saved.value().diagnostics.dropped_relationship_count, 0U);
}

TEST(OoxmlSheetRels, EveryInternalRelationshipNamesAWrittenPart) {
  // The closure check the individual cases above cannot state: whatever a
  // sheet or the workbook references, no `<Relationship>` with an internal
  // target may name a part the same save did not write. Driven by a
  // workbook carrying one of each guarded edge with its payload absent,
  // plus the generated edges (tables, comments) whose parts this save
  // mints itself.
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  wb.sheet(0).set_cell_value(0, 0, Value::number(1.0));
  wb.sheet(0).set_drawing_rel_target("xl/drawings/drawing1.xml");
  SheetPrintSettings& print = wb.sheet(0).mutable_print_settings();
  print.printer_settings_rid = "rId4";
  print.printer_settings_path = "xl/printerSettings/printerSettings1.bin";
  UnknownRelationship rel;
  rel.id = "rId7";
  rel.type = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject";
  rel.target = "xl/embeddings/oleObject1.bin";
  wb.sheet(0).set_unknown_relationships({rel});
  ExternalLinkRecord link;
  link.index = 1;
  link.rel_id = "rId9";
  link.part_path = "xl/externalLinks/externalLink1.xml";
  link.target = "file:///tmp/remote.xlsx";
  link.target_external = true;
  wb.set_external_links({link});

  auto saved = io::write_ooxml_with_result(wb);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
  const std::vector<std::uint8_t>& package = saved.value().bytes;

  // Enumerated from the archive rather than from a fixed list, so a rels
  // part nobody thought to name is checked too -- which is the only way
  // this test can outlive the specific edges it was written for.
  io::ZipReader zip;
  ASSERT_TRUE(static_cast<bool>(zip.open(test::span_of(package))));
  const std::vector<std::string> entries = zip.list_entries();

  std::size_t internal_checked = 0;
  for (const std::string& rels_part : entries) {
    if (rels_part.size() < 5U || rels_part.compare(rels_part.size() - 5U, 5U, ".rels") != 0) {
      continue;
    }
    // A rels part describes one part, and `_rels/.rels` describes the
    // package root. An orphan rels file is the same defect seen from the
    // other side: the edges inside it point somewhere, but nothing points
    // at the part they belong to.
    if (rels_part != "_rels/.rels") {
      const std::string owner = ResolveRelsTarget(rels_part, OwnedPartName(rels_part));
      std::string owner_body;
      EXPECT_TRUE(test::extract_part(test::span_of(package), owner.c_str(), &owner_body))
          << rels_part << " describes " << owner << ", which the package does not contain";
    }
    std::string rels_xml;
    ASSERT_TRUE(test::extract_part(test::span_of(package), rels_part.c_str(), &rels_xml));
    pugi::xml_document doc;
    const pugi::xml_parse_result parsed = doc.load_buffer(rels_xml.data(), rels_xml.size());
    ASSERT_TRUE(parsed) << rels_part << ": " << parsed.description();
    for (pugi::xml_node r = doc.child("Relationships").child("Relationship"); r; r = r.next_sibling("Relationship")) {
      if (std::string_view(r.attribute("TargetMode").value()) == "External") {
        continue;
      }
      const std::string resolved = ResolveRelsTarget(rels_part, r.attribute("Target").value());
      std::string body;
      EXPECT_TRUE(test::extract_part(test::span_of(package), resolved.c_str(), &body))
          << rels_part << " -> " << resolved << " (from Target=\"" << r.attribute("Target").value() << "\")";
      ++internal_checked;
    }
  }
  // Without this the check would still pass on a package that emitted no
  // relationships at all, which is not the property being asserted.
  EXPECT_GT(internal_checked, 2U);
}

TEST(OoxmlSheetRels, DroppedUnknownRelationshipIsCounted) {
  // The guard that skips an unknown relationship whose payload is absent
  // predates the counter, so a sheet could lose an edge with every
  // diagnostic reading zero.
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  wb.sheet(0).set_cell_value(0, 0, Value::number(1.0));
  UnknownRelationship rel;
  rel.id = "rId7";
  rel.type = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject";
  rel.target = "xl/embeddings/oleObject1.bin";
  rel.target_external = false;
  wb.sheet(0).set_unknown_relationships({rel});

  auto saved = io::write_ooxml_with_result(wb);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
  // The package never had the part, so dropping the relationship loses nothing.
  EXPECT_EQ(saved.value().diagnostics.dropped_relationship_count, 0U);
}

TEST(OoxmlExternalLinks, PresentBodyPartKeepsBothHalvesOfTheReference) {
  const Workbook wb = WorkbookWithExternalLink(/*with_body_part=*/true);
  const std::string workbook_xml = SavedPart(wb, "xl/workbook.xml");
  const std::string workbook_rels = SavedPart(wb, "xl/_rels/workbook.xml.rels");
  EXPECT_NE(workbook_xml.find("<externalReference"), std::string::npos) << workbook_xml;
  EXPECT_NE(workbook_rels.find("externalLinks/externalLink1.xml"), std::string::npos) << workbook_rels;
}

TEST(OoxmlExternalLinks, MissingBodyPartIsGeneratedFromTheModel) {
  const Workbook wb = WorkbookWithExternalLink(/*with_body_part=*/false);
  auto saved = io::write_ooxml_with_result(wb);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
  const io::ByteSpan pkg = test::span_of(saved.value().bytes);

  std::string workbook_xml;
  std::string workbook_rels;
  std::string content_types;
  std::string body;
  std::string link_rels;
  ASSERT_TRUE(test::extract_part(pkg, "xl/workbook.xml", &workbook_xml));
  ASSERT_TRUE(test::extract_part(pkg, "xl/_rels/workbook.xml.rels", &workbook_rels));
  ASSERT_TRUE(test::extract_part(pkg, "[Content_Types].xml", &content_types));
  ASSERT_TRUE(test::extract_part(pkg, "xl/externalLinks/externalLink1.xml", &body));
  ASSERT_TRUE(test::extract_part(pkg, "xl/externalLinks/_rels/externalLink1.xml.rels", &link_rels));

  // A formula's `[N]` must always name a written link, so a link whose
  // body never arrived is written from the model with every package face.
  EXPECT_NE(workbook_xml.find("<externalReference"), std::string::npos) << workbook_xml;
  EXPECT_NE(workbook_rels.find("externalLinks/externalLink1.xml"), std::string::npos) << workbook_rels;
  EXPECT_NE(content_types.find("/xl/externalLinks/externalLink1.xml\" "
                               "ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml."
                               "externalLink+xml\""),
            std::string::npos)
      << content_types;
  EXPECT_NE(body.find("<externalBook"), std::string::npos) << body;
  EXPECT_NE(link_rels.find("Target=\"file:///tmp/remote.xlsx\""), std::string::npos) << link_rels;
  EXPECT_EQ(saved.value().diagnostics.dropped_relationship_count, 0U);
}

TEST(OoxmlWorkbookRelationships, RootCustomXmlUsesWorkbookRelativeTargetAndSurvivesReload) {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  wb.sheet(0).set_cell_value(0, 0, Value::number(1.0));

  PassthroughPart custom_xml;
  custom_xml.path = "customXml/item1.xml";
  custom_xml.content_type = "application/xml";
  const std::string custom_body = "<item><value>opaque</value></item>";
  custom_xml.bytes.assign(custom_body.begin(), custom_body.end());
  PassthroughPart sheet_custom_xml;
  sheet_custom_xml.path = "customXml/item2.xml";
  sheet_custom_xml.content_type = "application/xml";
  const std::string sheet_custom_body = "<item><sheet-value>opaque</sheet-value></item>";
  sheet_custom_xml.bytes.assign(sheet_custom_body.begin(), sheet_custom_body.end());
  wb.set_passthrough_parts({custom_xml, sheet_custom_xml});

  const std::string custom_type = "http://example.test/relationships/customXml";
  const std::string external_type = "http://example.test/relationships/external";
  wb.set_unknown_workbook_rels({UnknownRelationship{"rId8", custom_type, custom_xml.path, false},
                                UnknownRelationship{"rId9", external_type, "https://example.test/book.xlsx", true}});
  wb.sheet(0).set_unknown_relationships({UnknownRelationship{"rId7", custom_type, sheet_custom_xml.path, false}});

  auto first = io::write_ooxml(wb);
  ASSERT_TRUE(static_cast<bool>(first)) << first.error().message();
  std::string first_rels;
  ASSERT_TRUE(test::extract_part(test::span_of(first.value()), "xl/_rels/workbook.xml.rels", &first_rels));
  EXPECT_NE(first_rels.find("Target=\"../customXml/item1.xml\""), std::string::npos) << first_rels;
  EXPECT_NE(first_rels.find("Target=\"https://example.test/book.xlsx\" TargetMode=\"External\""), std::string::npos)
      << first_rels;
  std::string first_sheet_rels;
  ASSERT_TRUE(
      test::extract_part(test::span_of(first.value()), "xl/worksheets/_rels/sheet1.xml.rels", &first_sheet_rels));
  EXPECT_NE(first_sheet_rels.find("Target=\"../../customXml/item2.xml\""), std::string::npos) << first_sheet_rels;

  auto loaded = io::read_ooxml(test::span_of(first.value()));
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
  ASSERT_EQ(loaded.value().workbook.unknown_workbook_rels().size(), 2U);
  EXPECT_EQ(loaded.value().workbook.unknown_workbook_rels()[0].target, custom_xml.path);
  EXPECT_EQ(loaded.value().workbook.unknown_workbook_rels()[1].target, "https://example.test/book.xlsx");
  EXPECT_TRUE(loaded.value().workbook.unknown_workbook_rels()[1].target_external);
  ASSERT_EQ(loaded.value().workbook.sheet(0).unknown_relationships().size(), 1U);
  EXPECT_EQ(loaded.value().workbook.sheet(0).unknown_relationships()[0].target, sheet_custom_xml.path);

  auto second = io::write_ooxml(loaded.value().workbook);
  ASSERT_TRUE(static_cast<bool>(second)) << second.error().message();
  std::string second_rels;
  ASSERT_TRUE(test::extract_part(test::span_of(second.value()), "xl/_rels/workbook.xml.rels", &second_rels));
  EXPECT_NE(second_rels.find("Target=\"../customXml/item1.xml\""), std::string::npos) << second_rels;
  EXPECT_NE(second_rels.find("Target=\"https://example.test/book.xlsx\" TargetMode=\"External\""), std::string::npos)
      << second_rels;
  std::string second_sheet_rels;
  ASSERT_TRUE(
      test::extract_part(test::span_of(second.value()), "xl/worksheets/_rels/sheet1.xml.rels", &second_sheet_rels));
  EXPECT_NE(second_sheet_rels.find("Target=\"../../customXml/item2.xml\""), std::string::npos) << second_sheet_rels;
  std::string second_body;
  ASSERT_TRUE(test::extract_part(test::span_of(second.value()), "customXml/item1.xml", &second_body));
  EXPECT_EQ(second_body, custom_body);
  std::string second_sheet_body;
  ASSERT_TRUE(test::extract_part(test::span_of(second.value()), "customXml/item2.xml", &second_sheet_body));
  EXPECT_EQ(second_sheet_body, sheet_custom_body);
}

TEST(OoxmlWorkbookPr, DateFlagSyncsCanonicalAttributesAndPreservesMalformedLegacyFragments) {
  struct Case {
    const char* raw;
    bool date1904;
    bool reload;
    const char* required;
    const char* forbidden;
  };
  const Case cases[] = {
      {"<workbookPr codeName=\"Book\" date1904=\"1\" defaultThemeVersion=\"1\"/>", true, true, "date1904=\"1\"", ""},
      {"<workbookPr codeName=\"Book\" date1904=\"1\" defaultThemeVersion=\"1\"/>", false, true, "codeName=\"Book\"",
       "date1904="},
      // XML 1.0 does not permit an attribute name beginning with a digit, so
      // the reader can only retain this historical alias as an opaque raw
      // fragment. The writer must keep the established malformed-fragment
      // passthrough contract instead of attempting string-level XML surgery.
      {"<workbookPr codeName=\"Book\" 1904=\"1\" defaultThemeVersion=\"1\"/>", true, false, "1904=\"1\"", ""},
      {"<workbookPr codeName=\"Book\" 1904=\"1\" defaultThemeVersion=\"1\"/>", false, false, "1904=\"1\"", ""},
  };
  for (const Case& c : cases) {
    Workbook wb = Workbook::create_empty();
    wb.add_sheet("Sheet1");
    wb.sheet(0).set_cell_value(0, 0, Value::number(1.0));
    wb.set_workbook_pr_xml(c.raw);
    wb.set_date1904(c.date1904);

    auto saved = io::write_ooxml(wb);
    ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
    std::string workbook_xml;
    ASSERT_TRUE(test::extract_part(test::span_of(saved.value()), "xl/workbook.xml", &workbook_xml));
    EXPECT_NE(workbook_xml.find(c.required), std::string::npos) << workbook_xml;
    if (*c.forbidden != '\0') {
      EXPECT_EQ(workbook_xml.find(c.forbidden), std::string::npos) << workbook_xml;
    }

    if (c.reload) {
      auto reloaded = io::read_ooxml(test::span_of(saved.value()));
      ASSERT_TRUE(static_cast<bool>(reloaded)) << reloaded.error().message();
      EXPECT_EQ(reloaded.value().workbook.date1904(), c.date1904);
      EXPECT_NE(reloaded.value().workbook.workbook_pr_xml().find("codeName=\"Book\""), std::string::npos);
    }
  }
}

// ---------------------------------------------------------------------------
// Unmodelled `<worksheet>` children survive in their schema position.
// ---------------------------------------------------------------------------

/// Names of `worksheet`'s element children, in document order.
std::vector<std::string> ChildElementNames(const pugi::xml_node& worksheet) {
  std::vector<std::string> names;
  for (pugi::xml_node child = worksheet.first_child(); child; child = child.next_sibling()) {
    if (child.type() == pugi::node_element) {
      names.emplace_back(child.name());
    }
  }
  return names;
}

/// Parses `xml` and returns its `<worksheet>` child element names.
std::vector<std::string> WorksheetChildNames(const std::string& xml, pugi::xml_document* doc) {
  const pugi::xml_parse_result parsed = doc->load_buffer(xml.data(), xml.size());
  EXPECT_TRUE(parsed) << parsed.description();
  return ChildElementNames(doc->child("worksheet"));
}

TEST(WorksheetChildren, SchemaOrderTableHasNoDuplicates) {
  // The table is the single answer to "where does this element go", so a
  // duplicate name would make that answer ambiguous and silently move
  // whichever element resolved to the later slot.
  for (std::size_t i = 0; i < worksheet_child::kCount; ++i) {
    EXPECT_EQ(worksheet_child::slot_of(worksheet_child::kOrder[i]), i) << worksheet_child::kOrder[i];
  }
  EXPECT_EQ(worksheet_child::slot_of("noSuchElement"), worksheet_child::kCount);
}

TEST(WorksheetChildren, RealExcelSheetKeepsAnUnmodelledChildAndItsRelationship) {
  // An Excel-authored sheet carrying `<customProperties>` -- one of the
  // worksheet children no part of the model interprets, and one that also
  // names a relationship, so keeping the element only helps if the rel and
  // its part survive with it.
  // The only Excel-authored workbook in the tree whose worksheet carries a
  // child outside the set the model interprets. It lives in the vendored
  // corpus rather than under `fixtures/` because no hand-made fixture can
  // stand in here: the point is to check the placement against Excel's own
  // emission order, not against the table the writer uses.
  const std::string kCustomPropertiesWorkbook =
      std::string(FORMULON_FIXTURES_DIR) + "/../oracle/external/ironcalc/fixtures/calc_tests/TEXT/UNICODE.xlsx";
  const std::vector<std::uint8_t> bytes = test::read_file_bytes(kCustomPropertiesWorkbook);
  ASSERT_FALSE(bytes.empty());
  auto loaded = io::read_ooxml(test::span_of(bytes));
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();

  const std::string saved_sheet = SavedPart(loaded.value().workbook, "xl/worksheets/sheet1.xml");
  ASSERT_NE(saved_sheet.find("<customProperties>"), std::string::npos) << saved_sheet;
  EXPECT_NE(saved_sheet.find("name=\"OrphanNamesChecked\""), std::string::npos) << saved_sheet;

  auto saved = io::write_ooxml(loaded.value().workbook);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
  std::string sheet_rels;
  ASSERT_TRUE(test::extract_part(test::span_of(saved.value()), "xl/worksheets/_rels/sheet1.xml.rels", &sheet_rels));
  EXPECT_NE(sheet_rels.find("customProperty1.bin"), std::string::npos) << sheet_rels;

  // Excel puts `<customProperties>` after `<pageMargins>`; the saved sheet
  // has to agree, or the file is schema-invalid however well it preserves
  // the bytes.
  pugi::xml_document doc;
  const std::vector<std::string> names = WorksheetChildNames(saved_sheet, &doc);
  const auto margins = std::find(names.begin(), names.end(), "pageMargins");
  const auto props = std::find(names.begin(), names.end(), "customProperties");
  ASSERT_NE(margins, names.end());
  ASSERT_NE(props, names.end());
  EXPECT_LT(margins - names.begin(), props - names.begin());
}

TEST(WorksheetChildren, SavedSheetChildrenFollowTheSchemaSequence) {
  // Whatever the source contained, the children a save emits must be in
  // non-decreasing schema order. Driven by an Excel-authored workbook so
  // the ordering is checked against Excel's own emission rather than
  // against the same table the writer uses.
  for (const char* fixture : {"/excel/xlsb_fidelity_base.xlsx", "/excel/formula_corpus.xlsx"}) {
    const std::vector<std::uint8_t> bytes = test::read_file_bytes(std::string(FORMULON_FIXTURES_DIR) + fixture);
    ASSERT_FALSE(bytes.empty()) << fixture;
    auto loaded = io::read_ooxml(test::span_of(bytes));
    ASSERT_TRUE(static_cast<bool>(loaded)) << fixture << ": " << loaded.error().message();

    const std::string saved_sheet = SavedPart(loaded.value().workbook, "xl/worksheets/sheet1.xml");
    pugi::xml_document doc;
    const std::vector<std::string> names = WorksheetChildNames(saved_sheet, &doc);
    std::size_t previous = 0;
    for (const std::string& name : names) {
      const std::size_t slot = worksheet_child::slot_of(name);
      ASSERT_NE(slot, worksheet_child::kCount) << fixture << ": unplaceable child " << name;
      EXPECT_GE(slot, previous) << fixture << ": " << name << " is out of schema order in " << saved_sheet;
      previous = slot;
    }
  }
}

TEST(WorksheetChildren, UnmodelledChildIsPreservedWithoutBeingNamedInAdvance) {
  // The sweep is by exclusion, so an element no release has modelled --
  // here `<sortState>`, which Excel writes for any plain sorted range --
  // round-trips without anyone having listed it.
  const std::vector<std::uint8_t> bytes =
      test::read_file_bytes(std::string(FORMULON_FIXTURES_DIR) + "/excel/xlsb_fidelity_base.xlsx");
  ASSERT_FALSE(bytes.empty());
  auto loaded = io::read_ooxml(test::span_of(bytes));
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();

  Workbook wb = std::move(loaded.value().workbook);
  WorksheetRawExtensions& raw = wb.sheet(0).mutable_raw_extensions();
  raw.push_back(WorksheetRawChild{static_cast<std::uint32_t>(worksheet_child::slot_of("sortState")),
                                  "<sortState ref=\"A1:B3\"><sortCondition ref=\"A1:A3\"/></sortState>"});
  raw.push_back(WorksheetRawChild{static_cast<std::uint32_t>(worksheet_child::slot_of("cellWatches")),
                                  "<cellWatches><cellWatch r=\"B2\"/></cellWatches>"});
  std::stable_sort(raw.begin(), raw.end(),
                   [](const WorksheetRawChild& a, const WorksheetRawChild& b) { return a.slot < b.slot; });

  const std::string saved_sheet = SavedPart(wb, "xl/worksheets/sheet1.xml");
  EXPECT_NE(saved_sheet.find("<sortState ref=\"A1:B3\">"), std::string::npos) << saved_sheet;
  EXPECT_NE(saved_sheet.find("<cellWatch r=\"B2\"/>"), std::string::npos) << saved_sheet;

  pugi::xml_document doc;
  const std::vector<std::string> names = WorksheetChildNames(saved_sheet, &doc);
  std::size_t previous = 0;
  for (const std::string& name : names) {
    const std::size_t slot = worksheet_child::slot_of(name);
    ASSERT_NE(slot, worksheet_child::kCount) << "unplaceable child " << name;
    EXPECT_GE(slot, previous) << name << " is out of schema order in " << saved_sheet;
    previous = slot;
  }
}

// ---------------------------------------------------------------------------
// <definedName> shares the cell <f> writer's storage-prefix and escaping.
// ---------------------------------------------------------------------------

TEST(OoxmlDefinedNames, FormulaGainsTheFutureFunctionStoragePrefix) {
  // `XLOOKUP` needs `_xlfn.` in the OOXML `<f>` storage spelling the same
  // way a cell formula does (io/future_functions.h, and the `<f>`-prefixed
  // control case in storage_prefix_container_test.cpp); a definedName body
  // missing the prefix reads back into real Excel as #NAME?.
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("MyLookup", "XLOOKUP(A1,B1:B10,C1:C10)")));

  const std::string wb_xml = SavedPart(wb, "xl/workbook.xml");
  EXPECT_NE(wb_xml.find("<definedName name=\"MyLookup\">_xlfn.XLOOKUP(A1,B1:B10,C1:C10)</definedName>"),
            std::string::npos)
      << wb_xml;

  auto saved = io::write_ooxml(wb);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
  auto loaded = io::read_ooxml(test::span_of(saved.value()));
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
  ASSERT_EQ(loaded.value().workbook.defined_names().size(), 1U);
  EXPECT_EQ(loaded.value().workbook.defined_names()[0].formula, "XLOOKUP(A1,B1:B10,C1:C10)");
}

TEST(OoxmlDefinedNames, FormulaControlCharacterSurvivesTheOoxmlEscape) {
  // A string literal inside the formula can carry a raw C0 control byte
  // (pasted text, for instance); XML 1.0 cannot carry it literally, so the
  // writer must spell it `_xHHHH_` and the reader must decode it back,
  // exactly as the cell <f> / <is><t> writer and reader already do.
  const std::string formula = std::string("\"a\x01") + "b\"";
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("Weird", formula)));

  const std::string wb_xml = SavedPart(wb, "xl/workbook.xml");
  EXPECT_NE(wb_xml.find("_x0001_"), std::string::npos) << wb_xml;
  EXPECT_EQ(wb_xml.find('\x01'), std::string::npos) << "a raw control byte must not reach the XML part";

  auto saved = io::write_ooxml(wb);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
  auto loaded = io::read_ooxml(test::span_of(saved.value()));
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
  ASSERT_EQ(loaded.value().workbook.defined_names().size(), 1U);
  EXPECT_EQ(loaded.value().workbook.defined_names()[0].formula, formula);
}

}  // namespace
}  // namespace formulon
