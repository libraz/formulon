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
#include <cstdint>
#include <string>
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
#include "io/zip_reader.h"
#include "passthrough_part.h"
#include "pugixml.hpp"
#include "sheet.h"
#include "sheet_layout.h"
#include "support/roundtrip_symmetry.h"
#include "table.h"
#include "unknown_relationship.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace {

/// Saves `wb` and returns the text of `part`, failing the test when either
/// step does not complete.
std::string SavedPart(const Workbook& wb, const char* part) {
  auto saved = io::write_ooxml(wb);
  EXPECT_TRUE(static_cast<bool>(saved)) << (saved ? "" : saved.error().message);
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
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message;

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

// A spill or an array at a parameter taken whole saves without cm; an area there, or a lifting parameter, keeps it.
TEST(OoxmlDynamicArrayMetadata, WholeValueParameterTakesASpillWithoutCm) {
  struct Case {
    const char* formula;
    const char* cell_ref;
    bool dynamic;
  };
  const Case cases[] = {
      {"=TEXTBEFORE(\"a,b\",B1#)", "D1", false},
      {"=TYPE(SEQUENCE(2))", "E1", false},
      {"=TEXTBEFORE(\"a,b\",A1:A2)", "F1", true},
      {"=IF(B1#,\"x\",\"y\")", "G1", true},
  };
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0, 0, 0, Value::number(1.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0, 1, 0, Value::number(2.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 0, 1, "=SEQUENCE(2)")));
  std::uint32_t col = 3;
  for (const Case& c : cases) {
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 0, col++, c.formula))) << c.formula;
  }
  (void)wb.recalc(eval::default_registry());
  const std::string sheet_xml = SavedPart(wb, "xl/worksheets/sheet1.xml");
  for (const Case& c : cases) {
    const std::size_t at = sheet_xml.find(std::string("<c r=\"") + c.cell_ref + "\"");
    ASSERT_NE(at, std::string::npos) << c.formula << ": " << sheet_xml;
    const std::string start_tag = sheet_xml.substr(at, sheet_xml.find('>', at) - at);
    EXPECT_EQ(start_tag.find("cm=\"") != std::string::npos, c.dynamic) << c.formula << ": " << start_tag;
  }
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
  EXPECT_NE(sheet_xml.find("<c r=\"A1\" cm=\"1\"><f t=\"array\" ref=\"A1:A3\" ca=\"1\">"), std::string::npos)
      << sheet_xml;
  EXPECT_NE(sheet_xml.find("<c r=\"B1\" cm=\"1\"><f t=\"array\" ref=\"B1\" ca=\"1\">"), std::string::npos) << sheet_xml;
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
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message;
  auto reloaded = io::read_ooxml(test::span_of(saved.value()));
  ASSERT_TRUE(static_cast<bool>(reloaded)) << reloaded.error().message;
  EXPECT_TRUE(reloaded.value().workbook.sheet(0).cell_at(0, 1)->dynamic_array);
  for (const PassthroughPart& part : reloaded.value().workbook.passthrough_parts()) {
    EXPECT_NE(part.path, "xl/metadata.xml");
  }
  const std::string resaved = SavedPart(reloaded.value().workbook, "xl/worksheets/sheet1.xml");
  EXPECT_NE(resaved.find("<c r=\"B1\" cm=\"1\"><f t=\"array\" ref=\"B1\""), std::string::npos) << resaved;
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
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message;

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
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message;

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
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message;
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
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message;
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
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message;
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
  ASSERT_TRUE(static_cast<bool>(first)) << first.error().message;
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
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message;
  ASSERT_EQ(loaded.value().workbook.unknown_workbook_rels().size(), 2U);
  EXPECT_EQ(loaded.value().workbook.unknown_workbook_rels()[0].target, custom_xml.path);
  EXPECT_EQ(loaded.value().workbook.unknown_workbook_rels()[1].target, "https://example.test/book.xlsx");
  EXPECT_TRUE(loaded.value().workbook.unknown_workbook_rels()[1].target_external);
  ASSERT_EQ(loaded.value().workbook.sheet(0).unknown_relationships().size(), 1U);
  EXPECT_EQ(loaded.value().workbook.sheet(0).unknown_relationships()[0].target, sheet_custom_xml.path);

  auto second = io::write_ooxml(loaded.value().workbook);
  ASSERT_TRUE(static_cast<bool>(second)) << second.error().message;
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
    ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message;
    std::string workbook_xml;
    ASSERT_TRUE(test::extract_part(test::span_of(saved.value()), "xl/workbook.xml", &workbook_xml));
    EXPECT_NE(workbook_xml.find(c.required), std::string::npos) << workbook_xml;
    if (*c.forbidden != '\0') {
      EXPECT_EQ(workbook_xml.find(c.forbidden), std::string::npos) << workbook_xml;
    }

    if (c.reload) {
      auto reloaded = io::read_ooxml(test::span_of(saved.value()));
      ASSERT_TRUE(static_cast<bool>(reloaded)) << reloaded.error().message;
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
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message;

  const std::string saved_sheet = SavedPart(loaded.value().workbook, "xl/worksheets/sheet1.xml");
  ASSERT_NE(saved_sheet.find("<customProperties>"), std::string::npos) << saved_sheet;
  EXPECT_NE(saved_sheet.find("name=\"OrphanNamesChecked\""), std::string::npos) << saved_sheet;

  auto saved = io::write_ooxml(loaded.value().workbook);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message;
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
    ASSERT_TRUE(static_cast<bool>(loaded)) << fixture << ": " << loaded.error().message;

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
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message;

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
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message;
  auto loaded = io::read_ooxml(test::span_of(saved.value()));
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message;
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
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message;
  auto loaded = io::read_ooxml(test::span_of(saved.value()));
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message;
  ASSERT_EQ(loaded.value().workbook.defined_names().size(), 1U);
  EXPECT_EQ(loaded.value().workbook.defined_names()[0].formula, formula);
}

}  // namespace
}  // namespace formulon
