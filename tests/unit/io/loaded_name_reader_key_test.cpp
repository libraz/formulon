// A formula that reads a defined name is found as that name's reader under the key the name itself records, however
// the formula spells the name: a spelling only the narrow fold equates, and a load that respells the formula to the
// name's stored spelling, keep the reader reachable through `dependents_of_names`.

#include <algorithm>
#include <cstdint>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "cell.h"
#include "defined_name.h"
#include "eval/dep_extractor.h"
#include "eval/dep_graph.h"
#include "eval/function_registry.h"
#include "eval/recalc_engine.h"
#include "excel_profile.h"
#include "gtest/gtest.h"
#include "io/ooxml_reader.h"
#include "io/read_options.h"
#include "io/xlsb/reader.h"
#include "io/xlsb/writer.h"
#include "sheet.h"
#include "support/ooxml_package_fixture.h"
#include "support/roundtrip_symmetry.h"
#include "table.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace {

using eval::CellNodeId;
using eval::NameRefKey;

// U+10400 and U+10428: equal under the narrow fold, distinct under the wide one.
constexpr const char* kUpper = "\xF0\x90\x90\x80";
constexpr const char* kLower = "\xF0\x90\x90\xA8";

struct Formula {
  int sheet;  // 0-based
  const char* ref;
  const char* text;
};

// Sheet `sheet` of two: C5:C9 hold 1..5 on Sheet1, plus the formulas placed on it.
std::string SheetXml(int sheet, const std::vector<Formula>& formulas) {
  std::string out = "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetData>";
  for (int row = 1; row <= 9; ++row) {
    std::string cells;
    for (const Formula& f : formulas) {
      if (f.sheet == sheet && std::string_view(f.ref).substr(1) == std::to_string(row)) {
        cells += std::string("<c r=\"") + f.ref + "\"><f>" + f.text + "</f></c>";
      }
    }
    if (sheet == 0 && row >= 5) {
      cells += "<c r=\"C" + std::to_string(row) + "\"><v>" + std::to_string(row - 4) + "</v></c>";
    }
    if (!cells.empty()) {
      out += "<row r=\"" + std::to_string(row) + "\">" + cells + "</row>";
    }
  }
  out += "</sheetData></worksheet>";
  return out;
}

// A two-sheet xlsx with `names_xml` as its definedNames and the given formulas.
std::vector<std::uint8_t> AuthorBook(const std::string& names_xml, const std::vector<Formula>& formulas) {
  std::string types =
      "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
      "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">"
      "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>"
      "<Default Extension=\"xml\" ContentType=\"application/xml\"/>"
      "<Override PartName=\"/xl/workbook.xml\" ContentType=\"";
  types += test::kXlsxWorkbookContentType;
  types += "\"/>";
  std::string workbook =
      "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
      "<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" "
      "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"><sheets>";
  std::string rels =
      "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
      "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">";
  for (int i = 1; i <= 2; ++i) {
    const std::string n = std::to_string(i);
    types += "<Override PartName=\"/xl/worksheets/sheet" + n +
             ".xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>";
    workbook += "<sheet name=\"Sheet" + n + "\" sheetId=\"" + n + "\" r:id=\"rId" + n + "\"/>";
    rels += "<Relationship Id=\"rId" + n +
            "\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" "
            "Target=\"worksheets/sheet" +
            n + ".xml\"/>";
  }
  types += "</Types>";
  workbook += "</sheets><definedNames>" + names_xml + "</definedNames></workbook>";
  rels += "</Relationships>";
  const std::string sheet2 = SheetXml(1, formulas);
  return test::BuildOoxmlPackage(types, SheetXml(0, formulas), workbook, rels, {{"xl/worksheets/sheet2.xml", sheet2}});
}

io::ReadOptions Under(ExcelProfile profile) {
  io::ReadOptions options;
  options.profile = profile;
  return options;
}

Workbook LoadXlsx(const std::vector<std::uint8_t>& bytes, ExcelProfile profile = mac_365_en_us_profile()) {
  auto loaded = io::read_ooxml(test::span_of(bytes), Under(profile));
  EXPECT_TRUE(static_cast<bool>(loaded)) << (loaded ? "" : loaded.error().message());
  return loaded ? std::move(loaded.value().workbook) : Workbook::create_empty();
}

// `xlsx` saved as an .xlsb from a German load, where `Print_Area` stays an ordinary name, and loaded as en-US.
Workbook LoadAsXlsb(const std::vector<std::uint8_t>& xlsx) {
  const Workbook unfolded = LoadXlsx(xlsx, ExcelProfile{ExcelHost::kMac365, ExcelLocale::kDeDE});
  auto saved = io::xlsb::write_xlsb(unfolded);
  EXPECT_TRUE(static_cast<bool>(saved)) << (saved ? "" : saved.error().message());
  if (!saved) {
    return Workbook::create_empty();
  }
  auto loaded = io::xlsb::read_xlsb(test::span_of(saved.value()), Under(mac_365_en_us_profile()));
  EXPECT_TRUE(static_cast<bool>(loaded)) << (loaded ? "" : loaded.error().message());
  return loaded ? std::move(loaded.value().workbook) : Workbook::create_empty();
}

void Recalc(Workbook& wb) {
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
}

double NumberAt(const Workbook& wb, std::size_t sheet, std::uint32_t row, std::uint32_t col) {
  const Cell* cell = wb.sheet(sheet).cell_at(row, col);
  if (cell == nullptr || !cell->cached_value.is_number()) {
    ADD_FAILURE() << "no number at sheet " << sheet << " row " << row << " col " << col;
    return -1.0;
  }
  return cell->cached_value.as_number();
}

// True when the engine lists `reader` among the readers of the defined name `entry`, keyed as the name records it.
bool ListedAsReader(const Workbook& wb, const DefinedName& entry, CellNodeId reader) {
  const std::int32_t scope = entry.local_sheet_id >= 0 ? entry.local_sheet_id : NameRefKey::kBookScope;
  const std::vector<CellNodeId> readers =
      wb.recalc_engine().dependents_of_names({NameRefKey{scope, eval::name_record_key(entry.name)}});
  return std::find(readers.begin(), readers.end(), reader) != readers.end();
}

TEST(NameReaderKey, ANarrowFoldSpellingIsAReaderOfTheName) {
  Workbook wb = Workbook::create();
  wb.add_sheet("Sheet2");
  wb.set_defined_names({DefinedName{kUpper, "=Sheet1!$C$5", -1, false, ""}});
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0, 4, 2, Value::number(3.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(1, 0, 0, std::string("=ROW(") + kLower + ")")));
  Recalc(wb);
  EXPECT_EQ(NumberAt(wb, 1, 0, 0), 5.0);
  EXPECT_TRUE(ListedAsReader(wb, wb.defined_names()[0], CellNodeId{1, 0, 0}));

  ASSERT_TRUE(static_cast<bool>(wb.insert_rows(0, 0, 2)));
  ASSERT_EQ(wb.defined_names()[0].formula, "=Sheet1!$C$7");
  Recalc(wb);
  EXPECT_EQ(NumberAt(wb, 1, 0, 0), 7.0);
}

TEST(NameReaderKey, ALoadRespelledToTheNameIsAReaderOfTheName) {
  const std::string names = std::string("<definedName name=\"") + kUpper + "\">Sheet1!$C$5</definedName>";
  const std::string reader = std::string("ROW(") + kLower + ")";
  Workbook wb = LoadXlsx(AuthorBook(names, {{1, "A1", reader.c_str()}}));
  ASSERT_EQ(wb.defined_names().size(), 1U);
  Recalc(wb);
  EXPECT_EQ(NumberAt(wb, 1, 0, 0), 5.0);
  EXPECT_TRUE(ListedAsReader(wb, wb.defined_names()[0], CellNodeId{1, 0, 0}));

  ASSERT_TRUE(static_cast<bool>(wb.insert_rows(0, 0, 2)));
  ASSERT_EQ(wb.defined_names()[0].formula, "Sheet1!$C$7");
  Recalc(wb);
  EXPECT_EQ(NumberAt(wb, 1, 0, 0), 7.0);
}

TEST(NameReaderKey, ABuiltInNameFoldedOnLoadKeepsItsReader) {
  const std::string names = "<definedName name=\"Print_Area\" localSheetId=\"0\">Sheet1!$C$5:$C$9</definedName>";
  Workbook wb = LoadXlsx(AuthorBook(names, {{0, "E1", "ROWS(Print_Area)"}}));
  ASSERT_EQ(wb.defined_names().size(), 1U);
  ASSERT_EQ(wb.defined_names()[0].name, "_xlnm.Print_Area");
  ASSERT_EQ(wb.sheet(0).cell_at(0, 4)->formula_text, "=ROWS(_xlnm.Print_Area)");
  Recalc(wb);
  EXPECT_EQ(NumberAt(wb, 0, 0, 4), 5.0);
  EXPECT_TRUE(ListedAsReader(wb, wb.defined_names()[0], CellNodeId{0, 0, 4}));

  // Rows 6..7 go: the name shrinks to C5:C7.
  ASSERT_TRUE(static_cast<bool>(wb.delete_rows(0, 5, 2)));
  ASSERT_EQ(wb.defined_names()[0].formula, "Sheet1!$C$5:$C$7");
  Recalc(wb);
  EXPECT_EQ(NumberAt(wb, 0, 0, 4), 3.0);
}

TEST(NameReaderKey, ABuiltInNameFoldedOnLoadGrowsForItsReader) {
  const std::string names = "<definedName name=\"Print_Area\" localSheetId=\"0\">Sheet1!$C$5:$C$9</definedName>";
  Workbook wb = LoadXlsx(AuthorBook(names, {{0, "E1", "ROWS(Print_Area)"}}));
  Recalc(wb);
  EXPECT_EQ(NumberAt(wb, 0, 0, 4), 5.0);

  // Two rows open inside the print area: the name grows to C5:C11 while its reader stays put.
  ASSERT_TRUE(static_cast<bool>(wb.insert_rows(0, 6, 2)));
  ASSERT_EQ(wb.defined_names()[0].formula, "Sheet1!$C$5:$C$11");
  Recalc(wb);
  EXPECT_EQ(NumberAt(wb, 0, 0, 4), 7.0);
}

TEST(NameReaderKey, ABuiltInNameFoldedOnLoadFeedsItsReader) {
  const std::string names = "<definedName name=\"Print_Area\" localSheetId=\"0\">Sheet1!$C$5:$C$9</definedName>";
  const std::vector<std::uint8_t> xlsx = AuthorBook(names, {{0, "E1", "SUM(Print_Area)"}});
  std::vector<std::pair<const char*, Workbook>> books;
  books.emplace_back("xlsx", LoadXlsx(xlsx));
  books.emplace_back("xlsb", LoadAsXlsb(xlsx));
  for (auto& [format, wb] : books) {
    SCOPED_TRACE(format);
    ASSERT_EQ(wb.defined_names().size(), 1U);
    ASSERT_EQ(wb.defined_names()[0].name, "_xlnm.Print_Area");
    Recalc(wb);
    EXPECT_EQ(NumberAt(wb, 0, 0, 4), 15.0);
    EXPECT_TRUE(ListedAsReader(wb, wb.defined_names()[0], CellNodeId{0, 0, 4}));

    ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0, 5, 2, Value::number(12.0))));
    Recalc(wb);
    EXPECT_EQ(NumberAt(wb, 0, 0, 4), 25.0);
  }
}

TEST(NameReaderKey, ANarrowFoldTableSpellingIsAReaderOfTheTable) {
  Workbook wb = Workbook::create();
  wb.add_sheet("Sheet2");
  TableMetadata table;
  table.id = 1;
  table.name = kUpper;
  table.display_name = kUpper;
  table.ref = "A1:B5";
  table.sheet_index = 0;
  table.header_row = true;
  for (const char* column : {"Name", "Amt"}) {
    TableColumn entry;
    entry.id = static_cast<std::uint32_t>(table.columns.size() + 1U);
    entry.name = column;
    table.columns.push_back(std::move(entry));
  }
  std::vector<TableMetadata> tables;
  tables.push_back(std::move(table));
  wb.set_tables(std::move(tables));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(1, 0, 0, std::string("=MIN(ROW(") + kLower + "[Amt]))")));
  Recalc(wb);
  EXPECT_EQ(NumberAt(wb, 1, 0, 0), 2.0);
  const std::vector<CellNodeId> readers =
      wb.recalc_engine().dependents_of_tables({eval::name_record_key(wb.tables()[0].name)});
  EXPECT_NE(std::find(readers.begin(), readers.end(), CellNodeId{1, 0, 0}), readers.end());

  ASSERT_TRUE(static_cast<bool>(wb.insert_rows(0, 0, 2)));
  ASSERT_EQ(wb.tables()[0].ref, "A3:B7");
  Recalc(wb);
  EXPECT_EQ(NumberAt(wb, 1, 0, 0), 4.0);
}

TEST(NameReaderKey, ANameDefinedAfterANarrowFoldReaderFindsIt) {
  Workbook wb = Workbook::create();
  wb.add_sheet("Sheet2");
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0, 4, 2, Value::number(3.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(1, 0, 0, std::string("=ROW(") + kLower + ")")));
  Recalc(wb);
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name(kUpper, "Sheet1!$C$5")));
  Recalc(wb);
  EXPECT_EQ(NumberAt(wb, 1, 0, 0), 5.0);
  EXPECT_TRUE(ListedAsReader(wb, wb.defined_names()[0], CellNodeId{1, 0, 0}));

  ASSERT_TRUE(static_cast<bool>(wb.insert_rows(0, 0, 2)));
  Recalc(wb);
  EXPECT_EQ(NumberAt(wb, 1, 0, 0), 7.0);
}

TEST(NameReaderKey, DeletingTheBoundNameHandsTheReaderToTheFoldedOne) {
  Workbook wb = Workbook::create();
  wb.add_sheet("Sheet2");
  wb.set_defined_names(
      {DefinedName{kUpper, "=Sheet1!$C$5", -1, false, ""}, DefinedName{kLower, "=Sheet1!$D$9", -1, false, ""}});
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(1, 0, 0, std::string("=ROW(") + kLower + ")")));
  Recalc(wb);
  EXPECT_EQ(NumberAt(wb, 1, 0, 0), 9.0);

  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name(kLower, "")));
  ASSERT_EQ(wb.defined_names().size(), 1U);
  Recalc(wb);
  EXPECT_EQ(NumberAt(wb, 1, 0, 0), 5.0);
  EXPECT_TRUE(ListedAsReader(wb, wb.defined_names()[0], CellNodeId{1, 0, 0}));

  ASSERT_TRUE(static_cast<bool>(wb.insert_rows(0, 0, 2)));
  Recalc(wb);
  EXPECT_EQ(NumberAt(wb, 1, 0, 0), 7.0);
}

}  // namespace
}  // namespace formulon
