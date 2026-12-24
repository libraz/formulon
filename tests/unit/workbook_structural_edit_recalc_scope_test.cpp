// Which formulas a structural edit recalculates in a book whose cached values were kept at open. Every plant is
// saved with a cached 999 that no formula computes, so a plant still reading 999 after the edit and a recalc was
// not recalculated. The expectations are Mac Excel's: every formula on the edited sheet, every formula naming one of
// its cells or reading it through a defined name or a table, a formula lying between two formulas naming it at most
// three cells apart in a column or row of another sheet, and the formulas reading any of these.

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <map>
#include <string>
#include <string_view>
#include <tuple>
#include <utility>
#include <vector>

#include "eval/function_registry.h"
#include "eval/recalc_engine.h"
#include "gtest/gtest.h"
#include "io/ooxml_reader.h"
#include "io/read_options.h"
#include "io/zip_reader.h"
#include "support/ooxml_package_fixture.h"
#include "utils/a1_ref.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace {

constexpr int kSheets = 5;
constexpr double kPlanted = 999.0;

// One formula cell saved with the planted cache; `recalculated` is what it computes.
struct Plant {
  const char* id;
  char book;
  int sheet;
  const char* cell;
  const char* formula;
  double recalculated;
};

// Book 'a' edits Sheet1, books 'b' and 'c' edit Sheet3; each holds A1:A30 = 1..30, E2 = 5 and E20 = 7 on that
// sheet. Book 'c' also holds Z1 = 9, A40 = 40, the tables tX (H1:H4, column V = 1..3) and tW (J40:J43, column
// W = 10..30) on Sheet3, Sheet5!A1 = 3, and the names nX = Sheet3!A2, nA = Sheet3!A1, nZ = Sheet3!Z1,
// nB = Sheet3!A40 and nY = Sheet5!A1. Its plants: formulas between two readers of Sheet3 at a given distance along
// Sheet1 columns and Sheet2 rows (R01-R33); readers through names and tables, which recalculate but bracket nothing,
// and a dependent, on Sheet4 (R34-R48); a row bracket of two Sheet3!A2 readers and a formula reading nothing on
// Sheet5 (R49-R52).
constexpr Plant kPlants[] = {
    {"P01", 'a', 1, "G1", "4*1", 4},
    {"P02", 'a', 1, "G30", "5*1", 5},
    {"P03", 'a', 2, "B1", "Sheet1!E20*1", 7},
    {"P04", 'a', 2, "B2", "1*1", 1},
    {"P05", 'a', 2, "C2", "15*1", 15},
    {"P06", 'a', 2, "B3", "Sheet1!E2*1", 5},
    {"P07", 'a', 2, "B4", "6*1", 6},
    {"P08", 'a', 3, "B1", "Sheet1!A2*1", 2},
    {"P09", 'a', 3, "B2", "2*1", 2},
    {"P10", 'a', 3, "B3", "Sheet1!A5*1", 5},
    {"P11", 'a', 4, "B1", "Sheet1!E20*2", 14},
    {"P12", 'a', 4, "B2", "Sheet1!A25*1", 25},
    {"P13", 'a', 4, "B3", "3*1", 3},
    {"P14", 'a', 5, "B1", "Sheet3!B1+10", 12},
    {"P15", 'a', 5, "B2", "7*1", 7},
    {"Q01", 'b', 1, "D5", "Sheet3!A2*1", 2},
    {"Q02", 'b', 1, "D6", "8*1", 8},
    {"Q03", 'b', 1, "D7", "Sheet3!E20*1", 7},
    {"Q04", 'b', 1, "D8", "9*1", 9},
    {"Q05", 'b', 2, "D5", "Sheet3!E20*2", 14},
    {"Q06", 'b', 2, "D6", "10*1", 10},
    {"Q07", 'b', 3, "G1", "11*1", 11},
    {"Q08", 'b', 3, "G30", "12*1", 12},
    {"Q09", 'b', 4, "B5", "Sheet3!A2*2", 4},
    {"Q10", 'b', 4, "C6", "13*1", 13},
    {"Q11", 'b', 4, "B7", "Sheet3!E2*1", 5},
    {"Q12", 'b', 4, "D8", "14*1", 14},
    {"Q13", 'b', 5, "B1", "Sheet2!D5+10", 24},
    {"R01", 'c', 1, "B1", "Sheet3!A3*1", 3},
    {"R02", 'c', 1, "B2", "101*1", 101},
    {"R03", 'c', 1, "B3", "Sheet3!A4*1", 4},
    {"R04", 'c', 1, "D5", "Sheet3!A5*1", 5},
    {"R05", 'c', 1, "D6", "102*1", 102},
    {"R06", 'c', 1, "D8", "Sheet3!A6*1", 6},
    {"R07", 'c', 1, "F10", "Sheet3!A7*1", 7},
    {"R08", 'c', 1, "F11", "103*1", 103},
    {"R09", 'c', 1, "F13", "Sheet3!A8*1", 8},
    {"R10", 'c', 1, "H15", "Sheet3!A2*2", 4},
    {"R11", 'c', 1, "H17", "104*1", 104},
    {"R12", 'c', 1, "H19", "Sheet3!A3*2", 6},
    {"R13", 'c', 1, "J21", "Sheet3!A4*2", 8},
    {"R14", 'c', 1, "J22", "105*1", 105},
    {"R15", 'c', 1, "J25", "Sheet3!A5*2", 10},
    {"R16", 'c', 1, "V63", "Sheet3!A2*4", 8},
    {"R17", 'c', 1, "V64", "111*1", 111},
    {"R18", 'c', 1, "V65", "112*1", 112},
    {"R19", 'c', 1, "V66", "Sheet3!A3*4", 12},
    {"R20", 'c', 1, "X68", "Sheet3!A4*4", 16},
    {"R21", 'c', 1, "X69", "113*1", 113},
    {"R22", 'c', 1, "X70", "114*1", 114},
    {"R23", 'c', 1, "X72", "Sheet3!A5*4", 20},
    {"R24", 'c', 2, "B2", "Sheet3!A4*6", 24},
    {"R25", 'c', 2, "C2", "130*1", 130},
    {"R26", 'c', 2, "D2", "Sheet3!A5*6", 30},
    {"R27", 'c', 2, "K6", "Sheet3!A8*6", 48},
    {"R28", 'c', 2, "M6", "132*1", 132},
    {"R29", 'c', 2, "O6", "Sheet3!A2*7", 14},
    {"R30", 'c', 2, "AL14", "Sheet3!A2*8", 16},
    {"R31", 'c', 2, "AM14", "136*1", 136},
    {"R32", 'c', 2, "AN14", "137*1", 137},
    {"R33", 'c', 2, "AO14", "Sheet3!A3*8", 24},
    {"R34", 'c', 4, "B1", "Sheet3!A5*9", 45},
    {"R35", 'c', 4, "B2", "148*1", 148},
    {"R36", 'c', 4, "B3", "nX*3", 6},
    {"R37", 'c', 4, "D5", "nX*4", 8},
    {"R38", 'c', 4, "D6", "149*1", 149},
    {"R39", 'c', 4, "D7", "Sheet3!A6*9", 54},
    {"R40", 'c', 4, "F9", "Sheet4!F11+1", 64},
    {"R41", 'c', 4, "F10", "150*1", 150},
    {"R42", 'c', 4, "F11", "Sheet3!A7*9", 63},
    {"R43", 'c', 4, "H13", "SUM(tW[W])", 60},
    {"R44", 'c', 4, "H15", "SUM(tX[V])", 6},
    {"R45", 'c', 4, "J17", "nA*5", 5},
    {"R46", 'c', 4, "J19", "nZ*1", 9},
    {"R47", 'c', 4, "J21", "nB*1", 40},
    {"R48", 'c', 4, "L23", "nY*1", 3},
    {"R49", 'c', 5, "B3", "Sheet3!A2*7", 14},
    {"R50", 'c', 5, "C3", "151*1", 151},
    {"R51", 'c', 5, "D3", "Sheet3!A2*8", 16},
    {"R52", 'c', 5, "B6", "152*1", 152},
};

int EditedSheet(char book) {
  return book == 'a' ? 1 : 3;
}

std::uint32_t RowOf(const char* a1) {
  std::uint32_t row = 0;
  std::uint32_t col = 0;
  EXPECT_TRUE(a1::parse_a1_ref(a1, &row, &col)) << a1;
  return row;
}

std::uint32_t ColOf(const char* a1) {
  std::uint32_t row = 0;
  std::uint32_t col = 0;
  EXPECT_TRUE(a1::parse_a1_ref(a1, &row, &col)) << a1;
  return col;
}

std::string SheetXml(char book, int sheet) {
  std::map<std::pair<std::uint32_t, std::uint32_t>, std::string> cells;
  const auto put = [&cells](const char* ref, std::string body) {
    cells[{RowOf(ref), ColOf(ref)}] = "<c r=\"" + std::string(ref) + "\">" + body + "</c>";
  };
  if (sheet == EditedSheet(book)) {
    for (int r = 1; r <= 30; ++r) {
      const std::string ref = "A" + std::to_string(r);
      put(ref.c_str(), "<v>" + std::to_string(r) + "</v>");
    }
    put("E2", "<v>5</v>");
    put("E20", "<v>7</v>");
  }
  const bool tables = book == 'c' && sheet == 3;
  if (tables) {
    put("Z1", "<v>9</v>");
    put("A40", "<v>40</v>");
    for (const auto& [head, column, first] : {std::tuple<const char*, const char*, int>{"H1", "V", 1},
                                              std::tuple<const char*, const char*, int>{"J40", "W", 10}}) {
      cells[{RowOf(head), ColOf(head)}] =
          "<c r=\"" + std::string(head) + "\" t=\"inlineStr\"><is><t>" + column + "</t></is></c>";
      for (int i = 1; i <= 3; ++i) {
        const std::string ref = std::string(1, head[0]) + std::to_string(RowOf(head) + 1U + i);
        put(ref.c_str(), "<v>" + std::to_string(first * i) + "</v>");
      }
    }
  }
  if (book == 'c' && sheet == 1) {
    put("F12", "<v>500</v>");
  }
  if (book == 'c' && sheet == 5) {
    put("A1", "<v>3</v>");
  }
  for (const Plant& p : kPlants) {
    if (p.book == book && p.sheet == sheet) {
      put(p.cell, "<f>" + std::string(p.formula) + "</f><v>999</v>");
    }
  }
  std::string out =
      "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" "
      "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"><sheetData>";
  std::uint32_t open_row = UINT32_MAX;
  for (const auto& [at, body] : cells) {
    if (at.first != open_row) {
      out += open_row == UINT32_MAX ? "" : "</row>";
      out += "<row r=\"" + std::to_string(at.first + 1U) + "\">";
      open_row = at.first;
    }
    out += body;
  }
  out += open_row == UINT32_MAX ? "" : "</row>";
  out += "</sheetData>";
  if (tables) {
    out += "<tableParts count=\"2\"><tablePart r:id=\"rId1\"/><tablePart r:id=\"rId2\"/></tableParts>";
  }
  return out + "</worksheet>";
}

// A five-sheet book in the shape whose cached values an automatic open keeps.
Workbook LoadBook(char book) {
  std::string types =
      "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">"
      "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>"
      "<Default Extension=\"xml\" ContentType=\"application/xml\"/>"
      "<Override PartName=\"/xl/workbook.xml\" ContentType=\"" +
      std::string(test::kXlsxWorkbookContentType) + "\"/>";
  std::string sheets;
  std::string rels = "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">";
  for (int i = 1; i <= kSheets; ++i) {
    const std::string n = std::to_string(i);
    types += "<Override PartName=\"/xl/worksheets/sheet" + n +
             ".xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>";
    sheets += "<sheet name=\"Sheet" + n + "\" sheetId=\"" + n + "\" r:id=\"rId" + n + "\"/>";
    rels += "<Relationship Id=\"rId" + n +
            "\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" "
            "Target=\"worksheets/sheet" +
            n + ".xml\"/>";
  }
  std::vector<std::pair<std::string, std::string>> parts;
  std::string names;
  if (book == 'c') {
    const std::string table_type = "application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml";
    std::string sheet_rels = "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">";
    int id = 0;
    for (const auto& [name, ref, column] : {std::tuple<const char*, const char*, const char*>{"tX", "H1:H4", "V"},
                                            std::tuple<const char*, const char*, const char*>{"tW", "J40:J43", "W"}}) {
      const std::string n = std::to_string(++id);
      types += "<Override PartName=\"/xl/tables/table" + n + ".xml\" ContentType=\"" + table_type + "\"/>";
      sheet_rels += "<Relationship Id=\"rId" + n +
                    "\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/table\" "
                    "Target=\"../tables/table" +
                    n + ".xml\"/>";
      parts.emplace_back(
          "xl/tables/table" + n + ".xml",
          "<table xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" id=\"" + n + "\" name=\"" + name +
              "\" displayName=\"" + name + "\" ref=\"" + ref + "\" totalsRowShown=\"0\"><autoFilter ref=\"" + ref +
              "\"/><tableColumns count=\"1\"><tableColumn id=\"1\" name=\"" + column + "\"/></tableColumns></table>");
    }
    parts.emplace_back("xl/worksheets/_rels/sheet3.xml.rels", sheet_rels + "</Relationships>");
    names =
        "<definedNames><definedName name=\"nX\">Sheet3!$A$2</definedName>"
        "<definedName name=\"nA\">Sheet3!$A$1</definedName><definedName name=\"nZ\">Sheet3!$Z$1</definedName>"
        "<definedName name=\"nB\">Sheet3!$A$40</definedName>"
        "<definedName name=\"nY\">Sheet5!$A$1</definedName></definedNames>";
  }
  types += "</Types>";
  rels += "</Relationships>";
  const std::string workbook =
      "<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" "
      "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">" +
      std::string(test::kExcelSavedFileVersionXml) + "<sheets>" + sheets + "</sheets>" + names +
      "<calcPr calcId=\"191029\"/>" + std::string(test::kExcelSavedCalcFeaturesXml) + "</workbook>";
  std::vector<std::string> bodies;
  std::vector<std::string> paths;
  for (int i = 1; i <= kSheets; ++i) {
    bodies.push_back(SheetXml(book, i));
    paths.push_back("xl/worksheets/sheet" + std::to_string(i) + ".xml");
  }
  std::vector<std::pair<const char*, std::string_view>> extra;
  for (int i = 1; i < kSheets; ++i) {
    extra.emplace_back(paths[static_cast<std::size_t>(i)].c_str(), bodies[static_cast<std::size_t>(i)]);
  }
  for (const auto& [path, body] : parts) {
    extra.emplace_back(path.c_str(), body);
  }
  const std::vector<std::uint8_t> bytes = test::BuildOoxmlPackage(types, bodies[0], workbook, rels, extra);
  auto read = io::read_ooxml(io::ByteSpan{bytes.data(), bytes.size()}, io::ReadOptions{});
  EXPECT_TRUE(static_cast<bool>(read)) << (read ? "" : read.error().message);
  return read ? std::move(read.value().workbook) : Workbook::create_empty();
}

double Read(const Workbook& wb, int sheet, const char* cell) {
  const Value v = wb.sheet(static_cast<std::size_t>(sheet - 1)).resolve_cell_value(RowOf(cell), ColOf(cell));
  EXPECT_TRUE(v.is_number()) << "Sheet" << sheet << "!" << cell;
  return v.is_number() ? v.as_number() : -1.0;
}

// Where a plant stands after the edit and whether Excel recalculated it.
struct Outcome {
  const char* id;
  int sheet;
  const char* cell;
  bool recalculated;
};

void ExpectOutcomes(const Workbook& wb, char book, const std::vector<Outcome>& outcomes) {
  std::size_t checked = 0;
  for (const Plant& p : kPlants) {
    if (p.book != book) {
      continue;
    }
    for (const Outcome& o : outcomes) {
      if (std::string_view(o.id) == p.id) {
        EXPECT_EQ(Read(wb, o.sheet, o.cell), o.recalculated ? p.recalculated : kPlanted) << p.id;
        ++checked;
      }
    }
  }
  EXPECT_EQ(checked, outcomes.size());
}

// Every plant of `book`, in place: one off the edited sheet keeps its cell. A plant listed in `ids` is recalculated
// when `ids_recalculate` holds, and the others are not; otherwise the reverse.
std::vector<Outcome> InPlaceOutcomes(char book, const std::vector<std::string_view>& ids, bool ids_recalculate) {
  std::vector<Outcome> out;
  for (const Plant& p : kPlants) {
    if (p.book == book) {
      const bool listed = std::find(ids.begin(), ids.end(), std::string_view(p.id)) != ids.end();
      out.push_back(Outcome{p.id, p.sheet, p.cell, listed == ids_recalculate});
    }
  }
  return out;
}

// The book 'c' plants Excel leaves alone under each row or column edit of Sheet3: a formula between two readers
// four or more apart, one between a reader and a name reader or a dependent, one reading another sheet's name,
// and one reading nothing.
std::vector<std::string_view> KeptByEdit() {
  return {"R11", "R14", "R21", "R22", "R28", "R35", "R38", "R41", "R48", "R52"};
}

void Recalc(Workbook& wb) {
  const auto done = wb.recalc(eval::default_registry());
  EXPECT_TRUE(static_cast<bool>(done)) << (done ? "" : done.error().message);
}

TEST(StructuralEditRecalcScope, OpenKeepsEveryPlantedCache) {
  for (const char book : {'a', 'b', 'c'}) {
    Workbook wb = LoadBook(book);
    Recalc(wb);
    for (const Plant& p : kPlants) {
      if (p.book == book) {
        EXPECT_EQ(Read(wb, p.sheet, p.cell), kPlanted) << p.id;
      }
    }
  }
}

TEST(StructuralEditRecalcScope, ValueEditRecalculatesNoPlant) {
  Workbook wb = LoadBook('a');
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0, 49, 25, Value::number(1.0))));
  Recalc(wb);
  for (const Plant& p : kPlants) {
    if (p.book == 'a') {
      EXPECT_EQ(Read(wb, p.sheet, p.cell), kPlanted) << p.id;
    }
  }
}

TEST(StructuralEditRecalcScope, InsertRowsRecalculatesTheSheetAndItsReaders) {
  Workbook wb = LoadBook('a');
  ASSERT_TRUE(static_cast<bool>(wb.insert_rows(0, 9, 3)));
  Recalc(wb);
  ExpectOutcomes(wb, 'a',
                 {{"P01", 1, "G1", true},
                  {"P02", 1, "G33", true},
                  {"P03", 2, "B1", true},
                  {"P04", 2, "B2", true},
                  {"P05", 2, "C2", false},
                  {"P06", 2, "B3", true},
                  {"P07", 2, "B4", false},
                  {"P08", 3, "B1", true},
                  {"P09", 3, "B2", true},
                  {"P10", 3, "B3", true},
                  {"P11", 4, "B1", true},
                  {"P12", 4, "B2", true},
                  {"P13", 4, "B3", false},
                  {"P14", 5, "B1", true},
                  {"P15", 5, "B2", false}});
}

TEST(StructuralEditRecalcScope, InsertColumnRecalculatesTheSheetAndItsReaders) {
  Workbook wb = LoadBook('a');
  ASSERT_TRUE(static_cast<bool>(wb.insert_cols(0, 2, 1)));
  Recalc(wb);
  ExpectOutcomes(wb, 'a',
                 {{"P01", 1, "H1", true},
                  {"P02", 1, "H30", true},
                  {"P03", 2, "B1", true},
                  {"P04", 2, "B2", true},
                  {"P05", 2, "C2", false},
                  {"P06", 2, "B3", true},
                  {"P07", 2, "B4", false},
                  {"P08", 3, "B1", true},
                  {"P09", 3, "B2", true},
                  {"P10", 3, "B3", true},
                  {"P11", 4, "B1", true},
                  {"P12", 4, "B2", true},
                  {"P13", 4, "B3", false},
                  {"P14", 5, "B1", true},
                  {"P15", 5, "B2", false}});
}

TEST(StructuralEditRecalcScope, DeleteRowRecalculatesTheSheetAndItsReaders) {
  Workbook wb = LoadBook('a');
  ASSERT_TRUE(static_cast<bool>(wb.delete_rows(0, 9, 1)));
  Recalc(wb);
  ExpectOutcomes(wb, 'a',
                 {{"P01", 1, "G1", true},
                  {"P02", 1, "G29", true},
                  {"P03", 2, "B1", true},
                  {"P04", 2, "B2", true},
                  {"P05", 2, "C2", false},
                  {"P06", 2, "B3", true},
                  {"P07", 2, "B4", false},
                  {"P08", 3, "B1", true},
                  {"P09", 3, "B2", true},
                  {"P10", 3, "B3", true},
                  {"P11", 4, "B1", true},
                  {"P12", 4, "B2", true},
                  {"P13", 4, "B3", false},
                  {"P14", 5, "B1", true},
                  {"P15", 5, "B2", false}});
}

TEST(StructuralEditRecalcScope, DeleteRowOnAMiddleSheetReachesSheetsOnEitherSide) {
  Workbook wb = LoadBook('b');
  ASSERT_TRUE(static_cast<bool>(wb.delete_rows(2, 9, 1)));
  Recalc(wb);
  ExpectOutcomes(wb, 'b',
                 {{"Q01", 1, "D5", true},
                  {"Q02", 1, "D6", true},
                  {"Q03", 1, "D7", true},
                  {"Q04", 1, "D8", false},
                  {"Q05", 2, "D5", true},
                  {"Q06", 2, "D6", false},
                  {"Q07", 3, "G1", true},
                  {"Q08", 3, "G29", true},
                  {"Q09", 4, "B5", true},
                  {"Q10", 4, "C6", false},
                  {"Q11", 4, "B7", true},
                  {"Q12", 4, "D8", false},
                  {"Q13", 5, "B1", true}});
}

TEST(StructuralEditRecalcScope, InsertRowsRecalculatesFormulasBetweenNearbyReaders) {
  Workbook wb = LoadBook('c');
  ASSERT_TRUE(static_cast<bool>(wb.insert_rows(2, 9, 3)));
  Recalc(wb);
  ExpectOutcomes(wb, 'c', InPlaceOutcomes('c', KeptByEdit(), false));
}

TEST(StructuralEditRecalcScope, InsertColumnRecalculatesFormulasBetweenNearbyReaders) {
  Workbook wb = LoadBook('c');
  ASSERT_TRUE(static_cast<bool>(wb.insert_cols(2, 2, 1)));
  Recalc(wb);
  ExpectOutcomes(wb, 'c', InPlaceOutcomes('c', KeptByEdit(), false));
}

TEST(StructuralEditRecalcScope, DeleteRowRecalculatesFormulasBetweenNearbyReaders) {
  Workbook wb = LoadBook('c');
  ASSERT_TRUE(static_cast<bool>(wb.delete_rows(2, 9, 1)));
  Recalc(wb);
  ExpectOutcomes(wb, 'c', InPlaceOutcomes('c', KeptByEdit(), false));
}

TEST(StructuralEditRecalcScope, ValueEditRecalculatesOnlyItsReaders) {
  Workbook wb = LoadBook('c');
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(2, 1, 0, Value::number(2.0))));
  Recalc(wb);
  ExpectOutcomes(wb, 'c', InPlaceOutcomes('c', {"R10", "R16", "R29", "R30", "R36", "R37", "R49", "R51"}, true));
}

}  // namespace
}  // namespace formulon
