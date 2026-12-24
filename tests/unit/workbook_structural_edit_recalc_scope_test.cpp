// Which formulas a structural edit recalculates in a book whose cached values were kept at open. Every plant is
// saved with a cached 999 that no formula computes, so a plant still reading 999 after the edit and a recalc was
// not recalculated. The expectations are Mac Excel's: every formula on the edited sheet, every formula naming one of
// its cells, and the formulas reading any of these. Excel also recalculates a formula lying between two of those in
// the same column of another sheet (P04, P09, Q02); that is not modelled yet, so those plants carry no expectation.

#include <cstddef>
#include <cstdint>
#include <map>
#include <string>
#include <string_view>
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

// Book 'a' edits Sheet1, book 'b' edits Sheet3; both hold A1:A30 = 1..30, E2 = 5 and E20 = 7 on that sheet.
constexpr Plant kPlants[] = {
    {"P01", 'a', 1, "G1", "4*1", 4},           {"P02", 'a', 1, "G30", "5*1", 5},
    {"P03", 'a', 2, "B1", "Sheet1!E20*1", 7},  {"P04", 'a', 2, "B2", "1*1", 1},
    {"P05", 'a', 2, "C2", "15*1", 15},         {"P06", 'a', 2, "B3", "Sheet1!E2*1", 5},
    {"P07", 'a', 2, "B4", "6*1", 6},           {"P08", 'a', 3, "B1", "Sheet1!A2*1", 2},
    {"P09", 'a', 3, "B2", "2*1", 2},           {"P10", 'a', 3, "B3", "Sheet1!A5*1", 5},
    {"P11", 'a', 4, "B1", "Sheet1!E20*2", 14}, {"P12", 'a', 4, "B2", "Sheet1!A25*1", 25},
    {"P13", 'a', 4, "B3", "3*1", 3},           {"P14", 'a', 5, "B1", "Sheet3!B1+10", 12},
    {"P15", 'a', 5, "B2", "7*1", 7},           {"Q01", 'b', 1, "D5", "Sheet3!A2*1", 2},
    {"Q02", 'b', 1, "D6", "8*1", 8},           {"Q03", 'b', 1, "D7", "Sheet3!E20*1", 7},
    {"Q04", 'b', 1, "D8", "9*1", 9},           {"Q05", 'b', 2, "D5", "Sheet3!E20*2", 14},
    {"Q06", 'b', 2, "D6", "10*1", 10},         {"Q07", 'b', 3, "G1", "11*1", 11},
    {"Q08", 'b', 3, "G30", "12*1", 12},        {"Q09", 'b', 4, "B5", "Sheet3!A2*2", 4},
    {"Q10", 'b', 4, "C6", "13*1", 13},         {"Q11", 'b', 4, "B7", "Sheet3!E2*1", 5},
    {"Q12", 'b', 4, "D8", "14*1", 14},         {"Q13", 'b', 5, "B1", "Sheet2!D5+10", 24},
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
  for (const Plant& p : kPlants) {
    if (p.book == book && p.sheet == sheet) {
      put(p.cell, "<f>" + std::string(p.formula) + "</f><v>999</v>");
    }
  }
  std::string out = "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetData>";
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
  return out + "</sheetData></worksheet>";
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
  types += "</Types>";
  rels += "</Relationships>";
  const std::string workbook =
      "<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" "
      "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">" +
      std::string(test::kExcelSavedFileVersionXml) + "<sheets>" + sheets + "</sheets><calcPr calcId=\"191029\"/>" +
      std::string(test::kExcelSavedCalcFeaturesXml) + "</workbook>";
  std::vector<std::string> bodies;
  std::vector<std::string> names;
  for (int i = 1; i <= kSheets; ++i) {
    bodies.push_back(SheetXml(book, i));
    names.push_back("xl/worksheets/sheet" + std::to_string(i) + ".xml");
  }
  std::vector<std::pair<const char*, std::string_view>> extra;
  for (int i = 1; i < kSheets; ++i) {
    extra.emplace_back(names[static_cast<std::size_t>(i)].c_str(), bodies[static_cast<std::size_t>(i)]);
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

void Recalc(Workbook& wb) {
  const auto done = wb.recalc(eval::default_registry());
  EXPECT_TRUE(static_cast<bool>(done)) << (done ? "" : done.error().message);
}

TEST(StructuralEditRecalcScope, OpenKeepsEveryPlantedCache) {
  for (const char book : {'a', 'b'}) {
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
                  {"P05", 2, "C2", false},
                  {"P06", 2, "B3", true},
                  {"P07", 2, "B4", false},
                  {"P08", 3, "B1", true},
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
                  {"P05", 2, "C2", false},
                  {"P06", 2, "B3", true},
                  {"P07", 2, "B4", false},
                  {"P08", 3, "B1", true},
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
                  {"P05", 2, "C2", false},
                  {"P06", 2, "B3", true},
                  {"P07", 2, "B4", false},
                  {"P08", 3, "B1", true},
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

}  // namespace
}  // namespace formulon
