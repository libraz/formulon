// A relative reference in a defined name's body: which cell it names from each using cell, what the formula then
// depends on, and what row and column edits do to the body.

#include <cstdint>
#include <cstdio>
#include <string>
#include <string_view>
#include <vector>

#include "defined_name.h"
#include "eval/dep_extractor.h"
#include "eval/dep_graph.h"
#include "eval/function_registry.h"
#include "eval/recalc_engine.h"
#include "gtest/gtest.h"
#include "io/ooxml_reader.h"
#include "io/ooxml_writer.h"
#include "io/xlsb/reader.h"
#include "io/xlsb/writer.h"
#include "io/zip_reader.h"
#include "parser/ast.h"
#include "parser/parser.h"
#include "sheet.h"
#include "utils/arena.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace eval {
namespace {

constexpr std::uint32_t kLastRow = Sheet::kMaxRows - 1U;
constexpr std::uint32_t kLastCol = Sheet::kMaxCols - 1U;

std::vector<DefinedName> RelativeNames() {
  return {{"RAll", "Sheet1!A1", -1, false, ""},
          {"RRow", "Sheet1!$A1", -1, false, ""},
          {"RCol", "Sheet1!A$1", -1, false, ""},
          {"RUp", "Sheet1!A1048576", -1, false, ""},
          {"RLeft", "Sheet1!XFD1", -1, false, ""},
          {"RR", "Sheet1!A1:B2", -1, false, ""},
          {"RN", "RAll+0", -1, false, ""},
          {"RSum", "SUM(Sheet1!A1:B2)", -1, false, ""},
          {"RL", "LAMBDA(x,x+Sheet1!A1)", -1, false, ""},
          {"RWCol", "Sheet1!A:A", -1, false, ""},
          {"RWRow", "Sheet1!1:1", -1, false, ""},
          {"Abs", "Sheet1!$A$1", -1, false, ""},
          {"RS", "Sheet1!B2", 0, false, ""}};
}

// Sheet1!A1:H12 = ROW*100+COLUMN; Sheet2 and Sheet3 are empty.
Workbook GridBook() {
  Workbook wb = Workbook::create();
  EXPECT_TRUE(static_cast<bool>(wb.add_sheet("Sheet2")));
  EXPECT_TRUE(static_cast<bool>(wb.add_sheet("Sheet3")));
  for (std::uint32_t r = 0; r < 12U; ++r) {
    for (std::uint32_t c = 0; c < 8U; ++c) {
      EXPECT_TRUE(static_cast<bool>(wb.set_cell_value(0, r, c, Value::number((r + 1U) * 100.0 + c + 1U))));
    }
  }
  wb.set_defined_names(RelativeNames());
  return wb;
}

void SetFormula(Workbook& wb, std::size_t sheet, std::uint32_t row, std::uint32_t col, const std::string& formula) {
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(sheet, row, col, formula))) << formula;
}

void Recalc(Workbook& wb) {
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
}

std::string Shown(const Workbook& wb, std::size_t sheet, std::uint32_t row, std::uint32_t col) {
  const Value v = wb.sheet(sheet).resolve_cell_value(row, col);
  if (v.is_number()) {
    char text[32];
    std::snprintf(text, sizeof(text), "%.17g", v.as_number());
    return text;
  }
  return v.is_text() ? std::string(v.as_text()) : v.debug_to_string();
}

struct Reading {
  const char* formula;
  const char* written_at_c3;
  const char* written_at_e7;
};

// Each formula reads what the same formula with its references written out from the using cell reads.
const Reading kReadings[] = {
    {"=RAll", "=Sheet1!C3", "=Sheet1!E7"},
    {"=RRow", "=Sheet1!$A3", "=Sheet1!$A7"},
    {"=RCol", "=Sheet1!C$1", "=Sheet1!E$1"},
    {"=RUp", "=Sheet1!C2", "=Sheet1!E6"},
    {"=RLeft", "=Sheet1!B3", "=Sheet1!D7"},
    {"=SUM(RR)", "=SUM(Sheet1!C3:D4)", "=SUM(Sheet1!E7:F8)"},
    {"=RN", "=Sheet1!C3+0", "=Sheet1!E7+0"},
    {"=RSum", "=SUM(Sheet1!C3:D4)", "=SUM(Sheet1!E7:F8)"},
    {"=RL(1)", "=1+Sheet1!C3", "=1+Sheet1!E7"},
    {"=SUM(RWCol)", "=SUM(Sheet1!C:C)", "=SUM(Sheet1!E:E)"},
    {"=SUM(RWRow)", "=SUM(Sheet1!3:3)", "=SUM(Sheet1!7:7)"},
    {"=SUM(RWCol*(RWCol>300))", "=SUM(Sheet1!C:C*(Sheet1!C:C>300))", "=SUM(Sheet1!E:E*(Sheet1!E:E>300))"},
    {"=MATCH(603,RWCol,0)", "=MATCH(603,Sheet1!C:C,0)", "=MATCH(603,Sheet1!E:E,0)"},
    {"=INDEX(RR,2,2)", "=INDEX(Sheet1!C3:D4,2,2)", "=INDEX(Sheet1!E7:F8,2,2)"},
    {"=OFFSET(RAll,1,1)", "=OFFSET(Sheet1!C3,1,1)", "=OFFSET(Sheet1!E7,1,1)"},
    {"=ROW(RAll)*100+COLUMN(RAll)", "=303", "=705"},
    {"=CELL(\"address\",RAll)", "=CELL(\"address\",Sheet1!C3)", "=CELL(\"address\",Sheet1!E7)"},
    {"=Abs", "=Sheet1!$A$1", "=Sheet1!$A$1"},
};

TEST(DefinedNameRelativeBody, ReadsTheCellsShiftedByTheUsingCell) {
  for (const Reading& reading : kReadings) {
    Workbook wb = GridBook();
    SetFormula(wb, 1, 2, 2, reading.formula);
    SetFormula(wb, 1, 6, 4, reading.formula);
    SetFormula(wb, 2, 2, 2, reading.written_at_c3);
    SetFormula(wb, 2, 6, 4, reading.written_at_e7);
    Recalc(wb);
    EXPECT_EQ(Shown(wb, 1, 2, 2), Shown(wb, 2, 2, 2)) << reading.formula;
    EXPECT_EQ(Shown(wb, 1, 6, 4), Shown(wb, 2, 6, 4)) << reading.formula;
    // The dependencies follow the same cells: an edit there reaches both formulas alike.
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0, 2, 2, Value::number(3333.0))));
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0, 6, 4, Value::number(7777.0))));
    Recalc(wb);
    EXPECT_EQ(Shown(wb, 1, 2, 2), Shown(wb, 2, 2, 2)) << reading.formula << " after the edit";
    EXPECT_EQ(Shown(wb, 1, 6, 4), Shown(wb, 2, 6, 4)) << reading.formula << " after the edit";
  }
}

ExtractedDeps DepsOf(const Workbook& wb, std::string_view formula, CellNodeId cell) {
  Arena arena;
  parser::Parser p(formula, arena);
  const parser::AstNode* root = p.parse();
  EXPECT_NE(root, nullptr) << formula;
  return root == nullptr ? ExtractedDeps{} : extract_deps(*root, cell, wb);
}

TEST(DefinedNameRelativeBody, DependsOnTheShiftedCellsOnly) {
  const Workbook wb = GridBook();
  for (const Reading& reading : kReadings) {
    const std::string_view formula = reading.formula;
    if (formula.find("ROW(") != std::string_view::npos && formula.find("COLUMN(") != std::string_view::npos) {
      continue;  // The written form is a constant.
    }
    const CellNodeId cell{1, 6, 4};
    const ExtractedDeps named = DepsOf(wb, formula, cell);
    const ExtractedDeps written = DepsOf(wb, reading.written_at_e7, cell);
    EXPECT_TRUE(named.cell_deps == written.cell_deps) << formula;
    EXPECT_TRUE(named.range_deps == written.range_deps) << formula;
  }
}

TEST(DefinedNameRelativeBody, ContinuesFromTheOppositeEdge) {
  Workbook wb = GridBook();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0, kLastRow, 2, Value::number(9001.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0, 2, kLastCol, Value::number(9002.0))));
  SetFormula(wb, 1, 0, 2, "=RUp");
  SetFormula(wb, 1, 2, 0, "=RLeft");
  // The corners of a wrapped area read as one rectangle: A1:XFD2 and A1:B1048576.
  SetFormula(wb, 1, 0, kLastCol, "=SUM(RR)");
  SetFormula(wb, 1, kLastRow, 0, "=SUM(RR)");
  Recalc(wb);
  EXPECT_EQ(Shown(wb, 1, 0, 2), "9001");
  EXPECT_EQ(Shown(wb, 1, 2, 0), "9002");
  EXPECT_EQ(Shown(wb, 1, 0, kLastCol), "2472");
  EXPECT_EQ(Shown(wb, 1, kLastRow, 0), "15636");
}

// INDIRECT reads the body as seen from A1, whatever the calling cell.
TEST(DefinedNameRelativeBody, IndirectReadsTheBodyFromA1) {
  Workbook wb = GridBook();
  SetFormula(wb, 1, 2, 2, "=INDIRECT(\"RAll\")");
  SetFormula(wb, 1, 6, 4, "=ROW(INDIRECT(\"RAll\"))*100+COLUMN(INDIRECT(\"RAll\"))");
  Recalc(wb);
  EXPECT_EQ(Shown(wb, 1, 2, 2), "101");
  EXPECT_EQ(Shown(wb, 1, 6, 4), "101");
}

TEST(DefinedNameRelativeBody, EveryElementOfAnArrayReadsFromTheAnchor) {
  Workbook wb = GridBook();
  SetFormula(wb, 1, 9, 2, "=RAll+{0,0}");
  SetFormula(wb, 1, 10, 2, "=SUM(MAP({1,2},LAMBDA(x,RAll)))/2");
  Recalc(wb);
  EXPECT_EQ(Shown(wb, 1, 9, 2), "1003");
  EXPECT_EQ(Shown(wb, 1, 9, 3), "1003");
  EXPECT_EQ(Shown(wb, 1, 10, 2), "1103");
}

TEST(DefinedNameRelativeBody, SheetLocalNameShiftsToo) {
  Workbook wb = GridBook();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0, 1, 10, Value::number(50.0))));
  SetFormula(wb, 0, 0, 9, "=RS+1");  // J1 reads K2.
  Recalc(wb);
  EXPECT_EQ(Shown(wb, 0, 0, 9), "51");
}

std::string BodyOf(const Workbook& wb, std::string_view name) {
  for (const DefinedName& entry : wb.defined_names()) {
    if (entry.name == name) {
      return entry.formula;
    }
  }
  return "(none)";
}

TEST(DefinedNameRelativeBody, BothFileFormatsKeepTheBody) {
  Workbook wb = GridBook();
  SetFormula(wb, 1, 2, 2, "=RAll");
  Recalc(wb);
  const auto xlsx = io::write_ooxml(wb);
  const auto xlsb = io::xlsb::write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(xlsx));
  ASSERT_TRUE(static_cast<bool>(xlsb));
  auto from_xlsx = io::read_ooxml(io::ByteSpan{xlsx.value().data(), xlsx.value().size()});
  auto from_xlsb = io::xlsb::read_xlsb(io::ByteSpan{xlsb.value().data(), xlsb.value().size()});
  ASSERT_TRUE(static_cast<bool>(from_xlsx));
  ASSERT_TRUE(static_cast<bool>(from_xlsb));
  for (Workbook* loaded : {&from_xlsx.value().workbook, &from_xlsb.value().workbook}) {
    for (const DefinedName& name : RelativeNames()) {
      EXPECT_EQ(BodyOf(*loaded, name.name), name.formula) << name.name;
    }
    ASSERT_TRUE(static_cast<bool>(loaded->set_cell_value(0, 2, 2, Value::number(5555.0))));
    Recalc(*loaded);
    EXPECT_EQ(Shown(*loaded, 1, 2, 2), "5555");
  }
}

struct Edit {
  const char* label;
  bool row_axis;
  bool is_delete;
  std::size_t sheet;
  std::uint32_t index;
  const char* values[6];  // Sheet2 C3, E7, D4, F8 (one row lower after an insert there), Sheet3 C3, E7.
};

// Row and column edits move only the `$` coordinates of a body; the using cells read their shifted cells anew.
TEST(DefinedNameRelativeBody, RowAndColumnEditsKeepRelativeCoordinates) {
  const Edit edits[] = {
      {"insert row 2", true, false, 0, 1, {"203", "605", "204", "705", "1014", "2622"}},
      {"delete row 2", true, true, 0, 1, {"403", "805", "404", "905", "1814", "3422"}},
      {"insert row 1", true, false, 0, 0, {"203", "605", "204", "705", "1014", "2622"}},
      {"delete row 500", true, true, 0, 499, {"303", "705", "304", "805", "1414", "3022"}},
      {"insert row 500", true, false, 0, 499, {"303", "705", "304", "805", "1414", "3022"}},
      {"insert column B", false, false, 0, 1, {"302", "704", "303", "804", "1410", "3018"}},
      {"insert row 2 on Sheet2", true, false, 1, 1, {"403", "805", "404", "905", "1414", "3022"}},
  };
  for (const Edit& edit : edits) {
    Workbook wb = GridBook();
    SetFormula(wb, 1, 2, 2, "=RAll");
    SetFormula(wb, 1, 6, 4, "=RAll");
    SetFormula(wb, 1, 3, 3, "=RUp");
    SetFormula(wb, 1, 7, 5, "=RLeft");
    SetFormula(wb, 2, 2, 2, "=SUM(RR)");
    SetFormula(wb, 2, 6, 4, "=SUM(RR)");
    Recalc(wb);
    const Expected<void, Error> edited = edit.row_axis ? (edit.is_delete ? wb.delete_rows(edit.sheet, edit.index, 1U)
                                                                         : wb.insert_rows(edit.sheet, edit.index, 1U))
                                                       : wb.insert_cols(edit.sheet, edit.index, 1U);
    ASSERT_TRUE(static_cast<bool>(edited)) << edit.label;
    for (const DefinedName& before : RelativeNames()) {
      std::string want = before.formula;
      if (edit.row_axis && edit.sheet == 0U && edit.index == 0U) {
        want = before.name == "RCol" ? "Sheet1!A$2" : before.name == "Abs" ? "Sheet1!$A$2" : want;
      }
      EXPECT_EQ(BodyOf(wb, before.name), want) << edit.label << " " << before.name;
    }
    Recalc(wb);
    const std::uint32_t down = edit.sheet == 1U ? 1U : 0U;
    EXPECT_EQ(Shown(wb, 1, 2U + down, 2), edit.values[0]) << edit.label;
    EXPECT_EQ(Shown(wb, 1, 6U + down, 4), edit.values[1]) << edit.label;
    EXPECT_EQ(Shown(wb, 1, 3U + down, 3), edit.values[2]) << edit.label;
    EXPECT_EQ(Shown(wb, 1, 7U + down, 5), edit.values[3]) << edit.label;
    EXPECT_EQ(Shown(wb, 2, 2, 2), edit.values[4]) << edit.label;
    EXPECT_EQ(Shown(wb, 2, 6, 4), edit.values[5]) << edit.label;
    // The reader follows its new source cell.
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0, 2U + down, 2, Value::number(5555.0))));
    Recalc(wb);
    EXPECT_EQ(Shown(wb, 1, 2U + down, 2), "5555") << edit.label;
  }
}

}  // namespace
}  // namespace eval
}  // namespace formulon
