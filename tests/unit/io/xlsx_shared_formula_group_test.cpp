// Loaded `.xlsx` shared-formula groups: the reader keeps each group and its members, so a save writes the group
// back shared with its stored `ref`, and a cell written after load leaves the group as it does in Excel.

#include <cstddef>
#include <cstdint>
#include <string>
#include <string_view>
#include <tuple>
#include <utility>
#include <vector>

#include "cell.h"
#include "eval/function_registry.h"
#include "eval/recalc_engine.h"
#include "gtest/gtest.h"
#include "io/ooxml_reader.h"
#include "io/ooxml_writer_cell.h"
#include "io/sheet_reader.h"
#include "io/xlsb/ptg_writer.h"
#include "parser/ast.h"
#include "sheet.h"
#include "support/ooxml_package_fixture.h"
#include "support/roundtrip_symmetry.h"
#include "value.h"
#include "workbook.h"

#ifndef FORMULON_FIXTURES_DIR
#error "FORMULON_FIXTURES_DIR must be defined by the build"
#endif

namespace formulon {
namespace {

std::string SheetXml(std::string_view rows) {
  std::string xml("<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetData>");
  xml.append(rows);
  xml.append("</sheetData></worksheet>");
  return xml;
}

/// A2:A5 = 1..4; C2 shares `master` over `ref` with followers C3:C5.
std::string ColumnGroup(std::string_view ref, std::string_view master = "A2*2") {
  std::string rows;
  for (int r = 2; r <= 5; ++r) {
    const std::string n = std::to_string(r);
    rows += "<row r=\"" + n + "\"><c r=\"A" + n + "\"><v>" + std::to_string(r - 1) + "</v></c><c r=\"C" + n + "\">";
    if (r == 2) {
      rows += "<f t=\"shared\" ref=\"" + std::string(ref) + "\" si=\"0\">" + std::string(master) + "</f>";
    } else {
      rows += "<f t=\"shared\" si=\"0\"/>";
    }
    rows += "<v>" + std::to_string(2 * (r - 1)) + "</v></c></row>";
  }
  return SheetXml(rows);
}

/// The two read paths: DOM (no streaming threshold) and SAX (every sheet streamed).
std::vector<std::size_t> Thresholds() {
  std::vector<std::size_t> out{static_cast<std::size_t>(-1)};
  if (io::kSaxThresholdBytes != static_cast<std::size_t>(-1)) {
    out.push_back(0U);
  }
  return out;
}

Workbook Load(const std::string& sheet_xml, std::size_t threshold) {
  const std::vector<std::uint8_t> pkg =
      test::BuildOoxmlPackage(test::OoxmlContentTypes(test::kXlsxWorkbookContentType), sheet_xml);
  auto read = io::internal::ReadOoxmlWithSaxThresholdForTesting(test::span_of(pkg), threshold);
  EXPECT_TRUE(static_cast<bool>(read)) << (read ? "" : read.error().message());
  return read ? std::move(read.value().workbook) : Workbook::create();
}

std::string SavedSheet(const Workbook& wb) {
  auto saved = wb.save();
  EXPECT_TRUE(static_cast<bool>(saved)) << (saved ? "" : saved.error().message());
  std::string sheet;
  if (saved) {
    EXPECT_TRUE(
        static_cast<bool>(test::extract_part(test::span_of(saved.value()), "xl/worksheets/sheet1.xml", &sheet)));
  }
  return sheet;
}

/// The `<f ...>` element of cell `addr` in `sheet`, "" when the cell has none.
std::string FormulaOf(const std::string& sheet, std::string_view addr) {
  const std::string key = "<c r=\"" + std::string(addr) + "\"";
  const std::size_t at = sheet.find(key);
  if (at == std::string::npos) {
    return {};
  }
  const std::size_t end = sheet.find("</c>", at);
  const std::size_t f = sheet.find("<f", at);
  if (f == std::string::npos || f > end) {
    return {};
  }
  const std::size_t tag_end = sheet.find('>', f);
  const std::size_t stop = sheet[tag_end - 1] == '/' ? tag_end + 1U : sheet.find("</f>", f) + 4U;
  return sheet.substr(f, stop - f);
}

bool Member(const Workbook& wb, std::uint32_t row, std::uint32_t col) {
  const Cell* cell = wb.sheet(0).cell_at(row, col);
  return cell != nullptr && cell->shared_formula_member;
}

TEST(XlsxSharedFormulaGroup, LoadedGroupIsKeptWithItsMembers) {
  for (const std::size_t threshold : Thresholds()) {
    SCOPED_TRACE(threshold);
    const Workbook wb = Load(ColumnGroup("C2:C5"), threshold);
    ASSERT_EQ(wb.sheet(0).shared_formula_groups().size(), 1U);
    EXPECT_EQ(wb.sheet(0).shared_formula_groups()[0].ref, (MergeRange{1, 2, 4, 2}));
    for (std::uint32_t row = 1; row <= 4U; ++row) {
      EXPECT_TRUE(Member(wb, row, 2)) << row;
    }
  }
}

TEST(XlsxSharedFormulaGroup, UnchangedGroupSavesShared) {
  for (const std::size_t threshold : Thresholds()) {
    SCOPED_TRACE(threshold);
    const std::string sheet = SavedSheet(Load(ColumnGroup("C2:C5"), threshold));
    EXPECT_EQ(FormulaOf(sheet, "C2"), "<f t=\"shared\" ref=\"C2:C5\" si=\"0\">A2*2</f>") << sheet;
    EXPECT_EQ(FormulaOf(sheet, "C3"), "<f t=\"shared\" si=\"0\"/>") << sheet;
    EXPECT_EQ(FormulaOf(sheet, "C5"), "<f t=\"shared\" si=\"0\"/>") << sheet;
  }
}

// Excel refuses to open an xlsx whose declared group holds a sheet-qualified reference (measured): the save writes
// such a group cell by cell. A union stays shared, as Excel's own xlsx save keeps it.
TEST(XlsxSharedFormulaGroup, GroupExcelRefusesToOpenSavesCellByCell) {
  for (const std::size_t threshold : Thresholds()) {
    SCOPED_TRACE(threshold);
    const std::string qualified = SavedSheet(Load(ColumnGroup("C2:C5", "Sheet1!A2*2"), threshold));
    EXPECT_EQ(qualified.find("t=\"shared\""), std::string::npos) << qualified;
    EXPECT_EQ(FormulaOf(qualified, "C2"), "<f>Sheet1!A2*2</f>") << qualified;
    EXPECT_EQ(FormulaOf(qualified, "C5"), "<f>Sheet1!A5*2</f>") << qualified;
    const std::string uni = SavedSheet(Load(ColumnGroup("C2:C5", "SUM((A2,A3))"), threshold));
    EXPECT_EQ(FormulaOf(uni, "C2"), "<f t=\"shared\" ref=\"C2:C5\" si=\"0\">SUM((A2,A3))</f>") << uni;
  }
}

// D1:D3 calls a function in one case and D4:D6 in another: one group on open and one shared formula in the save, as
// Excel saves them (measured on a built-in and on an unknown function).
TEST(XlsxSharedFormulaGroup, FunctionNamesOfAnyCaseGroupAndSaveShared) {
  // An unknown function's cells are recalculated every time, so they carry `ca`.
  const struct {
    std::string first;
    std::string second;
    std::string ca;
  } cases[] = {{"ABS", "abs", ""}, {"myudf", "MYUDF", " ca=\"1\""}};
  for (const auto& [first, second, ca] : cases) {
    SCOPED_TRACE(first);
    std::string rows;
    for (int r = 1; r <= 6; ++r) {
      const std::string n = std::to_string(r);
      rows += "<row r=\"" + n + "\"><c r=\"A" + n + "\"><v>" + n + "</v></c><c r=\"D" + n + "\"><f>" +
              (r <= 3 ? first : second) + "(A" + n + ")*10</f><v>" + std::to_string(10 * r) + "</v></c></row>";
    }
    for (const std::size_t threshold : Thresholds()) {
      SCOPED_TRACE(threshold);
      const Workbook wb = Load(SheetXml(rows), threshold);
      ASSERT_EQ(wb.sheet(0).shared_formula_groups().size(), 1U);
      EXPECT_EQ(wb.sheet(0).shared_formula_groups()[0].ref, (MergeRange{0, 3, 5, 3}));
      const std::string sheet = SavedSheet(wb);
      EXPECT_EQ(FormulaOf(sheet, "D1"), "<f t=\"shared\" ref=\"D1:D6\"" + ca + " si=\"0\">" + first + "(A1)*10</f>")
          << sheet;
      EXPECT_EQ(FormulaOf(sheet, "D4"), "<f t=\"shared\"" + ca + " si=\"0\"/>") << sheet;
      EXPECT_EQ(FormulaOf(sheet, "D6"), "<f t=\"shared\"" + ca + " si=\"0\"/>") << sheet;
    }
  }
}

// Excel keeps `ref` when a cell leaves the group and moves the master to the first remaining member.
TEST(XlsxSharedFormulaGroup, ValueOverTheMasterMovesTheMasterAndKeepsTheRef) {
  for (const std::size_t threshold : Thresholds()) {
    SCOPED_TRACE(threshold);
    Workbook wb = Load(ColumnGroup("C2:C5"), threshold);
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0, 1, 2, Value::number(7.0))));
    const std::string sheet = SavedSheet(wb);
    EXPECT_EQ(FormulaOf(sheet, "C2"), "") << sheet;
    EXPECT_EQ(FormulaOf(sheet, "C3"), "<f t=\"shared\" ref=\"C2:C5\" si=\"0\">A3*2</f>") << sheet;
    EXPECT_EQ(FormulaOf(sheet, "C4"), "<f t=\"shared\" si=\"0\"/>") << sheet;
  }
}

TEST(XlsxSharedFormulaGroup, OtherFormulaOverAMemberIsWrittenOnItsOwn) {
  for (const std::size_t threshold : Thresholds()) {
    SCOPED_TRACE(threshold);
    Workbook wb = Load(ColumnGroup("C2:C5"), threshold);
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 3, 2, "=A4+1")));
    const std::string sheet = SavedSheet(wb);
    EXPECT_EQ(FormulaOf(sheet, "C2"), "<f t=\"shared\" ref=\"C2:C5\" si=\"0\">A2*2</f>") << sheet;
    EXPECT_EQ(FormulaOf(sheet, "C3"), "<f t=\"shared\" si=\"0\"/>") << sheet;
    EXPECT_EQ(FormulaOf(sheet, "C4"), "<f>A4+1</f>") << sheet;
    EXPECT_EQ(FormulaOf(sheet, "C5"), "<f t=\"shared\" si=\"0\"/>") << sheet;
  }
}

TEST(XlsxSharedFormulaGroup, SameFormulaEnteredOverAMemberIsWrittenOnItsOwn) {
  for (const std::size_t threshold : Thresholds()) {
    SCOPED_TRACE(threshold);
    Workbook wb = Load(ColumnGroup("C2:C5"), threshold);
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 3, 2, "=A4*2")));
    const std::string sheet = SavedSheet(wb);
    EXPECT_EQ(FormulaOf(sheet, "C4"), "<f>A4*2</f>") << sheet;
    EXPECT_EQ(FormulaOf(sheet, "C5"), "<f t=\"shared\" si=\"0\"/>") << sheet;
  }
}

TEST(XlsxSharedFormulaGroup, FollowerOutsideTheRefIsNoMember) {
  for (const std::size_t threshold : Thresholds()) {
    SCOPED_TRACE(threshold);
    const Workbook wb = Load(ColumnGroup("C2:C4"), threshold);
    EXPECT_TRUE(Member(wb, 3, 2));
    EXPECT_FALSE(Member(wb, 4, 2));
    EXPECT_EQ(wb.sheet(0).cell_at(4, 2)->formula_text, "=A5*2");
    const std::string sheet = SavedSheet(wb);
    EXPECT_EQ(FormulaOf(sheet, "C4"), "<f t=\"shared\" si=\"0\"/>") << sheet;
    EXPECT_EQ(FormulaOf(sheet, "C5"), "<f>A5*2</f>") << sheet;
  }
}

TEST(XlsxSharedFormulaGroup, MasterWithoutARefIsAGroupOfItsOwnCell) {
  for (const std::size_t threshold : Thresholds()) {
    SCOPED_TRACE(threshold);
    const std::string xml = SheetXml(
        "<row r=\"1\"><c r=\"A1\"><f t=\"shared\" si=\"0\">B1+1</f></c></row>"
        "<row r=\"2\"><c r=\"A2\"><f t=\"shared\" si=\"0\"/></c></row>");
    const Workbook wb = Load(xml, threshold);
    ASSERT_EQ(wb.sheet(0).shared_formula_groups().size(), 1U);
    EXPECT_EQ(wb.sheet(0).shared_formula_groups()[0].ref, (MergeRange{0, 0, 0, 0}));
    EXPECT_TRUE(Member(wb, 0, 0));
    EXPECT_FALSE(Member(wb, 1, 0));
    EXPECT_EQ(wb.sheet(0).cell_at(1, 0)->formula_text, "=B2+1");
  }
}

// A stored `ref` over the whole grid costs the load and the save only the formula cells inside it, and opening
// shrinks it to the members' bounding box.
TEST(XlsxSharedFormulaGroup, WholeGridRefSavesTheMembersShared) {
  for (const std::size_t threshold : Thresholds()) {
    SCOPED_TRACE(threshold);
    const std::string sheet = SavedSheet(Load(ColumnGroup("A1:XFD1048576"), threshold));
    EXPECT_EQ(FormulaOf(sheet, "C2"), "<f t=\"shared\" ref=\"C2:C5\" si=\"0\">A2*2</f>") << sheet;
    EXPECT_EQ(FormulaOf(sheet, "C5"), "<f t=\"shared\" si=\"0\"/>") << sheet;
  }
}

// A follower is the ordered master shifted, so a mixed-`$` area can come out corner-reversed; Excel reads it so and
// keeps the cell in the group on save.
TEST(XlsxSharedFormulaGroup, FollowerWithAReversedAreaStaysAMember) {
  for (const std::size_t threshold : Thresholds()) {
    SCOPED_TRACE(threshold);
    const std::string xml = SheetXml(
        "<row r=\"2\"><c r=\"C2\"><f t=\"shared\" ref=\"C2:C4\" si=\"0\">SUM(E2:G$3)</f></c></row>"
        "<row r=\"3\"><c r=\"C3\"><f t=\"shared\" si=\"0\"/></c></row>"
        "<row r=\"4\"><c r=\"C4\"><f t=\"shared\" si=\"0\"/></c></row>");
    const Workbook wb = Load(xml, threshold);
    EXPECT_EQ(wb.sheet(0).cell_at(1, 2)->formula_text, "=SUM(E2:G$3)");
    EXPECT_EQ(wb.sheet(0).cell_at(2, 2)->formula_text, "=SUM(E3:G$3)");
    EXPECT_EQ(wb.sheet(0).cell_at(3, 2)->formula_text, "=SUM(E4:G$3)");
    EXPECT_TRUE(Member(wb, 3, 2));
    const std::string sheet = SavedSheet(wb);
    EXPECT_EQ(FormulaOf(sheet, "C3"), "<f t=\"shared\" si=\"0\"/>") << sheet;
    EXPECT_EQ(FormulaOf(sheet, "C4"), "<f t=\"shared\" si=\"0\"/>") << sheet;
  }
}

// A master stored corner-reversed is read ordered, and its followers are that ordered text shifted.
TEST(XlsxSharedFormulaGroup, ReversedMasterIsOrderedAndItsFollowersShiftFromIt) {
  for (const std::size_t threshold : Thresholds()) {
    SCOPED_TRACE(threshold);
    const std::string xml = SheetXml(
        "<row r=\"1\"><c r=\"B1\"><f t=\"shared\" ref=\"B1:B3\" si=\"0\">SUM(D$2:F1)</f></c>"
        "<c r=\"D1\"><v>1</v></c><c r=\"E1\"><v>2</v></c><c r=\"F1\"><v>4</v></c></row>"
        "<row r=\"2\"><c r=\"B2\"><f t=\"shared\" si=\"0\"/></c>"
        "<c r=\"D2\"><v>8</v></c><c r=\"E2\"><v>16</v></c><c r=\"F2\"><v>32</v></c></row>"
        "<row r=\"3\"><c r=\"B3\"><f t=\"shared\" si=\"0\"/></c>"
        "<c r=\"D3\"><v>64</v></c><c r=\"E3\"><v>128</v></c><c r=\"F3\"><v>256</v></c></row>");
    Workbook wb = Load(xml, threshold);
    EXPECT_EQ(wb.sheet(0).cell_at(0, 1)->formula_text, "=SUM(D1:F$2)");
    EXPECT_EQ(wb.sheet(0).cell_at(2, 1)->formula_text, "=SUM(D3:F$2)");
    ASSERT_EQ(wb.sheet(0).shared_formula_groups().size(), 1U);
    EXPECT_TRUE(Member(wb, 1, 1));
    EXPECT_TRUE(Member(wb, 2, 1));
    ASSERT_TRUE(static_cast<bool>(wb.recalc_full(eval::default_registry())));
    EXPECT_EQ(wb.sheet(0).cell_at(2, 1)->cached_value.as_number(), 504.0);
    const std::string sheet = SavedSheet(wb);
    EXPECT_EQ(FormulaOf(sheet, "B1"), "<f t=\"shared\" ref=\"B1:B3\" si=\"0\">SUM(D1:F$2)</f>") << sheet;
    EXPECT_EQ(FormulaOf(sheet, "B2"), "<f t=\"shared\" si=\"0\"/>") << sheet;
    EXPECT_EQ(FormulaOf(sheet, "B3"), "<f t=\"shared\" si=\"0\"/>") << sheet;
  }
}

// The relative corner can pass the absolute one on both axes at once.
TEST(XlsxSharedFormulaGroup, FollowerReversedOnBothAxesStaysAMember) {
  for (const std::size_t threshold : Thresholds()) {
    SCOPED_TRACE(threshold);
    const std::string xml = SheetXml(
        "<row r=\"4\"><c r=\"E4\"><f t=\"shared\" ref=\"E4:G6\" si=\"0\">SUM(B4:$C$5)</f></c></row>"
        "<row r=\"6\"><c r=\"G6\"><f t=\"shared\" si=\"0\"/></c></row>");
    const Workbook wb = Load(xml, threshold);
    EXPECT_EQ(wb.sheet(0).cell_at(5, 6)->formula_text, "=SUM(D6:$C$5)");
    EXPECT_TRUE(Member(wb, 5, 6));
    const std::string sheet = SavedSheet(wb);
    EXPECT_EQ(FormulaOf(sheet, "E4"), "<f t=\"shared\" ref=\"E4:G6\" si=\"0\">SUM(B4:$C$5)</f>") << sheet;
    EXPECT_EQ(FormulaOf(sheet, "G6"), "<f t=\"shared\" si=\"0\"/>") << sheet;
  }
}

TEST(XlsxSharedFormulaGroup, RefThatDoesNotParseIsTheMastersOwnCell) {
  for (const std::size_t threshold : Thresholds()) {
    SCOPED_TRACE(threshold);
    const Workbook wb = Load(ColumnGroup("C:C"), threshold);
    ASSERT_EQ(wb.sheet(0).shared_formula_groups().size(), 1U);
    EXPECT_EQ(wb.sheet(0).shared_formula_groups()[0].ref, (MergeRange{1, 2, 1, 2}));
    EXPECT_FALSE(Member(wb, 2, 2));
  }
}

TEST(XlsxSharedFormulaGroup, ReusedSiStartsAnotherGroup) {
  for (const std::size_t threshold : Thresholds()) {
    SCOPED_TRACE(threshold);
    const std::string xml = SheetXml(
        "<row r=\"2\"><c r=\"C2\"><f t=\"shared\" ref=\"C2:C3\" si=\"0\">A2*2</f></c>"
        "<c r=\"E2\"><f t=\"shared\" ref=\"E2:E3\" si=\"0\">A2+5</f></c></row>"
        "<row r=\"3\"><c r=\"E3\"><f t=\"shared\" si=\"0\"/></c></row>");
    const Workbook wb = Load(xml, threshold);
    EXPECT_EQ(wb.sheet(0).shared_formula_groups().size(), 2U);
    EXPECT_EQ(wb.sheet(0).cell_at(2, 4)->formula_text, "=A3+5");
    const std::string sheet = SavedSheet(wb);
    // Opening shrinks C2:C3, whose C3 is empty, to its one member.
    EXPECT_EQ(FormulaOf(sheet, "C2"), "<f t=\"shared\" ref=\"C2\" si=\"0\">A2*2</f>") << sheet;
    EXPECT_EQ(FormulaOf(sheet, "E2"), "<f t=\"shared\" ref=\"E2:E3\" si=\"1\">A2+5</f>") << sheet;
    EXPECT_EQ(FormulaOf(sheet, "E3"), "<f t=\"shared\" si=\"1\"/>") << sheet;
  }
}

// Groups whose refs all cover the whole grid: a cell belongs to the first, and the save stays linear in the
// sheet's formula cells however many such groups the file holds.
TEST(XlsxSharedFormulaGroup, OverlappingWholeGridGroupsSaveEachCellOnce) {
  constexpr int kRows = 80;
  std::string rows;
  for (int row = 0; row < kRows; ++row) {
    rows += "<row r=\"" + std::to_string(row + 1) + "\">";
    for (int col = 0; col < 26; ++col) {
      const int si = row * 26 + col;
      rows += "<c r=\"" + std::string(1, static_cast<char>('A' + col)) + std::to_string(row + 1) + "\">";
      rows += "<f t=\"shared\" ref=\"A1:XFD1048576\" si=\"" + std::to_string(si) + "\">1+" + std::to_string(si) +
              "</f></c>";
    }
    rows += "</row>";
  }
  const Workbook wb = Load(SheetXml(rows), static_cast<std::size_t>(-1));
  const std::string sheet = SavedSheet(wb);
  EXPECT_EQ(FormulaOf(sheet, "A1"), "<f t=\"shared\" ref=\"A1:XFD1048576\" si=\"0\">1+0</f>");
  EXPECT_EQ(FormulaOf(sheet, "B1"), "<f>1+1</f>");
}

TEST(XlsxSharedFormulaGroup, RowInsertAboveMovesTheLoadedGroup) {
  for (const std::size_t threshold : Thresholds()) {
    SCOPED_TRACE(threshold);
    Workbook wb = Load(ColumnGroup("C2:C5"), threshold);
    ASSERT_TRUE(static_cast<bool>(wb.insert_rows(0, 0, 1)));
    const std::string sheet = SavedSheet(wb);
    EXPECT_EQ(FormulaOf(sheet, "C3"), "<f t=\"shared\" ref=\"C3:C6\" si=\"0\">A3*2</f>") << sheet;
    EXPECT_EQ(FormulaOf(sheet, "C6"), "<f t=\"shared\" si=\"0\"/>") << sheet;
  }
}

/// Every `<f ...>` element of `sheet` with its cell, in document order.
std::vector<std::pair<std::string, std::string>> Formulas(const std::string& sheet) {
  std::vector<std::pair<std::string, std::string>> out;
  for (std::size_t at = sheet.find("<c r=\""); at != std::string::npos; at = sheet.find("<c r=\"", at + 1U)) {
    const std::size_t addr_end = sheet.find('"', at + 6U);
    const std::string addr = sheet.substr(at + 6U, addr_end - at - 6U);
    std::string f = FormulaOf(sheet, addr);
    if (!f.empty()) {
      out.emplace_back(addr, std::move(f));
    }
  }
  return out;
}

// An Excel-saved book: a range entry, a fill-down, separate entries, a block, a value / other formula / clear over a
// follower, a value over the master, a calculated column and a fill whose areas would invert. Saving it unchanged
// writes every cell's formula element as Excel wrote it, except that opening shrinks the group whose master cell
// holds a value (sheet8) to its members.
TEST(XlsxSharedFormulaGroup, ExcelSavedGroupsSaveUnchanged) {
  const std::vector<std::uint8_t> bytes =
      test::read_file_bytes(std::string(FORMULON_FIXTURES_DIR) + "/excel/shared_formula_groups_excel_saved.xlsx");
  ASSERT_FALSE(bytes.empty());
  for (const std::size_t threshold : Thresholds()) {
    SCOPED_TRACE(threshold);
    auto read = io::internal::ReadOoxmlWithSaxThresholdForTesting(test::span_of(bytes), threshold);
    ASSERT_TRUE(static_cast<bool>(read)) << read.error().message();
    auto saved = read.value().workbook.save();
    ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
    for (int n = 1; n <= 11; ++n) {
      const std::string part = "xl/worksheets/sheet" + std::to_string(n) + ".xml";
      SCOPED_TRACE(part);
      std::string excel;
      std::string ours;
      ASSERT_TRUE(static_cast<bool>(test::extract_part(test::span_of(bytes), part, &excel)));
      ASSERT_TRUE(static_cast<bool>(test::extract_part(test::span_of(saved.value()), part, &ours)));
      auto want = Formulas(excel);
      if (n == 8) {
        for (auto& [addr, f] : want) {
          const std::string stored = "ref=\"C2:C5\"";
          if (addr == "C3" && f.find(stored) != std::string::npos) {
            f.replace(f.find(stored), stored.size(), "ref=\"C3:C5\"");
          }
        }
      }
      EXPECT_EQ(Formulas(ours), want);
    }
  }
}

// (row, col, si, master, members) of each shared role the save computes, in the order it holds them.
using RoleRow = std::tuple<std::uint32_t, std::uint32_t, std::uint32_t, bool, std::uint32_t>;

std::vector<RoleRow> SavedRoles(const Workbook& wb) {
  const io::xlsb::NameShapes names = [](const parser::AstNode&) { return io::xlsb::NameShape{}; };
  const auto collected = io::CollectSharedRoles(wb.sheet(0), names, io::xlsb::HostFunctionRecalc{});
  std::vector<RoleRow> out;
  EXPECT_TRUE(static_cast<bool>(collected));
  if (!collected) {
    return out;
  }
  const io::SharedRoles& roles = collected.value();
  for (const io::SharedRoles::Entry& entry : roles.entries()) {
    out.emplace_back(static_cast<std::uint32_t>(entry.key >> 32U), static_cast<std::uint32_t>(entry.key & 0xFFFFFFFFU),
                     entry.role.si, entry.role.master, entry.role.members);
  }
  return out;
}

// A sheet whose row `r` holds A`r` = `r` followed by the given cell markup.
std::string GroupSheet(const std::vector<std::pair<std::uint32_t, std::string>>& rows) {
  std::string xml;
  for (const auto& [row, cells] : rows) {
    xml += "<row r=\"" + std::to_string(row) + "\"><c r=\"A" + std::to_string(row) + "\"><v>" + std::to_string(row) +
           "</v></c>" + cells + "</row>";
  }
  return SheetXml(xml);
}

std::string Master(std::string_view addr, std::string_view ref, int si, std::string_view formula) {
  return "<c r=\"" + std::string(addr) + "\"><f t=\"shared\" ref=\"" + std::string(ref) + "\" si=\"" +
         std::to_string(si) + "\">" + std::string(formula) + "</f></c>";
}

std::string Follower(std::string_view addr, int si) {
  return "<c r=\"" + std::string(addr) + "\"><f t=\"shared\" si=\"" + std::to_string(si) + "\"/></c>";
}

// Two column groups side by side interleave by row in the roles' key order.
TEST(XlsxSharedFormulaGroup, SideBySideColumnGroupsHoldRolesInRowOrder) {
  for (const std::size_t threshold : Thresholds()) {
    SCOPED_TRACE(threshold);
    const Workbook wb = Load(GroupSheet({{2, Master("B2", "B2:B4", 0, "A2*2") + Master("C2", "C2:C4", 1, "A2+1")},
                                         {3, Follower("B3", 0) + Follower("C3", 1)},
                                         {4, Follower("B4", 0) + Follower("C4", 1)}}),
                             threshold);
    const std::vector<RoleRow> want{{1, 1, 0, true, 3},  {1, 2, 1, true, 3},  {2, 1, 0, false, 0},
                                    {2, 2, 1, false, 0}, {3, 1, 0, false, 0}, {3, 2, 1, false, 0}};
    EXPECT_EQ(SavedRoles(wb), want);
  }
}

// The role list is requested once, for the cells the groups cover, whatever else the sheet holds.
TEST(XlsxSharedFormulaGroup, TheRoleListIsReservedForTheCoveredCells) {
  std::vector<std::pair<std::uint32_t, std::string>> rows{{1U, Master("B1", "B1:B300", 0, "A1*2")}};
  for (std::uint32_t row = 2; row <= 300U; ++row) {
    rows.emplace_back(row, Follower("B" + std::to_string(row), 0));
  }
  rows.back().second += "<c r=\"D300\"><f>A1&amp;A2</f></c>";
  for (const std::size_t threshold : Thresholds()) {
    SCOPED_TRACE(threshold);
    const Workbook wb = Load(GroupSheet(rows), threshold);
    const io::xlsb::NameShapes names = [](const parser::AstNode&) { return io::xlsb::NameShape{}; };
    const auto collected = io::CollectSharedRoles(wb.sheet(0), names, io::xlsb::HostFunctionRecalc{});
    ASSERT_TRUE(static_cast<bool>(collected));
    const io::SharedRoles& roles = collected.value();
    EXPECT_EQ(roles.entries().size(), 300U);
    EXPECT_EQ(roles.entries().capacity(), 300U);
  }
}

// Groups stacked down one column already come out in key order.
TEST(XlsxSharedFormulaGroup, StackedGroupsHoldRolesInRowOrder) {
  for (const std::size_t threshold : Thresholds()) {
    SCOPED_TRACE(threshold);
    const Workbook wb = Load(GroupSheet({{2, Master("B2", "B2:B3", 0, "A2*2")},
                                         {3, Follower("B3", 0)},
                                         {4, Master("B4", "B4:B5", 1, "A4+1")},
                                         {5, Follower("B5", 1)}}),
                             threshold);
    const std::vector<RoleRow> want{{1, 1, 0, true, 2}, {2, 1, 0, false, 0}, {3, 1, 1, true, 2}, {4, 1, 1, false, 0}};
    EXPECT_EQ(SavedRoles(wb), want);
  }
}

// A two-dimensional group's members, walked column by column, are held in row order.
TEST(XlsxSharedFormulaGroup, BlockGroupHoldsRolesInRowOrder) {
  for (const std::size_t threshold : Thresholds()) {
    SCOPED_TRACE(threshold);
    const Workbook wb = Load(GroupSheet({{2, Master("B2", "B2:C3", 0, "A2*2") + Follower("C2", 0)},
                                         {3, Follower("B3", 0) + Follower("C3", 0)}}),
                             threshold);
    const std::vector<RoleRow> want{{1, 1, 0, true, 4}, {1, 2, 0, false, 0}, {2, 1, 0, false, 0}, {2, 2, 0, false, 0}};
    EXPECT_EQ(SavedRoles(wb), want);
  }
}

// A block group whose left column an earlier group claims keeps the rest, with its master off the ref's corner.
TEST(XlsxSharedFormulaGroup, BlockGroupPartlyClaimedEarlierHoldsTheRestInRowOrder) {
  for (const std::size_t threshold : Thresholds()) {
    SCOPED_TRACE(threshold);
    const Workbook wb =
        Load(GroupSheet({{2, Master("B2", "B2:B4", 0, "A2*2") + Master("C2", "B2:D3", 1, "A2+1") + Follower("D2", 1)},
                         {3, Follower("B3", 0) + Follower("C3", 1) + Follower("D3", 1)},
                         {4, Follower("B4", 0)}}),
             threshold);
    const std::vector<RoleRow> want{{1, 1, 0, true, 3},  {1, 2, 1, true, 4},  {1, 3, 1, false, 0}, {2, 1, 0, false, 0},
                                    {2, 2, 1, false, 0}, {2, 3, 1, false, 0}, {3, 1, 0, false, 0}};
    EXPECT_EQ(SavedRoles(wb), want);
  }
}

}  // namespace
}  // namespace formulon
