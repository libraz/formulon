//
// Worksheet formulas that refer to an Excel 4.0 macro sheet. Excel evaluates such a reference like any cell
// reference, and leaves a macro sheet out of a 3-D span. The engine keeps a macro sheet as an opaque part saved
// verbatim, loading only its stored cell values (not its formulas), so a reference reads the value Excel cached.
// The expectations are Excel's cached values (Mac 16.115).

#include <cstddef>
#include <cstdint>
#include <cstdio>
#include <string>
#include <utility>
#include <vector>

#include "eval/function_registry.h"
#include "eval/recalc_engine.h"
#include "gtest/gtest.h"
#include "io/ooxml/shared_strings_writer.h"
#include "io/ooxml_reader.h"
#include "io/ooxml_writer.h"
#include "io/xlsb/reader.h"
#include "io/xlsb/writer.h"
#include "sheet.h"
#include "support/prefixed_xml.h"
#include "support/roundtrip_symmetry.h"
#include "value.h"
#include "workbook.h"

#ifndef FORMULON_FIXTURES_DIR
#error "FORMULON_FIXTURES_DIR must be defined by the build"
#endif

namespace formulon {
namespace {

std::vector<std::uint8_t> ReadFile(const std::string& path) {
  std::vector<std::uint8_t> out;
  FILE* file = std::fopen(path.c_str(), "rb");
  if (file == nullptr) {
    ADD_FAILURE() << "could not open fixture: " << path;
    return out;
  }
  std::fseek(file, 0, SEEK_END);
  const long size = std::ftell(file);
  std::fseek(file, 0, SEEK_SET);
  if (size > 0) {
    out.resize(static_cast<std::size_t>(size));
    if (std::fread(out.data(), 1, out.size(), file) != out.size()) {
      ADD_FAILURE() << "short read on fixture: " << path;
      out.clear();
    }
  }
  std::fclose(file);
  return out;
}

std::vector<std::uint8_t> FixtureBytes() {
  return ReadFile(std::string(FORMULON_FIXTURES_DIR) + "/excel/macrosheet_reference/reference_into_macro_sheet.xlsm");
}

// The macro-sheet reference book, loaded and fully recalculated. Sheet 0 holds the formulas in C1:C12 over the macro
// sheet Macro1 (A1 = 5, A2 = "txt", A3 = #N/A, A4 = 1+1, A6 = A1*2, B1:B3 = 1..3) and B1 = 7.
Workbook LoadAndRecalc() {
  const std::vector<std::uint8_t> bytes = FixtureBytes();
  auto loaded = io::read_ooxml(io::ByteSpan{bytes.data(), bytes.size()});
  EXPECT_TRUE(static_cast<bool>(loaded)) << (loaded ? "" : loaded.error().message);
  if (!loaded) {
    return Workbook::create_empty();
  }
  Workbook wb = std::move(loaded.value().workbook);
  auto stats = wb.recalc_full(eval::default_registry());
  EXPECT_TRUE(static_cast<bool>(stats)) << (stats ? "" : stats.error().message);
  return wb;
}

std::vector<Value> Column(const Workbook& wb, const std::vector<std::uint32_t>& rows) {
  std::vector<Value> out;
  for (const std::uint32_t row : rows) {
    out.push_back(wb.sheet(0).resolve_cell_value(row, 2U));
  }
  return out;
}

TEST(MacroSheetReference, TheMacroSheetIsKeptAsAnOpaqueSheet) {
  const Workbook wb = LoadAndRecalc();
  ASSERT_EQ(wb.sheet_count(), 2U);
  EXPECT_EQ(wb.sheet(1).kind(), SheetKind::kMacrosheet);
}

// C5 =Macro1!A5 (blank), C8 =SUM(W1), C9 =Macro1!M1 (blank), C10 =SUM(Sheet1:Macro1!B1), C12 =ROWS(Macro1!A1:A6):
// blank-as-0, the shape of a range, or a sum that leaves the macro sheet out.
TEST(MacroSheetReference, ReferencesThatDoNotDependOnMacroSheetCellsMatchExcel) {
  const Workbook wb = LoadAndRecalc();
  const std::vector<Value> expected = {Value::number(0.0), Value::number(0.0), Value::number(0.0), Value::number(7.0),
                                       Value::number(6.0)};
  EXPECT_EQ(Column(wb, {4U, 7U, 8U, 9U, 11U}), expected);
}

// C1 =Macro1!A1, C2 =Macro1!A2, C3 =Macro1!A3, C4 =Macro1!A4, C6 =Macro1!A6, C7 =SUM(Macro1!B1:B3): Excel's cached
// values, read from the macro sheet's stored cell values.
TEST(MacroSheetReference, AReferenceIntoMacroSheetCellsReadsTheirCachedValues) {
  const Workbook wb = LoadAndRecalc();
  const std::vector<Value> excel = {Value::number(5.0), Value::text("txt"),  Value::error(ErrorCode::NA),
                                    Value::number(2.0), Value::number(10.0), Value::number(6.0)};
  EXPECT_EQ(Column(wb, {0U, 1U, 2U, 3U, 5U, 6U}), excel);
}

// Excel returns TRUE for C11 =ISFORMULA(Macro1!A4); the engine does not load macro-sheet formulas, so it reads FALSE.
TEST(MacroSheetReference, IsFormulaOverAMacroSheetFormulaCellIsFalseBecauseMacroSheetFormulasAreNotLoaded) {
  const Workbook wb = LoadAndRecalc();
  EXPECT_EQ(Column(wb, {10U}), (std::vector<Value>{Value::boolean(false)}));
}

// The macro sheet's cells keep their stored values through a full recalculation and carry no formula text.
TEST(MacroSheetReference, MacroSheetCellsKeepTheirCachedValuesAndHoldNoFormula) {
  const Workbook wb = LoadAndRecalc();
  EXPECT_EQ(wb.sheet(1).resolve_cell_value(5U, 0U), Value::number(10.0));
  EXPECT_EQ(wb.sheet(1).resolve_cell_value(3U, 0U), Value::number(2.0));
  for (const std::uint32_t row : {0U, 1U, 2U, 3U, 5U}) {
    const Cell* cell = wb.sheet(1).cell_at(row, 0U);
    ASSERT_NE(cell, nullptr) << "row " << row;
    EXPECT_TRUE(cell->formula_text.empty()) << "row " << row;
  }
}

// Excel reads a part by namespace, so a macro sheet whose SpreadsheetML elements carry a prefix loads the same
// cached values.
TEST(MacroSheetReference, APrefixedMacroSheetReadsTheSameCachedValues) {
  const std::vector<std::uint8_t> input = FixtureBytes();
  std::string part;
  ASSERT_TRUE(test::extract_part(io::ByteSpan{input.data(), input.size()}, "xl/macrosheets/sheet1.xml", &part));
  const std::string prefixed = test::prefix_default_namespace(part);
  ASSERT_FALSE(prefixed.empty());
  const std::vector<std::uint8_t> variant =
      test::replace_part(io::ByteSpan{input.data(), input.size()}, "xl/macrosheets/sheet1.xml", prefixed);
  auto loaded = io::read_ooxml(test::span_of(variant));
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message;
  const Sheet& macro = loaded.value().workbook.sheet(1);
  EXPECT_EQ(macro.resolve_cell_value(0U, 0U), Value::number(5.0));
  EXPECT_EQ(macro.resolve_cell_value(1U, 0U), Value::text("txt"));
  EXPECT_EQ(macro.resolve_cell_value(2U, 0U), Value::error(ErrorCode::NA));
  EXPECT_EQ(macro.resolve_cell_value(5U, 0U), Value::number(10.0));
  EXPECT_EQ(macro.resolve_cell_value(2U, 1U), Value::number(3.0));
}

// The macro sheet part is written back byte for byte.
TEST(MacroSheetReference, SavingKeepsTheMacroSheetPartByteIdentical) {
  const std::vector<std::uint8_t> input = FixtureBytes();
  auto loaded = io::read_ooxml(io::ByteSpan{input.data(), input.size()});
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message;
  auto saved = io::write_ooxml(loaded.value().workbook);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message;
  std::string before;
  std::string after;
  ASSERT_TRUE(test::extract_part(io::ByteSpan{input.data(), input.size()}, "xl/macrosheets/sheet1.xml", &before));
  ASSERT_TRUE(test::extract_part(test::span_of(saved.value()), "xl/macrosheets/sheet1.xml", &after));
  EXPECT_EQ(before, after);
}

// The macro sheet's shared-string cells still name their text after an xlsx save, with or without worksheet text
// taking slots in the rebuilt table.
TEST(MacroSheetReference, AnXlsxSaveKeepsTheMacroSheetSharedStrings) {
  for (const bool worksheet_text : {false, true}) {
    const std::vector<std::uint8_t> input = FixtureBytes();
    auto loaded = io::read_ooxml(io::ByteSpan{input.data(), input.size()});
    ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message;
    if (worksheet_text) {
      loaded.value().workbook.sheet(0).set_cell_value(20U, 0U, Value::text("first"));
    }
    auto saved = io::write_ooxml(loaded.value().workbook);
    ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message;
    auto back = io::read_ooxml(test::span_of(saved.value()));
    ASSERT_TRUE(static_cast<bool>(back)) << back.error().message;
    EXPECT_EQ(back.value().workbook.sheet(1).resolve_cell_value(1U, 0U), Value::text("txt")) << worksheet_text;
  }
}

// The fixture with t="s" cells after B1 on the macro sheet, each naming `indices[k]` of the one-entry source table.
std::vector<std::uint8_t> WithStringIndexCells(const std::vector<const char*>& indices) {
  const std::vector<std::uint8_t> input = FixtureBytes();
  std::string part;
  EXPECT_TRUE(test::extract_part(io::ByteSpan{input.data(), input.size()}, "xl/macrosheets/sheet1.xml", &part));
  const std::string cell = "<c r=\"B1\"><v>1</v></c>";
  std::string added;
  char column = 'C';
  for (const char* index : indices) {
    added.append("<c r=\"").append(1U, column++).append("1\" t=\"s\"><v>").append(index).append("</v></c>");
  }
  part.insert(part.find(cell) + cell.size(), added);
  return test::replace_part(io::ByteSpan{input.data(), input.size()}, "xl/macrosheets/sheet1.xml", part);
}

std::string SavedSst(const std::vector<std::uint8_t>& saved) {
  std::string sst;
  EXPECT_TRUE(test::extract_part(test::span_of(saved), "xl/sharedStrings.xml", &sst));
  return sst;
}

std::size_t SiCount(const std::string& sst) {
  std::size_t n = 0;
  for (std::size_t at = sst.find("<si>"); at != std::string::npos; at = sst.find("<si>", at + 1U)) {
    ++n;
  }
  return n;
}

// A macro sheet index past the source table reads as blank; a save adding no string keeps it past the rebuilt table
// without sizing the table to it.
TEST(MacroSheetReference, AnXlsxSaveDoesNotSizeTheSharedStringsToAnIndexPastTheTable) {
  for (const char* index : {"1", "100000", "4294967295"}) {
    auto loaded = io::read_ooxml(test::span_of(WithStringIndexCells({index})));
    ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message;
    EXPECT_EQ(loaded.value().workbook.sheet(1).resolve_cell_value(0U, 2U), Value::blank()) << index;
    auto saved = io::write_ooxml(loaded.value().workbook);
    ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message;
    const std::string sst = SavedSst(saved.value());
    EXPECT_NE(sst.find("count=\"2\" uniqueCount=\"1\""), std::string::npos) << index << " " << sst.substr(0, 200);
    EXPECT_EQ(SiCount(sst), 1U) << index;
    auto back = io::read_ooxml(test::span_of(saved.value()));
    ASSERT_TRUE(static_cast<bool>(back)) << back.error().message;
    EXPECT_EQ(back.value().workbook.sheet(1).resolve_cell_value(1U, 0U), Value::text("txt")) << index;
    EXPECT_EQ(back.value().workbook.sheet(1).resolve_cell_value(0U, 2U), Value::blank()) << index;
  }
}

// A string added elsewhere never takes a slot a macro sheet cell names past the source table: the table writes an
// empty entry there, so the cell reads an empty string once the table grows past it.
TEST(MacroSheetReference, AStringAddedOnSaveDoesNotTakeAReservedIndex) {
  struct Case {
    std::vector<const char*> indices;
    std::size_t reserved;
  };
  const Case cases[] = {{{"1"}, 1U}, {{"1", "2"}, 2U}, {{"2", "1", "2"}, 2U}};
  for (const Case& c : cases) {
    auto loaded = io::read_ooxml(test::span_of(WithStringIndexCells(c.indices)));
    ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message;
    Workbook& wb = loaded.value().workbook;
    wb.sheet(0).set_cell_text(0U, 0U, "new");
    auto saved = io::write_ooxml(wb);
    ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message;
    const std::string sst = SavedSst(saved.value());
    EXPECT_NE(sst.find("uniqueCount=\"" + std::to_string(SiCount(sst)) + "\""), std::string::npos) << sst;
    auto back = io::read_ooxml(test::span_of(saved.value()));
    ASSERT_TRUE(static_cast<bool>(back)) << back.error().message;
    const Workbook& reopened = back.value().workbook;
    EXPECT_EQ(reopened.sheet(0).resolve_cell_value(0U, 0U), Value::text("new")) << c.reserved;
    EXPECT_EQ(reopened.sheet(1).resolve_cell_value(1U, 0U), Value::text("txt")) << c.reserved;
    for (std::uint32_t k = 0; k < c.indices.size(); ++k) {
      EXPECT_EQ(reopened.sheet(1).resolve_cell_value(0U, 2U + k), Value::text("")) << c.reserved << " cell " << k;
    }
  }
}

// An edit to a macro sheet cell does not reach its verbatim part, so the save pins and reserves the indices the part
// stores from the source table as read: an edited out-of-range cell does not size the table, and an edited in-range
// cell leaves its slot holding the source text.
TEST(MacroSheetReference, AnEditedMacroSheetCellDoesNotChangeTheSlotItsPartNames) {
  for (const char* index : {"100000", "4294967295"}) {
    auto loaded = io::read_ooxml(test::span_of(WithStringIndexCells({index})));
    ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message;
    Workbook& wb = loaded.value().workbook;
    wb.sheet(1).set_cell_text(0U, 2U, "x");
    auto saved = io::write_ooxml(wb);
    ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message;
    const std::string sst = SavedSst(saved.value());
    EXPECT_NE(sst.find("count=\"2\" uniqueCount=\"1\""), std::string::npos) << index << " " << sst.substr(0, 200);
    auto back = io::read_ooxml(test::span_of(saved.value()));
    ASSERT_TRUE(static_cast<bool>(back)) << back.error().message;
    EXPECT_EQ(back.value().workbook.sheet(1).resolve_cell_value(0U, 2U), Value::blank()) << index;
  }
  auto loaded = io::read_ooxml(test::span_of(WithStringIndexCells({"0"})));
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message;
  Workbook& wb = loaded.value().workbook;
  wb.sheet(1).set_cell_text(1U, 0U, "edited");
  auto saved = io::write_ooxml(wb);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message;
  const std::string sst = SavedSst(saved.value());
  EXPECT_EQ(SiCount(sst), 1U) << sst;
  EXPECT_EQ(sst.find("edited"), std::string::npos) << sst;
  auto back = io::read_ooxml(test::span_of(saved.value()));
  ASSERT_TRUE(static_cast<bool>(back)) << back.error().message;
  EXPECT_EQ(back.value().workbook.sheet(1).resolve_cell_value(1U, 0U), Value::text("txt"));
  EXPECT_EQ(back.value().workbook.sheet(1).resolve_cell_value(0U, 2U), Value::text("txt"));
}

// A dialog sheet loads no cells, so its t="s" cells (A2 names "txt") keep their text only through the part's record.
TEST(MacroSheetReference, ADialogSheetKeepsItsSharedStringTextThroughAnXlsxSave) {
  const std::vector<std::uint8_t> input = FixtureBytes();
  std::string rels;
  ASSERT_TRUE(test::extract_part(io::ByteSpan{input.data(), input.size()}, "xl/_rels/workbook.xml.rels", &rels));
  const std::string macro = "http://schemas.microsoft.com/office/2006/relationships/xlMacrosheet";
  ASSERT_NE(rels.find(macro), std::string::npos);
  rels.replace(rels.find(macro), macro.size(),
               "http://schemas.openxmlformats.org/officeDocument/2006/relationships/dialogsheet");
  const std::vector<std::uint8_t> dialog =
      test::replace_part(io::ByteSpan{input.data(), input.size()}, "xl/_rels/workbook.xml.rels", rels);
  auto loaded = io::read_ooxml(test::span_of(dialog));
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message;
  ASSERT_EQ(loaded.value().workbook.sheet(1).kind(), SheetKind::kDialogsheet);
  auto saved = io::write_ooxml(loaded.value().workbook);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message;
  const std::string sst = SavedSst(saved.value());
  EXPECT_EQ(SiCount(sst), 1U) << sst;
  EXPECT_NE(sst.find(">txt</t></si>"), std::string::npos) << sst;
}

// The macro sheet part's shared-string record cannot go stale: replacing its bytes is refused and the part is kept.
TEST(MacroSheetReference, AMacroSheetPartWithStringCellsCannotBeReplaced) {
  auto loaded = io::read_ooxml(test::span_of(WithStringIndexCells({"0"})));
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message;
  Workbook& wb = loaded.value().workbook;
  const std::string replacement = "<worksheet/>";
  const auto replaced = wb.replace_passthrough_part("xl/macrosheets/sheet1.xml",
                                                    std::vector<std::uint8_t>(replacement.begin(), replacement.end()));
  ASSERT_FALSE(static_cast<bool>(replaced));
  EXPECT_EQ(replaced.error().code, FormulonErrorCode::kInvalidArgument);
  auto saved = io::write_ooxml(wb);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message;
  auto back = io::read_ooxml(test::span_of(saved.value()));
  ASSERT_TRUE(static_cast<bool>(back)) << back.error().message;
  EXPECT_EQ(back.value().workbook.sheet(1).resolve_cell_value(0U, 2U), Value::text("txt"));
}

// An append that would take a reserved slot writes an empty entry there first, however many reserved slots follow.
TEST(MacroSheetReference, SharedStringsSkipReservedSlots) {
  io::SharedStrings table;
  table.reserve(0U);
  table.reserve(1U);
  table.reserve(3U);
  table.reserve(3U);
  table.reserve(4294967295U);
  EXPECT_TRUE(table.empty());
  EXPECT_EQ(table.intern("a", {}, {}), 2U);
  EXPECT_EQ(table.intern("b", {}, {}), 4U);
  EXPECT_EQ(table.intern("a", {}, {}), 2U);
  ASSERT_EQ(table.entries().size(), 5U);
  EXPECT_EQ(table.entries()[0].text, "");
  EXPECT_EQ(table.entries()[1].text, "");
  EXPECT_EQ(table.entries()[3].text, "");
  EXPECT_EQ(table.total_count(), 8U);
}

// An .xlsb save writes a macro sheet read from .xlsx as a worksheet holding its stored values.
TEST(MacroSheetReference, AnXlsbSaveWritesTheMacroSheetAsAWorksheetOfItsStoredValues) {
  const std::vector<std::uint8_t> input = FixtureBytes();
  auto loaded = io::read_ooxml(io::ByteSpan{input.data(), input.size()});
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message;
  auto saved = io::xlsb::write_xlsb(loaded.value().workbook);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message;
  auto back = io::xlsb::read_xlsb(io::ByteSpan{saved.value().data(), saved.value().size()});
  ASSERT_TRUE(static_cast<bool>(back)) << back.error().message;
  const Workbook& wb = back.value().workbook;
  ASSERT_EQ(wb.sheet_count(), 2U);
  EXPECT_EQ(wb.sheet(1).kind(), SheetKind::kWorksheet);
  EXPECT_EQ(wb.sheet(1).resolve_cell_value(0U, 0U), Value::number(5.0));
  EXPECT_EQ(wb.sheet(1).resolve_cell_value(1U, 0U), Value::text("txt"));
  EXPECT_EQ(wb.sheet(1).resolve_cell_value(5U, 0U), Value::number(10.0));
}

}  // namespace
}  // namespace formulon
