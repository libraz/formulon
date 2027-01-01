//
// Worksheet formulas that refer to an Excel 4.0 macro sheet. Excel evaluates such a reference like any cell
// reference, and leaves a macro sheet out of a 3-D span. The engine keeps a macro sheet as an opaque part saved
// verbatim, loading only its stored cell values (not its formulas), so a reference reads the value Excel cached.
// The expectations are Excel's cached values (Mac 16.115).

#include <cstddef>
#include <cstdint>
#include <cstdio>
#include <map>
#include <string>
#include <string_view>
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
#include "support/xlsb_package_validator.h"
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
  EXPECT_TRUE(static_cast<bool>(loaded)) << (loaded ? "" : loaded.error().message());
  if (!loaded) {
    return Workbook::create_empty();
  }
  Workbook wb = std::move(loaded.value().workbook);
  auto stats = wb.recalc_full(eval::default_registry());
  EXPECT_TRUE(static_cast<bool>(stats)) << (stats ? "" : stats.error().message());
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
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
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
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
  auto saved = io::write_ooxml(loaded.value().workbook);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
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
    ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
    if (worksheet_text) {
      loaded.value().workbook.sheet(0).set_cell_value(20U, 0U, Value::text("first"));
    }
    auto saved = io::write_ooxml(loaded.value().workbook);
    ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
    auto back = io::read_ooxml(test::span_of(saved.value()));
    ASSERT_TRUE(static_cast<bool>(back)) << back.error().message();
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
    ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
    EXPECT_EQ(loaded.value().workbook.sheet(1).resolve_cell_value(0U, 2U), Value::blank()) << index;
    auto saved = io::write_ooxml(loaded.value().workbook);
    ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
    const std::string sst = SavedSst(saved.value());
    EXPECT_NE(sst.find("count=\"2\" uniqueCount=\"1\""), std::string::npos) << index << " " << sst.substr(0, 200);
    EXPECT_EQ(SiCount(sst), 1U) << index;
    auto back = io::read_ooxml(test::span_of(saved.value()));
    ASSERT_TRUE(static_cast<bool>(back)) << back.error().message();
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
    ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
    Workbook& wb = loaded.value().workbook;
    wb.sheet(0).set_cell_text(0U, 0U, "new");
    auto saved = io::write_ooxml(wb);
    ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
    const std::string sst = SavedSst(saved.value());
    EXPECT_NE(sst.find("uniqueCount=\"" + std::to_string(SiCount(sst)) + "\""), std::string::npos) << sst;
    auto back = io::read_ooxml(test::span_of(saved.value()));
    ASSERT_TRUE(static_cast<bool>(back)) << back.error().message();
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
    ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
    Workbook& wb = loaded.value().workbook;
    wb.sheet(1).set_cell_text(0U, 2U, "x");
    auto saved = io::write_ooxml(wb);
    ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
    const std::string sst = SavedSst(saved.value());
    EXPECT_NE(sst.find("count=\"2\" uniqueCount=\"1\""), std::string::npos) << index << " " << sst.substr(0, 200);
    auto back = io::read_ooxml(test::span_of(saved.value()));
    ASSERT_TRUE(static_cast<bool>(back)) << back.error().message();
    EXPECT_EQ(back.value().workbook.sheet(1).resolve_cell_value(0U, 2U), Value::blank()) << index;
  }
  auto loaded = io::read_ooxml(test::span_of(WithStringIndexCells({"0"})));
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
  Workbook& wb = loaded.value().workbook;
  wb.sheet(1).set_cell_text(1U, 0U, "edited");
  auto saved = io::write_ooxml(wb);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
  const std::string sst = SavedSst(saved.value());
  EXPECT_EQ(SiCount(sst), 1U) << sst;
  EXPECT_EQ(sst.find("edited"), std::string::npos) << sst;
  auto back = io::read_ooxml(test::span_of(saved.value()));
  ASSERT_TRUE(static_cast<bool>(back)) << back.error().message();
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
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
  ASSERT_EQ(loaded.value().workbook.sheet(1).kind(), SheetKind::kDialogsheet);
  auto saved = io::write_ooxml(loaded.value().workbook);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
  const std::string sst = SavedSst(saved.value());
  EXPECT_EQ(SiCount(sst), 1U) << sst;
  EXPECT_NE(sst.find(">txt</t></si>"), std::string::npos) << sst;
}

// The macro sheet part's shared-string record cannot go stale: replacing its bytes is refused and the part is kept.
TEST(MacroSheetReference, AMacroSheetPartWithStringCellsCannotBeReplaced) {
  auto loaded = io::read_ooxml(test::span_of(WithStringIndexCells({"0"})));
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
  Workbook& wb = loaded.value().workbook;
  const std::string replacement = "<worksheet/>";
  const auto replaced = wb.replace_passthrough_part("xl/macrosheets/sheet1.xml",
                                                    std::vector<std::uint8_t>(replacement.begin(), replacement.end()));
  ASSERT_FALSE(static_cast<bool>(replaced));
  EXPECT_EQ(replaced.error().code, FormulonErrorCode::kInvalidArgument);
  auto saved = io::write_ooxml(wb);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
  auto back = io::read_ooxml(test::span_of(saved.value()));
  ASSERT_TRUE(static_cast<bool>(back)) << back.error().message();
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
  EXPECT_EQ(table.intern("a", {}, {}, false), 2U);
  EXPECT_EQ(table.intern("b", {}, {}, false), 4U);
  EXPECT_EQ(table.intern("a", {}, {}, false), 2U);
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
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
  auto saved = io::xlsb::write_xlsb(loaded.value().workbook);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
  auto back = io::xlsb::read_xlsb(io::ByteSpan{saved.value().data(), saved.value().size()});
  ASSERT_TRUE(static_cast<bool>(back)) << back.error().message();
  const Workbook& wb = back.value().workbook;
  ASSERT_EQ(wb.sheet_count(), 2U);
  EXPECT_EQ(wb.sheet(1).kind(), SheetKind::kWorksheet);
  EXPECT_EQ(wb.sheet(1).resolve_cell_value(0U, 0U), Value::number(5.0));
  EXPECT_EQ(wb.sheet(1).resolve_cell_value(1U, 0U), Value::text("txt"));
  EXPECT_EQ(wb.sheet(1).resolve_cell_value(5U, 0U), Value::number(10.0));
}

// The fixture saved as .xlsb by the engine, with its second sheet's relationship retyped to `rel_type` and, when
// `body` is set, that sheet's part replaced by it.
std::vector<std::uint8_t> XlsbWithSecondSheetAs(std::string_view rel_type, const std::vector<std::uint8_t>* body) {
  const std::vector<std::uint8_t> input = FixtureBytes();
  auto loaded = io::read_ooxml(io::ByteSpan{input.data(), input.size()});
  EXPECT_TRUE(static_cast<bool>(loaded));
  if (!loaded) {
    return {};
  }
  auto xlsb = io::xlsb::write_xlsb(loaded.value().workbook);
  EXPECT_TRUE(static_cast<bool>(xlsb));
  if (!xlsb) {
    return {};
  }
  std::string rels;
  EXPECT_TRUE(test::extract_part(test::span_of(xlsb.value()), "xl/_rels/workbook.bin.rels", &rels));
  const std::size_t at = rels.find("Target=\"worksheets/sheet2.bin\"");
  const std::size_t open = at == std::string::npos ? at : rels.rfind("<Relationship ", at);
  const std::string worksheet = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet";
  const std::size_t type = open == std::string::npos ? open : rels.find(worksheet, open);
  EXPECT_TRUE(type != std::string::npos && type < at) << rels;
  if (type == std::string::npos || type > at) {
    return {};
  }
  rels.replace(type, worksheet.size(), rel_type);
  std::vector<std::uint8_t> out = test::replace_part(test::span_of(xlsb.value()), "xl/_rels/workbook.bin.rels", rels);
  if (body != nullptr) {
    out = test::replace_part(test::span_of(out), "xl/worksheets/sheet2.bin",
                             std::string_view(reinterpret_cast<const char*>(body->data()), body->size()));
  }
  return out;
}

// Column A of the second sheet at `rows`.
std::vector<Value> SecondSheetColumnA(const Workbook& wb, const std::vector<std::uint32_t>& rows) {
  std::vector<Value> out;
  for (const std::uint32_t row : rows) {
    out.push_back(wb.sheet(1).resolve_cell_value(row, 0U));
  }
  return out;
}

constexpr std::string_view kMacroRel = "http://schemas.microsoft.com/office/2006/relationships/xlMacrosheet";

// The record stream Excel (Mac 16.115) wrote for the fixture's macro sheet in an .xlsb save.
std::vector<std::uint8_t> ExcelMacroSheetBin() {
  return ReadFile(std::string(FORMULON_FIXTURES_DIR) + "/excel/macrosheet_reference/macro_sheet_values.bin");
}

// An .xlsb macro sheet loads its stored values as the .xlsx one does: a reference into it reads them.
TEST(MacroSheetReference, AnXlsbMacroSheetLoadsItsStoredValues) {
  const std::vector<std::uint8_t> body = ExcelMacroSheetBin();
  ASSERT_FALSE(body.empty());
  auto loaded = io::xlsb::read_xlsb(test::span_of(XlsbWithSecondSheetAs(kMacroRel, &body)));
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
  Workbook& wb = loaded.value().workbook;
  ASSERT_EQ(wb.sheet(1).kind(), SheetKind::kMacrosheet);
  EXPECT_EQ(SecondSheetColumnA(wb, {0U, 1U, 2U, 3U, 5U}),
            (std::vector<Value>{Value::number(5.0), Value::text("txt"), Value::error(ErrorCode::NA), Value::number(2.0),
                                Value::number(10.0)}));
  EXPECT_EQ(wb.sheet(1).resolve_cell_value(2U, 1U), Value::number(3.0));
  for (const std::uint32_t row : {3U, 5U}) {
    const Cell* cell = wb.sheet(1).cell_at(row, 0U);
    ASSERT_NE(cell, nullptr) << "row " << row;
    EXPECT_TRUE(cell->formula_text.empty()) << "row " << row;
  }
  auto stats = wb.recalc_full(eval::default_registry());
  ASSERT_TRUE(static_cast<bool>(stats)) << stats.error().message();
  EXPECT_EQ(wb.sheet(0).resolve_cell_value(0U, 2U), Value::number(5.0));
  EXPECT_EQ(wb.sheet(0).resolve_cell_value(5U, 2U), Value::number(10.0));
}

// An .xlsx save writes an .xlsb macro sheet as a worksheet of its stored values, as the .xlsb save does for an .xlsx
// one, and names no binary part.
TEST(MacroSheetReference, AnXlsxSaveWritesAnXlsbMacroSheetAsAWorksheetOfItsStoredValues) {
  const std::vector<std::uint8_t> body = ExcelMacroSheetBin();
  auto loaded = io::xlsb::read_xlsb(test::span_of(XlsbWithSecondSheetAs(kMacroRel, &body)));
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
  auto saved = io::write_ooxml(loaded.value().workbook);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
  std::string rels;
  ASSERT_TRUE(test::extract_part(test::span_of(saved.value()), "xl/_rels/workbook.xml.rels", &rels));
  EXPECT_EQ(rels.find(".bin"), std::string::npos) << rels;
  EXPECT_EQ(rels.find("xlMacrosheet"), std::string::npos) << rels;
  auto back = io::read_ooxml(test::span_of(saved.value()));
  ASSERT_TRUE(static_cast<bool>(back)) << back.error().message();
  const Workbook& wb = back.value().workbook;
  ASSERT_EQ(wb.sheet_count(), 2U);
  EXPECT_EQ(wb.sheet(1).kind(), SheetKind::kWorksheet);
  EXPECT_EQ(wb.sheet(1).name(), "Macro1");
  EXPECT_EQ(SecondSheetColumnA(wb, {0U, 1U, 5U}),
            (std::vector<Value>{Value::number(5.0), Value::text("txt"), Value::number(10.0)}));
}

// The sheet body here is a worksheet record stream under a dialog-sheet relationship: it proves the routing and the
// save. A dialog sheet loads no cells on either format, so the .xlsx save writes it as an empty worksheet.
TEST(MacroSheetReference, AnXlsxSaveWritesAnXlsbDialogSheetAsAnEmptyWorksheet) {
  auto loaded = io::xlsb::read_xlsb(test::span_of(XlsbWithSecondSheetAs(
      "http://schemas.openxmlformats.org/officeDocument/2006/relationships/dialogsheet", nullptr)));
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
  ASSERT_EQ(loaded.value().workbook.sheet(1).kind(), SheetKind::kDialogsheet);
  EXPECT_EQ(loaded.value().workbook.sheet(1).cell_at(0U, 0U), nullptr);
  auto saved = io::write_ooxml(loaded.value().workbook);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
  auto back = io::read_ooxml(test::span_of(saved.value()));
  ASSERT_TRUE(static_cast<bool>(back)) << back.error().message();
  EXPECT_EQ(back.value().workbook.sheet(1).kind(), SheetKind::kWorksheet);
  EXPECT_EQ(back.value().workbook.sheet(1).cell_at(0U, 0U), nullptr);
}

// A save to the other format turns the sheet into a worksheet and reports it once; a save to its own keeps it.
TEST(MacroSheetReference, ASaveThatLosesTheSheetKindCountsTheSheet) {
  const auto deferred = [](const Workbook& wb, bool xlsb) {
    if (xlsb) {
      auto saved = io::xlsb::write_xlsb_with_result(wb);
      EXPECT_TRUE(static_cast<bool>(saved));
      return saved ? saved.value().diagnostics.deferred_feature_count : 99U;
    }
    auto saved = io::write_ooxml_with_result(wb);
    EXPECT_TRUE(static_cast<bool>(saved));
    return saved ? saved.value().diagnostics.deferred_feature_count : 99U;
  };
  const Workbook from_xlsx = LoadAndRecalc();
  EXPECT_EQ(deferred(from_xlsx, true), 1U);
  EXPECT_EQ(deferred(from_xlsx, false), 0U);

  const std::vector<std::uint8_t> body = ExcelMacroSheetBin();
  const std::string_view rel_types[] = {
      kMacroRel, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/dialogsheet"};
  for (const std::string_view rel_type : rel_types) {
    SCOPED_TRACE(rel_type);
    auto loaded = io::xlsb::read_xlsb(test::span_of(XlsbWithSecondSheetAs(rel_type, &body)));
    ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
    EXPECT_EQ(deferred(loaded.value().workbook, false), 1U);
    EXPECT_EQ(deferred(loaded.value().workbook, true), 0U);
  }
}

// An .xlsb save copies an .xlsb macro sheet's part as read and builds no body for it, so its loaded values add no
// shared string: the table matches the one written for the same part under a dialog-sheet relationship, which loads
// no cells.
TEST(MacroSheetReference, AnXlsbSaveOfAnXlsbMacroSheetAddsNoSharedString) {
  const std::vector<std::uint8_t> body = ExcelMacroSheetBin();
  std::string sst[2];
  bool has_sst[2] = {false, false};
  const std::string_view rel_types[2] = {
      kMacroRel, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/dialogsheet"};
  for (std::size_t k = 0; k < 2U; ++k) {
    auto loaded = io::xlsb::read_xlsb(test::span_of(XlsbWithSecondSheetAs(rel_types[k], &body)));
    ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
    auto saved = io::xlsb::write_xlsb(loaded.value().workbook);
    ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
    has_sst[k] = test::extract_part(test::span_of(saved.value()), "xl/sharedStrings.bin", &sst[k]);
    std::string part;
    ASSERT_TRUE(test::extract_part(test::span_of(saved.value()), "xl/worksheets/sheet2.bin", &part));
    EXPECT_EQ(part, std::string(reinterpret_cast<const char*>(body.data()), body.size()));
  }
  EXPECT_EQ(has_sst[0], has_sst[1]);
  EXPECT_EQ(sst[0], sst[1]);
}

// An .xlsb save pins the shared strings a kept macro sheet part names at the indices it stores, so a string added
// elsewhere takes the next free slot and the part still reads its own text.
TEST(MacroSheetReference, AnXlsbSaveKeepsTheSharedStringsAKeptMacroSheetNames) {
  const std::vector<std::uint8_t> body = ExcelMacroSheetBin();
  auto loaded = io::xlsb::read_xlsb(test::span_of(XlsbWithSecondSheetAs(kMacroRel, &body)));
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
  Workbook& wb = loaded.value().workbook;
  wb.sheet(0).set_cell_text(0U, 0U, "new");
  auto saved = io::xlsb::write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
  auto back = io::xlsb::read_xlsb(test::span_of(saved.value()));
  ASSERT_TRUE(static_cast<bool>(back)) << back.error().message();
  const Workbook& reopened = back.value().workbook;
  EXPECT_EQ(reopened.sheet(0).resolve_cell_value(0U, 0U), Value::text("new"));
  EXPECT_EQ(reopened.sheet(1).resolve_cell_value(1U, 0U), Value::text("txt"));
}

// An index a kept .xlsb macro sheet part names past the source table is reserved: strings added on save skip it, and
// the cell reads an empty string once the table grows past it. Row 0 holds an Isst 0 at A1 and an Isst 3 at B1.
TEST(MacroSheetReference, AnXlsbSaveDoesNotGiveAReservedIndexToAnAddedString) {
  const std::vector<std::uint8_t> body = {
      0x00, 0x04, 0x00, 0x00, 0x00, 0x00,                                                   // BrtRowHdr row 0
      0x07, 0x0C, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00,   // BrtCellIsst A1 0
      0x07, 0x0C, 0x01, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x03, 0x00, 0x00, 0x00};  // BrtCellIsst B1 3
  auto loaded = io::xlsb::read_xlsb(test::span_of(XlsbWithSecondSheetAs(kMacroRel, &body)));
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
  Workbook& wb = loaded.value().workbook;
  for (std::uint32_t row = 0; row < 3U; ++row) {
    wb.sheet(0).set_cell_text(row, 0U, std::string(1, static_cast<char>('a' + row)));
  }
  auto saved = io::xlsb::write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
  auto back = io::xlsb::read_xlsb(test::span_of(saved.value()));
  ASSERT_TRUE(static_cast<bool>(back)) << back.error().message();
  const Workbook& reopened = back.value().workbook;
  EXPECT_EQ(reopened.sheet(0).resolve_cell_value(2U, 0U), Value::text("c"));
  EXPECT_EQ(reopened.sheet(1).resolve_cell_value(0U, 0U), Value::text("txt"));
  EXPECT_EQ(reopened.sheet(1).resolve_cell_value(0U, 1U), Value::text(""));
}

// A macro sheet record that does not decode is passed over and a stream that stops framing ends the read: the load
// keeps the values before and around it. Row 0 holds an Isst past the one-entry table at A1 and an RK 7 at B1, then
// a record whose length runs past the part.
TEST(MacroSheetReference, AnUndecodableXlsbMacroSheetRecordIsSkipped) {
  const std::vector<std::uint8_t> body = {
      0x00, 0x04, 0x00, 0x00, 0x00, 0x00,                                                  // BrtRowHdr row 0
      0x07, 0x0C, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x63, 0x00, 0x00, 0x00,  // BrtCellIsst A1 99
      0x02, 0x0C, 0x01, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x1E, 0x00, 0x00, 0x00,  // BrtCellRk B1 7
      0x02, 0x40, 0x02, 0x00};                                                             // truncated record
  auto loaded = io::xlsb::read_xlsb(test::span_of(XlsbWithSecondSheetAs(kMacroRel, &body)));
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
  const Workbook& wb = loaded.value().workbook;
  EXPECT_EQ(wb.sheet(1).resolve_cell_value(0U, 0U), Value::blank());
  EXPECT_EQ(wb.sheet(1).resolve_cell_value(0U, 1U), Value::number(7.0));
}

// A kept .xlsb macro sheet part holds its path: a worksheet ordered after it, whose number names the same path, moves
// to the next free one and the macro sheet keeps its bytes and values.
TEST(MacroSheetReference, AnXlsbSaveMovesAWorksheetOffAKeptMacroSheetPath) {
  const std::vector<std::uint8_t> body = ExcelMacroSheetBin();
  auto loaded = io::xlsb::read_xlsb(test::span_of(XlsbWithSecondSheetAs(kMacroRel, &body)));
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
  Workbook& wb = loaded.value().workbook;
  ASSERT_TRUE(static_cast<bool>(wb.move_sheet(1U, 0U)));
  auto saved = io::xlsb::write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
  std::string part;
  ASSERT_TRUE(test::extract_part(test::span_of(saved.value()), "xl/worksheets/sheet2.bin", &part));
  EXPECT_EQ(part, std::string(reinterpret_cast<const char*>(body.data()), body.size()));
  EXPECT_EQ(test::ValidateXlsbPackage(test::span_of(saved.value())), std::vector<std::string>{});
  auto back = io::xlsb::read_xlsb(test::span_of(saved.value()));
  ASSERT_TRUE(static_cast<bool>(back)) << back.error().message();
  const Workbook& reopened = back.value().workbook;
  ASSERT_EQ(reopened.sheet_count(), 2U);
  EXPECT_EQ(reopened.sheet(0).kind(), SheetKind::kMacrosheet);
  EXPECT_EQ(reopened.sheet(0).resolve_cell_value(1U, 0U), Value::text("txt"));
  EXPECT_EQ(reopened.sheet(1).name(), "Sheet1");
  EXPECT_EQ(reopened.sheet(1).resolve_cell_value(0U, 1U), Value::number(7.0));
}

// `text` with each occurrence of `a` and `b` traded; each must occur once.
std::string Trade(std::string text, const std::string& a, const std::string& b) {
  const std::size_t at_a = text.find(a);
  const std::size_t at_b = text.find(b);
  EXPECT_TRUE(at_a != std::string::npos && text.find(a, at_a + 1U) == std::string::npos) << a;
  EXPECT_TRUE(at_b != std::string::npos && text.find(b, at_b + 1U) == std::string::npos) << b;
  if (at_a == std::string::npos || at_b == std::string::npos) {
    return text;
  }
  if (at_a < at_b) {
    text.replace(at_b, b.size(), a);
    text.replace(at_a, a.size(), b);
  } else {
    text.replace(at_a, a.size(), b);
    text.replace(at_b, b.size(), a);
  }
  return text;
}

// The fixture with its two sheet parts trading paths: the macro sheet at xl/worksheets/sheet1.xml, the worksheet at
// xl/macrosheets/sheet1.xml.
std::vector<std::uint8_t> XlsmWithTheMacroSheetAtWorksheetOne() {
  const std::vector<std::uint8_t> input = FixtureBytes();
  const io::ByteSpan span{input.data(), input.size()};
  std::string rels;
  std::string types;
  std::string worksheet;
  std::string macro;
  EXPECT_TRUE(test::extract_part(span, "xl/_rels/workbook.xml.rels", &rels));
  EXPECT_TRUE(test::extract_part(span, "[Content_Types].xml", &types));
  EXPECT_TRUE(test::extract_part(span, "xl/worksheets/sheet1.xml", &worksheet));
  EXPECT_TRUE(test::extract_part(span, "xl/macrosheets/sheet1.xml", &macro));
  return test::replace_parts(
      span,
      std::map<std::string, std::string>{
          {"xl/_rels/workbook.xml.rels", Trade(rels, "\"worksheets/sheet1.xml\"", "\"macrosheets/sheet1.xml\"")},
          {"[Content_Types].xml", Trade(types, "\"/xl/worksheets/sheet1.xml\"", "\"/xl/macrosheets/sheet1.xml\"")},
          {"xl/worksheets/sheet1.xml", macro},
          {"xl/macrosheets/sheet1.xml", worksheet}});
}

// A kept .xlsx macro sheet part holds its path: the worksheet whose number names the same path moves to the next
// free one and the macro sheet keeps its bytes and values.
TEST(MacroSheetReference, AnXlsxSaveMovesAWorksheetOffAKeptMacroSheetPath) {
  const std::vector<std::uint8_t> input = XlsmWithTheMacroSheetAtWorksheetOne();
  auto loaded = io::read_ooxml(test::span_of(input));
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
  ASSERT_EQ(loaded.value().workbook.sheet(1).kind(), SheetKind::kMacrosheet);
  auto saved = io::write_ooxml(loaded.value().workbook);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
  std::string before;
  std::string after;
  ASSERT_TRUE(test::extract_part(test::span_of(input), "xl/worksheets/sheet1.xml", &before));
  ASSERT_TRUE(test::extract_part(test::span_of(saved.value()), "xl/worksheets/sheet1.xml", &after));
  EXPECT_EQ(before, after);
  auto back = io::read_ooxml(test::span_of(saved.value()));
  ASSERT_TRUE(static_cast<bool>(back)) << back.error().message();
  const Workbook& reopened = back.value().workbook;
  ASSERT_EQ(reopened.sheet_count(), 2U);
  EXPECT_EQ(reopened.sheet(1).kind(), SheetKind::kMacrosheet);
  EXPECT_EQ(reopened.sheet(1).resolve_cell_value(1U, 0U), Value::text("txt"));
  EXPECT_EQ(reopened.sheet(0).kind(), SheetKind::kWorksheet);
  EXPECT_EQ(reopened.sheet(0).resolve_cell_value(0U, 1U), Value::number(7.0));
}

}  // namespace
}  // namespace formulon
