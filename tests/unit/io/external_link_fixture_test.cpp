//
// Checks cross-workbook reference support against real Mac Excel
// 365-produced packages, in both container formats.
//
// Each fixture carries both engines' answers at once: Excel evaluated
// every formula while the supporting workbooks were open and saved the
// results into the cached cell values, so the expectations below are
// direct comparisons against what Excel produced rather than numbers
// transcribed into this file. The cached value is exactly what Excel
// itself shows once the source is closed, which is the state the engine
// reproduces.
//
// The two fixture pairs are the same workbook saved twice, so the xlsx
// and xlsb readers are held to one answer:
//
//   `external_link_mixed.{xlsx,xlsb}` — `Use` sheet, over two supporting
//     workbooks, mixing internal and external references so the
//     supporting-book table has to be read rather than assumed:
//       A1  =Local!A1                  (internal, same book)
//       A2  =SUM(Local!A1:A3)          (internal, same book)
//       A3  =[1]Data!A1                (external sheet reference)
//       A4  =[1]!SrcTotal              (external book-scope name)
//       A5  =[2]!FarCell               (a second supporting workbook)
//
//   `external_link_cell_kinds.{xlsx,xlsb}` — `Use` sheet, over one
//     supporting workbook with two sheets, covering every cached cell
//     kind and both name shapes:
//       A1  =[1]!OnSecond              (name -> a cell on the 2nd sheet)
//       A2  =SUM([1]!SecondRange)      (name -> a rectangle)
//       A3  =[1]Second!B5              (cached boolean)
//       A4  =[1]Second!B6              (cached error)
//       A5  =[1]Second!B4              (never cached -> blank, shown as 0)
//       A6  =[1]Second!B7              (cached text)
//
// A5 is the case worth stating twice: Excel caches only the cells the
// consuming workbook references, and reads an address it does not hold
// as numeric zero rather than as blank or `#REF!`.

#include <algorithm>
#include <cstdint>
#include <cstdio>
#include <cstdlib>
#include <functional>
#include <map>
#include <set>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "cf/cf_types.h"
#include "defined_name.h"
#include "eval/function_registry.h"
#include "eval/recalc_engine.h"
#include "external_book.h"
#include "external_link.h"
#include "gtest/gtest-spi.h"
#include "gtest/gtest.h"
#include "io/ooxml/external_link_reader.h"
#include "io/ooxml/workbook_rels_reader.h"
#include "io/ooxml_reader.h"
#include "io/ooxml_writer.h"
#include "io/xlsb/reader.h"
#include "io/xlsb/writer.h"
#include "io/zip_reader.h"
#include "miniz.h"
#include "passthrough_part.h"
#include "pugixml.hpp"
#include "sheet.h"
#include "support/roundtrip_symmetry.h"
#include "value.h"
#include "workbook.h"

#ifndef FORMULON_FIXTURES_DIR
#error "FORMULON_FIXTURES_DIR must be defined by the build"
#endif

namespace formulon {
namespace {

std::vector<std::uint8_t> ReadFileBytes(const std::string& path) {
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
    const std::size_t read = std::fread(out.data(), 1, out.size(), file);
    if (read != out.size()) {
      ADD_FAILURE() << "short read on fixture: " << path;
      out.clear();
    }
  }
  std::fclose(file);
  return out;
}

/// Loads `<stem>.xlsx` or `<stem>.xlsb`, dispatching on the extension so
/// both readers run against the same expectations below.
Workbook LoadFixture(const std::string& stem, const std::string& extension) {
  const std::string path = std::string(FORMULON_FIXTURES_DIR) + "/excel/" + stem + extension;
  const std::vector<std::uint8_t> bytes = ReadFileBytes(path);
  if (bytes.empty()) {
    return Workbook::create_empty();
  }
  const io::ByteSpan span{bytes.data(), bytes.size()};
  if (extension == ".xlsb") {
    auto result_or = io::xlsb::read_xlsb(span);
    EXPECT_TRUE(static_cast<bool>(result_or)) << path << ": " << (result_or ? "" : result_or.error().message);
    if (!result_or) {
      return Workbook::create_empty();
    }
    return std::move(result_or.value().workbook);
  }
  auto result_or = io::read_ooxml(span);
  EXPECT_TRUE(static_cast<bool>(result_or)) << path << ": " << (result_or ? "" : result_or.error().message);
  if (!result_or) {
    return Workbook::create_empty();
  }
  return std::move(result_or.value().workbook);
}

/// The cached value Excel stored in `Use!A<row>` (1-based row).
Value ExcelAnswer(const Workbook& wb, std::uint32_t row) {
  const Cell* cell = wb.sheet(0).cell_at(row - 1U, 0U);
  if (cell == nullptr) {
    ADD_FAILURE() << "no cell at Use!A" << row;
    return Value::blank();
  }
  return cell->cached_value;
}

/// Recalculates and returns what the engine computed for `Use!A<row>`.
Value OurAnswer(Workbook& wb, std::uint32_t row) {
  auto recalc_or = wb.recalc(eval::default_registry());
  EXPECT_TRUE(static_cast<bool>(recalc_or)) << (recalc_or ? "" : recalc_or.error().message);
  const Cell* cell = wb.sheet(0).cell_at(row - 1U, 0U);
  if (cell == nullptr) {
    ADD_FAILURE() << "no cell at Use!A" << row;
    return Value::blank();
  }
  return cell->cached_value;
}

void ExpectSameAsExcel(const Value& ours, const Value& excel, const char* label) {
  ASSERT_EQ(ours.kind(), excel.kind()) << label;
  switch (excel.kind()) {
    case ValueKind::Number:
      EXPECT_EQ(ours.as_number(), excel.as_number()) << label;
      break;
    case ValueKind::Bool:
      EXPECT_EQ(ours.as_boolean(), excel.as_boolean()) << label;
      break;
    case ValueKind::Error:
      EXPECT_EQ(ours.as_error(), excel.as_error()) << label;
      break;
    case ValueKind::Text:
      EXPECT_EQ(ours.as_text(), excel.as_text()) << label;
      break;
    default:
      ADD_FAILURE() << label << ": unexpected cached kind";
      break;
  }
}

// ---------------------------------------------------------------------------
// (a) The external link body reaches the model.
// ---------------------------------------------------------------------------

class ExternalLinkFixture : public ::testing::TestWithParam<const char*> {};

TEST_P(ExternalLinkFixture, SupportingWorkbookCachesReachTheModel) {
  Workbook wb = LoadFixture("external_link_mixed", GetParam());
  // Two supporting workbooks, in the order the `[N]` prefixes select
  // them. Getting this order wrong would bind `[2]` to the first book.
  ASSERT_EQ(wb.external_links().size(), 2U);

  const ExternalBook& first = wb.external_links()[0].book;
  ASSERT_EQ(first.sheet_names.size(), 1U);
  EXPECT_EQ(first.sheet_names[0], "Data");
  ASSERT_NE(first.find_name("SrcTotal"), nullptr);
  EXPECT_TRUE(first.find_name("SrcTotal")->resolvable);
  // Excel caches only the cells this workbook references: A1 for the
  // direct reference and A3 for the one the name resolves to.
  EXPECT_TRUE(first.cached_cell(0, 0, 0).is_number());
  EXPECT_EQ(first.cached_cell(0, 2, 0).as_number(), 30.0);

  const ExternalBook& second = wb.external_links()[1].book;
  ASSERT_NE(second.find_name("FarCell"), nullptr);
  EXPECT_EQ(second.cached_cell(0, 6, 3).as_number(), 77.0);
}

TEST_P(ExternalLinkFixture, AnUncachedAddressReadsAsBlank) {
  Workbook wb = LoadFixture("external_link_cell_kinds", GetParam());
  ASSERT_EQ(wb.external_links().size(), 1U);
  const ExternalBook& book = wb.external_links()[0].book;
  const std::uint32_t second = book.sheet_index("Second");
  ASSERT_NE(second, ExternalBook::kNoSheet);
  // B4 (row index 3) was never cached; B5 was. In a closed book Excel reads
  // an uncached cell as blank (`&"x"` gives "x", ISBLANK is TRUE); only the
  // top-level display shows it as 0.
  EXPECT_TRUE(book.cached_cell(second, 3, 1).is_blank());
  EXPECT_TRUE(book.cached_cell(second, 4, 1).is_boolean());
}

// ---------------------------------------------------------------------------
// (b) Recalc reproduces what Excel computed.
// ---------------------------------------------------------------------------

TEST_P(ExternalLinkFixture, RecalcReproducesTheExcelAnswersOverTwoBooks) {
  Workbook wb = LoadFixture("external_link_mixed", GetParam());
  const Value excel_a3 = ExcelAnswer(wb, 3);
  const Value excel_a4 = ExcelAnswer(wb, 4);
  const Value excel_a5 = ExcelAnswer(wb, 5);
  ExpectSameAsExcel(OurAnswer(wb, 3), excel_a3, "[1]Data!A1");
  ExpectSameAsExcel(OurAnswer(wb, 4), excel_a4, "[1]!SrcTotal");
  ExpectSameAsExcel(OurAnswer(wb, 5), excel_a5, "[2]!FarCell");
}

TEST_P(ExternalLinkFixture, RecalcReproducesEveryCachedCellKind) {
  Workbook wb = LoadFixture("external_link_cell_kinds", GetParam());
  const char* labels[] = {"[1]!OnSecond", "SUM([1]!SecondRange)", "[1]Second!B5",
                          "[1]Second!B6", "[1]Second!B4",         "[1]Second!B7"};
  Value expected[6] = {Value::blank(), Value::blank(), Value::blank(), Value::blank(), Value::blank(), Value::blank()};
  // Text payloads point into the workbook's own storage, which the
  // recalc below rewrites, so every cached value is captured first.
  std::string cached_text[6];
  for (std::uint32_t row = 1; row <= 6U; ++row) {
    const Value excel = ExcelAnswer(wb, row);
    if (excel.is_text()) {
      cached_text[row - 1U] = std::string(excel.as_text());
      expected[row - 1U] = Value::text(cached_text[row - 1U]);
    } else {
      expected[row - 1U] = excel;
    }
  }
  for (std::uint32_t row = 1; row <= 6U; ++row) {
    ExpectSameAsExcel(OurAnswer(wb, row), expected[row - 1U], labels[row - 1U]);
  }
}

// ---------------------------------------------------------------------------
// (c) The internal references in the same workbook are unaffected.
// ---------------------------------------------------------------------------

TEST_P(ExternalLinkFixture, InternalReferencesInTheSameWorkbookStillResolve) {
  // The supporting-book table is what keeps these apart from the
  // external ones. Binding an external sheet index to a local sheet
  // would show up here as a changed value, not as an error.
  Workbook wb = LoadFixture("external_link_mixed", GetParam());
  const Value excel_a1 = ExcelAnswer(wb, 1);
  const Value excel_a2 = ExcelAnswer(wb, 2);
  ExpectSameAsExcel(OurAnswer(wb, 1), excel_a1, "Local!A1");
  ExpectSameAsExcel(OurAnswer(wb, 2), excel_a2, "SUM(Local!A1:A3)");
}

// ---------------------------------------------------------------------------
// (d) Loaded `[N]` formulas read back in the formula bar's spelling.
// ---------------------------------------------------------------------------

std::string FormulaAt(const Workbook& wb, std::uint32_t row) {
  const Cell* cell = wb.sheet(0).cell_at(row - 1U, 0U);
  return cell == nullptr ? std::string() : cell->formula_text;
}

TEST_P(ExternalLinkFixture, LoadedFormulasSpellTheBookWithItsAbsolutePath) {
  Workbook wb = LoadFixture("external_link_mixed", GetParam());
  EXPECT_EQ(FormulaAt(wb, 1), "=Local!A1");
  EXPECT_EQ(FormulaAt(wb, 3), "='/Users/libraz/Documents/ext_link_probe/[ExtSource.xlsx]Data'!A1");
  // A legacy formula shows the `@` Excel 365 implies on a name.
  EXPECT_EQ(FormulaAt(wb, 4), "=@'/Users/libraz/Documents/ext_link_probe/ExtSource.xlsx'!SrcTotal");
  EXPECT_EQ(FormulaAt(wb, 5), "=@'/Users/libraz/Documents/ext_link_probe/ExtSource2.xlsx'!FarCell");
  // No stored `[N]` link index survives into the model text.
  for (std::uint32_t row = 1; row <= 5U; ++row) {
    EXPECT_EQ(FormulaAt(wb, row).find("[1]"), std::string::npos) << row;
    EXPECT_EQ(FormulaAt(wb, row).find("[2]"), std::string::npos) << row;
  }
  // Reading the spelling back binds to the loaded links, not new ones.
  ASSERT_EQ(wb.external_links().size(), 2U);
  EXPECT_EQ(wb.external_links()[0].target, "ExtSource.xlsx");
  EXPECT_EQ(wb.external_links()[0].absolute_target, "/Users/libraz/Documents/ext_link_probe/ExtSource.xlsx");
  EXPECT_EQ(wb.external_links()[1].absolute_target, "/Users/libraz/Documents/ext_link_probe/ExtSource2.xlsx");
}

TEST_P(ExternalLinkFixture, LoadedFormulasOverTwoSheetsSpellEveryShape) {
  Workbook wb = LoadFixture("external_link_cell_kinds", GetParam());
  const std::string dir = "/Users/libraz/Documents/ext_link_probe/";
  EXPECT_EQ(FormulaAt(wb, 1), "=@'" + dir + "ExtSource3.xlsx'!OnSecond");
  EXPECT_EQ(FormulaAt(wb, 2), "=SUM('" + dir + "ExtSource3.xlsx'!SecondRange)");
  EXPECT_EQ(FormulaAt(wb, 3), "='" + dir + "[ExtSource3.xlsx]Second'!B5");
  EXPECT_EQ(FormulaAt(wb, 6), "='" + dir + "[ExtSource3.xlsx]Second'!B7");
  EXPECT_EQ(wb.external_links().size(), 1U);
}

// ---------------------------------------------------------------------------
// (e) Variants of the xlsx fixture, edited part by part.
// ---------------------------------------------------------------------------

using PartEdit = std::function<std::string(std::string)>;

/// The fixture `<stem>.xlsx` with each named entry rewritten by its edit.
std::vector<std::uint8_t> EditedFixture(const std::string& stem, const std::map<std::string, PartEdit>& edits) {
  const std::vector<std::uint8_t> src = ReadFileBytes(std::string(FORMULON_FIXTURES_DIR) + "/excel/" + stem + ".xlsx");
  std::map<std::string, std::string> rewritten;
  for (const auto& [name, edit] : edits) {
    std::string bytes;
    EXPECT_TRUE(test::extract_part(test::span_of(src), name, &bytes));
    std::string edited = edit(bytes);
    EXPECT_NE(edited, bytes) << "edit did not apply to " << name;
    rewritten[name] = std::move(edited);
  }
  return test::replace_parts(test::span_of(src), rewritten);
}

PartEdit Replace(std::string from, std::string to) {
  return [from = std::move(from), to = std::move(to)](std::string text) {
    const std::size_t at = text.find(from);
    if (at != std::string::npos) {
      text.replace(at, from.size(), to);
    }
    return text;
  };
}

std::string ReplaceAllText(std::string text, std::string_view from, std::string_view to) {
  std::size_t at = 0U;
  while ((at = text.find(from, at)) != std::string::npos) {
    text.replace(at, from.size(), to);
    at += to.size();
  }
  return text;
}

PartEdit AddQuotedExternalNames() {
  return [](std::string xml) {
    xml = ReplaceAllText(std::move(xml), "<sheetName val=\"Data\"/>",
                         "<sheetName val=\"Data\"/><sheetName val=\"O'Brien! 東京\"/>");
    xml = ReplaceAllText(std::move(xml), "</definedNames>",
                         "<definedName name=\"QuotedCell\" refersTo=\"='O''Brien! 東京'!$A$1\"/>"
                         "<definedName name=\"QuotedRange\" refersTo=\"='O''Brien! 東京'!$A$1:$A$3\"/>"
                         "<definedName name=\"UnquotedCell\" refersTo=\"=Data!$A$1\"/></definedNames>");
    return ReplaceAllText(std::move(xml), "</sheetDataSet>",
                          "<sheetData sheetId=\"1\"><row r=\"1\"><cell r=\"A1\"><v>10</v></cell></row>"
                          "<row r=\"3\"><cell r=\"A3\"><v>30</v></cell></row></sheetData></sheetDataSet>");
  };
}

PartEdit PrefixExternalLinkRelationships() {
  return [](std::string xml) {
    constexpr std::string_view kRelationshipsNamespace = "http://schemas.openxmlformats.org/package/2006/relationships";
    xml = ReplaceAllText(
        std::move(xml), "<Relationships xmlns=\"" + std::string(kRelationshipsNamespace) + "\">",
        "<pkg:Relationships xmlns:pkg=\"" + std::string(kRelationshipsNamespace) + "\" xmlns:foreign=\"urn:foreign\">");
    xml = ReplaceAllText(std::move(xml), "<Relationship ", "<pkg:Relationship ");
    xml = ReplaceAllText(std::move(xml), "</Relationships>", "</pkg:Relationships>");
    const std::size_t first_relationship = xml.find("<pkg:Relationship ");
    if (first_relationship != std::string::npos) {
      xml.insert(first_relationship,
                 "<foreign:Relationship Id=\"rId1\" "
                 "Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath\" "
                 "Target=\"Wrong.xlsx\" TargetMode=\"Internal\"/>");
    }
    return xml;
  };
}

PartEdit NamespaceLessExternalLinkRelationships() {
  return [](std::string xml) {
    constexpr std::string_view kRelationshipsNamespace = "http://schemas.openxmlformats.org/package/2006/relationships";
    xml = ReplaceAllText(std::move(xml), "<Relationships xmlns=\"" + std::string(kRelationshipsNamespace) + "\">",
                         "<Relationships xmlns:foreign=\"urn:foreign\">");
    const std::size_t first_relationship = xml.find("<Relationship ");
    if (first_relationship != std::string::npos) {
      xml.insert(first_relationship,
                 "<foreign:Relationship Id=\"rId1\" "
                 "Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath\" "
                 "Target=\"Wrong.xlsx\" TargetMode=\"Internal\"/>");
    }
    return xml;
  };
}

PartEdit ForeignOnlyPrefixedExternalLinkRelationships() {
  return [](std::string) {
    return "<pkg:Relationships xmlns:pkg=\"http://schemas.openxmlformats.org/package/2006/relationships\" "
           "xmlns:foreign=\"urn:foreign\"><foreign:Relationship Id=\"rId1\" "
           "Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath\" "
           "Target=\"Wrong.xlsx\" TargetMode=\"External\"/></pkg:Relationships>";
  };
}

Workbook LoadBytes(const std::vector<std::uint8_t>& bytes) {
  auto result_or = io::read_ooxml(io::ByteSpan{bytes.data(), bytes.size()});
  EXPECT_TRUE(static_cast<bool>(result_or)) << (result_or ? "" : result_or.error().message);
  if (!result_or) {
    return Workbook::create_empty();
  }
  return std::move(result_or.value().workbook);
}

constexpr const char* kSheet1 = "xl/worksheets/sheet1.xml";
constexpr const char* kLink1 = "xl/externalLinks/externalLink1.xml";
constexpr const char* kLink2 = "xl/externalLinks/externalLink2.xml";
constexpr const char* kLink1Rels = "xl/externalLinks/_rels/externalLink1.xml.rels";
constexpr const char* kAlternateUrls = "<xxl21:alternateUrls><xxl21:absoluteUrl r:id=\"rId2\"/></xxl21:alternateUrls>";

/// Appends `cells` (a run of `<c>` elements) as a new row 6 of `Use`.
PartEdit AddRow6(const std::string& cells) {
  return Replace("</sheetData>", "<row r=\"6\">" + cells + "</row></sheetData>");
}

TEST(ExternalLinkFixtureEdited, QuotedExternalNamesDecodeDoubledApostrophesForLookup) {
  Workbook wb = LoadBytes(
      EditedFixture("external_link_mixed", {{kLink1, AddQuotedExternalNames()},
                                            {kSheet1, AddRow6("<c r=\"A6\"><f>[1]!QuotedCell</f><v>0</v></c>"
                                                              "<c r=\"B6\"><f>SUM([1]!QuotedRange)</f><v>0</v></c>"
                                                              "<c r=\"C6\"><f>[1]!UnquotedCell</f><v>0</v></c>")}}));
  ASSERT_EQ(wb.external_links().size(), 2U);
  const ExternalBook& book = wb.external_links()[0].book;
  ASSERT_EQ(book.sheet_index("O'Brien! 東京"), 1U);
  const ExternalBookName* single = book.find_name("QuotedCell");
  const ExternalBookName* range = book.find_name("QuotedRange");
  const ExternalBookName* unquoted = book.find_name("UnquotedCell");
  ASSERT_NE(single, nullptr);
  ASSERT_NE(range, nullptr);
  ASSERT_NE(unquoted, nullptr);
  EXPECT_TRUE(single->resolvable);
  EXPECT_EQ(single->sheet, 1U);
  EXPECT_EQ(single->row, 0U);
  EXPECT_EQ(single->col, 0U);
  EXPECT_TRUE(range->resolvable);
  EXPECT_TRUE(range->is_range);
  EXPECT_EQ(range->sheet, 1U);
  EXPECT_EQ(range->row_end, 2U);
  EXPECT_TRUE(unquoted->resolvable);
  EXPECT_EQ(unquoted->sheet, 0U);

  auto recalc_or = wb.recalc(eval::default_registry());
  ASSERT_TRUE(static_cast<bool>(recalc_or)) << (recalc_or ? "" : recalc_or.error().message);
  const Cell* single_cell = wb.sheet(0).cell_at(5U, 0U);
  const Cell* range_cell = wb.sheet(0).cell_at(5U, 1U);
  const Cell* unquoted_cell = wb.sheet(0).cell_at(5U, 2U);
  ASSERT_NE(single_cell, nullptr);
  ASSERT_NE(range_cell, nullptr);
  ASSERT_NE(unquoted_cell, nullptr);
  ASSERT_TRUE(single_cell->cached_value.is_number());
  ASSERT_TRUE(range_cell->cached_value.is_number());
  ASSERT_TRUE(unquoted_cell->cached_value.is_number());
  EXPECT_EQ(single_cell->cached_value.as_number(), 10.0);
  EXPECT_EQ(range_cell->cached_value.as_number(), 40.0);
  EXPECT_EQ(unquoted_cell->cached_value.as_number(), 10.0);

  auto saved = wb.save();
  ASSERT_TRUE(static_cast<bool>(saved)) << (saved ? "" : saved.error().message);
  Workbook roundtrip = LoadBytes(saved.value());
  ASSERT_FALSE(roundtrip.external_links().empty());
  const ExternalBookName* saved_single = roundtrip.external_links()[0].book.find_name("QuotedCell");
  ASSERT_NE(saved_single, nullptr);
  EXPECT_TRUE(saved_single->resolvable);
  ExpectSameAsExcel(OurAnswer(roundtrip, 6U), Value::number(10.0), "[1]!QuotedCell after save/reload");
}

TEST(ExternalLinkFixtureEdited, PrefixedPerLinkRelationshipsPreserveTargetsThroughSaveReload) {
  Workbook baseline = LoadFixture("external_link_mixed", ".xlsx");
  ASSERT_FALSE(baseline.external_links().empty());
  const ExternalLinkRecord& default_record = baseline.external_links()[0];
  ASSERT_EQ(default_record.target, "ExtSource.xlsx");
  ASSERT_TRUE(default_record.target_external);
  ASSERT_EQ(default_record.body_rel_id, "rId1");
  ASSERT_EQ(default_record.absolute_target, "/Users/libraz/Documents/ext_link_probe/ExtSource.xlsx");

  Workbook wb = LoadBytes(EditedFixture("external_link_mixed", {{kLink1Rels, PrefixExternalLinkRelationships()}}));
  ASSERT_FALSE(wb.external_links().empty());
  const ExternalLinkRecord& prefixed_record = wb.external_links()[0];
  EXPECT_EQ(prefixed_record.target, default_record.target);
  EXPECT_EQ(prefixed_record.target_external, default_record.target_external);
  EXPECT_EQ(prefixed_record.body_rel_id, default_record.body_rel_id);
  EXPECT_EQ(prefixed_record.absolute_target, default_record.absolute_target);
  ExpectSameAsExcel(OurAnswer(wb, 3U), Value::number(10.0), "[1]Data!A1");

  auto saved = wb.save();
  ASSERT_TRUE(static_cast<bool>(saved)) << (saved ? "" : saved.error().message);
  Workbook roundtrip = LoadBytes(saved.value());
  ASSERT_FALSE(roundtrip.external_links().empty());
  const ExternalLinkRecord& reloaded = roundtrip.external_links()[0];
  EXPECT_EQ(reloaded.target, default_record.target);
  EXPECT_EQ(reloaded.target_external, default_record.target_external);
  EXPECT_EQ(reloaded.body_rel_id, default_record.body_rel_id);
  EXPECT_EQ(reloaded.absolute_target, default_record.absolute_target);
  ExpectSameAsExcel(OurAnswer(roundtrip, 3U), Value::number(10.0), "[1]Data!A1 after save/reload");
}

TEST(ExternalLinkFixtureEdited, NamespaceLessRelationshipPartsRemainReadable) {
  Workbook wb =
      LoadBytes(EditedFixture("external_link_mixed", {{kLink1Rels, NamespaceLessExternalLinkRelationships()}}));
  ASSERT_FALSE(wb.external_links().empty());
  const ExternalLinkRecord& record = wb.external_links()[0];
  EXPECT_EQ(record.target, "ExtSource.xlsx");
  EXPECT_TRUE(record.target_external);
  EXPECT_EQ(record.body_rel_id, "rId1");
  EXPECT_EQ(record.absolute_target, "/Users/libraz/Documents/ext_link_probe/ExtSource.xlsx");
}

TEST(ExternalLinkFixtureEdited, ForeignRelationshipChildrenAreIgnored) {
  const std::vector<std::uint8_t> bytes =
      EditedFixture("external_link_mixed", {{kLink1Rels, ForeignOnlyPrefixedExternalLinkRelationships()}});
  io::ZipReader zip;
  ASSERT_TRUE(static_cast<bool>(zip.open(io::ByteSpan{bytes.data(), bytes.size()})));

  pugi::xml_document workbook_doc;
  ASSERT_TRUE(workbook_doc.load_string(
      "<workbook xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">"
      "<externalReferences><externalReference r:id=\"rId1\"/></externalReferences></workbook>"));
  io::ooxml::WorkbookRels workbook_rels;
  workbook_rels.external_link_paths_by_rid.emplace("rId1", "xl/externalLinks/externalLink1.xml");
  auto loaded = io::ooxml::load_external_links(zip, workbook_doc.child("workbook"), workbook_rels);
  ASSERT_TRUE(static_cast<bool>(loaded));
  ASSERT_EQ(loaded.value().records.size(), 1U);
  const ExternalLinkRecord& record = loaded.value().records[0];
  EXPECT_EQ(record.body_rel_id, "rId1");
  EXPECT_TRUE(record.target.empty());
  EXPECT_TRUE(record.absolute_target.empty());
}

TEST(ExternalLinkFixtureEdited, WithoutAnAbsoluteUrlTheBookIsSpelledBare) {
  Workbook wb = LoadBytes(EditedFixture("external_link_mixed", {{kLink1, Replace(kAlternateUrls, "")}}));
  EXPECT_EQ(FormulaAt(wb, 3), "=[ExtSource.xlsx]Data!A1");
  EXPECT_EQ(FormulaAt(wb, 4), "=@ExtSource.xlsx!SrcTotal");
  EXPECT_TRUE(wb.external_links()[0].absolute_target.empty());
  ExpectSameAsExcel(OurAnswer(wb, 3), Value::number(10.0), "[ExtSource.xlsx]Data!A1");
  ExpectSameAsExcel(OurAnswer(wb, 4), Value::number(30.0), "ExtSource.xlsx!SrcTotal");
}

TEST(ExternalLinkFixtureEdited, AnIndexWithNoLinkCreatesARecordThatSurvivesTheLoad) {
  Workbook wb = LoadBytes(
      EditedFixture("external_link_mixed", {{kSheet1, AddRow6("<c r=\"A6\"><f>[3]Data!A1</f><v>0</v></c>")}}));
  ASSERT_EQ(wb.external_links().size(), 3U);
  EXPECT_EQ(wb.external_links()[2].index, 3U);
  EXPECT_EQ(wb.external_links()[2].target, "3");
  EXPECT_EQ(FormulaAt(wb, 6), "=[3]Data!A1");
  ExpectSameAsExcel(OurAnswer(wb, 6), Value::error(ErrorCode::Ref), "[3]Data!A1");
}

// A cached value reads as a sheet cell's does; one Excel cannot read leaves the address uncached (not measured
// for external links).
TEST(ExternalLinkFixtureEdited, CachedValuesReadAsSheetCellsDo) {
  Workbook wb = LoadBytes(EditedFixture(
      "external_link_mixed",
      {{kLink2, Replace("<row r=\"7\"><cell r=\"D7\"><v>77</v></cell></row>",
                        "<row r=\"7\"><cell r=\"D7\"><v> 77 </v></cell><cell r=\"E7\" t=\"b\"><v>2</v></cell>"
                        "<cell r=\"F7\" t=\"e\"><v>#n/a</v></cell><cell r=\"G7\" t=\"e\"><v>#FOO!</v></cell>"
                        "<cell r=\"H7\"><v>+1</v></cell><cell r=\"I7\"><v>-1e400</v></cell></row>")}}));
  const ExternalBook& book = wb.external_links()[1].book;
  const auto cached = [&book](std::uint32_t col) {
    return book.cells.find(ExternalBook::cell_key(0U, 6U, col)) != book.cells.end();
  };
  ASSERT_TRUE(cached(3U));
  EXPECT_EQ(book.cached_cell(0U, 6U, 3U).as_number(), 77.0);
  EXPECT_FALSE(cached(4U));
  ASSERT_TRUE(cached(5U));
  EXPECT_EQ(book.cached_cell(0U, 6U, 5U).as_error(), ErrorCode::NA);
  EXPECT_FALSE(cached(6U));
  EXPECT_FALSE(cached(7U));
  ASSERT_TRUE(cached(8U));
  EXPECT_EQ(book.cached_cell(0U, 6U, 8U).as_error(), ErrorCode::Null);
}

TEST(ExternalLinkFixtureEdited, ARefreshErrorSheetWithoutCellsReadsRef) {
  Workbook wb = LoadBytes(EditedFixture(
      "external_link_mixed",
      {{kLink2, Replace("<sheetData sheetId=\"0\"><row r=\"7\"><cell r=\"D7\"><v>77</v></cell></row></sheetData>",
                        "<sheetData sheetId=\"0\" refreshError=\"1\"/>")},
       {kSheet1, AddRow6("<c r=\"A6\"><f>[2]Data!A1</f></c>")}}));
  EXPECT_FALSE(wb.external_links()[1].book.sheet_has_data(0));
  EXPECT_TRUE(wb.external_links()[0].book.sheet_has_data(0));
  ExpectSameAsExcel(OurAnswer(wb, 6), Value::error(ErrorCode::Ref), "[2]Data!A1");
}

// A failed-refresh sheet that still caches some cells (Mac Excel 16.115): the mark is kept on load, a single uncached
// cell reads #REF!, a cached one its value, a range skips the uncached cells, and a save writes the mark back.
TEST(ExternalLinkFixtureEdited, ARefreshErrorSheetWithCellsKeepsTheMark) {
  Workbook wb = LoadBytes(EditedFixture(
      "external_link_mixed", {{kLink2, Replace("<sheetData sheetId=\"0\"><row r=\"7\">",
                                               "<sheetData sheetId=\"0\" refreshError=\"1\"><row r=\"7\">")},
                              {kSheet1, AddRow6("<c r=\"A6\"><f>[2]Data!D8</f></c><c r=\"B6\"><f>[2]Data!D7</f></c>"
                                                "<c r=\"C6\"><f>SUM([2]Data!D7:D8)</f></c>")}}));
  const ExternalBook& book = wb.external_links()[1].book;
  EXPECT_TRUE(book.sheet_has_data(0));
  EXPECT_TRUE(book.sheet_refresh_failed(0));
  ExpectSameAsExcel(OurAnswer(wb, 6), Value::error(ErrorCode::Ref), "[2]Data!D8");
  const Cell* b6 = wb.sheet(0).cell_at(5, 1);
  ASSERT_NE(b6, nullptr);
  ASSERT_TRUE(b6->cached_value.is_number());
  EXPECT_EQ(b6->cached_value.as_number(), 77.0);
  const Cell* c6 = wb.sheet(0).cell_at(5, 2);
  ASSERT_NE(c6, nullptr);
  ASSERT_TRUE(c6->cached_value.is_number());
  EXPECT_EQ(c6->cached_value.as_number(), 77.0);

  auto saved = io::write_ooxml(wb);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message;
  Workbook reloaded = LoadBytes(saved.value());
  EXPECT_TRUE(reloaded.external_links()[1].book.sheet_refresh_failed(0));
  auto xlsb = io::xlsb::write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(xlsb)) << xlsb.error().message;
  auto from_xlsb = io::xlsb::read_xlsb(io::ByteSpan{xlsb.value().data(), xlsb.value().size()});
  ASSERT_TRUE(static_cast<bool>(from_xlsb)) << from_xlsb.error().message;
  EXPECT_TRUE(from_xlsb.value().workbook.external_links()[1].book.sheet_refresh_failed(0));
}

/// The named part of a zip package, empty when absent.
std::string ZipPart(const std::vector<std::uint8_t>& package, const char* name) {
  mz_zip_archive zip{};
  if (mz_zip_reader_init_mem(&zip, package.data(), package.size(), 0) == MZ_FALSE) {
    ADD_FAILURE() << "not a zip package";
    return {};
  }
  std::size_t size = 0;
  void* data = mz_zip_reader_extract_file_to_heap(&zip, name, &size, 0);
  std::string out = data != nullptr ? std::string(static_cast<const char*>(data), size) : std::string();
  mz_free(data);
  mz_zip_reader_end(&zip);
  return out;
}

/// The payload of every record of type `wanted` in an xlsb part, in order.
std::vector<std::string> RecordPayloads(const std::string& part, std::uint32_t wanted) {
  std::vector<std::string> out;
  std::size_t at = 0;
  const auto varint = [&](int max_bytes) {
    std::uint32_t value = 0;
    for (int i = 0; i < max_bytes && at < part.size(); ++i) {
      const auto byte = static_cast<std::uint8_t>(part[at++]);
      value |= static_cast<std::uint32_t>(byte & 0x7FU) << (7 * i);
      if ((byte & 0x80U) == 0U) {
        break;
      }
    }
    return value;
  };
  while (at < part.size()) {
    const std::uint32_t type = varint(2);
    const std::uint32_t size = varint(4);
    if (type == wanted) {
      out.push_back(part.substr(at, size));
    }
    at += size;
  }
  return out;
}

/// The payload of every `BrtBeginExternTable` (363) in an xlsb external link part, in order.
std::vector<std::string> ExternTablePayloads(const std::string& part) {
  return RecordPayloads(part, 363U);
}

// Excel's own saves of one book whose link marks only its second sheet as a failed refresh: the xlsx spells it
// `<sheetData sheetId="1" refreshError="1"/>`, the xlsb sets bit 0 of the byte after the table's sheetId.
TEST(ExternalLinkRefreshError, ExcelTwinMarksTheSameSheetInBothFormats) {
  for (const char* extension : {".xlsx", ".xlsb"}) {
    Workbook wb = LoadFixture("external_table_ref_closed", extension);
    ASSERT_EQ(wb.external_links().size(), 1U) << extension;
    const ExternalBook& book = wb.external_links()[0].book;
    EXPECT_FALSE(book.sheet_refresh_failed(0)) << extension;
    EXPECT_TRUE(book.sheet_refresh_failed(1)) << extension;
  }
}

TEST(ExternalLinkRefreshError, SavesWriteTheMarkAsExcelDoes) {
  const std::vector<std::uint8_t> excel_xlsb =
      ReadFileBytes(std::string(FORMULON_FIXTURES_DIR) + "/excel/external_table_ref_closed.xlsb");
  const std::vector<std::string> excel_tables =
      ExternTablePayloads(ZipPart(excel_xlsb, "xl/externalLinks/externalLink1.bin"));
  ASSERT_EQ(excel_tables.size(), 2U);
  EXPECT_EQ(excel_tables[1], std::string("\x01\x00\x00\x00\x01", 5));

  Workbook wb = LoadFixture("external_table_ref_closed", ".xlsx");
  auto xlsb = io::xlsb::write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(xlsb)) << xlsb.error().message;
  EXPECT_EQ(ExternTablePayloads(ZipPart(xlsb.value(), "xl/externalLinks/externalLink1.bin")), excel_tables);

  auto xlsx = io::write_ooxml(wb);
  ASSERT_TRUE(static_cast<bool>(xlsx)) << xlsx.error().message;
  EXPECT_NE(ZipPart(xlsx.value(), "xl/externalLinks/externalLink1.xml")
                .find("<sheetData sheetId=\"0\"/><sheetData sheetId=\"1\" refreshError=\"1\"/>"),
            std::string::npos);
}

// A marked sheet with no cached cells survives xlsx -> xlsb -> xlsx and still reads #REF! for every address.
TEST(ExternalLinkRefreshError, AnEmptyMarkedSheetSurvivesBothFormats) {
  Workbook wb = LoadFixture("external_table_ref_closed", ".xlsx");
  auto xlsb = io::xlsb::write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(xlsb)) << xlsb.error().message;
  auto from_xlsb = io::xlsb::read_xlsb(io::ByteSpan{xlsb.value().data(), xlsb.value().size()});
  ASSERT_TRUE(static_cast<bool>(from_xlsb)) << from_xlsb.error().message;
  auto xlsx = io::write_ooxml(from_xlsb.value().workbook);
  ASSERT_TRUE(static_cast<bool>(xlsx)) << xlsx.error().message;
  Workbook reloaded = LoadBytes(xlsx.value());
  const ExternalBook& book = reloaded.external_links()[0].book;
  EXPECT_FALSE(book.sheet_refresh_failed(0));
  EXPECT_TRUE(book.sheet_refresh_failed(1));
  EXPECT_TRUE(book.referenced_cell(1, 0, 0).is_error());
  EXPECT_EQ(book.referenced_cell(1, 0, 0).as_error(), ErrorCode::Ref);
}

TEST(ExternalLinkFixtureEdited, ASheetIdScopesAnExternalName) {
  Workbook wb = LoadBytes(
      EditedFixture("external_link_mixed",
                    {{kLink1, Replace("</definedNames>",
                                      "<definedName name=\"OnData\" refersTo=\"='Data'!$A$1\" sheetId=\"0\"/>"
                                      "</definedNames>")},
                     {kSheet1, AddRow6("<c r=\"A6\"><f>[1]Data!OnData</f></c><c r=\"B6\"><f>[1]!OnData</f></c>")}}));
  const ExternalBookName* local = wb.external_links()[0].book.find_name("OnData", 0);
  ASSERT_NE(local, nullptr);
  EXPECT_EQ(wb.external_links()[0].book.find_name("OnData"), nullptr);
  ExpectSameAsExcel(OurAnswer(wb, 6), Value::number(10.0), "[1]Data!OnData");
  const Cell* b6 = wb.sheet(0).cell_at(5, 1);
  ASSERT_NE(b6, nullptr);
  ASSERT_TRUE(b6->cached_value.is_error());
  EXPECT_EQ(b6->cached_value.as_error(), ErrorCode::Name);
}

TEST(ExternalLinkFixtureEdited, AbsentNameIsRecordedInPlaceAndReadsAsNoSuchName) {
  Workbook wb = LoadBytes(EditedFixture(
      "external_link_mixed", {{kLink1, Replace("</definedNames>",
                                               "<definedName name=\"NoSuch\"/>"
                                               "<definedName name=\"Dead\" refersTo=\"#REF!\"/>"
                                               "<definedName name=\"AfterGap\" refersTo=\"='Data'!$A$1\"/>"
                                               "</definedNames>")},
                              {kSheet1, AddRow6("<c r=\"A6\"><f>[1]!NoSuch</f></c><c r=\"B6\"><f>[1]!Dead</f></c>"
                                                "<c r=\"C6\"><f>[1]!AfterGap</f></c>")}}));
  const ExternalBook& book = wb.external_links()[0].book;
  const ExternalBookName* absent = book.find_name("NoSuch");
  const ExternalBookName* dead = book.find_name("Dead");
  const ExternalBookName* after = book.find_name("AfterGap");
  ASSERT_NE(absent, nullptr);
  ASSERT_NE(dead, nullptr);
  ASSERT_NE(after, nullptr);
  EXPECT_FALSE(absent->exists);
  EXPECT_TRUE(dead->exists);
  EXPECT_FALSE(dead->resolvable);
  EXPECT_TRUE(after->exists);
  EXPECT_TRUE(after->resolvable);
  ExpectSameAsExcel(OurAnswer(wb, 6), Value::error(ErrorCode::Name), "[1]!NoSuch");
  const Cell* b6 = wb.sheet(0).cell_at(5, 1);
  const Cell* c6 = wb.sheet(0).cell_at(5, 2);
  ASSERT_NE(b6, nullptr);
  ASSERT_NE(c6, nullptr);
  ASSERT_TRUE(b6->cached_value.is_error());
  EXPECT_EQ(b6->cached_value.as_error(), ErrorCode::Ref);
  ASSERT_TRUE(c6->cached_value.is_number());
  EXPECT_EQ(c6->cached_value.as_number(), 10.0);
}

TEST(ExternalLinkFixtureEdited, NamesFeatureFormulasAndValidationsAreSpelledToo) {
  Workbook wb = LoadBytes(EditedFixture(
      "external_link_mixed",
      {{kSheet1, Replace("<phoneticPr fontId=\"1\"/>",
                         "<phoneticPr fontId=\"1\"/><conditionalFormatting sqref=\"B1\"><cfRule type=\"expression\" "
                         "priority=\"1\"><formula>[1]Data!A1&gt;5</formula></cfRule></conditionalFormatting>"
                         "<dataValidations count=\"1\"><dataValidation type=\"whole\" operator=\"lessThan\" "
                         "sqref=\"C1\"><formula1>[2]!FarCell</formula1></dataValidation></dataValidations>")},
       {"xl/workbook.xml",
        Replace("</externalReferences>",
                "</externalReferences><definedNames><definedName name=\"Ext\">[1]Data!$A$1</definedName>"
                "<definedName name=\"Fresh\">[4]Other!$B$2</definedName></definedNames>")}}));
  const std::string dir = "/Users/libraz/Documents/ext_link_probe/";
  ASSERT_EQ(wb.sheet(0).conditional_formats().size(), 1U);
  ASSERT_EQ(wb.sheet(0).conditional_formats()[0].rules.size(), 1U);
  EXPECT_EQ(wb.sheet(0).conditional_formats()[0].rules[0].formula1.value_or(""),
            "'" + dir + "[ExtSource.xlsx]Data'!#REF!>5");
  ASSERT_EQ(wb.sheet(0).validations().size(), 1U);
  EXPECT_EQ(wb.sheet(0).validations()[0].formula1, "'" + dir + "ExtSource2.xlsx'!FarCell");
  ASSERT_EQ(wb.defined_names().size(), 2U);
  EXPECT_EQ(wb.defined_names()[0].formula, "'" + dir + "[ExtSource.xlsx]Data'!$A$1");
  EXPECT_EQ(wb.defined_names()[1].formula, "[4]Other!$B$2");
  // `[4]` had no link: the name created one. Links follow first use: the names come first, so the link `[4]` created
  // sits before the one only the validation names.
  ASSERT_EQ(wb.external_links().size(), 3U);
  EXPECT_EQ(wb.external_links()[1].target, "4");
  EXPECT_EQ(wb.external_links()[2].target, "ExtSource2.xlsx");
}

// Names each instantiation after its container extension without the dot,
// so the two cases read as `xlsx` and `xlsb`. It is a free function rather
// than a lambda spelled inside the macro argument because the macro expands
// around a parameter of its own named `info`, which a lambda parameter of
// that name shadows.
std::string ContainerSuffixName(const ::testing::TestParamInfo<const char*>& info) {
  return std::string(info.param).substr(1);
}

INSTANTIATE_TEST_SUITE_P(BothContainerFormats, ExternalLinkFixture, ::testing::Values(".xlsx", ".xlsb"),
                         ContainerSuffixName);

// ---------------------------------------------------------------------------
// (f) External links are numbered by first use at load.
// ---------------------------------------------------------------------------

std::string BaseName(const std::string& path) {
  const std::size_t slash = path.find_last_of('/');
  return slash == std::string::npos ? path : path.substr(slash + 1U);
}

/// The base names of the links' targets in index order.
std::vector<std::string> LinkTargets(const Workbook& wb) {
  std::vector<std::string> out;
  for (const ExternalLinkRecord* rec : wb.external_links_by_index(/*skip_ole_dde=*/false)) {
    out.push_back(BaseName(rec->target.empty() ? rec->absolute_target : rec->target));
  }
  return out;
}

/// The base names of the links' targets in the order the file stored them: a loaded link keeps its part path, and
/// a part's number is its stored position.
std::vector<std::string> StoredTargets(const Workbook& wb) {
  std::vector<std::pair<int, std::string>> numbered;
  for (const ExternalLinkRecord& rec : wb.external_links()) {
    const std::size_t digits = rec.part_path.find_first_of("0123456789");
    EXPECT_NE(digits, std::string::npos) << rec.part_path;
    numbered.emplace_back(digits == std::string::npos ? 0 : std::atoi(rec.part_path.c_str() + digits),
                          BaseName(rec.target.empty() ? rec.absolute_target : rec.target));
  }
  std::sort(numbered.begin(), numbered.end());
  std::vector<std::string> out;
  for (const auto& entry : numbered) {
    out.push_back(entry.second);
  }
  return out;
}

/// Every cell formula as `sheet:row:col=text`, sorted.
std::vector<std::string> CellFormulas(const Workbook& wb) {
  std::vector<std::string> out;
  for (std::size_t i = 0; i < wb.sheet_count(); ++i) {
    for (const auto& row : wb.sheet(i).rows()) {
      for (const RowCells::Entry entry : row.second) {
        if (!entry.cell.formula_text.empty()) {
          out.push_back(std::to_string(i) + ":" + std::to_string(row.first) + ":" + std::to_string(entry.col) + "=" +
                        entry.cell.formula_text);
        }
      }
    }
  }
  std::sort(out.begin(), out.end());
  return out;
}

Workbook LoadXlsbBytes(const std::vector<std::uint8_t>& bytes) {
  auto result_or = io::xlsb::read_xlsb(io::ByteSpan{bytes.data(), bytes.size()});
  EXPECT_TRUE(static_cast<bool>(result_or)) << (result_or ? "" : result_or.error().message);
  if (!result_or) {
    return Workbook::create_empty();
  }
  return std::move(result_or.value().workbook);
}

// In the external_link_renumber fixtures each link's absolute path is normalised to a neutral home directory;
// nothing else in the packages is edited. The xlsb_third_active pair and xlsb_no_tail_reopened are Excel's packages
// unedited; xlsb_no_tail_input is the engine's xlsb writer's.
struct RenumberRow {
  const char* row;
  const char* authored_extension;
  /// True when Excel's save drops a link nothing uses, so its book has fewer links than the authored one.
  bool drops_unused;
};

constexpr RenumberRow kRenumberRows[] = {
    {"in_use_order", ".xlsx", false},          {"out_of_use_order", ".xlsx", false},
    {"xlsb_in_use_order", ".xlsb", false},     {"unused_link", ".xlsx", true},
    {"sheets_in_tab_order", ".xlsx", false},   {"names_in_stored_order", ".xlsx", false},
    {"sheet_name_first", ".xlsx", false},      {"book_name_first", ".xlsx", false},
    {"external_defined_name", ".xlsx", false},
};

Workbook LoadRenumberAuthored(const RenumberRow& row) {
  return LoadFixture(std::string("external_link_renumber/") + row.row + "_authored", row.authored_extension);
}

Workbook LoadRenumberSaved(const RenumberRow& row) {
  return LoadFixture(std::string("external_link_renumber/") + row.row + "_saved", ".xlsx");
}

/// The links of `ours` in index order against Excel's `saved`: equal, or `saved` is the used prefix when Excel's
/// save drops unused links.
void ExpectLinkOrder(const RenumberRow& row, const std::vector<std::string>& ours,
                     const std::vector<std::string>& saved) {
  if (row.drops_unused) {
    ASSERT_LE(saved.size(), ours.size());
    EXPECT_TRUE(std::equal(saved.begin(), saved.end(), ours.begin()));
  } else {
    EXPECT_EQ(ours, saved);
  }
}

// Excel's save writes the order its load gave, and its own saves are renumbered again on the next load, so the
// comparison is against the order the saved file stores.
TEST(ExternalLinkRenumber, LoadNumbersLinksAsExcelDoes) {
  for (const RenumberRow& row : kRenumberRows) {
    SCOPED_TRACE(row.row);
    const Workbook authored = LoadRenumberAuthored(row);
    const Workbook saved = LoadRenumberSaved(row);
    ExpectLinkOrder(row, LinkTargets(authored), StoredTargets(saved));
  }
}

TEST(ExternalLinkRenumber, XlsxSaveMatchesExcelsSave) {
  for (const RenumberRow& row : kRenumberRows) {
    SCOPED_TRACE(row.row);
    const Workbook saved = LoadRenumberSaved(row);
    Workbook authored = LoadRenumberAuthored(row);
    auto bytes = io::write_ooxml(authored);
    ASSERT_TRUE(static_cast<bool>(bytes)) << bytes.error().message;
    const Workbook reloaded = LoadBytes(bytes.value());
    EXPECT_EQ(StoredTargets(reloaded), StoredTargets(saved));
    EXPECT_EQ(CellFormulas(reloaded), CellFormulas(saved));
  }
}

TEST(ExternalLinkRenumber, XlsbSaveMatchesExcelsSave) {
  for (const RenumberRow& row : kRenumberRows) {
    SCOPED_TRACE(row.row);
    const Workbook saved = LoadRenumberSaved(row);
    Workbook authored = LoadRenumberAuthored(row);
    auto bytes = io::xlsb::write_xlsb(authored);
    ASSERT_TRUE(static_cast<bool>(bytes)) << bytes.error().message;
    const Workbook reloaded = LoadXlsbBytes(bytes.value());
    EXPECT_EQ(StoredTargets(reloaded), StoredTargets(saved));
    EXPECT_EQ(CellFormulas(reloaded), CellFormulas(saved));
  }
}

struct ReopenRow {
  /// Fixture stem, under tests/fixtures/excel, of the book Excel opened.
  const char* input;
  /// Fixture stem of Excel's save of it, opened with no edit.
  const char* reopened;
};

constexpr ReopenRow kReopenRows[] = {
    {"extlink_gap_nameonly_excel", "external_link_renumber/name_link_reopened"},
    {"external_link_renumber/names_in_stored_order_saved", "external_link_renumber/names_in_stored_order_reopened"},
    {"external_link_renumber/sheet_name_first_saved", "external_link_renumber/sheet_name_first_reopened"},
    {"external_link_renumber/second_sheet_active_input", "external_link_renumber/second_sheet_active_reopened"},
    {"external_link_renumber/name_link_before_cells_input", "external_link_renumber/name_link_before_cells_reopened"},
    {"external_link_renumber/no_calc_chain_input", "external_link_renumber/no_calc_chain_reopened"},
    {"external_link_renumber/relative_cell_refs_input", "external_link_renumber/relative_cell_refs_reopened"},
    {"external_link_renumber/first_sheet_excel_save_input", "external_link_renumber/first_sheet_excel_save_reopened"},
    {"external_link_renumber/bare_link_targets_input", "external_link_renumber/bare_link_targets_reopened"},
    {"external_link_renumber/first_sheet_active_input", "external_link_renumber/first_sheet_active_reopened"},
    {"external_link_renumber/second_of_three_active_input", "external_link_renumber/second_of_three_active_reopened"},
    {"external_link_renumber/third_of_three_active_input", "external_link_renumber/third_of_three_active_reopened"},
    {"external_link_renumber/middle_active_rest_in_tab_order_input",
     "external_link_renumber/middle_active_rest_in_tab_order_reopened"},
    {"external_link_renumber/last_active_input", "external_link_renumber/last_active_reopened"},
    {"external_link_renumber/no_active_tab_input", "external_link_renumber/no_active_tab_reopened"},
    {"external_link_renumber/excel_session_book_input", "external_link_renumber/excel_session_book_reopened"},
};

// Names first, then cells from the active sheet (activeTab, else the first sheet; tabSelected is not read), then the
// other sheets in tab order. Several inputs are Excel's own saves, which are not fixed points of its load.
TEST(ExternalLinkRenumber, AReopenNumbersLinksAsExcelDoes) {
  for (const ReopenRow& row : kReopenRows) {
    SCOPED_TRACE(row.input);
    const Workbook input = LoadFixture(row.input, ".xlsx");
    const Workbook reopened = LoadFixture(row.reopened, ".xlsx");
    ASSERT_FALSE(input.external_links().empty());
    EXPECT_EQ(LinkTargets(input), StoredTargets(reopened));
  }
}

// An xlsb whose active tab is the third sheet, with its links stored S2, S1, S3 and the XTIs naming them in that order:
// the links are numbered by first use in the XTI list, which here is the stored order, not from the active sheet.
TEST(ExternalLinkRenumber, AnXlsbReopenNumbersLinksByFirstXtiUse) {
  const Workbook input = LoadFixture("external_link_renumber/xlsb_third_active_input", ".xlsb");
  const Workbook reopened = LoadFixture("external_link_renumber/xlsb_third_active_reopened", ".xlsx");
  ASSERT_EQ(input.active_sheet(), 2U);
  EXPECT_EQ(LinkTargets(input), StoredTargets(reopened));
}

/// The `<f>` texts of every worksheet part `xl/worksheets/sheet<n>.xml`, in sheet then document order.
std::vector<std::string> StoredSheetFormulas(const std::vector<std::uint8_t>& package) {
  std::vector<std::string> out;
  for (int n = 1;; ++n) {
    const std::string name = "xl/worksheets/sheet" + std::to_string(n) + ".xml";
    const std::string part = ZipPart(package, name.c_str());
    if (part.empty()) {
      return out;
    }
    for (std::size_t at = part.find("<f"); at != std::string::npos; at = part.find("<f", at + 1)) {
      const std::size_t open_end = part.find('>', at);
      if (part[at + 2] != '>' && part[at + 2] != ' ') {
        continue;
      }
      const std::size_t close = part.find("</f>", open_end);
      if (open_end == std::string::npos || part[open_end - 1] == '/' || close == std::string::npos) {
        continue;
      }
      out.push_back(std::to_string(n) + ":" + part.substr(open_end + 1, close - open_end - 1));
    }
  }
}

/// Saves an xlsb's load as .xlsx and expects the link order and the stored `[n]` cell formulas of Excel's save of it.
void ExpectXlsbReopenAsExcel(const char* input_stem, const char* reopened_stem) {
  const Workbook input = LoadFixture(input_stem, ".xlsb");
  auto saved = io::write_ooxml(input);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message;
  auto reloaded = io::read_ooxml(io::ByteSpan{saved.value().data(), saved.value().size()});
  ASSERT_TRUE(static_cast<bool>(reloaded)) << reloaded.error().message;
  const Workbook excel = LoadFixture(reopened_stem, ".xlsx");
  EXPECT_EQ(StoredTargets(reloaded.value().workbook), StoredTargets(excel));
  const std::vector<std::uint8_t> excel_package =
      ReadFileBytes(std::string(FORMULON_FIXTURES_DIR) + "/excel/" + reopened_stem + ".xlsx");
  const std::vector<std::string> excel_formulas = StoredSheetFormulas(excel_package);
  ASSERT_FALSE(excel_formulas.empty());
  EXPECT_EQ(StoredSheetFormulas(saved.value()), excel_formulas);
}

// One-sheet xlsb written by the engine's xlsb writer, links stored First, Second, A1 naming Second first.
TEST(ExternalLinkRenumber, AnXlsbLoadNumbersLinksByFirstXtiUse) {
  {
    const Workbook input = LoadFixture("external_link_renumber/xlsb_no_tail_input", ".xlsb");
    EXPECT_EQ(LinkTargets(input), (std::vector<std::string>{"Second.xlsx", "First.xlsx"}));
  }
  ExpectXlsbReopenAsExcel("external_link_renumber/xlsb_no_tail_input", "external_link_renumber/xlsb_no_tail_reopened");
}

// XTIs name the stored books out of order, whoever wrote the file.
TEST(ExternalLinkRenumber, AnXlsbWithPermutedXtisReopensAsExcel) {
  ExpectXlsbReopenAsExcel("external_link_renumber/xti_permuted_excel_input",
                          "external_link_renumber/xti_permuted_excel_reopened");
  ExpectXlsbReopenAsExcel("external_link_renumber/xti_permuted_engine_input",
                          "external_link_renumber/xti_permuted_engine_reopened");
}

// A supporting book no XTI names is dropped on save and the named ones keep their relative order.
TEST(ExternalLinkRenumber, AnXlsbBookNoXtiNamesIsDroppedOnSave) {
  ExpectXlsbReopenAsExcel("external_link_renumber/xti_unnamed_book_input",
                          "external_link_renumber/xti_unnamed_book_reopened");
}

/// Loads an input fixture, saves it as .xlsx, and returns the saved package; `excel` receives Excel's own save.
std::vector<std::uint8_t> SaveRuleFixture(const std::string& stem, std::vector<std::uint8_t>* excel) {
  const Workbook input = LoadFixture(stem + "_input", ".xlsx");
  auto saved = io::write_ooxml(input);
  EXPECT_TRUE(static_cast<bool>(saved)) << (saved ? "" : saved.error().message);
  *excel = ReadFileBytes(std::string(FORMULON_FIXTURES_DIR) + "/excel/" + stem + "_saved.xlsx");
  return saved ? saved.value() : std::vector<std::uint8_t>{};
}

/// The text between each `open` and the next `close` in `part`, in document order.
std::vector<std::string> TextsBetween(const std::string& part, std::string_view open, std::string_view close) {
  std::vector<std::string> out;
  for (std::size_t at = part.find(open); at != std::string::npos; at = part.find(open, at)) {
    at += open.size();
    const std::size_t end = part.find(close, at);
    if (end == std::string::npos) {
      break;
    }
    out.push_back(part.substr(at, end - at));
    at = end;
  }
  return out;
}

/// `StoredTargets` over the links the file stored as parts; a load also binds links a formula names by path alone.
std::vector<std::string> LinkPartTargets(const Workbook& wb) {
  Workbook parts = Workbook::create_empty();
  std::vector<ExternalLinkRecord> links;
  for (const ExternalLinkRecord& rec : wb.external_links()) {
    if (rec.part_path.find_first_of("0123456789") != std::string::npos) {
      links.push_back(rec);
    }
  }
  parts.set_external_links(std::move(links));
  return StoredTargets(parts);
}

/// The stored link targets of a saved package, by file name, in stored order.
std::vector<std::string> StoredTargetsOf(const std::vector<std::uint8_t>& package) {
  auto loaded = io::read_ooxml(io::ByteSpan{package.data(), package.size()});
  EXPECT_TRUE(static_cast<bool>(loaded)) << (loaded ? "" : loaded.error().message);
  return loaded ? LinkPartTargets(loaded.value().workbook) : std::vector<std::string>{};
}

// Links are numbered by first use and a rule naming a book without a link part creates its link.
TEST(ExternalLinkRuleText, ARuleNamingAnUnlinkedBookCreatesItsLinkInFirstUseOrder) {
  std::vector<std::uint8_t> excel;
  const std::vector<std::uint8_t> ours = SaveRuleFixture("external_link_renumber/rule_unlinked_book", &excel);
  const std::vector<std::string> expected = StoredTargetsOf(excel);
  ASSERT_EQ(expected.size(), 4U);
  EXPECT_EQ(StoredTargetsOf(ours), expected);
  EXPECT_EQ(StoredSheetFormulas(ours), StoredSheetFormulas(excel));
}

/// The values of `attribute` on each element opening with `<tag` in `part`.
std::vector<std::string> AttributeValues(const std::string& part, std::string_view tag, std::string_view attribute) {
  std::vector<std::string> out;
  const std::string open = "<" + std::string(tag);
  for (std::size_t at = part.find(open); at != std::string::npos; at = part.find(open, at + 1U)) {
    const std::size_t end = part.find('>', at);
    const std::string element = part.substr(at, end - at);
    const std::string key = " " + std::string(attribute) + "=\"";
    const std::size_t value = element.find(key);
    if (value != std::string::npos) {
      const std::size_t from = value + key.size();
      out.push_back(element.substr(from, element.find('"', from) - from));
    }
  }
  return out;
}

/// A rule naming an unlinked book creates a third link; its relationships and alternate URLs match Excel's save.
void ExpectCreatedLinkMatchesExcel(const std::string& stem) {
  std::vector<std::uint8_t> excel;
  const std::vector<std::uint8_t> ours = SaveRuleFixture("external_link_renumber/" + stem, &excel);
  const char* rels = "xl/externalLinks/_rels/externalLink3.xml.rels";
  const char* body = "xl/externalLinks/externalLink3.xml";
  const std::string excel_rels = ZipPart(excel, rels);
  const std::string our_rels = ZipPart(ours, rels);
  ASSERT_FALSE(AttributeValues(excel_rels, "Relationship", "Target").empty());
  EXPECT_EQ(AttributeValues(our_rels, "Relationship", "Id"), AttributeValues(excel_rels, "Relationship", "Id"));
  EXPECT_EQ(AttributeValues(our_rels, "Relationship", "Target"), AttributeValues(excel_rels, "Relationship", "Target"));
  EXPECT_EQ(TextsBetween(ZipPart(ours, body), "<xxl21:alternateUrls>", "</xxl21:alternateUrls>"),
            TextsBetween(ZipPart(excel, body), "<xxl21:alternateUrls>", "</xxl21:alternateUrls>"));
  EXPECT_EQ(TextsBetween(ZipPart(ours, "xl/worksheets/sheet1.xml"), "<xm:f>", "</xm:f>"),
            TextsBetween(ZipPart(excel, "xl/worksheets/sheet1.xml"), "<xm:f>", "</xm:f>"));
}

// A created link is spelled relative to the folder of the book that names it, as Excel spells it.
TEST(ExternalLinkRuleText, ACreatedLinkTargetIsRelativeToTheBooksFolder) {
  std::vector<std::uint8_t> excel;
  const std::vector<std::uint8_t> ours = SaveRuleFixture("external_link_renumber/rule_unlinked_book", &excel);
  const char* rels = "xl/externalLinks/_rels/externalLink3.xml.rels";
  const std::vector<std::string> excel_target = TextsBetween(ZipPart(excel, rels), "Target=\"", "\"");
  const std::vector<std::string> our_target = TextsBetween(ZipPart(ours, rels), "Target=\"", "\"");
  ASSERT_FALSE(excel_target.empty());
  ASSERT_FALSE(our_target.empty());
  EXPECT_EQ(our_target.front(), excel_target.front());
}

TEST(ExternalLinkRuleText, ACreatedLinkBelowTheFolderIsItsOnlyRelativeTarget) {
  ExpectCreatedLinkMatchesExcel("created_link_below_folder");
  ExpectCreatedLinkMatchesExcel("created_link_deep_below_folder");
}

TEST(ExternalLinkRuleText, ACreatedLinkInTheParentFolderAddsARelativeUrl) {
  ExpectCreatedLinkMatchesExcel("created_link_in_parent");
}

TEST(ExternalLinkRuleText, ACreatedLinkInASiblingFolderAddsARelativeUrl) {
  ExpectCreatedLinkMatchesExcel("created_link_in_sibling");
  ExpectCreatedLinkMatchesExcel("created_link_deep_in_sibling");
}

TEST(ExternalLinkRuleText, ACreatedLinkInAFolderSharingTheNamePrefixIsNotBelowTheFolder) {
  ExpectCreatedLinkMatchesExcel("created_link_in_prefix_sibling");
}

/// How a book whose rule folder is `folder` saves the link a rule over `path` + `[Zed.xlsx]` creates.
ExternalLinkSpelling CreatedLinkFor(const std::string& folder, const std::string& path) {
  Workbook wb = Workbook::create_empty();
  wb.set_loaded_abs_path(folder);
  wb.bind_external_books("'" + path + "[Zed.xlsx]A'!A1");
  return spell_link(wb, wb.external_links().back());
}

TEST(ExternalLinkCreatedSpelling, BelowTheFolderIsTheOnlyTarget) {
  const ExternalLinkSpelling spelling = CreatedLinkFor("/work/m", "/work/m/sub/");
  EXPECT_EQ(spelling.target, "sub/Zed.xlsx");
  EXPECT_TRUE(spelling.relative_target.empty());
}

TEST(ExternalLinkCreatedSpelling, BelowTheParentIsAnAlternate) {
  const ExternalLinkSpelling spelling = CreatedLinkFor("/work/m", "/work/z/deep/");
  EXPECT_EQ(spelling.relative_target, "../z/deep/Zed.xlsx");
  EXPECT_EQ(spelling.target, "/work/z/deep/Zed.xlsx");
}

TEST(ExternalLinkCreatedSpelling, ASiblingSharingTheNamePrefixIsBelowTheParent) {
  const ExternalLinkSpelling spelling = CreatedLinkFor("/work/m", "/work/mx/");
  EXPECT_EQ(spelling.relative_target, "../mx/Zed.xlsx");
  EXPECT_EQ(spelling.target, "/work/mx/Zed.xlsx");
}

TEST(ExternalLinkCreatedSpelling, TwoLevelsUpKeepsTheAbsoluteTarget) {
  const ExternalLinkSpelling spelling = CreatedLinkFor("/work/m/n", "/work/z/");
  EXPECT_EQ(spelling.target, "/work/z/Zed.xlsx");
  EXPECT_TRUE(spelling.relative_target.empty());
}

TEST(ExternalLinkCreatedSpelling, WithoutARuleFolderKeepsTheAbsoluteTarget) {
  const ExternalLinkSpelling spelling = CreatedLinkFor("", "/work/m/");
  EXPECT_EQ(spelling.target, "/work/m/Zed.xlsx");
  EXPECT_TRUE(spelling.relative_target.empty());
}

TEST(ExternalLinkCreatedSpelling, ALinkEnteredBeforeTheBookIsLocatedFollowsTheLocation) {
  Workbook wb = Workbook::create_empty();
  wb.bind_external_books("'/work/m/sub/[Zed.xlsx]A'!A1");
  EXPECT_EQ(spell_link(wb, wb.external_links().back()).target, "/work/m/sub/Zed.xlsx");
  ASSERT_TRUE(static_cast<bool>(wb.set_location(WorkbookLocation{std::string("/work/m"), "Main.xlsx"})));
  const ExternalLinkSpelling spelling = spell_link(wb, wb.external_links().back());
  EXPECT_EQ(spelling.target, "sub/Zed.xlsx");
  EXPECT_TRUE(spelling.relative_target.empty());
}

TEST(ExternalLinkCreatedSpelling, ARetargetedLinkKeepsItsPathAsTargetAndAbsoluteUrl) {
  Workbook wb = Workbook::create_empty();
  wb.set_loaded_abs_path("/work/m");
  wb.bind_external_books("'[Zed.xlsx]A'!A1");
  wb.bind_external_books("'/work/m/sub/[Zed.xlsx]A'!A1");
  ASSERT_EQ(wb.external_links().size(), 1U);
  const ExternalLinkSpelling spelling = spell_link(wb, wb.external_links().back());
  EXPECT_EQ(spelling.target, "/work/m/sub/Zed.xlsx");
  EXPECT_EQ(spelling.absolute_target, "/work/m/sub/Zed.xlsx");
  EXPECT_EQ(spelling.absolute_rel_id, "rId2");
  EXPECT_TRUE(spelling.relative_target.empty());
}

TEST(ExternalLinkCreatedSpelling, ALinkEnteredBeforeTheFolderIsLoadedFollowsTheFolder) {
  Workbook wb = Workbook::create_empty();
  wb.bind_external_books("'/work/z/deep/[Zed.xlsx]A'!A1");
  wb.set_loaded_abs_path("/work/m");
  const ExternalLinkSpelling spelling = spell_link(wb, wb.external_links().back());
  EXPECT_EQ(spelling.target, "/work/z/deep/Zed.xlsx");
  EXPECT_EQ(spelling.relative_target, "../z/deep/Zed.xlsx");
  EXPECT_EQ(spelling.relative_rel_id, "rId2");
}

// A rule over a link whose book path is dead is stored as an x14 rule on the `#REF!` spelling of the book, in the
// folder the link's target resolves to.
TEST(ExternalLinkRuleText, ADeadPathRuleIsStoredAsAnX14RuleOnTheBookName) {
  std::vector<std::uint8_t> excel;
  const std::vector<std::uint8_t> ours = SaveRuleFixture("external_link_renumber/rule_dead_path", &excel);
  const std::vector<std::string> ours_f = TextsBetween(ZipPart(ours, "xl/worksheets/sheet1.xml"), "<xm:f>", "</xm:f>");
  const std::vector<std::string> excel_f =
      TextsBetween(ZipPart(excel, "xl/worksheets/sheet1.xml"), "<xm:f>", "</xm:f>");
  ASSERT_EQ(ours_f.size(), 1U);
  ASSERT_EQ(excel_f.size(), 1U);
  const std::string tail = "[S2.xlsx]A'!#REF!&gt;0";
  for (const std::string* text : {&ours_f.front(), &excel_f.front()}) {
    ASSERT_GE(text->size(), tail.size());
    EXPECT_EQ(text->substr(text->size() - tail.size()), tail);
  }
  EXPECT_EQ(ours_f.front(), excel_f.front());
}

// A rule naming an external defined name keeps the links in first-use order and is stored as Excel stores it.
TEST(ExternalLinkRuleText, ARuleNamingAnExternalNameKeepsLinksInFirstUseOrder) {
  std::vector<std::uint8_t> excel;
  const std::vector<std::uint8_t> ours = SaveRuleFixture("external_link_renumber/rule_external_name", &excel);
  const std::vector<std::string> expected = StoredTargetsOf(excel);
  ASSERT_EQ(expected.size(), 2U);
  EXPECT_EQ(StoredTargetsOf(ours), expected);
  const std::vector<std::string> ours_rule =
      TextsBetween(ZipPart(ours, "xl/worksheets/sheet1.xml"), "<formula>", "</formula>");
  const std::vector<std::string> excel_rule =
      TextsBetween(ZipPart(excel, "xl/worksheets/sheet1.xml"), "<formula>", "</formula>");
  ASSERT_FALSE(excel_rule.empty());
  EXPECT_EQ(ours_rule, excel_rule);
}

constexpr char kRuleSheetPart[] = "xl/worksheets/sheet1.xml";
constexpr char kRuleSheetBinPart[] = "xl/worksheets/sheet1.bin";
constexpr char kM21Folder[] = "/Users/libraz/Library/Containers/com.microsoft.Excel/Data/m21/";

// A rule over a book-scope external name stays in the legacy block, spelled by the book's path.
TEST(ExternalLinkRuleText, ARuleOverAnExternalNameIsStoredInTheLegacyBlockByBookPath) {
  std::vector<std::uint8_t> excel;
  const std::vector<std::uint8_t> ours = SaveRuleFixture("external_link_renumber/rule_external_name_sum", &excel);
  const std::vector<std::string> excel_rule = TextsBetween(ZipPart(excel, kRuleSheetPart), "<formula>", "</formula>");
  ASSERT_EQ(excel_rule.size(), 1U);
  EXPECT_EQ(TextsBetween(ZipPart(ours, kRuleSheetPart), "<formula>", "</formula>"), excel_rule);
  EXPECT_EQ(ZipPart(ours, kRuleSheetPart).find("<xm:f>"), std::string::npos);
}

// The same rule saved as .xlsb is a legacy rule record whose formula names the external name.
TEST(ExternalLinkRuleText, AnExternalNameRuleIsStoredAsALegacyXlsbRecord) {
  const Workbook input = LoadFixture("external_link_renumber/rule_external_name_sum_input", ".xlsx");
  auto saved = io::xlsb::write_xlsb(input);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message;
  const std::vector<std::uint8_t> excel = ReadFileBytes(
      std::string(FORMULON_FIXTURES_DIR) + "/excel/external_link_renumber/rule_external_name_sum_saved.xlsb");
  const std::vector<std::string> excel_rules = RecordPayloads(ZipPart(excel, kRuleSheetBinPart), 463U);
  ASSERT_EQ(excel_rules.size(), 1U);
  EXPECT_EQ(RecordPayloads(ZipPart(saved.value(), kRuleSheetBinPart), 463U), excel_rules);
}

// A validation over a book-scope external name spells the book by its path.
TEST(ExternalLinkRuleText, AValidationOverAnExternalNameIsSpelledByBookPath) {
  std::vector<std::uint8_t> excel;
  const std::vector<std::uint8_t> ours = SaveRuleFixture("external_link_renumber/dv_external_name", &excel);
  const std::vector<std::string> excel_formula =
      TextsBetween(ZipPart(excel, kRuleSheetPart), "<formula1>", "</formula1>");
  ASSERT_EQ(excel_formula.size(), 1U);
  EXPECT_EQ(TextsBetween(ZipPart(ours, kRuleSheetPart), "<formula1>", "</formula1>"), excel_formula);
}

TEST(ExternalLinkRuleText, AValidationOverAnExternalNameIsStoredAsAnXlsbRecord) {
  const Workbook input = LoadFixture("external_link_renumber/dv_external_name_input", ".xlsx");
  auto saved = io::xlsb::write_xlsb(input);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message;
  const std::vector<std::uint8_t> excel =
      ReadFileBytes(std::string(FORMULON_FIXTURES_DIR) + "/excel/external_link_renumber/dv_external_name_saved.xlsb");
  const std::vector<std::string> excel_dvs = RecordPayloads(ZipPart(excel, kRuleSheetBinPart), 64U);
  ASSERT_EQ(excel_dvs.size(), 1U);
  EXPECT_EQ(RecordPayloads(ZipPart(saved.value(), kRuleSheetBinPart), 64U), excel_dvs);
}

// The folder a file records for itself is kept apart from the location and is not written back.
TEST(ExternalLinkLoadedFolder, AnAbsPathIsKeptWithoutSettingTheLocation) {
  for (const char* fixture : {"external_link_renumber/rule_external_name_sum_input.xlsx",
                              "external_link_renumber/rule_external_name_sum_saved.xlsb"}) {
    const std::string name(fixture);
    const std::size_t dot = name.find_last_of('.');
    const Workbook wb = LoadFixture(name.substr(0, dot), name.substr(dot));
    EXPECT_EQ(wb.loaded_abs_path(), kM21Folder) << fixture;
    EXPECT_FALSE(wb.location().has_value()) << fixture;
  }
}

/// A book saved at `/a/b` and loaded from `loaded` (empty for none), with `located` as its location when set.
Workbook BookInFolders(bool located, const std::string& loaded) {
  Workbook wb = Workbook::create_empty();
  if (located) {
    auto set = wb.set_location(WorkbookLocation{std::string("/a/b"), "Book.xlsx"});
    EXPECT_TRUE(static_cast<bool>(set));
  }
  wb.set_loaded_abs_path(loaded);
  return wb;
}

ExternalLinkRecord LinkTargeting(std::string target) {
  ExternalLinkRecord rec;
  rec.index = 1U;
  rec.target = std::move(target);
  return rec;
}

TEST(ExternalLinkLoadedFolder, TheBookPathResolvesAgainstTheFolderTheBookIsIn) {
  const ExternalLinkRecord rel = LinkTargeting("S1.xlsx");
  EXPECT_EQ(linked_book_path(BookInFolders(true, ""), rel), "/a/b/S1.xlsx");
  EXPECT_EQ(linked_book_path(BookInFolders(true, "/a/b/"), rel), "/a/b/S1.xlsx");
  EXPECT_EQ(linked_book_path(BookInFolders(false, "/a/b/"), rel), "/a/b/S1.xlsx");
}

TEST(ExternalLinkLoadedFolder, AMovedBookOrOneWithNoFolderKeepsTheLinkSpelling) {
  const ExternalLinkRecord rel = LinkTargeting("S1.xlsx");
  EXPECT_TRUE(linked_book_path(BookInFolders(true, "/elsewhere/"), rel).empty());
  EXPECT_TRUE(linked_book_path(BookInFolders(false, ""), rel).empty());
}

TEST(ExternalLinkLoadedFolder, ATargetIsJoinedOrUsedAsStored) {
  const Workbook wb = BookInFolders(true, "");
  EXPECT_EQ(linked_book_path(wb, LinkTargeting("x/S1.xlsx")), "/a/b/x/S1.xlsx");
  EXPECT_TRUE(linked_book_path(wb, LinkTargeting("../x/S1.xlsx")).empty());
  EXPECT_EQ(linked_book_path(wb, LinkTargeting("/other/dir/S1.xlsx")), "/other/dir/S1.xlsx");
  EXPECT_TRUE(linked_book_path(wb, LinkTargeting("")).empty());
}

/// The `Target` of every relationship in a link part's rels file, sorted.
std::vector<std::string> LinkRelTargets(const std::vector<std::uint8_t>& package, int link) {
  const std::string name = "xl/externalLinks/_rels/externalLink" + std::to_string(link) + ".xml.rels";
  std::vector<std::string> out = TextsBetween(ZipPart(package, name.c_str()), "Target=\"", "\"");
  std::sort(out.begin(), out.end());
  return out;
}

// An Excel-made xlsb saved as xlsx keeps each link's absolute location, so the formulas spell the books by path.
TEST(ExternalLinkXlsbToXlsx, LinksKeepTheirAbsoluteLocation) {
  const Workbook input = LoadFixture("external_link_renumber/xti_permuted_excel_input", ".xlsb");
  auto saved = io::write_ooxml(input);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message;
  auto reloaded = io::read_ooxml(io::ByteSpan{saved.value().data(), saved.value().size()});
  ASSERT_TRUE(static_cast<bool>(reloaded)) << reloaded.error().message;
  const Workbook excel = LoadFixture("external_link_renumber/xti_permuted_excel_reopened", ".xlsx");
  EXPECT_EQ(CellFormulas(reloaded.value().workbook), CellFormulas(excel));
  const std::vector<std::uint8_t> excel_package = ReadFileBytes(
      std::string(FORMULON_FIXTURES_DIR) + "/excel/external_link_renumber/xti_permuted_excel_reopened.xlsx");
  // Link 3 carries no relative URL.
  EXPECT_EQ(LinkRelTargets(saved.value(), 3), LinkRelTargets(excel_package, 3));
  ASSERT_EQ(LinkRelTargets(excel_package, 1).size(), 3U);
  EXPECT_EQ(LinkRelTargets(saved.value(), 1), LinkRelTargets(excel_package, 1));
  EXPECT_EQ(LinkRelTargets(saved.value(), 2), LinkRelTargets(excel_package, 2));
}

/// Every link's relative target, in link order.
std::vector<std::string> RelativeTargets(const Workbook& wb) {
  std::vector<std::string> out;
  for (const ExternalLinkRecord& rec : wb.external_links()) {
    out.push_back(rec.relative_target);
  }
  return out;
}

/// Expects `targets` to hold at least one link and a relative target on each.
void ExpectEveryLinkRelative(const std::vector<std::string>& targets) {
  ASSERT_FALSE(targets.empty());
  for (const std::string& target : targets) {
    EXPECT_FALSE(target.empty());
  }
}

// An xlsx external link keeps its relative URL through a save and reload.
TEST(ExternalLinkRelativeUrl, XlsxRoundTripKeepsTheRelativeUrl) {
  for (const char* stem :
       {"external_link_renumber/excel_session_book_input", "external_link_renumber/first_sheet_active_input"}) {
    SCOPED_TRACE(stem);
    const Workbook input = LoadFixture(stem, ".xlsx");
    const std::vector<std::string> loaded = RelativeTargets(input);
    ExpectEveryLinkRelative(loaded);
    auto saved = io::write_ooxml(input);
    ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message;
    EXPECT_EQ(RelativeTargets(LoadBytes(saved.value())), loaded);
    EXPECT_NE(ZipPart(saved.value(), kLink1).find("<xxl21:relativeUrl r:id=\"rId3\"/>"), std::string::npos);
    const std::vector<std::string> ids = TextsBetween(ZipPart(saved.value(), kLink1Rels), "Id=\"", "\"");
    EXPECT_EQ(std::set<std::string>(ids.begin(), ids.end()), (std::set<std::string>{"rId1", "rId2", "rId3"}));
  }
}

// A link without a relative URL writes none.
TEST(ExternalLinkRelativeUrl, ALinkWithoutOneWritesNone) {
  const Workbook input = LoadFixture("cf_dv_external_link/x14_cf_real_path_link", ".xlsx");
  auto saved = io::write_ooxml(input);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message;
  EXPECT_EQ(ZipPart(saved.value(), kLink1).find("relativeUrl"), std::string::npos);
}

// The relative URL survives a conversion from xlsx to xlsb.
TEST(ExternalLinkRelativeUrl, XlsxToXlsbKeepsTheRelativeUrl) {
  const Workbook input = LoadFixture("external_link_renumber/excel_session_book_input", ".xlsx");
  const std::vector<std::string> loaded = RelativeTargets(input);
  ExpectEveryLinkRelative(loaded);
  auto saved = io::xlsb::write_xlsb(input);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message;
  EXPECT_EQ(RelativeTargets(LoadXlsbBytes(saved.value())), loaded);
}

// An xlsb read holds the relative URLs Excel's xlsx twin holds, and an xlsb round trip keeps them.
TEST(ExternalLinkRelativeUrl, XlsbReadMatchesTheXlsxTwinAndRoundTrips) {
  const Workbook xlsb = LoadFixture("external_link_renumber/name_link_reopened", ".xlsb");
  const std::vector<std::string> loaded = RelativeTargets(xlsb);
  ExpectEveryLinkRelative(loaded);
  EXPECT_EQ(loaded, RelativeTargets(LoadFixture("external_link_renumber/name_link_reopened", ".xlsx")));

  const Workbook third = LoadFixture("external_link_renumber/xlsb_third_active_input", ".xlsb");
  const std::vector<std::string> third_loaded = RelativeTargets(third);
  // The third link's alternate-URL record carries no relative id.
  ASSERT_EQ(third_loaded.size(), 3U);
  EXPECT_FALSE(third_loaded[0].empty());
  EXPECT_FALSE(third_loaded[1].empty());
  EXPECT_TRUE(third_loaded[2].empty());
  auto saved = io::xlsb::write_xlsb(third);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message;
  EXPECT_EQ(RelativeTargets(LoadXlsbBytes(saved.value())), third_loaded);
}

/// The calculated-column and totals-row formula texts of every table part in the package `bytes`, sorted.
std::vector<std::string> TablePartFormulas(const std::vector<std::uint8_t>& bytes) {
  std::vector<std::string> out;
  io::ZipReader zip;
  if (!zip.open(io::ByteSpan{bytes.data(), bytes.size()})) {
    ADD_FAILURE() << "unreadable package";
    return out;
  }
  for (const std::string& name : zip.list_entries()) {
    if (name.rfind("xl/tables/table", 0) != 0 || name.find("/_rels/") != std::string::npos) {
      continue;
    }
    auto part = zip.read_entry(name);
    pugi::xml_document doc;
    if (!part || !doc.load_buffer(part.value().data(), part.value().size())) {
      ADD_FAILURE() << "unreadable table part " << name;
      continue;
    }
    for (const pugi::xpath_node& f :
         doc.select_nodes("//*[local-name()='calculatedColumnFormula' or local-name()='totalsRowFormula']")) {
      out.emplace_back(f.node().text().get());
    }
  }
  std::sort(out.begin(), out.end());
  return out;
}

/// Expects the link order of a save of `link_holder_order/<book>.xlsx` to equal Excel's save of it, and its table
/// formulas to spell the same link numbers.
void ExpectHolderOrderAsExcel(const char* book) {
  const std::string stem = std::string("link_holder_order/") + book;
  const Workbook input = LoadFixture(stem, ".xlsx");
  auto saved = io::write_ooxml(input);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message;
  EXPECT_EQ(LinkPartTargets(LoadBytes(saved.value())), LinkPartTargets(LoadFixture(stem + "_saved", ".xlsx")));
  const std::vector<std::string> excel_tables =
      TablePartFormulas(ReadFileBytes(std::string(FORMULON_FIXTURES_DIR) + "/excel/" + stem + "_saved.xlsx"));
  if (std::string_view(book).rfind("table_", 0) == 0) {
    EXPECT_FALSE(excel_tables.empty());
  }
  EXPECT_EQ(TablePartFormulas(saved.value()), excel_tables);
}

// Books with links S1, S2, S3 stored, Sheet1!A1 naming S1 and two other holders naming S2 and S3: a chart, a 2007 or
// x14-only conditional format, a chartsheet's chart or a table formula, on one sheet or on two. Excel numbers the
// links by one walk: each sheet in walk order with its cells, then its rule holders in element order, then its charts
// in drawing anchor order, a chartsheet at its tab, and every table's formulas after the whole sheet walk. A load
// follows that walk, so a save matches Excel's link order and its spelling of table formulas.
TEST(ExternalLinkRenumber, ChartAndTableLinksFollowTheWalk) {
  for (const char* book : {"chart_cf", "chart_cf_swapped", "chart_x14", "chart_x14_swapped", "chart_sheet2_cf_sheet3",
                           "chart_sheet2_cf_sheet3_swapped", "chartsheet_cf", "chartsheet_cf_swapped", "table_x14",
                           "table_x14_swapped", "table_chart", "table_chart_swapped", "table_sheet1_cf_sheet2",
                           "table_sheet1_cf_sheet2_swapped", "table_sheet2_cf_sheet3", "table_sheet2_cf_sheet3_swapped",
                           "table_sheet1_chart_sheet2", "table_sheet1_chart_sheet2_swapped"}) {
    SCOPED_TRACE(book);
    ExpectHolderOrderAsExcel(book);
  }
}

/// The `<c:f>` texts of every chart part of `wb`, sorted: Excel renumbers the chart parts themselves.
std::vector<std::string> ChartFormulas(const Workbook& wb) {
  std::vector<std::string> out;
  for (const PassthroughPart& part : wb.passthrough_parts()) {
    if (part.path.rfind("xl/charts/chart", 0) != 0 || part.path.find("/_rels/") != std::string::npos) {
      continue;
    }
    const std::string xml(part.bytes.begin(), part.bytes.end());
    for (std::size_t at = xml.find("<c:f>"); at != std::string::npos; at = xml.find("<c:f>", at)) {
      at += 5U;
      out.push_back(xml.substr(at, xml.find("</c:f>", at) - at));
    }
  }
  std::sort(out.begin(), out.end());
  return out;
}

// A renumbered link is re-spelled in the chart's series formulas as Excel saves it.
TEST(ExternalLinkRenumber, ARenumberedLinkIsRespelledInTheSavedChart) {
  for (const char* book : {"chart_cf", "chart_x14", "chart_sheet2_cf_sheet3_swapped", "chartsheet_cf_swapped"}) {
    SCOPED_TRACE(book);
    const std::string stem = std::string("link_holder_order/") + book;
    const Workbook input = LoadFixture(stem, ".xlsx");
    auto saved = io::write_ooxml(input);
    ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message;
    const std::vector<std::string> formulas = ChartFormulas(LoadBytes(saved.value()));
    EXPECT_FALSE(formulas.empty());
    EXPECT_EQ(formulas, ChartFormulas(LoadFixture(stem + "_saved", ".xlsx")));
  }
}

/// `formulas` with each quoted book path cut to its file name: the fixtures' link directories differ.
std::vector<std::string> WithoutBookDirectories(std::vector<std::string> formulas) {
  for (std::string& text : formulas) {
    for (std::size_t open = text.find('\''); open != std::string::npos; open = text.find('\'', open + 1U)) {
      const std::size_t close = text.find('\'', open + 1U);
      if (close == std::string::npos) {
        break;
      }
      const std::size_t slash = text.rfind('/', close);
      if (slash != std::string::npos && slash > open) {
        text.erase(open + 1U, slash - open);
      }
      open = text.find('\'', open + 1U);
      if (open == std::string::npos) {
        break;
      }
    }
  }
  return formulas;
}

TEST(ExternalLinkRenumber, ASaveOfAReopenStoresExcelsOrder) {
  for (const ReopenRow& row : kReopenRows) {
    SCOPED_TRACE(row.input);
    Workbook input = LoadFixture(row.input, ".xlsx");
    const Workbook reopened = LoadFixture(row.reopened, ".xlsx");
    auto bytes = io::write_ooxml(input);
    ASSERT_TRUE(static_cast<bool>(bytes)) << bytes.error().message;
    const Workbook reloaded = LoadBytes(bytes.value());
    EXPECT_EQ(StoredTargets(reloaded), StoredTargets(reopened));
    EXPECT_EQ(WithoutBookDirectories(CellFormulas(reloaded)), WithoutBookDirectories(CellFormulas(reopened)));
  }
}

TEST(ExternalLinkRenumber, LinksAlreadyInFirstUseOrderAreUntouched) {
  Workbook wb = LoadFixture("external_link_renumber/in_use_order_authored", ".xlsx");
  ASSERT_EQ(wb.external_links().size(), 2U);
  for (std::uint32_t i = 0; i < 2U; ++i) {
    const ExternalLinkRecord& rec = wb.external_links()[i];
    EXPECT_EQ(rec.index, i + 1U);
    EXPECT_EQ(rec.part_path, "xl/externalLinks/externalLink" + std::to_string(i + 1U) + ".xml");
  }
  EXPECT_EQ(LinkTargets(wb), (std::vector<std::string>{"S1.xlsx", "S2.xlsx"}));
}

TEST(ExternalLinkRenumber, LoadedPartsKeepTheirPathsUntilTheNextSave) {
  Workbook wb = LoadFixture("external_link_renumber/out_of_use_order_authored", ".xlsx");
  ASSERT_EQ(LinkTargets(wb), (std::vector<std::string>{"S3.xlsx", "S1.xlsx", "S2.xlsx"}));
  // The first link is the part the file stored as the third.
  EXPECT_EQ(wb.external_links()[0].index, 1U);
  EXPECT_EQ(wb.external_links()[0].part_path, "xl/externalLinks/externalLink3.xml");
}

TEST(ExternalLinkRenumber, SaveWritesEachLinkAtTheDensePathOfItsNumber) {
  Workbook wb = LoadFixture("external_link_renumber/out_of_use_order_authored", ".xlsx");
  auto bytes = io::write_ooxml(wb);
  ASSERT_TRUE(static_cast<bool>(bytes)) << bytes.error().message;
  const char* rels[] = {"xl/externalLinks/_rels/externalLink1.xml.rels",
                        "xl/externalLinks/_rels/externalLink2.xml.rels",
                        "xl/externalLinks/_rels/externalLink3.xml.rels"};
  const char* targets[] = {"S3.xlsx", "S1.xlsx", "S2.xlsx"};
  for (std::size_t i = 0; i < 3U; ++i) {
    EXPECT_NE(ZipPart(bytes.value(), rels[i]).find(targets[i]), std::string::npos) << rels[i];
  }
  const Workbook reloaded = LoadBytes(bytes.value());
  ASSERT_EQ(reloaded.external_links().size(), 3U);
  for (const ExternalLinkRecord& rec : reloaded.external_links()) {
    EXPECT_EQ(rec.part_path, "xl/externalLinks/externalLink" + std::to_string(rec.index) + ".xml") << rec.index;
  }
}

TEST(ExternalLinkRenumber, ALinkNamedByAConditionalFormatFollowsFirstUse) {
  // A rule formula is held by book name like a cell formula, so its link is numbered by first use. The order between a
  // cell and a rule on the same sheet is unmeasured: this is current behaviour.
  Workbook wb = LoadBytes(EditedFixture(
      "external_link_renumber/out_of_use_order_authored",
      {{kSheet1, Replace("<phoneticPr fontId=\"1\"/>",
                         "<phoneticPr fontId=\"1\"/><conditionalFormatting sqref=\"B1\"><cfRule type=\"expression\" "
                         "priority=\"1\"><formula>[1]A!A1&gt;5</formula></cfRule></conditionalFormatting>")}}));
  EXPECT_EQ(LinkTargets(wb), (std::vector<std::string>{"S3.xlsx", "S1.xlsx", "S2.xlsx"}));
}

TEST(ExternalLinkRenumber, ALinkWithNoTargetStaysPinned) {
  // Link 1 has no target and no formula; links 2 and 3 are numbered by first use above it.
  Workbook wb = LoadBytes(EditedFixture(
      "external_link_renumber/out_of_use_order_authored",
      {{kLink1Rels,
        [](std::string) {
          return "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"/>";
        }},
       {kSheet1, Replace("<f>[1]A!A1</f>", "")}}));
  ASSERT_EQ(wb.external_links().size(), 3U);
  // A link with no target carries its number as its target.
  EXPECT_EQ(wb.external_links_by_index(false)[0]->target, "1");
  EXPECT_EQ(LinkTargets(wb), (std::vector<std::string>{"1", "S3.xlsx", "S2.xlsx"}));
}

// Excel's saves of books whose links name a source it could not locate (a sheet qualifier naming no sheet of the
// workbook): the link's target relationship is the `xlPathMissing` kind with the bare qualifier as its target.
//   one_link     Sheet1!A1 `[1]Nope!A1`
//   two_links    Sheet1!A1 `[1]Nope!A1`, A2 `[2]Other!B3`
//   book_name    Sheet1!A1 `[1]!LocalName`; the link lists the name with no target
constexpr const char* kPathMissingStems[] = {"one_link", "two_links", "book_name"};
constexpr std::string_view kPathMissingType =
    "http://schemas.microsoft.com/office/2006/relationships/xlExternalLinkPath/xlPathMissing";

std::string PathMissingStem(const char* stem) {
  return std::string("external_link_path_missing/") + stem;
}

std::vector<std::uint8_t> PathMissingBytes(const char* stem, const char* extension) {
  return ReadFileBytes(std::string(FORMULON_FIXTURES_DIR) + "/excel/" + PathMissingStem(stem) + extension);
}

/// Every relationship of a rels part as `Type|Target|TargetMode`, sorted.
std::vector<std::string> Relationships(const std::string& rels) {
  pugi::xml_document doc;
  EXPECT_TRUE(doc.load_string(rels.c_str())) << rels;
  std::vector<std::string> out;
  for (const pugi::xml_node rel : doc.document_element().children("Relationship")) {
    out.push_back(std::string(rel.attribute("Type").value()) + "|" + rel.attribute("Target").value() + "|" +
                  rel.attribute("TargetMode").value());
  }
  std::sort(out.begin(), out.end());
  return out;
}

std::string LinkRelsPart(std::size_t number, const char* extension) {
  return "xl/externalLinks/_rels/externalLink" + std::to_string(number) +
         (std::string_view(extension) == ".xlsb" ? ".bin" : ".xml") + ".rels";
}

TEST(ExternalLinkPathMissing, LoadKeepsTheBareTarget) {
  for (const char* extension : {".xlsx", ".xlsb"}) {
    for (const char* stem : kPathMissingStems) {
      SCOPED_TRACE(std::string(stem) + extension);
      const Workbook wb = LoadFixture(PathMissingStem(stem), extension);
      const std::vector<std::string> expected = std::string_view(stem) == "two_links"
                                                    ? std::vector<std::string>{"Nope", "Other"}
                                                    : std::vector<std::string>{"Nope"};
      EXPECT_EQ(LinkTargets(wb), expected);
      for (const ExternalLinkRecord& rec : wb.external_links()) {
        EXPECT_TRUE(rec.target_path_missing);
        EXPECT_TRUE(rec.target_external);
        EXPECT_TRUE(rec.absolute_target.empty());
        ASSERT_EQ(rec.book.sheet_names.size(), 1U);
        EXPECT_EQ(rec.book.sheet_names[0], rec.target);
        EXPECT_TRUE(rec.book.sheet_refresh_failed(0));
      }
      if (std::string_view(stem) == "book_name") {
        EXPECT_NE(wb.external_links()[0].book.find_name("LocalName"), nullptr);
      }
    }
  }
}

TEST(ExternalLinkPathMissing, SavesWriteTheRelationshipAsExcelDoes) {
  for (const char* source : {".xlsx", ".xlsb"}) {
    for (const char* stem : kPathMissingStems) {
      Workbook wb = LoadFixture(PathMissingStem(stem), source);
      for (const char* extension : {".xlsx", ".xlsb"}) {
        SCOPED_TRACE(std::string(stem) + source + " -> " + extension);
        auto saved = std::string_view(extension) == ".xlsb" ? io::xlsb::write_xlsb(wb) : io::write_ooxml(wb);
        ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message;
        const std::vector<std::uint8_t> excel = PathMissingBytes(stem, extension);
        for (std::size_t number = 1; number <= wb.external_links().size(); ++number) {
          const std::vector<std::string> ours =
              Relationships(ZipPart(saved.value(), LinkRelsPart(number, extension).c_str()));
          EXPECT_EQ(ours, Relationships(ZipPart(excel, LinkRelsPart(number, extension).c_str())));
          ASSERT_EQ(ours.size(), 1U);
          EXPECT_EQ(ours[0].rfind(kPathMissingType, 0), 0U) << ours[0];
        }
        const Workbook reloaded =
            std::string_view(extension) == ".xlsb" ? LoadXlsbBytes(saved.value()) : LoadBytes(saved.value());
        EXPECT_EQ(LinkTargets(reloaded), LinkTargets(wb));
        EXPECT_EQ(CellFormulas(reloaded), CellFormulas(wb));
        for (const ExternalLinkRecord& rec : reloaded.external_links()) {
          EXPECT_TRUE(rec.target_path_missing);
        }
      }
    }
  }
}

TEST(ExternalLinkPathMissing, BothExcelSavesLoadTheSameFormulas) {
  for (const char* stem : kPathMissingStems) {
    SCOPED_TRACE(stem);
    EXPECT_EQ(CellFormulas(LoadFixture(PathMissingStem(stem), ".xlsx")),
              CellFormulas(LoadFixture(PathMissingStem(stem), ".xlsb")));
  }
}

// Mac Excel 365 opening an authored book whose missing-path link target is spelled `<stem>` below, then saving it
// as .xlsx and .xlsb: the target is percent-decoded (a malformed escape kept as written) and re-encoded with only
// a space and `%` escaped.
//   target_escaped_percent  a%25b     kept
//   target_raw_percent      a%b       a%25b
//   target_escaped_space    a%20b     kept
//   target_space            My Sheet  My%20Sheet
constexpr const char* kPathMissingTargetStems[] = {"target_escaped_percent", "target_raw_percent",
                                                   "target_escaped_space", "target_space"};

TEST(ExternalLinkPathMissing, SavesEncodeTheTargetAsExcelDoes) {
  for (const char* stem : kPathMissingTargetStems) {
    const std::string saved_stem = std::string(stem) + "_saved";
    for (const char* source : {"", "_saved"}) {
      Workbook wb = LoadFixture(PathMissingStem(stem) + source, ".xlsx");
      for (const char* extension : {".xlsx", ".xlsb"}) {
        SCOPED_TRACE(std::string(stem) + source + " -> " + extension);
        auto saved = std::string_view(extension) == ".xlsb" ? io::xlsb::write_xlsb(wb) : io::write_ooxml(wb);
        ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message;
        const std::vector<std::uint8_t> excel = PathMissingBytes(saved_stem.c_str(), extension);
        EXPECT_EQ(Relationships(ZipPart(saved.value(), LinkRelsPart(1, extension).c_str())),
                  Relationships(ZipPart(excel, LinkRelsPart(1, extension).c_str())));
      }
    }
  }
}

// ---------------------------------------------------------------------------
// Links to books on Windows drive and UNC paths, against Windows Excel 365 saves.
//
//   `external_links_windows/Main`  saved in C:\fxl-check\c\main\:
//     [1] C:\fxl-check\c\ext\Book.xlsx         (folder beside the book's own)
//     [2] C:\fxl-check\c\it's ext\Book 2.xlsx  (the same, with a space and an apostrophe)
//     [3] C:\fxl-check\c\main\Side.xlsx        (the book's own folder)
//   `external_links_windows/Main2` saved in C:\fxl-check\c2\:
//     [1] X:\Other.xlsx                        (another drive)
//     [2] \\localhost\C$\fxl-check\u\Unc.xlsx  (a UNC share)
//     [3] C:\fxl-check\c\ext\Book.xlsx         (one level up, then two down)
// ---------------------------------------------------------------------------

constexpr char kWindowsDir[] = "external_links_windows/";

struct WindowsBook {
  const char* stem;
  const char* directory;              // The folder Excel saved the book in, as a location.
  std::vector<std::string> formulas;  // Column A from row 1, as the formula bar shows them.
  std::vector<std::string> entered;   // One formula per link, in link order.
};

const std::vector<WindowsBook>& WindowsBooks() {
  static const std::vector<WindowsBook> books = {
      {"Main",
       "C:/fxl-check/c/main",
       {R"(='C:\fxl-check\c\ext\[Book.xlsx]Sheet1'!A1)", R"(='C:\fxl-check\c\ext\[Book.xlsx]My Sheet'!A1)",
        R"(=SUM('C:\fxl-check\c\ext\[Book.xlsx]Sheet1'!A1:A2))",
        R"(='C:\fxl-check\c\it''s ext\[Book 2.xlsx]Sheet1'!A1)", R"(='C:\fxl-check\c\main\[Side.xlsx]Sheet1'!A1)"},
       {R"(='C:\fxl-check\c\ext\[Book.xlsx]Sheet1'!A1)", R"(='C:\fxl-check\c\it''s ext\[Book 2.xlsx]Sheet1'!A1)",
        R"(='C:\fxl-check\c\main\[Side.xlsx]Sheet1'!A1)"}},
      {"Main2",
       "C:/fxl-check/c2",
       {R"(='X:\[Other.xlsx]Sheet1'!A1)", R"(='\\localhost\C$\fxl-check\u\[Unc.xlsx]Sheet1'!A1)",
        R"(='C:\fxl-check\c\ext\[Book.xlsx]Sheet1'!A1)"},
       {R"(='X:\[Other.xlsx]Sheet1'!A1)", R"(='\\localhost\C$\fxl-check\u\[Unc.xlsx]Sheet1'!A1)",
        R"(='C:\fxl-check\c\ext\[Book.xlsx]Sheet1'!A1)"}},
  };
  return books;
}

std::vector<std::uint8_t> WindowsBytes(const WindowsBook& book, const char* extension) {
  return ReadFileBytes(std::string(FORMULON_FIXTURES_DIR) + "/excel/" + kWindowsDir + book.stem + extension);
}

/// Every relationship of a rels part as `Id|Target`, in document order.
std::vector<std::string> RelIdTargets(const std::string& rels) {
  pugi::xml_document doc;
  EXPECT_TRUE(doc.load_string(rels.c_str())) << rels;
  std::vector<std::string> out;
  for (const pugi::xml_node rel : doc.document_element().children("Relationship")) {
    out.push_back(std::string(rel.attribute("Id").value()) + "|" + rel.attribute("Target").value());
  }
  return out;
}

std::string LinkBodyPart(std::size_t number, const char* extension) {
  return "xl/externalLinks/externalLink" + std::to_string(number) +
         (std::string_view(extension) == ".xlsb" ? ".bin" : ".xml");
}

/// The alternate URLs a link body names: the `<xxl21:alternateUrls>` content, or the BrtAlternateUrls payloads.
std::vector<std::string> AlternateUrls(const std::string& body, const char* extension) {
  if (std::string_view(extension) == ".xlsb") {
    return RecordPayloads(body, 5108U);
  }
  return TextsBetween(body, "<xxl21:alternateUrls>", "</xxl21:alternateUrls>");
}

/// Each link's relationships and alternate URLs in `ours` equal those of Excel's save of `book` as `extension`.
void ExpectLinksSpelledAsExcel(const std::vector<std::uint8_t>& ours, const WindowsBook& book, const char* extension) {
  const std::vector<std::uint8_t> excel = WindowsBytes(book, extension);
  for (std::size_t link = 1; link <= book.entered.size(); ++link) {
    SCOPED_TRACE(std::string(book.stem) + extension + " link " + std::to_string(link));
    const std::string rels = LinkRelsPart(link, extension);
    const std::vector<std::string> expected = RelIdTargets(ZipPart(excel, rels.c_str()));
    ASSERT_FALSE(expected.empty());
    EXPECT_EQ(RelIdTargets(ZipPart(ours, rels.c_str())), expected);
    const std::string body = LinkBodyPart(link, extension);
    EXPECT_EQ(AlternateUrls(ZipPart(ours, body.c_str()), extension),
              AlternateUrls(ZipPart(excel, body.c_str()), extension));
  }
}

std::vector<std::uint8_t> SaveAs(const Workbook& wb, const char* extension) {
  auto saved = std::string_view(extension) == ".xlsb" ? io::xlsb::write_xlsb(wb) : io::write_ooxml(wb);
  EXPECT_TRUE(static_cast<bool>(saved)) << (saved ? "" : saved.error().message);
  return saved ? saved.value() : std::vector<std::uint8_t>{};
}

Workbook LoadSaved(const std::vector<std::uint8_t>& bytes, const char* extension) {
  return std::string_view(extension) == ".xlsb" ? LoadXlsbBytes(bytes) : LoadBytes(bytes);
}

std::vector<std::string> ColumnAFormulas(const Workbook& wb, std::size_t rows) {
  std::vector<std::string> out;
  for (std::uint32_t row = 1; row <= rows; ++row) {
    out.push_back(FormulaAt(wb, row));
  }
  return out;
}

void Locate(Workbook& wb, const WindowsBook& book) {
  ASSERT_TRUE(static_cast<bool>(
      wb.set_location(WorkbookLocation{std::string(book.directory), std::string(book.stem) + ".xlsx"})));
}

/// A new book holding `book`'s links entered by formula, one per row of `Sheet1`; `located` puts the book in
/// Excel's folder before the entry.
Workbook EnteredWindowsBook(const WindowsBook& book, bool located) {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  if (located) {
    Locate(wb, book);
  }
  for (std::size_t i = 0; i < book.entered.size(); ++i) {
    EXPECT_TRUE(static_cast<bool>(wb.set_cell_formula(0, static_cast<std::uint32_t>(i), 0, book.entered[i])))
        << book.entered[i];
  }
  return wb;
}

class ExternalLinkWindowsFixture : public ::testing::TestWithParam<const char*> {};

TEST_P(ExternalLinkWindowsFixture, LoadedFormulasSpellDriveAndUncPathsAsExcelShowsThem) {
  for (const WindowsBook& book : WindowsBooks()) {
    SCOPED_TRACE(book.stem);
    const Workbook wb = LoadFixture(std::string(kWindowsDir) + book.stem, GetParam());
    EXPECT_EQ(ColumnAFormulas(wb, book.formulas.size()), book.formulas);
    EXPECT_EQ(wb.external_links().size(), book.entered.size());
  }
}

TEST_P(ExternalLinkWindowsFixture, AnUntouchedSaveWritesExcelsRelationships) {
  for (const WindowsBook& book : WindowsBooks()) {
    const Workbook wb = LoadFixture(std::string(kWindowsDir) + book.stem, GetParam());
    ExpectLinksSpelledAsExcel(SaveAs(wb, GetParam()), book, GetParam());
  }
}

TEST_P(ExternalLinkWindowsFixture, AnUntouchedSaveElsewhereKeepsTheLoadedRelationships) {
  for (const WindowsBook& book : WindowsBooks()) {
    Workbook wb = LoadFixture(std::string(kWindowsDir) + book.stem, GetParam());
    ASSERT_TRUE(static_cast<bool>(wb.set_location(WorkbookLocation{std::string("D:/moved/away"), "Moved.xlsx"})));
    ExpectLinksSpelledAsExcel(SaveAs(wb, GetParam()), book, GetParam());
  }
}

TEST_P(ExternalLinkWindowsFixture, LinksEnteredInALocatedBookAreSavedAsExcelSavesThem) {
  for (const WindowsBook& book : WindowsBooks()) {
    const Workbook wb = EnteredWindowsBook(book, /*located=*/true);
    ExpectLinksSpelledAsExcel(SaveAs(wb, GetParam()), book, GetParam());
  }
}

TEST_P(ExternalLinkWindowsFixture, LinksEnteredBeforeTheBookIsLocatedFollowTheLocation) {
  for (const WindowsBook& book : WindowsBooks()) {
    Workbook wb = EnteredWindowsBook(book, /*located=*/false);
    Locate(wb, book);
    ExpectLinksSpelledAsExcel(SaveAs(wb, GetParam()), book, GetParam());
  }
  Workbook wb = EnteredWindowsBook(WindowsBooks().front(), /*located=*/true);
  ASSERT_TRUE(static_cast<bool>(wb.set_location(WorkbookLocation{std::string("C:/fxl-check/c/ext"), "Main.xlsx"})));
  const ExternalLinkSpelling saved = spell_link(wb, wb.external_links().front());
  EXPECT_EQ(saved.target, "Book.xlsx");
  EXPECT_EQ(saved.absolute_target, R"(file:///C:\fxl-check\c\ext\Book.xlsx)");
  EXPECT_TRUE(saved.relative_target.empty());
}

TEST_P(ExternalLinkWindowsFixture, LinksEnteredUnderALoadedFolderAreSavedAsExcelSavesThem) {
  const WindowsBook& main = WindowsBooks().front();
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  wb.set_loaded_abs_path(R"(C:\fxl-check\c\main\)");
  for (std::size_t i = 0; i < main.entered.size(); ++i) {
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, static_cast<std::uint32_t>(i), 0, main.entered[i])));
  }
  ExpectLinksSpelledAsExcel(SaveAs(wb, GetParam()), main, GetParam());
}

TEST_P(ExternalLinkWindowsFixture, LinksEnteredBeforeTheFolderIsLoadedFollowTheFolder) {
  const WindowsBook& main = WindowsBooks().front();
  Workbook wb = EnteredWindowsBook(main, /*located=*/false);
  wb.set_loaded_abs_path(R"(C:\fxl-check\c\main\)");
  ExpectLinksSpelledAsExcel(SaveAs(wb, GetParam()), main, GetParam());
}

TEST_P(ExternalLinkWindowsFixture, ALinkRetargetedAtAPathIsSavedAsOneEnteredWithIt) {
  const WindowsBook& main = WindowsBooks().front();
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  Locate(wb, main);
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 0, 0, "=[Book.xlsx]Sheet1!A1")));
  for (std::size_t i = 0; i < main.entered.size(); ++i) {
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, static_cast<std::uint32_t>(i + 1U), 0, main.entered[i])));
  }
  ASSERT_EQ(wb.external_links().size(), main.entered.size());
  ExpectLinksSpelledAsExcel(SaveAs(wb, GetParam()), main, GetParam());
}

TEST_P(ExternalLinkWindowsFixture, LinksEnteredWithNoFolderSaveTheAbsoluteUrlTwiceAndReloadTheSamePath) {
  for (const WindowsBook& book : WindowsBooks()) {
    SCOPED_TRACE(book.stem);
    const Workbook wb = EnteredWindowsBook(book, /*located=*/false);
    const std::vector<std::uint8_t> ours = SaveAs(wb, GetParam());
    for (std::size_t link = 1; link <= book.entered.size(); ++link) {
      const std::vector<std::string> rels = RelIdTargets(ZipPart(ours, LinkRelsPart(link, GetParam()).c_str()));
      ASSERT_EQ(rels.size(), 2U) << link;
      EXPECT_EQ(rels[0].substr(0, 5), "rId2|") << link;
      EXPECT_EQ(rels[1].substr(0, 5), "rId1|") << link;
      EXPECT_EQ(rels[0].substr(5), rels[1].substr(5)) << link;
      EXPECT_EQ(rels[0].substr(5, 8), "file:///") << link;
    }
    const Workbook reloaded = LoadSaved(ours, GetParam());
    EXPECT_EQ(ColumnAFormulas(reloaded, book.entered.size()), book.entered);
  }
}

TEST_P(ExternalLinkWindowsFixture, LinksEnteredInALocatedBookReloadWithTheEnteredSpelling) {
  for (const WindowsBook& book : WindowsBooks()) {
    SCOPED_TRACE(book.stem);
    const Workbook wb = EnteredWindowsBook(book, /*located=*/true);
    const Workbook reloaded = LoadSaved(SaveAs(wb, GetParam()), GetParam());
    EXPECT_EQ(ColumnAFormulas(reloaded, book.entered.size()), book.entered);
  }
}

INSTANTIATE_TEST_SUITE_P(BothContainerFormats, ExternalLinkWindowsFixture, ::testing::Values(".xlsx", ".xlsb"),
                         ContainerSuffixName);

TEST(ExternalLinkWindowsFixtureSaves, XlsbLinkRelationshipsEqualTheXlsxOnes) {
  for (const WindowsBook& book : WindowsBooks()) {
    const Workbook wb = EnteredWindowsBook(book, /*located=*/true);
    const std::vector<std::uint8_t> xlsx = SaveAs(wb, ".xlsx");
    const std::vector<std::uint8_t> xlsb = SaveAs(wb, ".xlsb");
    for (std::size_t link = 1; link <= book.entered.size(); ++link) {
      EXPECT_EQ(RelIdTargets(ZipPart(xlsb, LinkRelsPart(link, ".xlsb").c_str())),
                RelIdTargets(ZipPart(xlsx, LinkRelsPart(link, ".xlsx").c_str())))
          << book.stem << " link " << link;
    }
  }
}

TEST(ExternalLinkWindowsBookPath, ARuleSpellsAWindowsLinkByItsDriveOrSharePath) {
  const Workbook main = LoadFixture(std::string(kWindowsDir) + "Main", ".xlsx");
  EXPECT_EQ(linked_book_path(main, main.external_links()[0]), R"(C:\fxl-check\c\ext\Book.xlsx)");
  EXPECT_EQ(linked_book_path(main, main.external_links()[2]), R"(C:\fxl-check\c\main\Side.xlsx)");
  const Workbook main2 = LoadFixture(std::string(kWindowsDir) + "Main2", ".xlsx");
  EXPECT_EQ(linked_book_path(main2, main2.external_links()[1]), R"(\\localhost\C$\fxl-check\u\Unc.xlsx)");
}

TEST(ExternalLinkWindowsBookPath, ARootedTargetWithNoAbsoluteUrlIsOnTheDriveOrShareOfTheBook) {
  struct Row {
    const char* abs_path;
    const char* target;
    const char* formula;
  };
  for (const Row& row : {Row{R"(C:\fxl-check\c\main\)", "/fxl-check/c/it's%20ext/Book%202.xlsx",
                             R"(='C:\fxl-check\c\it''s ext\[Book 2.xlsx]Sheet1'!A1)"},
                         Row{R"(\\h\s\w\m\)", "/a/Bk.xlsx", R"(='\\h\s\a\[Bk.xlsx]Sheet1'!A1)"},
                         Row{"/w/m/", "/a/Bk.xlsx", "='/a/[Bk.xlsx]Sheet1'!A1"}}) {
    Workbook wb = Workbook::create_empty();
    wb.add_sheet("Sheet1");
    wb.set_loaded_abs_path(row.abs_path);
    ExternalLinkRecord rec;
    rec.index = 1;
    rec.kind = ExternalLinkRecord::Kind::kExternalBook;
    rec.target = row.target;
    rec.book.sheet_names = {"Sheet1"};
    wb.set_external_links({rec});
    EXPECT_EQ(wb.ingest_stored_formula("=[1]Sheet1!A1", Workbook::FormulaSource::kEntered), row.formula)
        << row.abs_path;
  }
}

/// `text` as the XLWideString payload of a record: a 32-bit character count, then UTF-16LE.
std::string WideStringPayload(std::string_view text) {
  std::string out;
  const auto count = static_cast<std::uint32_t>(text.size());
  for (int shift = 0; shift < 32; shift += 8) {
    out.push_back(static_cast<char>((count >> shift) & 0xFFU));
  }
  for (const char c : text) {
    out.push_back(c);
    out.push_back('\0');
  }
  return out;
}

TEST(ExternalLinkWindowsAbsPath, AWindowsLocationIsWrittenWithBackslashes) {
  struct Row {
    const char* directory;
    const char* abs_path;
  };
  for (const Row& row : {Row{"C:/fxl-check/c/main", R"(C:\fxl-check\c\main\)"}, Row{"C:/", R"(C:\)"},
                         Row{"//host/share/dir", R"(\\host\share\dir\)"}, Row{"/w/m", "/w/m/"}}) {
    Workbook wb = Workbook::create_empty();
    wb.add_sheet("Sheet1");
    ASSERT_TRUE(static_cast<bool>(wb.set_location(WorkbookLocation{std::string(row.directory), "Main.xlsx"})));
    const std::string xml = ZipPart(SaveAs(wb, ".xlsx"), "xl/workbook.xml");
    EXPECT_NE(xml.find("<x15ac:absPath url=\"" + std::string(row.abs_path) + "\""), std::string::npos)
        << row.directory << "\n"
        << xml;
    EXPECT_EQ(RecordPayloads(ZipPart(SaveAs(wb, ".xlsb"), "xl/workbook.bin"), 2071U),
              std::vector<std::string>{WideStringPayload(row.abs_path)})
        << row.directory;
  }
}

// The spelling a save gives a link entered by formula, by the book's folder and the link's path: `main` is where
// the book is saved (`unknown`: nowhere), `link` the root of the linked book's folder, `placement` that folder
// relative to `<root>\w\m\`, and `from_abs_path` whether the folder comes from a loaded absPath.
struct CreatedSpellingCase {
  const char* main;
  const char* link;
  const char* placement;
  bool from_abs_path;
  const char* target;
  const char* absolute;
  const char* relative;
};

constexpr CreatedSpellingCase kCreatedSpellingCases[] = {
    {"unc_hs", "unc_ht", "below", false, R"(file:///\\h\t\w\m\s\Bk.xlsx)", R"(file:///\\h\t\w\m\s\Bk.xlsx)", ""},
    {"drive_c", "unc_hs", "same", false, R"(file:///\\h\s\w\m\Bk.xlsx)", R"(file:///\\h\s\w\m\Bk.xlsx)", ""},
    {"unknown", "drive_c", "two_up", false, R"(file:///C:\v\Bk.xlsx)", R"(file:///C:\v\Bk.xlsx)", ""},
    {"posix", "drive_x", "parent_then_down", false, R"(file:///X:\w\x%20y\Bk.xlsx)", R"(file:///X:\w\x%20y\Bk.xlsx)",
     ""},
    {"unknown", "drive_x", "same", false, R"(file:///X:\w\m\Bk.xlsx)", R"(file:///X:\w\m\Bk.xlsx)", ""},
    {"unc_hs", "unc_hs", "two_up", true, "/v/Bk.xlsx", R"(file:///\\h\s\v\Bk.xlsx)", ""},
    {"drive_c", "drive_c", "parent_then_down", true, "/w/x%20y/Bk.xlsx", R"(file:///C:\w\x%20y\Bk.xlsx)",
     "../x%20y/Bk.xlsx"},
    {"posix", "unc_hs", "below", true, R"(file:///\\h\s\w\m\s\Bk.xlsx)", R"(file:///\\h\s\w\m\s\Bk.xlsx)", ""},
    {"posix", "unc_ht", "two_up", true, R"(file:///\\h\t\v\Bk.xlsx)", R"(file:///\\h\t\v\Bk.xlsx)", ""},
    {"unc_hs", "unc_hs", "parent_then_down", true, "/w/x%20y/Bk.xlsx", R"(file:///\\h\s\w\x%20y\Bk.xlsx)",
     "../x%20y/Bk.xlsx"},
    {"posix", "unc_ht", "same", true, R"(file:///\\h\t\w\m\Bk.xlsx)", R"(file:///\\h\t\w\m\Bk.xlsx)", ""},
    {"drive_c", "drive_c", "below", true, "s/Bk.xlsx", R"(file:///C:\w\m\s\Bk.xlsx)", ""},
    {"unknown", "unc_ht", "parent_then_down", false, R"(file:///\\h\t\w\x%20y\Bk.xlsx)",
     R"(file:///\\h\t\w\x%20y\Bk.xlsx)", ""},
    {"unknown", "drive_x", "below", false, R"(file:///X:\w\m\s\Bk.xlsx)", R"(file:///X:\w\m\s\Bk.xlsx)", ""},
    {"unc_hs", "drive_c", "same", false, R"(file:///C:\w\m\Bk.xlsx)", R"(file:///C:\w\m\Bk.xlsx)", ""},
    {"drive_c", "drive_x", "two_up", true, R"(file:///X:\v\Bk.xlsx)", R"(file:///X:\v\Bk.xlsx)", ""},
    {"drive_c", "unc_ht", "two_up", true, R"(file:///\\h\t\v\Bk.xlsx)", R"(file:///\\h\t\v\Bk.xlsx)", ""},
    {"unknown", "unc_hs", "parent_then_down", false, R"(file:///\\h\s\w\x%20y\Bk.xlsx)",
     R"(file:///\\h\s\w\x%20y\Bk.xlsx)", ""},
    {"posix", "drive_c", "two_up", false, R"(file:///C:\v\Bk.xlsx)", R"(file:///C:\v\Bk.xlsx)", ""},
    {"unc_hs", "drive_x", "parent_then_down", false, R"(file:///X:\w\x%20y\Bk.xlsx)", R"(file:///X:\w\x%20y\Bk.xlsx)",
     ""},
};

std::string CaseLinkFolder(std::string_view link, std::string_view placement) {
  std::string root = link == "drive_c" ? "C:" : link == "drive_x" ? "X:" : link == "unc_hs" ? R"(\\h\s)" : R"(\\h\t)";
  if (placement == "same") {
    return root + R"(\w\m\)";
  }
  if (placement == "below") {
    return root + R"(\w\m\s\)";
  }
  if (placement == "parent_then_down") {
    return root + R"(\w\x y\)";
  }
  return root + R"(\v\)";
}

TEST(ExternalLinkCreatedWindowsSpelling, TheSpellingFollowsTheRootsOfTheBookAndTheLink) {
  for (const CreatedSpellingCase& c : kCreatedSpellingCases) {
    SCOPED_TRACE(std::string(c.main) + " / " + c.link + " / " + c.placement + (c.from_abs_path ? " / absPath" : ""));
    Workbook wb = Workbook::create_empty();
    const std::string_view main = c.main;
    if (main != "unknown") {
      const char* location = main == "drive_c" ? "C:/w/m" : main == "unc_hs" ? "//h/s/w/m" : "/w/m";
      const char* abs_path = main == "drive_c" ? R"(C:\w\m\)" : main == "unc_hs" ? R"(\\h\s\w\m\)" : "/w/m/";
      if (c.from_abs_path) {
        wb.set_loaded_abs_path(abs_path);
      } else {
        ASSERT_TRUE(static_cast<bool>(wb.set_location(WorkbookLocation{std::string(location), "Main.xlsx"})));
      }
    }
    wb.bind_external_books("'" + CaseLinkFolder(c.link, c.placement) + "[Bk.xlsx]A'!A1");
    ASSERT_EQ(wb.external_links().size(), 1U);
    const ExternalLinkSpelling saved = spell_link(wb, wb.external_links().front());
    EXPECT_EQ(saved.target, c.target);
    EXPECT_EQ(saved.absolute_target, c.absolute);
    EXPECT_EQ(saved.absolute_rel_id, "rId2");
    EXPECT_EQ(saved.relative_target, c.relative);
    if (*c.relative != '\0') {
      EXPECT_EQ(saved.relative_rel_id, "rId3");
    }
  }
}

}  // namespace
}  // namespace formulon
