// Parts derived from sheet content the reader modelled are the writer's own retained originals, not passthroughs:
// a save that regenerates or leaves them out counts no lost part or relationship, and they are not listed.
//
// A sheet's note drawing is written from its notes; a drawing the reader did not tie to notes stays a passthrough,
// listed and kept at its path, and the notes' parts take the next free number. A desktop-written .xlsb's binary index
// over a sheet's cell records holds nothing the model lacks, Excel rebuilds it, and .xlsx has no such part, so leaving
// it out loses nothing. An .xlsb external-book link's part and its relationships are written again from the link the
// reader modelled. The calculation chain and the volatile dependencies of either format are rebuilt by Excel; the
// readers consume them and neither save writes or counts them.

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <map>
#include <optional>
#include <string>
#include <utility>
#include <vector>

#include "c_api/formulon_c.h"
#include "gtest/gtest.h"
#include "io/ooxml_reader.h"
#include "io/ooxml_writer.h"
#include "io/package_diagnostics.h"
#include "io/xlsb/reader.h"
#include "io/xlsb/writer.h"
#include "passthrough_part.h"
#include "sheet.h"
#include "workbook.h"
#include "xlsb_twin_compare.h"
#include "zip_repack_helpers.h"

namespace formulon {
namespace io {
namespace xlsb {
namespace {

namespace tc = test;

const char kVml[] = "xl/drawings/vmlDrawing1.vml";
const char kBinaryIndex[] = "xl/worksheets/binaryIndex1.bin";
// Desktop-written without a calculation chain: two sheets, and eight sheets, each with its binary index.
const char* const kIndexedFixtures[] = {"xlsb_parity/pivot/formats_areas.xlsb", "xlsb_pivot_source_sheet.xlsb"};

tc::Bytes Fixture(const char* name) {
  return tc::ReadBytes(std::string(FORMULON_FIXTURES_DIR) + "/excel/" + name);
}

Workbook LoadXlsb(const tc::Bytes& bytes) {
  auto read = read_xlsb(ByteSpan{bytes.data(), bytes.size()});
  EXPECT_TRUE(read.has_value()) << read.error().message();
  return read.has_value() ? std::move(read.value().workbook) : Workbook::create();
}

void ExpectCounts(const WriteDiagnostics& diagnostics, std::uint32_t parts) {
  EXPECT_EQ(diagnostics.dropped_part_count, parts);
  EXPECT_EQ(diagnostics.dropped_relationship_count, 0U);
}

Workbook NotedWorkbook() {
  Workbook wb = Workbook::create();
  wb.set_cell_value(0, 0, 0, Value::number(1.0));
  wb.sheet(0).mutable_comments().push_back(CellComment{0, 0, "Author", "Note"});
  return wb;
}

std::vector<std::uint8_t> NotedXlsx() {
  auto bytes = write_ooxml(NotedWorkbook());
  EXPECT_TRUE(bytes.has_value()) << bytes.error().message();
  return bytes.has_value() ? bytes.value() : std::vector<std::uint8_t>{};
}

std::vector<std::uint8_t> NotedXlsb() {
  auto bytes = write_xlsb(NotedWorkbook());
  EXPECT_TRUE(bytes.has_value()) << bytes.error().message();
  return bytes.has_value() ? bytes.value() : std::vector<std::uint8_t>{};
}

void ExpectBothSavesCountNothing(const Workbook& wb) {
  auto xlsx = write_ooxml_with_result(wb);
  ASSERT_TRUE(xlsx.has_value()) << xlsx.error().message();
  EXPECT_EQ(xlsx.value().diagnostics.dropped_part_count, 0U);
  auto xlsb = write_xlsb_with_result(wb);
  ASSERT_TRUE(xlsb.has_value()) << xlsb.error().message();
  EXPECT_EQ(xlsb.value().diagnostics.dropped_part_count, 0U);
  auto back = read_xlsb(ByteSpan{xlsb.value().bytes.data(), xlsb.value().bytes.size()});
  ASSERT_TRUE(back.has_value()) << back.error().message();
  EXPECT_EQ(back.value().workbook.sheet(0).comments().size(), 1U);
}

bool Listed(const std::vector<std::uint8_t>& package, const char* path) {
  fm_workbook_t* wb = nullptr;
  EXPECT_EQ(fm_workbook_load(package.data(), package.size(), nullptr, &wb), 0) << fm_get_last_error_message();
  int32_t present = -1;
  EXPECT_EQ(fm_workbook_has_passthrough(wb, path, &present), 0);
  fm_workbook_destroy(wb);
  return present == 1;
}

TEST(NoteDrawingRetained, AnXlsxNoteDrawingIsNotCountedByEitherSave) {
  const std::vector<std::uint8_t> source = NotedXlsx();
  auto read = read_ooxml(ByteSpan{source.data(), source.size()});
  ASSERT_TRUE(read.has_value()) << read.error().message();
  ExpectBothSavesCountNothing(read.value().workbook);
}

TEST(NoteDrawingRetained, AnXlsbNoteDrawingIsNotCountedByEitherSave) {
  const std::vector<std::uint8_t> source = NotedXlsb();
  auto read = read_xlsb(ByteSpan{source.data(), source.size()});
  ASSERT_TRUE(read.has_value()) << read.error().message();
  ExpectBothSavesCountNothing(read.value().workbook);
}

TEST(NoteDrawingRetained, AModelledNoteDrawingIsNotListed) {
  EXPECT_FALSE(Listed(NotedXlsx(), kVml));
  EXPECT_FALSE(Listed(NotedXlsb(), kVml));
}

// Without its comments relationship the sheet has no notes to tie the drawing to, so the drawing stays unmodelled.
TEST(NoteDrawingRetained, ADrawingNotTiedToNotesIsListed) {
  const std::vector<std::uint8_t> source = NotedXlsx();
  const char kRels[] = "xl/worksheets/_rels/sheet1.xml.rels";
  const std::optional<tc::Bytes> rels_bytes = tc::ReadPart(source, kRels);
  ASSERT_TRUE(rels_bytes.has_value());
  std::string rels(rels_bytes->begin(), rels_bytes->end());
  const std::size_t type = rels.find("/relationships/comments\"");
  ASSERT_NE(type, std::string::npos);
  const std::size_t open = rels.rfind("<Relationship ", type);
  const std::size_t close = rels.find("/>", type);
  ASSERT_TRUE(open != std::string::npos && close != std::string::npos);
  rels.erase(open, close + 2U - open);
  const std::vector<std::uint8_t> untied =
      RepackWithEntries(source, {{kRels, std::vector<std::uint8_t>(rels.begin(), rels.end())}});
  EXPECT_TRUE(Listed(untied, kVml));
}

Workbook NotedWorkbookKeepingADrawingAtTheNotesPath() {
  Workbook wb = NotedWorkbook();
  wb.set_passthrough_parts({PassthroughPart(kVml, "", std::vector<std::uint8_t>{'<', 'x', '/', '>'})});
  return wb;
}

/// A save of `NotedWorkbookKeepingADrawingAtTheNotesPath`: the kept drawing stays at its path and is listed, the
/// notes' comments part and drawing take number 2, and nothing is counted.
template <typename Result>
void ExpectKeptDrawingAndMovedNotes(const Expected<Result, Error>& saved, const char* comments) {
  ASSERT_TRUE(saved.has_value()) << saved.error().message();
  ExpectCounts(saved.value().diagnostics, 0U);
  const tc::Bytes& package = saved.value().bytes;
  EXPECT_EQ(tc::ReadPart(package, kVml), (tc::Bytes{'<', 'x', '/', '>'}));
  EXPECT_TRUE(tc::ReadPart(package, comments).has_value());
  EXPECT_TRUE(tc::ReadPart(package, "xl/drawings/vmlDrawing2.vml").has_value());
  EXPECT_TRUE(Listed(package, kVml));
}

TEST(NoteDrawingRetained, AnXlsxSaveKeepsADrawingAtTheNotesPathAndMovesTheNotes) {
  ExpectKeptDrawingAndMovedNotes(write_ooxml_with_result(NotedWorkbookKeepingADrawingAtTheNotesPath()),
                                 "xl/comments2.xml");
}

TEST(NoteDrawingRetained, AnXlsbSaveKeepsADrawingAtTheNotesPathAndMovesTheNotes) {
  const auto saved = write_xlsb_with_result(NotedWorkbookKeepingADrawingAtTheNotesPath());
  ExpectKeptDrawingAndMovedNotes(saved, "xl/comments2.bin");
  ASSERT_TRUE(saved.has_value());
  auto back = read_xlsb(ByteSpan{saved.value().bytes.data(), saved.value().bytes.size()});
  ASSERT_TRUE(back.has_value()) << back.error().message();
  EXPECT_EQ(back.value().workbook.sheet(0).comments().size(), 1U);
}

TEST(BinaryIndexRetained, AnUneditedSaveCountsNothingInEitherFormat) {
  for (const char* name : kIndexedFixtures) {
    SCOPED_TRACE(name);
    const Workbook wb = LoadXlsb(Fixture(name));
    auto xlsb = write_xlsb_with_result(wb);
    ASSERT_TRUE(xlsb.has_value()) << xlsb.error().message();
    ExpectCounts(xlsb.value().diagnostics, 0U);
    auto xlsx = write_ooxml_with_result(wb);
    ASSERT_TRUE(xlsx.has_value()) << xlsx.error().message();
    ExpectCounts(xlsx.value().diagnostics, 0U);
  }
}

TEST(BinaryIndexRetained, ABinaryIndexIsNotListed) {
  for (const char* name : kIndexedFixtures) {
    SCOPED_TRACE(name);
    EXPECT_FALSE(Listed(Fixture(name), kBinaryIndex));
  }
}

/// The fixture with an unmodelled part at its first sheet's path in the format whose sheets end in `extension`.
Workbook IndexedWorkbookKeepingFirstSheetPath(const std::string& extension) {
  Workbook wb = LoadXlsb(Fixture(kIndexedFixtures[0]));
  EXPECT_EQ(wb.sheet_count(), 2U);
  std::vector<PassthroughPart> parts = wb.passthrough_parts();
  parts.emplace_back("xl/worksheets/sheet1" + extension, "", tc::Bytes{'<', 'x', '/', '>'});
  wb.set_passthrough_parts(std::move(parts));
  return wb;
}

template <typename Result>
void ExpectKeptPartAndMovedSheets(const Expected<Result, Error>& saved, const std::string& extension) {
  ASSERT_TRUE(saved.has_value()) << saved.error().message();
  ExpectCounts(saved.value().diagnostics, 0U);
  EXPECT_EQ(tc::ReadPart(saved.value().bytes, "xl/worksheets/sheet1" + extension), (tc::Bytes{'<', 'x', '/', '>'}));
  EXPECT_TRUE(tc::ReadPart(saved.value().bytes, "xl/worksheets/sheet2" + extension).has_value());
  EXPECT_TRUE(tc::ReadPart(saved.value().bytes, "xl/worksheets/sheet3" + extension).has_value());
}

// An unmodelled part beside the indexes, under a path the save would give a sheet, is kept there; the sheets take
// the next free numbers and nothing is counted.
TEST(BinaryIndexRetained, AnUnmodelledPartBesideItIsKeptAndTheSheetsMove) {
  ExpectKeptPartAndMovedSheets(write_xlsb_with_result(IndexedWorkbookKeepingFirstSheetPath(".bin")), ".bin");
  ExpectKeptPartAndMovedSheets(write_ooxml_with_result(IndexedWorkbookKeepingFirstSheetPath(".xml")), ".xml");
}

// Desktop-written twins with formulas and a calculation chain.
const char* const kChainedFixtures[] = {"self_book_name.xlsx", "self_book_name.xlsb"};

Workbook LoadEither(const char* name) {
  const tc::Bytes bytes = Fixture(name);
  if (std::string(name).find(".xlsb") != std::string::npos) {
    return LoadXlsb(bytes);
  }
  auto read = read_ooxml(ByteSpan{bytes.data(), bytes.size()});
  EXPECT_TRUE(read.has_value()) << read.error().message();
  return read.has_value() ? std::move(read.value().workbook) : Workbook::create();
}

/// Whether `package` has the part at `path`, or a workbook relationship in `rels` whose type ends in `type`.
bool HasRebuiltPart(const tc::Bytes& package, const char* path, const char* rels, const std::string& type) {
  const std::optional<tc::Bytes> rel_part = tc::ReadPart(package, rels);
  EXPECT_TRUE(rel_part.has_value());
  const std::string rel_xml = rel_part.has_value() ? std::string(rel_part->begin(), rel_part->end()) : std::string();
  return tc::ReadPart(package, path).has_value() || rel_xml.find("/" + type + "\"") != std::string::npos;
}

bool HasChain(const tc::Bytes& package, const char* chain, const char* rels) {
  return HasRebuiltPart(package, chain, rels, "calcChain");
}

TEST(CalcChainLeftOut, AnUneditedSaveCountsNothingAndWritesNoChain) {
  for (const char* name : kChainedFixtures) {
    SCOPED_TRACE(name);
    const Workbook wb = LoadEither(name);
    auto xlsx = write_ooxml_with_result(wb);
    ASSERT_TRUE(xlsx.has_value()) << xlsx.error().message();
    ExpectCounts(xlsx.value().diagnostics, 0U);
    EXPECT_FALSE(HasChain(xlsx.value().bytes, "xl/calcChain.xml", "xl/_rels/workbook.xml.rels"));
    auto xlsb = write_xlsb_with_result(wb);
    ASSERT_TRUE(xlsb.has_value()) << xlsb.error().message();
    ExpectCounts(xlsb.value().diagnostics, 0U);
    EXPECT_FALSE(HasChain(xlsb.value().bytes, "xl/calcChain.bin", "xl/_rels/workbook.bin.rels"));
  }
}

TEST(CalcChainLeftOut, ASuppliedChainIsNeitherWrittenNorCounted) {
  const std::vector<std::uint8_t> body{'<', 'c', 'a', 'l', 'c', 'C', 'h', 'a', 'i', 'n', '/', '>'};
  Workbook wb = Workbook::create();
  ASSERT_TRUE(wb.set_cell_formula(0, 0, 0, "=1+1").has_value());
  std::vector<PassthroughPart> parts;
  parts.emplace_back("xl/calcChain.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml",
                     body);
  parts.emplace_back("xl/calcChain.bin", "application/vnd.ms-excel.calcChain", body);
  wb.set_passthrough_parts(std::move(parts));
  auto xlsx = write_ooxml_with_result(wb);
  ASSERT_TRUE(xlsx.has_value()) << xlsx.error().message();
  ExpectCounts(xlsx.value().diagnostics, 0U);
  EXPECT_FALSE(HasChain(xlsx.value().bytes, "xl/calcChain.xml", "xl/_rels/workbook.xml.rels"));
  EXPECT_FALSE(tc::ReadPart(xlsx.value().bytes, "xl/calcChain.bin").has_value());
  auto xlsb = write_xlsb_with_result(wb);
  ASSERT_TRUE(xlsb.has_value()) << xlsb.error().message();
  ExpectCounts(xlsb.value().diagnostics, 0U);
  EXPECT_FALSE(HasChain(xlsb.value().bytes, "xl/calcChain.bin", "xl/_rels/workbook.bin.rels"));
  EXPECT_FALSE(tc::ReadPart(xlsb.value().bytes, "xl/calcChain.xml").has_value());
}

TEST(CalcChainLeftOut, AChainIsNotListed) {
  EXPECT_FALSE(Listed(Fixture("self_book_name.xlsx"), "xl/calcChain.xml"));
  EXPECT_FALSE(Listed(Fixture("self_book_name.xlsb"), "xl/calcChain.bin"));
}

// Desktop-written with a cube formula, so with volatile dependencies.
const char kVolatileFixture[] = "xlsb_cm_marks_cell.xlsb";
const char kVolatilePart[] = "xl/volatileDependencies.bin";

TEST(VolatileDependenciesLeftOut, AnUneditedSaveCountsNothingAndWritesNone) {
  const Workbook wb = LoadXlsb(Fixture(kVolatileFixture));
  auto xlsx = write_ooxml_with_result(wb);
  ASSERT_TRUE(xlsx.has_value()) << xlsx.error().message();
  ExpectCounts(xlsx.value().diagnostics, 0U);
  EXPECT_FALSE(HasRebuiltPart(xlsx.value().bytes, "xl/volatileDependencies.xml", "xl/_rels/workbook.xml.rels",
                              "volatileDependencies"));
  auto xlsb = write_xlsb_with_result(wb);
  ASSERT_TRUE(xlsb.has_value()) << xlsb.error().message();
  ExpectCounts(xlsb.value().diagnostics, 0U);
  EXPECT_FALSE(HasRebuiltPart(xlsb.value().bytes, kVolatilePart, "xl/_rels/workbook.bin.rels", "volatileDependencies"));
}

TEST(VolatileDependenciesLeftOut, TheyAreNotListed) {
  EXPECT_FALSE(Listed(Fixture(kVolatileFixture), kVolatilePart));
}

TEST(VolatileDependenciesLeftOut, ThePartWithoutItsRelationshipIsNotListed) {
  const tc::Bytes source = Fixture(kVolatileFixture);
  const std::optional<tc::Bytes> rels = tc::ReadPart(source, "xl/_rels/workbook.bin.rels");
  ASSERT_TRUE(rels.has_value());
  std::string xml(rels->begin(), rels->end());
  const std::string rel =
      "<Relationship Id=\"rId10\" "
      "Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/volatileDependencies\" "
      "Target=\"volatileDependencies.bin\"/>";
  const std::size_t at = xml.find(rel);
  ASSERT_NE(at, std::string::npos);
  xml.erase(at, rel.size());
  const tc::Bytes unlinked =
      RepackWithEntries(source, {{"xl/_rels/workbook.bin.rels", tc::Bytes(xml.begin(), xml.end())}});
  ASSERT_TRUE(tc::ReadPart(unlinked, kVolatilePart).has_value());
  EXPECT_FALSE(Listed(unlinked, kVolatilePart));
}

/// `package` with every stored occurrence of the entry name `from` renamed to `to`, a name of the same length.
tc::Bytes Renamed(tc::Bytes package, const std::string& from, const std::string& to) {
  std::size_t renamed = 0;
  for (auto it = std::search(package.begin(), package.end(), from.begin(), from.end()); it != package.end();
       it = std::search(it, package.end(), from.begin(), from.end())) {
    it = std::copy(to.begin(), to.end(), it);
    ++renamed;
  }
  EXPECT_EQ(renamed, 2U);
  return package;
}

TEST(VolatileDependenciesLeftOut, AnXlsxPartWithoutARelationshipIsNotListed) {
  const char kPath[] = "xl/volatileDependencies.xml";
  const char kStandIn[] = "xl/volatileDependencieQ.xml";
  Workbook wb = Workbook::create();
  wb.set_passthrough_parts({PassthroughPart(kStandIn, "", {'<', 'v', '/', '>'})});
  auto written = write_ooxml_with_result(wb);
  ASSERT_TRUE(written.has_value()) << written.error().message();
  ASSERT_TRUE(Listed(written.value().bytes, kStandIn));
  const tc::Bytes renamed = Renamed(written.value().bytes, kStandIn, kPath);
  ASSERT_TRUE(tc::ReadPart(renamed, kPath).has_value());
  EXPECT_FALSE(Listed(renamed, kPath));
}

// Each part Excel rebuilds, supplied by the caller, is left out of both saves and not counted as lost.
TEST(ExcelRebuiltPartsLeftOut, SuppliedOnesAreNeitherWrittenNorCounted) {
  const std::vector<std::uint8_t> body{'<', 'x', '/', '>'};
  const std::pair<const char*, const char*> supplied[] = {
      {"xl/volatileDependencies.xml",
       "application/vnd.openxmlformats-officedocument.spreadsheetml.volatileDependencies+xml"},
      {"xl/volatileDependencies.bin", "application/vnd.ms-excel.volatileDependencies"},
      {kBinaryIndex, "application/vnd.ms-excel.binIndexWs"},
  };
  Workbook wb = Workbook::create();
  ASSERT_TRUE(wb.set_cell_formula(0, 0, 0, "=NOW()").has_value());
  std::vector<PassthroughPart> parts;
  for (const auto& part : supplied) {
    parts.emplace_back(part.first, part.second, body);
  }
  wb.set_passthrough_parts(std::move(parts));
  auto xlsx = write_ooxml_with_result(wb);
  ASSERT_TRUE(xlsx.has_value()) << xlsx.error().message();
  ExpectCounts(xlsx.value().diagnostics, 0U);
  auto xlsb = write_xlsb_with_result(wb);
  ASSERT_TRUE(xlsb.has_value()) << xlsb.error().message();
  ExpectCounts(xlsb.value().diagnostics, 0U);
  for (const auto& part : supplied) {
    SCOPED_TRACE(part.first);
    EXPECT_FALSE(tc::ReadPart(xlsx.value().bytes, part.first).has_value());
    EXPECT_FALSE(tc::ReadPart(xlsb.value().bytes, part.first).has_value());
  }
  EXPECT_FALSE(HasRebuiltPart(xlsx.value().bytes, "xl/volatileDependencies.xml", "xl/_rels/workbook.xml.rels",
                              "volatileDependencies"));
  EXPECT_FALSE(HasRebuiltPart(xlsb.value().bytes, kVolatilePart, "xl/_rels/workbook.bin.rels", "volatileDependencies"));
}

// Desktop-written with external-book links: one, and two beside other link kinds.
const char* const kLinkedFixtures[] = {"external_link_cell_kinds.xlsb", "external_link_mixed.xlsb"};
const char kLinkPart[] = "xl/externalLinks/externalLink1.bin";

TEST(ExternalLinkRetained, AnUneditedSaveCountsNothingAndWritesTheLink) {
  for (const char* name : kLinkedFixtures) {
    SCOPED_TRACE(name);
    const Workbook wb = LoadXlsb(Fixture(name));
    auto xlsx = write_ooxml_with_result(wb);
    ASSERT_TRUE(xlsx.has_value()) << xlsx.error().message();
    ExpectCounts(xlsx.value().diagnostics, 0U);
    EXPECT_TRUE(tc::ReadPart(xlsx.value().bytes, "xl/externalLinks/externalLink1.xml").has_value());
    auto xlsb = write_xlsb_with_result(wb);
    ASSERT_TRUE(xlsb.has_value()) << xlsb.error().message();
    ExpectCounts(xlsb.value().diagnostics, 0U);
    EXPECT_TRUE(tc::ReadPart(xlsb.value().bytes, kLinkPart).has_value());
  }
}

TEST(ExternalLinkRetained, AnExternalBookLinkPartIsNotListed) {
  for (const char* name : kLinkedFixtures) {
    SCOPED_TRACE(name);
    EXPECT_FALSE(Listed(Fixture(name), kLinkPart));
  }
}

}  // namespace
}  // namespace xlsb
}  // namespace io
}  // namespace formulon
