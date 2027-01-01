//
// The formatted runs of a cell's text: read from the string table and inline strings, kept by the model while the text
// stays, and written back. Expected items are the ones Mac Excel 365 saved.

#include <cstddef>
#include <cstdint>
#include <limits>
#include <optional>
#include <string>
#include <utility>
#include <vector>

#include "cell.h"
#include "excel_profile.h"
#include "gtest/gtest.h"
#include "io/ooxml_reader.h"
#include "io/ooxml_writer.h"
#include "io/zip_reader.h"
#include "merge_range.h"
#include "sheet.h"
#include "support/roundtrip_symmetry.h"
#include "text_run.h"
#include "utils/error.h"
#include "workbook.h"
#include "xlsb/zip_repack_helpers.h"

#ifndef FORMULON_FIXTURES_DIR
#error "FORMULON_FIXTURES_DIR must be defined by the build"
#endif

namespace formulon::io {
namespace {

using Bytes = std::vector<std::uint8_t>;

constexpr char kSstHead[] = "<sst xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">";
constexpr char kBold[] = "<r><rPr><b/><sz val=\"11\"/><rFont val=\"Arial\"/></rPr><t>beta</t></r>";
constexpr char kItalic[] = "<r><rPr><i/><sz val=\"11\"/><rFont val=\"Arial\"/></rPr><t>beta</t></r>";

std::string Entry(const Bytes& package, const char* name) {
  ZipReader zip;
  if (!zip.open(ByteSpan{package.data(), package.size()})) {
    ADD_FAILURE() << "not a package";
    return {};
  }
  auto bytes = zip.read_entry(name);
  return bytes ? std::string(bytes.value().begin(), bytes.value().end()) : std::string();
}

Workbook Load(const Bytes& package, std::size_t sax_threshold = std::numeric_limits<std::size_t>::max()) {
  auto read = internal::ReadOoxmlWithSaxThresholdForTesting(ByteSpan{package.data(), package.size()}, sax_threshold);
  EXPECT_TRUE(static_cast<bool>(read)) << (read ? "" : read.error().message());
  return read ? std::move(read.value().workbook) : Workbook::create();
}

Bytes Save(const Workbook& wb) {
  auto written = write_ooxml(wb);
  EXPECT_TRUE(static_cast<bool>(written)) << (written ? "" : written.error().message());
  return written ? std::move(written.value()) : Bytes();
}

std::string SavedStrings(const Workbook& wb) {
  return Entry(Save(wb), "xl/sharedStrings.xml");
}

/// A book whose cells A1, A2, ... hold the string items `items` in order.
Bytes PackageWithItems(const std::vector<std::string>& items) {
  Workbook wb = Workbook::create();
  std::string sst = kSstHead;
  for (std::size_t i = 0; i < items.size(); ++i) {
    wb.sheet(0).set_cell_text(static_cast<std::uint32_t>(i), 0U, "text " + std::to_string(i));
    sst += "<si>" + items[i] + "</si>";
  }
  sst += "</sst>";
  return xlsb::RepackWithEntries(Save(wb), {{"xl/sharedStrings.xml", Bytes(sst.begin(), sst.end())}});
}

const std::vector<TextRun>& RunsAt(const Workbook& wb, std::uint32_t row, std::uint32_t col, std::size_t sheet = 0U) {
  static const std::vector<TextRun> kNone;
  const Cell* cell = wb.sheet(sheet).cell_at(row, col);
  return cell == nullptr ? kNone : cell->format_runs();
}

std::string RunElements(const std::string& xml) {
  std::string out;
  for (std::size_t at = xml.find("<si><r>"); at != std::string::npos; at = xml.find("<si><r>", at + 1U)) {
    out += xml.substr(at, xml.find("</si>", at) + 5U - at);
  }
  return out;
}

std::string SstAttribute(const std::string& xml, const std::string& name) {
  const std::string key = " " + name + "=\"";
  const std::size_t at = xml.find(key);
  return at == std::string::npos ? std::string()
                                 : xml.substr(at + key.size(), xml.find('"', at + key.size()) - at - key.size());
}

TEST(CellTextRuns, ExcelBooksKeepTheirItemsAndTotals) {
  for (const char* name : {"FV.xlsx", "PV.xlsx"}) {
    SCOPED_TRACE(name);
    const Bytes source = test::read_file_bytes(std::string(FORMULON_FIXTURES_DIR) +
                                               "/../oracle/external/ironcalc/fixtures/docs/" + name);
    ASSERT_FALSE(source.empty());
    const std::string before = Entry(source, "xl/sharedStrings.xml");
    const std::string after = SavedStrings(Load(source));
    EXPECT_FALSE(RunElements(before).empty());
    EXPECT_EQ(RunElements(after), RunElements(before));
    EXPECT_EQ(SstAttribute(after, "count"), SstAttribute(before, "count"));
    EXPECT_EQ(SstAttribute(after, "uniqueCount"), SstAttribute(before, "uniqueCount"));
  }
}

/// The items a load and save of the Excel-saved book `name` writes under the profile it was saved with.
std::string ResavedItems(const std::string& name) {
  const Bytes source = test::read_file_bytes(std::string(FORMULON_FIXTURES_DIR) + "/excel/cell_text_runs/" + name);
  ReadOptions options;
  options.profile = mac_365_ja_jp_profile();
  auto read = read_ooxml(ByteSpan{source.data(), source.size()}, options);
  EXPECT_TRUE(static_cast<bool>(read)) << (read ? "" : read.error().message());
  return read ? RunElements(SavedStrings(read.value().workbook)) : std::string();
}

std::string StoredItems(const std::string& name) {
  const Bytes source = test::read_file_bytes(std::string(FORMULON_FIXTURES_DIR) + "/excel/cell_text_runs/" + name);
  return RunElements(Entry(source, "xl/sharedStrings.xml"));
}

TEST(CellTextRuns, ALaterRunWithoutAFontIsSavedWithTheCellsFont) {
  EXPECT_FALSE(StoredItems("runs.xlsx").empty());
  EXPECT_EQ(ResavedItems("runs.xlsx"), StoredItems("runs.xlsx"));
  EXPECT_EQ(ResavedItems("middle_without_font.xlsx"), StoredItems("middle_without_font_saved.xlsx"));
}

TEST(CellTextRuns, ItemsThatDifferOnlyInRunsStayApart) {
  const std::string lead = "<r><t xml:space=\"preserve\">alpha </t></r>";
  const Workbook wb = Load(PackageWithItems({lead + kBold, lead + kItalic, "<t>alpha beta</t>", lead + kBold}));
  for (std::uint32_t row = 0; row < 4U; ++row) {
    EXPECT_EQ(wb.sheet(0).cell_at(row, 0U)->cached_value.as_text(), "alpha beta");
  }
  const std::string sst = SavedStrings(wb);
  EXPECT_EQ(SstAttribute(sst, "count"), "4");
  EXPECT_EQ(SstAttribute(sst, "uniqueCount"), "3");
  EXPECT_NE(sst.find("<si>" + lead + kBold + "</si>"), std::string::npos) << sst;
  EXPECT_NE(sst.find("<si>" + lead + kItalic + "</si>"), std::string::npos) << sst;
}

TEST(CellTextRuns, OnlyAFirstRunStaysWithoutAFont) {
  const Workbook wb = Load(PackageWithItems({std::string("<r><t>one</t></r>") + kBold + "<r><t>three</t></r>"}));
  const std::vector<TextRun>& runs = RunsAt(wb, 0U, 0U);
  ASSERT_EQ(runs.size(), 3U);
  EXPECT_FALSE(runs[0].font.has_value());
  ASSERT_TRUE(runs[2].font.has_value());
  EXPECT_EQ(runs[2].font->name, wb.styles().fonts.front().name);
  EXPECT_EQ(runs[2].font->size, wb.styles().fonts.front().size);
}

TEST(CellTextRuns, ARunWithoutTextOrFontAddsNothing) {
  const Workbook wb = Load(PackageWithItems({
      "<r><t>plain</t></r>",
      std::string(kBold) + "<r><rPr><i/></rPr><t/></r>",
      "<r><rPr><b/><family val=\"x\"/></rPr><t>kept</t></r>",
  }));
  EXPECT_TRUE(RunsAt(wb, 0U, 0U).empty());
  EXPECT_EQ(RunsAt(wb, 1U, 0U).size(), 1U);
  // A font no reader accepts costs the runs, not the text.
  EXPECT_TRUE(RunsAt(wb, 2U, 0U).empty());
  EXPECT_EQ(wb.sheet(0).cell_at(2U, 0U)->cached_value.as_text(), "kept");
}

TEST(CellTextRuns, BothSheetReadersReadInlineRunsAlike) {
  const Workbook empty = Workbook::create();
  const std::string sheet =
      std::string(
          "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\""
          " xmlns:x=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetData>"
          "<row r=\"1\"><c r=\"A1\" t=\"inlineStr\"><is><t>lead </t>") +
      kBold +
      "<r><t>&amp;tail</t></r></is></c>"
      "<c r=\"B1\" t=\"inlineStr\"><x:is><x:r><x:rPr><x:color theme=\"4\" tint=\"-0.5\"/>"
      "<x:rFont x:val=\"A&amp;B\"/></x:rPr><x:t>blue</x:t></x:r></x:is></c>"
      "<c r=\"C1\" t=\"inlineStr\"><is><r><t>plain</t></r></is></c></row></sheetData></worksheet>";
  const Bytes package =
      xlsb::RepackWithEntries(Save(empty), {{"xl/worksheets/sheet1.xml", Bytes(sheet.begin(), sheet.end())}});
  const std::string dom = SavedStrings(Load(package));
  EXPECT_EQ(SavedStrings(Load(package, 0U)), dom);
  EXPECT_NE(dom.find(std::string("<si><r><t xml:space=\"preserve\">lead </t></r>") + kBold), std::string::npos) << dom;
  EXPECT_NE(dom.find("<color theme=\"4\" tint=\"-0.499984740745262\"/><rFont val=\"A&amp;B\"/></rPr><t>blue</t>"),
            std::string::npos)
      << dom;
  EXPECT_NE(dom.find("<si><t xml:space=\"preserve\">plain</t></si>"), std::string::npos) << dom;
}

// Each cell copies the runs of the one item it names, so a small file could hold far more than the load limit.
TEST(CellTextRuns, CopiesOfOneItemsRunsReachTheSheetLoadLimit) {
  constexpr std::uint32_t kCells = 10000U;
  // Letters without a pattern, which the package's compression-ratio check accepts.
  std::string letters;
  std::uint32_t state = 1U;
  for (std::size_t i = 0; i < 30000U; ++i) {
    state = state * 1103515245U + 12345U;
    letters += static_cast<char>('a' + ((state >> 16U) % 26U));
  }
  Workbook wb = Workbook::create();
  for (std::uint32_t row = 0; row < kCells; ++row) {
    wb.sheet(0).set_cell_text(row, 0U, "x");
  }
  const Bytes saved = Save(wb);
  for (const std::string& item : {"<r><t>a</t></r><r><rPr><b/></rPr><t>" + letters + "</t></r>",
                                  "<t>a</t><rPh sb=\"0\" eb=\"1\"><t>" + letters + "</t></rPh>"}) {
    const std::string sst = std::string(kSstHead) + "<si>" + item + "</si></sst>";
    const Bytes package = xlsb::RepackWithEntries(saved, {{"xl/sharedStrings.xml", Bytes(sst.begin(), sst.end())}});
    ASSERT_LT(package.size(), 200000U);
    auto read = read_ooxml(ByteSpan{package.data(), package.size()});
    ASSERT_FALSE(static_cast<bool>(read)) << item.substr(0, 20);
    EXPECT_EQ(read.error().code, FormulonErrorCode::kSecurityResourceLimit);
    EXPECT_EQ(read.error().context().rfind("part=sheet_load_bytes requested=", 0), 0U) << read.error().context();
  }
}

TEST(CellTextRuns, RunsLastAsLongAsTheText) {
  const std::string item = std::string("<r><t>a</t></r>") + kBold;
  Workbook wb = Load(PackageWithItems({item, item, item, item, item}));
  ASSERT_EQ(RunsAt(wb, 0U, 0U).size(), 2U);
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_text(0U, 0U, 0U, "abeta")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 1U, 0U, Value::number(1.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 2U, 0U, "=1")));
  for (std::uint32_t row = 0; row < 3U; ++row) {
    EXPECT_TRUE(RunsAt(wb, row, 0U).empty()) << row;
  }
  ASSERT_TRUE(static_cast<bool>(wb.copy_sheet(0U, 1U, std::nullopt)));
  EXPECT_EQ(RunsAt(wb, 4U, 0U, 1U).size(), 2U);
  ASSERT_TRUE(static_cast<bool>(wb.move_cells(0U, MergeRange{3U, 0U, 3U, 0U}, 3U, 4U)));
  EXPECT_EQ(RunsAt(wb, 3U, 4U).size(), 2U);
  EXPECT_TRUE(RunsAt(wb, 3U, 0U).empty());
  ASSERT_TRUE(static_cast<bool>(wb.copy_cells(0U, MergeRange{4U, 0U, 4U, 0U}, 4U, 4U)));
  EXPECT_EQ(RunsAt(wb, 4U, 4U).size(), 2U);
  EXPECT_EQ(RunsAt(wb, 4U, 0U).size(), 2U);
}

}  // namespace
}  // namespace formulon::io
