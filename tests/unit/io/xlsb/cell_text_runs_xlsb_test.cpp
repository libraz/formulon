//
// The formatted runs of a cell's text through .xlsb, against one book Mac Excel 365 saved in both formats.

#include <cstddef>
#include <cstdint>
#include <string>
#include <utility>
#include <vector>

#include "cell.h"
#include "excel_profile.h"
#include "gtest/gtest.h"
#include "io/ooxml_reader.h"
#include "io/ooxml_writer.h"
#include "io/xlsb/reader.h"
#include "io/xlsb/record.h"
#include "io/xlsb/rich_str.h"
#include "io/xlsb/run_fonts.h"
#include "io/xlsb/writer.h"
#include "io/zip_reader.h"
#include "sheet.h"
#include "styles.h"
#include "support/roundtrip_symmetry.h"
#include "text_run.h"
#include "utils/error.h"
#include "workbook.h"

#ifndef FORMULON_FIXTURES_DIR
#error "FORMULON_FIXTURES_DIR must be defined by the build"
#endif

namespace formulon::io::xlsb {
namespace {

using Bytes = std::vector<std::uint8_t>;

constexpr std::uint16_t kBrtBeginSst = 159;
constexpr std::uint16_t kBrtSstItem = 19;

Bytes Fixture(const std::string& name) {
  return test::read_file_bytes(std::string(FORMULON_FIXTURES_DIR) + "/excel/cell_text_runs/" + name);
}

Bytes CorpusBook(const std::string& name) {
  return test::read_file_bytes(std::string(FORMULON_FIXTURES_DIR) + "/../oracle/external/ironcalc/fixtures/docs/" +
                               name);
}

Bytes Entry(const Bytes& package, const char* name) {
  ZipReader zip;
  if (!zip.open(ByteSpan{package.data(), package.size()})) {
    ADD_FAILURE() << "not a package";
    return {};
  }
  auto bytes = zip.read_entry(name);
  EXPECT_TRUE(static_cast<bool>(bytes)) << name;
  return bytes ? std::move(bytes.value()) : Bytes();
}

Workbook LoadXlsx(const Bytes& bytes, ExcelProfile profile) {
  ReadOptions options;
  options.profile = profile;
  auto read = read_ooxml(ByteSpan{bytes.data(), bytes.size()}, options);
  EXPECT_TRUE(static_cast<bool>(read)) << (read ? "" : read.error().message());
  return read ? std::move(read.value().workbook) : Workbook::create();
}

Workbook LoadXlsb(const Bytes& bytes, ExcelProfile profile) {
  ReadOptions options;
  options.profile = profile;
  auto read = read_xlsb(ByteSpan{bytes.data(), bytes.size()}, options);
  EXPECT_TRUE(static_cast<bool>(read)) << (read ? "" : read.error().message());
  return read ? std::move(read.value().workbook) : Workbook::create();
}

Bytes SaveXlsb(const Workbook& wb) {
  auto written = write_xlsb(wb);
  EXPECT_TRUE(static_cast<bool>(written)) << (written ? "" : written.error().message());
  return written ? std::move(written.value()) : Bytes();
}

/// The `<si>` items with runs that a save as .xlsx writes.
std::string XlsxItems(const Workbook& wb) {
  auto written = write_ooxml(wb);
  EXPECT_TRUE(static_cast<bool>(written)) << (written ? "" : written.error().message());
  if (!written) {
    return {};
  }
  const Bytes part = Entry(written.value(), "xl/sharedStrings.xml");
  const std::string xml(part.begin(), part.end());
  std::string out;
  for (std::size_t at = xml.find("<si><r>"); at != std::string::npos; at = xml.find("<si><r>", at + 1U)) {
    out += xml.substr(at, xml.find("</si>", at) + 5U - at);
  }
  return out;
}

struct StringTable {
  Bytes totals;
  std::vector<RichStr> items;
};

StringTable TableOf(const Bytes& package) {
  StringTable out;
  const Bytes part = Entry(package, "xl/sharedStrings.bin");
  ByteSpan cursor{part.data(), part.size()};
  while (cursor.size != 0U) {
    auto rec = read_record(cursor);
    if (!rec) {
      ADD_FAILURE() << rec.error().message();
      return out;
    }
    ByteSpan payload = rec.value().payload;
    if (rec.value().type == kBrtBeginSst) {
      out.totals.assign(payload.data, payload.data + payload.size);
    } else if (rec.value().type == kBrtSstItem) {
      auto item = read_rich_str(payload);
      EXPECT_TRUE(static_cast<bool>(item));
      if (item) {
        out.items.push_back(std::move(item.value()));
      }
    }
  }
  return out;
}

TEST(CellTextRunsXlsb, BothFormatsOfOneBookHoldTheSameRuns) {
  const ExcelProfile ja = mac_365_ja_jp_profile();
  const std::string items = XlsxItems(LoadXlsx(Fixture("runs.xlsx"), ja));
  ASSERT_FALSE(items.empty());
  EXPECT_EQ(XlsxItems(LoadXlsb(Fixture("runs.xlsb"), ja)), items);
  const Bytes converted = SaveXlsb(LoadXlsx(Fixture("runs.xlsx"), ja));
  EXPECT_EQ(XlsxItems(LoadXlsb(converted, ja)), items);
  EXPECT_EQ(XlsxItems(LoadXlsb(SaveXlsb(LoadXlsb(Fixture("runs.xlsb"), ja)), ja)), items);

  const StringTable excel = TableOf(Fixture("runs.xlsb"));
  const StringTable ours = TableOf(converted);
  EXPECT_EQ(ours.totals, excel.totals);
  ASSERT_EQ(ours.items.size(), excel.items.size());
  for (std::size_t i = 0; i < ours.items.size(); ++i) {
    EXPECT_EQ(ours.items[i].text, excel.items[i].text);
    // A first run without a font has no entry.
    ASSERT_EQ(ours.items[i].runs.size(), excel.items[i].runs.size());
    for (std::size_t k = 0; k < ours.items[i].runs.size(); ++k) {
      EXPECT_EQ(ours.items[i].runs[k].ich, excel.items[i].runs[k].ich);
    }
  }
}

TEST(CellTextRunsXlsb, TheTableTotalsAreTheOnesOfTheXlsx) {
  for (const char* name : {"FV.xlsx", "PV.xlsx"}) {
    SCOPED_TRACE(name);
    const Workbook wb = LoadXlsx(CorpusBook(name), win_365_en_us_profile());
    const Bytes saved = SaveXlsb(wb);
    // Excel's string table states count="15" uniqueCount="14" in both books.
    EXPECT_EQ(TableOf(saved).totals, (Bytes{15U, 0U, 0U, 0U, 14U, 0U, 0U, 0U}));
    EXPECT_EQ(XlsxItems(LoadXlsb(saved, win_365_en_us_profile())), XlsxItems(wb));
  }
}

TEST(CellTextRunsXlsb, ARunLinkedToTheThemeFollowsTheProfile) {
  for (const ExcelProfile profile : {mac_365_ja_jp_profile(), mac_365_en_us_profile()}) {
    const Workbook wb = LoadXlsx(Fixture("runs.xlsx"), profile);
    const Cell* cell = wb.sheet(0).cell_at(0U, 0U);
    ASSERT_NE(cell, nullptr);
    ASSERT_EQ(cell->format_runs().size(), 3U);
    ASSERT_TRUE(cell->format_runs()[2].font.has_value());
    EXPECT_EQ(cell->format_runs()[2].font->name, wb.styles().fonts.front().name);
  }
}

TEST(CellTextRunsXlsb, TextAheadOfTheFirstEntryIsARunWithoutAFont) {
  RichStr str;
  str.text = "alpha beta";
  str.runs = {StrRun{6U, 0U}, StrRun{8U, 9U}};
  FontRecord font;
  font.name = "Arial";
  const std::vector<TextRun> runs = text_runs_of(str, {font});
  ASSERT_EQ(runs.size(), 3U);
  EXPECT_EQ(runs[0].text, "alpha ");
  EXPECT_FALSE(runs[0].font.has_value());
  EXPECT_EQ(runs[1].text, "be");
  ASSERT_TRUE(runs[1].font.has_value());
  EXPECT_EQ(runs[1].font->name, "Arial");
  // An index outside the table names no font.
  EXPECT_EQ(runs[2].text, "ta");
  EXPECT_FALSE(runs[2].font.has_value());
}

TEST(CellTextRunsXlsb, ARunPastTheOffsetFieldRefusesTheSave) {
  for (const std::size_t start : {std::size_t{0xFFFFU}, std::size_t{0x10000U}}) {
    Workbook wb = Workbook::create();
    TextRun lead;
    lead.text = std::string(start, 'a');
    TextRun bold;
    bold.text = "b";
    bold.font = wb.styles().fonts.front();
    bold.font->has_bold = true;
    bold.font->bold = true;
    wb.sheet(0).set_cell_text(0U, 0U, lead.text + bold.text);
    wb.sheet(0).set_cell_format_runs(0U, 0U, {lead, bold});
    auto saved = write_xlsb(wb);
    EXPECT_EQ(static_cast<bool>(saved), start == 0xFFFFU);
    if (!saved) {
      EXPECT_EQ(saved.error().code, FormulonErrorCode::kIoFeatureNotWritable);
      EXPECT_NE(saved.error().context().find("kind=cell_rich_text"), std::string::npos) << saved.error().context();
    }
  }
}

}  // namespace
}  // namespace formulon::io::xlsb
