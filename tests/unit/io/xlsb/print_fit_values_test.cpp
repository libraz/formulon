// BrtPageSetup fit-to-page values and the BrtWsProp fit bit as Excel 16.115 saves them
// (tests/fixtures/excel/xlsbprint/fit_*): fitToWidth / fitToHeight keep any value, 0 included, independent of
// fitToPage, which alone sets bit 0 of BrtWsProp's second byte. The other `<sheetPr>` members BrtWsProp carries
// are pinned against Excel's saves in tests/fixtures/excel/xlsbsheetpr/.

#include <cstddef>
#include <cstdint>
#include <cstdio>
#include <map>
#include <optional>
#include <string>
#include <utility>
#include <vector>

#include "gtest/gtest.h"
#include "io/ooxml_reader.h"
#include "io/ooxml_writer.h"
#include "io/xlsb/reader.h"
#include "io/xlsb/record.h"
#include "io/xlsb/record_ids.h"
#include "io/xlsb/record_writer.h"
#include "io/xlsb/writer.h"
#include "io/zip_reader.h"
#include "workbook.h"
#include "writer_test_helpers.h"
#include "zip_repack_helpers.h"

#ifndef FORMULON_FIXTURES_DIR
#error "FORMULON_FIXTURES_DIR must be defined by the build"
#endif

namespace formulon {
namespace io {
namespace xlsb {
namespace {

using Bytes = std::vector<std::uint8_t>;

constexpr std::size_t kPageSetupSize = 38U;
constexpr std::size_t kFitWidthOffset = 24U;
constexpr std::size_t kFitHeightOffset = 28U;
constexpr std::size_t kWsPropFlagsHighByte = 1U;
constexpr std::uint8_t kFitToPageBit = 0x01U;

struct FitCase {
  const char* name;
  std::uint32_t width;
  std::uint32_t height;
  bool fit_to_page;
};

// P2 2x3 + fitToPage, P3 0x0 + fitToPage, P4 1x0 + fitToPage, P8 2x3 without fitToPage.
const FitCase kCases[] = {{"p2", 2U, 3U, true}, {"p3", 0U, 0U, true}, {"p4", 1U, 0U, true}, {"p8", 2U, 3U, false}};

Bytes ReadFile(const std::string& path) {
  Bytes out;
  FILE* f = std::fopen(path.c_str(), "rb");
  if (f == nullptr) {
    ADD_FAILURE() << "could not open fixture: " << path;
    return out;
  }
  std::fseek(f, 0, SEEK_END);
  const long size = std::ftell(f);
  std::fseek(f, 0, SEEK_SET);
  out.resize(size > 0 ? static_cast<std::size_t>(size) : 0U);
  if (std::fread(out.data(), 1, out.size(), f) != out.size()) {
    ADD_FAILURE() << "short read on fixture: " << path;
  }
  std::fclose(f);
  return out;
}

Bytes Fixture(const std::string& name, const char* ext) {
  return ReadFile(std::string(FORMULON_FIXTURES_DIR) + "/excel/xlsbprint/fit_" + name + ext);
}

/// The payload of the first record of `type` in sheet1.bin; empty (with a failure) when absent.
Bytes FirstRecord(const Bytes& package, std::uint16_t type) {
  ZipReader zip;
  EXPECT_TRUE(static_cast<bool>(zip.open(SpanOf(package))));
  auto part = zip.read_entry("xl/worksheets/sheet1.bin");
  EXPECT_TRUE(static_cast<bool>(part));
  if (part) {
    for (const FramedRecord& rec : split_records(part.value())) {
      if (rec.type == type) {
        return Bytes(rec.payload.data, rec.payload.data + rec.payload.size);
      }
    }
  }
  ADD_FAILURE() << "no record " << type;
  return Bytes{};
}

std::uint32_t U32At(const Bytes& payload, std::size_t offset) {
  if (payload.size() < offset + 4U) {
    ADD_FAILURE() << "payload too short for offset " << offset;
    return 0xFFFFFFFFU;
  }
  return static_cast<std::uint32_t>(payload[offset]) | (static_cast<std::uint32_t>(payload[offset + 1U]) << 8U) |
         (static_cast<std::uint32_t>(payload[offset + 2U]) << 16U) |
         (static_cast<std::uint32_t>(payload[offset + 3U]) << 24U);
}

bool FitBit(const Bytes& package) {
  const Bytes ws_prop = FirstRecord(package, static_cast<std::uint16_t>(XlsbRecordType::BrtWsProp));
  return ws_prop.size() > kWsPropFlagsHighByte && (ws_prop[kWsPropFlagsHighByte] & kFitToPageBit) != 0U;
}

void ExpectFit(const Bytes& package, const FitCase& c) {
  const Bytes setup = FirstRecord(package, kBrtPageSetup);
  ASSERT_EQ(setup.size(), kPageSetupSize);
  EXPECT_EQ(U32At(setup, kFitWidthOffset), c.width);
  EXPECT_EQ(U32At(setup, kFitHeightOffset), c.height);
  EXPECT_EQ(FitBit(package), c.fit_to_page);
}

TEST(XlsbPrintFitValues, ExcelFixturesCarryTheMeasuredValues) {
  for (const FitCase& c : kCases) {
    SCOPED_TRACE(c.name);
    ExpectFit(Fixture(c.name, ".xlsb"), c);
  }
}

TEST(XlsbPrintFitValues, ModelBuiltSheetWritesTheValues) {
  for (const FitCase& c : kCases) {
    SCOPED_TRACE(c.name);
    Workbook wb = Workbook::create();
    SheetPrintSettings& print = wb.sheet(0).mutable_print_settings();
    print.page_setup_xml =
        "<pageSetup fitToWidth=\"" + std::to_string(c.width) + "\" fitToHeight=\"" + std::to_string(c.height) + "\"/>";
    if (c.fit_to_page) {
      print.sheet_pr_xml = "<sheetPr><pageSetUpPr fitToPage=\"1\"/></sheetPr>";
    }
    auto saved = write_xlsb_with_result(wb);
    ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
    ExpectFit(saved.value().bytes, c);
  }
}

// Excel stores no page setup for a worksheet that declines the printer defaults.
TEST(XlsbPrintFitValues, DeclinedPrinterDefaultsStoreNoPageSetup) {
  const struct {
    const char* attributes;
    bool stored;
  } cases[] = {
      {"usePrinterDefaults=\"0\"", false},
      {"paperSize=\"9\" orientation=\"landscape\" usePrinterDefaults=\"0\"", false},
      {"paperSize=\"9\" orientation=\"landscape\" usePrinterDefaults=\"0\" horizontalDpi=\"300\" verticalDpi=\"300\" "
       "copies=\"2\"",
       false},
      {"usePrinterDefaults=\"0\" scale=\"70\"", false},
      {"usePrinterDefaults=\"0\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" "
       "r:id=\"rId1\"",
       false},
      {"paperSize=\"9\" orientation=\"landscape\" usePrinterDefaults=\"1\"", true},
      {"paperSize=\"9\" orientation=\"landscape\" copies=\"0\"", true},
  };
  for (const auto& c : cases) {
    SCOPED_TRACE(c.attributes);
    Workbook wb = Workbook::create();
    wb.sheet(0).mutable_print_settings().page_setup_xml = "<pageSetup " + std::string(c.attributes) + "/>";
    auto saved = write_xlsb_with_result(wb);
    ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
    ZipReader zip;
    ASSERT_TRUE(static_cast<bool>(zip.open(SpanOf(saved.value().bytes))));
    auto part = zip.read_entry("xl/worksheets/sheet1.bin");
    ASSERT_TRUE(static_cast<bool>(part));
    bool stored = false;
    for (const FramedRecord& rec : split_records(part.value())) {
      stored = stored || rec.type == kBrtPageSetup;
    }
    EXPECT_EQ(stored, c.stored);
  }
}

// The payloads and the elements are Mac Excel 365's: an attribute it keeps beside a declined default stores the page
// setup, without the paper, orientation and scale.
TEST(XlsbPrintFitValues, DeclinedPrinterDefaultsKeepTheOtherAttributes) {
  const struct {
    const char* attributes;
    std::uint32_t first_page;
    std::uint32_t width;
    std::uint32_t height;
    std::uint8_t flags_low;
    std::uint8_t flags_high;
    const char* leading;
    const char* trailing;
  } cases[] = {
      {"blackAndWhite=\"1\"", 1U, 1U, 1U, 0x0CU, 0U, "", " blackAndWhite=\"1\""},
      {"draft=\"1\"", 1U, 1U, 1U, 0x14U, 0U, "", " draft=\"1\""},
      {"firstPageNumber=\"3\" useFirstPageNumber=\"1\"", 3U, 1U, 1U, 0x84U, 0U, " firstPageNumber=\"3\"",
       " useFirstPageNumber=\"1\""},
      {"fitToWidth=\"2\"", 1U, 2U, 1U, 0x04U, 0U, " fitToWidth=\"2\"", ""},
      {"fitToHeight=\"0\"", 1U, 1U, 0U, 0x04U, 0U, " fitToHeight=\"0\"", ""},
      {"cellComments=\"atEnd\"", 1U, 1U, 1U, 0x24U, 1U, "", " cellComments=\"atEnd\""},
      {"errors=\"blank\"", 1U, 1U, 1U, 0x04U, 2U, "", " errors=\"blank\""},
      {"pageOrder=\"overThenDown\"", 1U, 1U, 1U, 0x05U, 0U, " pageOrder=\"overThenDown\"", ""},
      {"paperSize=\"9\" orientation=\"landscape\" scale=\"70\" blackAndWhite=\"1\"", 1U, 1U, 1U, 0x0CU, 0U, "",
       " blackAndWhite=\"1\""},
  };
  for (const auto& c : cases) {
    SCOPED_TRACE(c.attributes);
    Workbook wb = Workbook::create();
    wb.sheet(0).mutable_print_settings().page_setup_xml =
        "<pageSetup usePrinterDefaults=\"0\" " + std::string(c.attributes) + "/>";
    Bytes expected(20U, 0U);
    for (const std::uint32_t field : {c.first_page, c.width, c.height}) {
      expected.insert(expected.end(), {static_cast<std::uint8_t>(field), 0U, 0U, 0U});
    }
    expected.insert(expected.end(), {c.flags_low, c.flags_high, 0xFFU, 0xFFU, 0xFFU, 0xFFU});
    auto saved = write_xlsb_with_result(wb);
    ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
    EXPECT_EQ(FirstRecord(saved.value().bytes, kBrtPageSetup), expected);
    auto loaded = read_xlsb(SpanOf(saved.value().bytes));
    ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
    EXPECT_EQ(loaded.value().workbook.sheet(0).print_settings().page_setup_xml,
              "<pageSetup paperSize=\"0\" scale=\"0\"" + std::string(c.leading) +
                  " orientation=\"portrait\" usePrinterDefaults=\"0\"" + c.trailing +
                  " horizontalDpi=\"0\" verticalDpi=\"0\" copies=\"0\"/>");
    auto resaved = write_xlsb_with_result(loaded.value().workbook);
    ASSERT_TRUE(static_cast<bool>(resaved)) << resaved.error().message();
    EXPECT_EQ(FirstRecord(resaved.value().bytes, kBrtPageSetup), expected);
  }
}

TEST(XlsbPrintFitValues, ExcelXlsxReadsIntoTheModelAndSavesExcelsBytes) {
  for (const FitCase& c : kCases) {
    SCOPED_TRACE(c.name);
    auto loaded = read_ooxml(SpanOf(Fixture(c.name, ".xlsx")));
    ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
    const PageSetup& setup = loaded.value().workbook.sheet(0).print_settings().page_setup;
    EXPECT_EQ(setup.fit_to_width, c.width);
    EXPECT_EQ(setup.fit_to_height, c.height);
    EXPECT_EQ(setup.fit_to_page, c.fit_to_page);

    auto saved = write_xlsb_with_result(loaded.value().workbook);
    ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
    ExpectFit(saved.value().bytes, c);
    EXPECT_EQ(FirstRecord(saved.value().bytes, kBrtPageSetup), FirstRecord(Fixture(c.name, ".xlsb"), kBrtPageSetup));
  }
}

TEST(XlsbPrintFitValues, ExcelXlsbResaveKeepsPageSetupBytesAndFitBit) {
  for (const FitCase& c : kCases) {
    SCOPED_TRACE(c.name);
    const Bytes excel = Fixture(c.name, ".xlsb");
    auto loaded = read_xlsb(SpanOf(excel));
    ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
    auto saved = write_xlsb_with_result(loaded.value().workbook);
    ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
    EXPECT_EQ(FirstRecord(saved.value().bytes, kBrtPageSetup), FirstRecord(excel, kBrtPageSetup));
    EXPECT_EQ(FitBit(saved.value().bytes), c.fit_to_page);
    EXPECT_EQ(FirstRecord(saved.value().bytes, static_cast<std::uint16_t>(XlsbRecordType::BrtWsProp)),
              FirstRecord(excel, static_cast<std::uint16_t>(XlsbRecordType::BrtWsProp)));
  }
}

/// The page-setup fields the introspection API reports.
void ExpectSamePageSetup(const SheetPrintSettings& got, const SheetPrintSettings& want) {
  EXPECT_EQ(got.page_setup_xml, want.page_setup_xml);
  EXPECT_EQ(got.page_setup.fit_to_page, want.page_setup.fit_to_page);
  EXPECT_EQ(got.page_setup.fit_to_width, want.page_setup.fit_to_width);
  EXPECT_EQ(got.page_setup.fit_to_height, want.page_setup.fit_to_height);
  EXPECT_EQ(got.page_setup.orientation, want.page_setup.orientation);
  EXPECT_EQ(got.page_setup.scale, want.page_setup.scale);
  EXPECT_EQ(got.page_setup.paper_size, want.page_setup.paper_size);
}

TEST(XlsbPrintFitValues, ExcelXlsbLoadsThePageSetupOfItsXlsxTwinThroughEitherSave) {
  for (const FitCase& c : kCases) {
    SCOPED_TRACE(c.name);
    auto twin = read_ooxml(SpanOf(Fixture(c.name, ".xlsx")));
    ASSERT_TRUE(static_cast<bool>(twin)) << twin.error().message();
    const SheetPrintSettings& want = twin.value().workbook.sheet(0).print_settings();
    auto loaded = read_xlsb(SpanOf(Fixture(c.name, ".xlsb")));
    ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
    const Workbook& wb = loaded.value().workbook;
    ExpectSamePageSetup(wb.sheet(0).print_settings(), want);

    auto as_xlsx = write_ooxml(wb);
    ASSERT_TRUE(static_cast<bool>(as_xlsx)) << as_xlsx.error().message();
    auto from_xlsx = read_ooxml(SpanOf(as_xlsx.value()));
    ASSERT_TRUE(static_cast<bool>(from_xlsx)) << from_xlsx.error().message();
    ExpectSamePageSetup(from_xlsx.value().workbook.sheet(0).print_settings(), want);

    auto as_xlsb = write_xlsb_with_result(wb);
    ASSERT_TRUE(static_cast<bool>(as_xlsb)) << as_xlsb.error().message();
    auto from_xlsb = read_xlsb(SpanOf(as_xlsb.value().bytes));
    ASSERT_TRUE(static_cast<bool>(from_xlsb)) << from_xlsb.error().message();
    ExpectSamePageSetup(from_xlsb.value().workbook.sheet(0).print_settings(), want);
  }
}

TEST(XlsbPrintFitValues, ModelBuiltFitSurvivesAnXlsbRoundTrip) {
  Workbook wb = Workbook::create();
  SheetPrintSettings& print = wb.sheet(0).mutable_print_settings();
  print.page_setup_xml = "<pageSetup fitToWidth=\"2\" fitToHeight=\"3\" orientation=\"portrait\"/>";
  print.page_setup.fit_to_width = 2U;
  print.page_setup.fit_to_height = 3U;
  print.page_setup.orientation = Orientation::kPortrait;
  print.sheet_pr_xml = "<sheetPr><pageSetUpPr fitToPage=\"1\"/></sheetPr>";
  print.page_setup.fit_to_page = true;
  auto saved = write_xlsb_with_result(wb);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
  auto loaded = read_xlsb(SpanOf(saved.value().bytes));
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
  ExpectSamePageSetup(loaded.value().workbook.sheet(0).print_settings(), wb.sheet(0).print_settings());
}

// A paper stated by its height and width has no BrtPageSetup field, so the save reports the setting it leaves out.
TEST(XlsbPrintFitValues, PaperStatedBySizeIsReportedAsDeferred) {
  for (const auto& [xml, deferred] :
       {std::pair<const char*, std::uint32_t>{"<pageSetup orientation=\"landscape\"/>", 0U},
        {"<pageSetup paperHeight=\"297mm\" paperWidth=\"210mm\" orientation=\"landscape\"/>", 1U}}) {
    SCOPED_TRACE(xml);
    Workbook wb = Workbook::create();
    wb.sheet(0).mutable_print_settings().page_setup_xml = xml;
    wb.sheet(0).mutable_print_settings().page_setup.orientation = Orientation::kLandscape;
    auto saved = write_xlsb_with_result(wb);
    ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
    EXPECT_EQ(saved.value().diagnostics.deferred_feature_count, deferred);
  }
}

/// `package` with sheet1's BrtPageSetup payload replaced by `edit(payload)`.
template <typename Edit>
Bytes WithPageSetup(const Bytes& package, Edit edit) {
  ZipReader zip;
  EXPECT_TRUE(static_cast<bool>(zip.open(SpanOf(package))));
  auto part = zip.read_entry("xl/worksheets/sheet1.bin");
  EXPECT_TRUE(static_cast<bool>(part));
  Bytes sheet;
  if (part) {
    const Bytes& src = part.value();
    for (const FramedRecord& rec : split_records(src)) {
      if (rec.type == kBrtPageSetup) {
        emit_record(sheet, kBrtPageSetup, edit(Bytes(rec.payload.data, rec.payload.data + rec.payload.size)));
      } else {
        sheet.insert(sheet.end(), src.begin() + static_cast<std::ptrdiff_t>(rec.begin),
                     src.begin() + static_cast<std::ptrdiff_t>(rec.end));
      }
    }
  }
  return RepackWithEntries(package, {{"xl/worksheets/sheet1.bin", sheet}});
}

TEST(XlsbPrintFitValues, PageSetupHoldingMoreIsAdoptedAndStaysPassThrough) {
  constexpr std::size_t kFlagsOffset = 32U;
  constexpr std::uint8_t kNoOrientationBit = 0x40U;
  const Bytes excel = Fixture("p8", ".xlsb");
  const Bytes with_flag = WithPageSetup(excel, [](Bytes payload) {
    payload[kFlagsOffset] |= kNoOrientationBit;
    return payload;
  });
  const Bytes with_rel_id = WithPageSetup(excel, [](Bytes payload) {
    payload.resize(kFlagsOffset + 2U);
    emit_xlnullablewidestring(payload, std::optional<std::string_view>("rId1"));
    return payload;
  });
  auto plain = read_xlsb(SpanOf(excel));
  ASSERT_TRUE(static_cast<bool>(plain)) << plain.error().message();
  const PageSetup& stated = plain.value().workbook.sheet(0).print_settings().page_setup;
  for (const Bytes* source : {&with_flag, &with_rel_id}) {
    auto loaded = read_xlsb(SpanOf(*source));
    ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
    const SheetPrintSettings& print = loaded.value().workbook.sheet(0).print_settings();
    EXPECT_FALSE(print.page_setup_xml.empty());
    EXPECT_EQ(print.page_setup.fit_to_width, stated.fit_to_width);
    EXPECT_EQ(print.page_setup.fit_to_height, stated.fit_to_height);
    EXPECT_EQ(print.page_setup.scale, stated.scale);
    EXPECT_EQ(print.page_setup.paper_size, stated.paper_size);
    auto saved = write_xlsb_with_result(loaded.value().workbook);
    ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
    EXPECT_EQ(FirstRecord(saved.value().bytes, kBrtPageSetup), FirstRecord(*source, kBrtPageSetup));
  }
}

/// An Excel-saved `.xlsx` / `.xlsb` pair and the `<sheetPr>` Excel wrote in the `.xlsx`.
struct SheetPrCase {
  const char* name;
  const char* sheet_pr;
};

// Each boolean member sits in its own BrtWsProp flag bit and syncRef is the 0-based rwSync / colSync. p7's source
// stated enableFormatConditionsCalculation="0", which Excel dropped on open.
const SheetPrCase kSheetPrCases[] = {
    {"p1_summary_below", "<sheetPr><outlinePr summaryBelow=\"0\"/></sheetPr>"},
    {"p2_summary_right", "<sheetPr><outlinePr summaryRight=\"0\"/></sheetPr>"},
    {"p3_unpublished", "<sheetPr published=\"0\"/>"},
    {"p4_no_auto_breaks", "<sheetPr><pageSetUpPr autoPageBreaks=\"0\"/></sheetPr>"},
    {"p5_transition", "<sheetPr transitionEvaluation=\"1\" transitionEntry=\"1\"/>"},
    {"p6_sync", "<sheetPr syncHorizontal=\"1\" syncVertical=\"1\" syncRef=\"C5\"/>"},
    {"p7_no_cf_calc", ""},
    {"p8_sync_h_only", "<sheetPr syncHorizontal=\"1\" syncRef=\"B3\"/>"},
    {"p9_all",
     "<sheetPr syncHorizontal=\"1\" syncVertical=\"1\" syncRef=\"D7\" transitionEvaluation=\"1\" "
     "transitionEntry=\"1\" published=\"0\" codeName=\"Probe\"><outlinePr applyStyles=\"1\" summaryBelow=\"0\" "
     "summaryRight=\"0\" showOutlineSymbols=\"0\"/><pageSetUpPr autoPageBreaks=\"0\" fitToPage=\"1\"/></sheetPr>"},
};

Bytes SheetPrFixture(const SheetPrCase& c, const char* ext) {
  return ReadFile(std::string(FORMULON_FIXTURES_DIR) + "/excel/xlsbsheetpr/" + c.name + ext);
}

Bytes WsProp(const Bytes& package) {
  return FirstRecord(package, static_cast<std::uint16_t>(XlsbRecordType::BrtWsProp));
}

TEST(XlsbSheetPrFlags, ExcelXlsbReadsAsItsXlsxTwinSpellsSheetPr) {
  for (const SheetPrCase& c : kSheetPrCases) {
    SCOPED_TRACE(c.name);
    auto twin = read_ooxml(SpanOf(SheetPrFixture(c, ".xlsx")));
    ASSERT_TRUE(static_cast<bool>(twin)) << twin.error().message();
    EXPECT_EQ(twin.value().workbook.sheet(0).print_settings().sheet_pr_xml, c.sheet_pr);
    auto loaded = read_xlsb(SpanOf(SheetPrFixture(c, ".xlsb")));
    ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
    EXPECT_EQ(loaded.value().workbook.sheet(0).print_settings().sheet_pr_xml, c.sheet_pr);
  }
}

TEST(XlsbSheetPrFlags, ExcelXlsxSavesExcelsWsPropBytes) {
  for (const SheetPrCase& c : kSheetPrCases) {
    SCOPED_TRACE(c.name);
    auto loaded = read_ooxml(SpanOf(SheetPrFixture(c, ".xlsx")));
    ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
    auto saved = write_xlsb_with_result(loaded.value().workbook);
    ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
    EXPECT_EQ(WsProp(saved.value().bytes), WsProp(SheetPrFixture(c, ".xlsb")));
  }
}

TEST(XlsbSheetPrFlags, ExcelXlsbResaveKeepsWsPropBytes) {
  for (const SheetPrCase& c : kSheetPrCases) {
    SCOPED_TRACE(c.name);
    const Bytes excel = SheetPrFixture(c, ".xlsb");
    auto loaded = read_xlsb(SpanOf(excel));
    ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
    auto saved = write_xlsb_with_result(loaded.value().workbook);
    ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
    EXPECT_EQ(WsProp(saved.value().bytes), WsProp(excel));
  }
}

TEST(XlsbSheetPrFlags, ModelBuiltSheetPrSavesExcelsWsPropBytes) {
  // The sources as written before Excel opened them, enableFormatConditionsCalculation included.
  const SheetPrCase sources[] = {
      {"p7_no_cf_calc", "<sheetPr enableFormatConditionsCalculation=\"0\"/>"},
      {"p9_all",
       "<sheetPr syncHorizontal=\"1\" syncVertical=\"1\" syncRef=\"D7\" transitionEvaluation=\"1\" "
       "transitionEntry=\"1\" published=\"0\" codeName=\"Probe\" enableFormatConditionsCalculation=\"0\">"
       "<outlinePr applyStyles=\"1\" summaryBelow=\"0\" summaryRight=\"0\" showOutlineSymbols=\"0\"/>"
       "<pageSetUpPr autoPageBreaks=\"0\" fitToPage=\"1\"/></sheetPr>"},
  };
  for (const SheetPrCase& c : sources) {
    SCOPED_TRACE(c.name);
    Workbook wb = Workbook::create();
    wb.sheet(0).mutable_print_settings().sheet_pr_xml = c.sheet_pr;
    auto saved = write_xlsb_with_result(wb);
    ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
    EXPECT_EQ(WsProp(saved.value().bytes), WsProp(SheetPrFixture(c, ".xlsb")));
  }
}

}  // namespace
}  // namespace xlsb
}  // namespace io
}  // namespace formulon
