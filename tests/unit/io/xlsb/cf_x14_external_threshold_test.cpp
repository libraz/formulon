//
// Conditional-format thresholds naming another workbook, saved as xlsb, against Excel's saves (Mac 16.115; the
// source book present or absent gives the same bytes). A cell threshold loads as that book's `#REF!` and is written
// as Excel writes it, a PtgRefErr3d through the link's XTI; Excel also keeps the original coordinates in the
// token's unused bytes, which the engine writes from the `#REF!` text. A defined-name threshold is refused: Excel
// keeps it a live PtgNameX, adds a legacy block for a data bar, and cuts the link part's cache to the cells the
// formulas name, none of which is modelled. A `#REF!` qualified by a sheet of this book (Mac 16.118) is a
// PtgRefErr3d on that sheet with a zero location, in a rule and in a validation alike.

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <cstdio>
#include <string>
#include <utility>
#include <vector>

#include "gtest/gtest.h"
#include "io/ooxml_reader.h"
#include "io/xlsb/record.h"
#include "io/xlsb/writer.h"
#include "io/zip_reader.h"
#include "sheet.h"
#include "utils/error.h"
#include "workbook.h"

#ifndef FORMULON_FIXTURES_DIR
#error "FORMULON_FIXTURES_DIR must be defined by the build"
#endif

namespace formulon {
namespace io {
namespace {

constexpr std::uint16_t kBrtCfvo14 = 1050U;
constexpr std::uint16_t kBrtCfRule14 = 1048U;
constexpr std::uint16_t kBrtDVal14 = 1053U;

std::vector<std::uint8_t> ReadFixture(const std::string& name, const char* dir = "cf_x14_external_threshold") {
  const std::string path = std::string(FORMULON_FIXTURES_DIR) + "/excel/" + dir + "/" + name;
  std::vector<std::uint8_t> out;
  FILE* file = std::fopen(path.c_str(), "rb");
  if (file == nullptr) {
    ADD_FAILURE() << "could not open fixture: " << path;
    return out;
  }
  std::fseek(file, 0, SEEK_END);
  const long size = std::ftell(file);
  std::fseek(file, 0, SEEK_SET);
  out.resize(size > 0 ? static_cast<std::size_t>(size) : 0U);
  if (std::fread(out.data(), 1, out.size(), file) != out.size()) {
    ADD_FAILURE() << "short read on fixture: " << path;
    out.clear();
  }
  std::fclose(file);
  return out;
}

Expected<std::vector<std::uint8_t>, Error> SaveXlsb(const std::string& fixture,
                                                    const char* dir = "cf_x14_external_threshold") {
  const std::vector<std::uint8_t> bytes = ReadFixture(fixture, dir);
  auto read = read_ooxml(ByteSpan{bytes.data(), bytes.size()});
  EXPECT_TRUE(static_cast<bool>(read)) << fixture;
  if (!read) {
    return xlsb::write_xlsb(Workbook::create_empty());
  }
  return xlsb::write_xlsb(read.value().workbook);
}

// The BrtCFVO14 payloads of the first sheet, with the six unused bytes of a PtgRefErr3d threshold cleared.
std::vector<std::vector<std::uint8_t>> Cfvo14Records(const std::vector<std::uint8_t>& package) {
  ZipReader zip;
  EXPECT_TRUE(static_cast<bool>(zip.open(ByteSpan{package.data(), package.size()})));
  auto entry = zip.read_entry("xl/worksheets/sheet1.bin");
  EXPECT_TRUE(static_cast<bool>(entry));
  std::vector<std::vector<std::uint8_t>> out;
  if (!entry) {
    return out;
  }
  // FRT header, formula count, item flags, cce and cb come before the rgce.
  constexpr std::size_t kRgceAt = 20U;
  constexpr std::uint8_t kPtgRefErr3d = 0x5CU;
  constexpr std::size_t kUnusedAt = kRgceAt + 3U;
  constexpr std::size_t kUnusedBytes = 6U;
  for (const xlsb::FramedRecord& rec : xlsb::split_records(entry.value())) {
    if (rec.type != kBrtCfvo14) {
      continue;
    }
    std::vector<std::uint8_t> payload(rec.payload.data, rec.payload.data + rec.payload.size);
    if (payload.size() > kUnusedAt + kUnusedBytes && payload[kRgceAt] == kPtgRefErr3d) {
      std::fill_n(payload.begin() + kUnusedAt, kUnusedBytes, std::uint8_t{0});
    }
    out.push_back(std::move(payload));
  }
  return out;
}

// The first formula of each `type` record on the first sheet: its cce, the second formula's cce and the rgce. A
// rule's formula count sits after its type, template and priority; a validation's after nine header fields.
std::vector<std::vector<std::uint8_t>> FirstFormulas(const std::vector<std::uint8_t>& package, std::uint16_t type) {
  ZipReader zip;
  EXPECT_TRUE(static_cast<bool>(zip.open(ByteSpan{package.data(), package.size()})));
  auto entry = zip.read_entry("xl/worksheets/sheet1.bin");
  EXPECT_TRUE(static_cast<bool>(entry));
  std::vector<std::vector<std::uint8_t>> out;
  if (!entry) {
    return out;
  }
  const std::size_t cce_at = type == kBrtCfRule14 ? 12U : 40U;
  for (const xlsb::FramedRecord& rec : xlsb::split_records(entry.value())) {
    if (rec.type != type || rec.payload.size < cce_at + 8U) {
      continue;
    }
    const std::uint8_t* at = rec.payload.data + cce_at;
    const std::size_t cce = static_cast<std::size_t>(at[0]) | (static_cast<std::size_t>(at[1]) << 8U);
    const std::size_t end = std::min(rec.payload.size, cce_at + 8U + cce);
    out.emplace_back(at, rec.payload.data + end);
  }
  return out;
}

TEST(CfX14ExternalThreshold, SheetQualifiedRefErrorIsWrittenAsExcelsRefError) {
  constexpr const char* kDir = "x14_sheet_ref_error";
  const std::vector<std::uint8_t> excel = ReadFixture("sheet_ref_error_excel_saved.xlsb", kDir);
  auto saved = SaveXlsb("sheet_ref_error_authored.xlsx", kDir);
  ASSERT_TRUE(static_cast<bool>(saved));
  for (const std::uint16_t type : {kBrtCfRule14, kBrtDVal14}) {
    const std::vector<std::vector<std::uint8_t>> want = FirstFormulas(excel, type);
    ASSERT_EQ(want.size(), 1U) << type;
    EXPECT_EQ(FirstFormulas(saved.value(), type), want) << type;
  }
}

// A #REF! qualified by a sheet the book does not have stays a PtgErr #REF!.
TEST(CfX14ExternalThreshold, RefErrorQualifiedByAnUnknownSheetStaysAnErrorLiteral) {
  Workbook wb = Workbook::create_empty();
  const std::size_t first = wb.add_sheet("Sheet1");
  wb.add_sheet("Sheet2");
  DataValidation validation;
  validation.ranges.push_back(MergeRange{0U, 0U, 0U, 0U});
  validation.type = 7;  // custom
  validation.formula1 = "Nope!#REF!>0";
  wb.sheet(first).mutable_validations().push_back(std::move(validation));
  auto written = xlsb::write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(written)) << written.error().message();
  ZipReader zip;
  ASSERT_TRUE(static_cast<bool>(zip.open(ByteSpan{written.value().data(), written.value().size()})));
  auto entry = zip.read_entry("xl/worksheets/sheet1.bin");
  ASSERT_TRUE(static_cast<bool>(entry));
  const std::vector<std::uint8_t>& bin = entry.value();
  const std::vector<std::uint8_t> ptg_err_ref = {0x1C, 0x17};
  EXPECT_NE(std::search(bin.begin(), bin.end(), ptg_err_ref.begin(), ptg_err_ref.end()), bin.end());
}

TEST(CfX14ExternalThreshold, CellThresholdOnAnotherBookIsWrittenAsExcelsRefError) {
  const std::vector<std::vector<std::uint8_t>> excel = Cfvo14Records(ReadFixture("ext_cell_excel_saved.xlsb"));
  ASSERT_EQ(excel.size(), 2U);
  for (const char* fixture : {"ext_cell_authored.xlsx", "ext_cell_excel_saved.xlsx"}) {
    auto saved = SaveXlsb(fixture);
    ASSERT_TRUE(static_cast<bool>(saved)) << fixture;
    EXPECT_EQ(Cfvo14Records(saved.value()), excel) << fixture;
  }
}

TEST(CfX14ExternalThreshold, NameThresholdOnAnotherBookRefusesTheXlsbSave) {
  for (const char* fixture : {"ext_name_authored.xlsx", "ext_name_excel_saved.xlsx"}) {
    auto saved = SaveXlsb(fixture);
    ASSERT_FALSE(static_cast<bool>(saved)) << fixture;
    EXPECT_EQ(saved.error().message(),
              "XLSB conditional format threshold naming another workbook has no x14 record form")
        << fixture;
  }
}

}  // namespace
}  // namespace io
}  // namespace formulon
