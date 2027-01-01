// A BrtRowHdr of a row without its own height states the same height as
// BrtWsFmtInfo, including when the sheet default is one Excel does not hold.

#include <cstdint>
#include <string>
#include <vector>

#include "gtest/gtest.h"
#include "io/xlsb/reader.h"
#include "io/xlsb/record.h"
#include "io/xlsb/writer.h"
#include "io/zip_reader.h"
#include "sheet.h"
#include "sheet_layout.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace io {
namespace xlsb {
namespace {

ByteSpan Span(const std::vector<std::uint8_t>& v) {
  return ByteSpan{v.data(), v.size()};
}

std::uint16_t U16(const ByteSpan& p, std::size_t at) {
  return static_cast<std::uint16_t>(p.data[at] | (p.data[at + 1U] << 8));
}

/// The miyRw of every BrtRowHdr of sheet 1, in stream order.
std::vector<std::uint16_t> RowHeights(const std::vector<std::uint8_t>& package) {
  std::vector<std::uint16_t> out;
  ZipReader zip;
  EXPECT_TRUE(static_cast<bool>(zip.open(Span(package))));
  auto sheet = zip.read_entry("xl/worksheets/sheet1.bin");
  if (!sheet) {
    ADD_FAILURE() << "sheet1.bin missing";
    return out;
  }
  ByteSpan cursor{sheet.value().data(), sheet.value().size()};
  while (cursor.size > 0U) {
    auto record = read_record(cursor);
    if (!record) {
      ADD_FAILURE() << "unreadable record";
      break;
    }
    if (record.value().type == static_cast<std::uint16_t>(XlsbRecordType::BrtRowHdr) &&
        record.value().payload.size >= 10U) {
      out.push_back(U16(record.value().payload, 8U));
    }
  }
  return out;
}

void ExpectRowStatesSheetDefault(double invalid_height) {
  SCOPED_TRACE(invalid_height);
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  Sheet& sheet = wb.sheet(0);
  sheet.set_cell_value(0U, 0U, Value::number(1.0));
  sheet.mutable_format_defaults().default_row_height = invalid_height;
  sheet.mutable_format_defaults().has_default_row_height = true;
  auto saved = write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
  auto loaded = read_xlsb(Span(saved.value()));
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
  const SheetFormatDefaults& defaults = loaded.value().workbook.sheet(0).format_defaults();
  const auto twips = static_cast<std::uint16_t>(defaults.default_row_height * kTwipsPerPoint);
  const std::vector<std::uint16_t> heights = RowHeights(saved.value());
  ASSERT_EQ(heights.size(), 1U);
  EXPECT_EQ(heights[0], twips);
  EXPECT_EQ(heights[0], 300U);
}

TEST(XlsbDefaultRowHeightRows, RowStatesTheStandInWhenTheDefaultIsAboveTheMaximum) {
  ExpectRowStatesSheetDefault(500.0);
}

TEST(XlsbDefaultRowHeightRows, RowStatesTheStandInWhenTheDefaultIsNegative) {
  ExpectRowStatesSheetDefault(-3.0);
}

}  // namespace
}  // namespace xlsb
}  // namespace io
}  // namespace formulon
