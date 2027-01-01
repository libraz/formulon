// A hidden BrtRowHdr without its own height states the sheet default in miyRw, as Excel's own saves do.

#include <cstdint>
#include <map>
#include <optional>
#include <string>
#include <utility>
#include <vector>

#include "gtest/gtest.h"
#include "io/ooxml_reader.h"
#include "io/xlsb/writer.h"
#include "workbook.h"
#include "xlsb_twin_compare.h"

namespace formulon {
namespace io {
namespace xlsb {
namespace {

using test::Bytes;

constexpr std::uint16_t kBrtRowHdr = 0;
constexpr std::uint16_t kBrtWsFmtInfo = 485;
constexpr std::uint8_t kRowHidden = 0x10;

std::uint16_t U16(const Bytes& p, std::size_t at) {
  return static_cast<std::uint16_t>(p[at] | (p[at + 1U] << 8));
}

std::uint32_t U32(const Bytes& p, std::size_t at) {
  return static_cast<std::uint32_t>(p[at] | (p[at + 1U] << 8) | (p[at + 2U] << 16)) |
         (static_cast<std::uint32_t>(p[at + 3U]) << 24);
}

struct RowHeights {
  std::uint16_t default_twips = 0;
  /// miyRw of each hidden row, keyed by row index.
  std::map<std::uint32_t, std::uint16_t> hidden;
};

RowHeights ReadRowHeights(const Bytes& package) {
  RowHeights out;
  const std::optional<Bytes> part = test::ReadPart(package, "xl/worksheets/sheet1.bin");
  EXPECT_TRUE(part.has_value());
  if (!part) {
    return out;
  }
  for (const test::IndexedRecord& record : test::SplitPart(*part)) {
    if (record.type == kBrtWsFmtInfo && record.payload.size() >= 8U) {
      out.default_twips = U16(record.payload, 6U);
    } else if (record.type == kBrtRowHdr && record.payload.size() >= 12U && (record.payload[11] & kRowHidden) != 0U) {
      out.hidden[U32(record.payload, 0U)] = U16(record.payload, 8U);
    }
  }
  return out;
}

std::string Fixture(const std::string& name) {
  return std::string(FORMULON_FIXTURES_DIR) + "/excel/xlsb_parity/claims/" + name;
}

TEST(XlsbHiddenRowHeightWriter, HiddenRowStatesTheSheetDefaultAsExcelDoes) {
  const RowHeights excel = ReadRowHeights(test::ReadBytes(Fixture("row_zero_height.xlsb")));
  ASSERT_EQ(excel.hidden.size(), 1U);
  EXPECT_EQ(excel.hidden.begin()->second, excel.default_twips);

  const Bytes source = test::ReadBytes(Fixture("row_zero_height_src.xlsx"));
  auto read = read_ooxml(ByteSpan{source.data(), source.size()});
  ASSERT_TRUE(static_cast<bool>(read)) << read.error().message();
  auto written = write_xlsb(read.value().workbook);
  ASSERT_TRUE(static_cast<bool>(written)) << written.error().message();
  const RowHeights ours = ReadRowHeights(written.value());
  ASSERT_EQ(ours.hidden.size(), 1U);
  EXPECT_EQ(ours.hidden.begin()->first, excel.hidden.begin()->first);
  EXPECT_NE(ours.default_twips, 0U);
  EXPECT_EQ(ours.hidden.begin()->second, ours.default_twips);
}

}  // namespace
}  // namespace xlsb
}  // namespace io
}  // namespace formulon
