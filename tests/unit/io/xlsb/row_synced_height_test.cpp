// A BrtRowHdr without fUnsynced whose miyRw differs from the sheet default is an
// automatic row height, read as the xlsx `ht` without `customHeight` is.

#include <cstdint>
#include <string>
#include <utility>
#include <vector>

#include "gtest/gtest.h"
#include "io/ooxml_reader.h"
#include "io/xlsb/reader.h"
#include "io/xlsb/writer.h"
#include "sheet.h"
#include "sheet_layout.h"
#include "value.h"
#include "workbook.h"
#include "xlsb_twin_compare.h"

namespace formulon {
namespace io {
namespace xlsb {
namespace {

ByteSpan Span(const std::vector<std::uint8_t>& v) {
  return ByteSpan{v.data(), v.size()};
}

const RowLayout* FindRow(const Sheet& sheet, std::uint32_t row) {
  for (const RowLayout& layout : sheet.layout().row_overrides) {
    if (layout.row == row) {
      return &layout;
    }
  }
  return nullptr;
}

Workbook RoundTrip(const Workbook& wb) {
  auto saved = write_xlsb(wb);
  EXPECT_TRUE(static_cast<bool>(saved)) << (saved ? "" : saved.error().message());
  auto loaded = read_xlsb(Span(saved.value()));
  EXPECT_TRUE(static_cast<bool>(loaded)) << (loaded ? "" : loaded.error().message());
  return std::move(loaded.value().workbook);
}

TEST(XlsbRowSyncedHeight, ExcelSavedRowsReadAsTheirXlsxTwin) {
  const std::string dir = std::string(FORMULON_FIXTURES_DIR) + "/excel/xlsb_parity/format/";
  const std::vector<std::uint8_t> xlsb = test::ReadBytes(dir + "height_0.xlsb");
  const std::vector<std::uint8_t> xlsx = test::ReadBytes(dir + "height_0.xlsx");
  auto from_xlsb = read_xlsb(Span(xlsb));
  ASSERT_TRUE(static_cast<bool>(from_xlsb)) << from_xlsb.error().message();
  auto from_xlsx = read_ooxml(Span(xlsx));
  ASSERT_TRUE(static_cast<bool>(from_xlsx)) << from_xlsx.error().message();
  const Sheet& got = from_xlsb.value().workbook.sheet(0);
  const Sheet& want = from_xlsx.value().workbook.sheet(0);
  ASSERT_EQ(want.layout().row_overrides.size(), 5U);
  for (const RowLayout& expected : want.layout().row_overrides) {
    SCOPED_TRACE(expected.row);
    const RowLayout* row = FindRow(got, expected.row);
    ASSERT_NE(row, nullptr);
    EXPECT_TRUE(expected.has_height);
    EXPECT_FALSE(expected.custom_height);
    EXPECT_EQ(row->has_height, expected.has_height);
    EXPECT_EQ(row->custom_height, expected.custom_height);
    EXPECT_EQ(row->height, expected.height);
  }
}

TEST(XlsbRowSyncedHeight, AutomaticHeightRoundTripsWithoutBecomingCustom) {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  Sheet& sheet = wb.sheet(0);
  sheet.set_cell_value(0U, 0U, Value::number(1.0));
  RowLayout automatic;
  automatic.row = 0U;
  automatic.height = 21.0;
  automatic.has_height = true;
  sheet.mutable_layout().row_overrides.push_back(automatic);
  const Workbook loaded = RoundTrip(wb);
  ASSERT_NE(loaded.sheet(0).format_defaults().default_row_height, 21.0);
  const RowLayout* row = FindRow(loaded.sheet(0), 0U);
  ASSERT_NE(row, nullptr);
  EXPECT_TRUE(row->has_height);
  EXPECT_FALSE(row->custom_height);
  EXPECT_EQ(row->height, 21.0);
}

TEST(XlsbRowSyncedHeight, AutomaticHeightAtTheSheetDefaultReadsAsNoHeight) {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  Sheet& sheet = wb.sheet(0);
  sheet.set_cell_value(0U, 0U, Value::number(1.0));
  sheet.mutable_format_defaults().default_row_height = 15.0;
  sheet.mutable_format_defaults().has_default_row_height = true;
  RowLayout automatic;
  automatic.row = 0U;
  automatic.height = 15.0;
  automatic.has_height = true;
  sheet.mutable_layout().row_overrides.push_back(automatic);
  const Workbook loaded = RoundTrip(wb);
  ASSERT_EQ(loaded.sheet(0).format_defaults().default_row_height, 15.0);
  EXPECT_EQ(FindRow(loaded.sheet(0), 0U), nullptr);
}

TEST(XlsbRowSyncedHeight, CustomHeightStaysCustom) {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  Sheet& sheet = wb.sheet(0);
  sheet.set_cell_value(0U, 0U, Value::number(1.0));
  RowLayout custom;
  custom.row = 0U;
  custom.height = 21.0;
  custom.has_height = true;
  custom.custom_height = true;
  sheet.mutable_layout().row_overrides.push_back(custom);
  const Workbook loaded = RoundTrip(wb);
  const RowLayout* row = FindRow(loaded.sheet(0), 0U);
  ASSERT_NE(row, nullptr);
  EXPECT_TRUE(row->has_height);
  EXPECT_TRUE(row->custom_height);
  EXPECT_EQ(row->height, 21.0);
}

TEST(XlsbRowSyncedHeight, RowAtTheSheetDefaultHasNoHeight) {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  Sheet& sheet = wb.sheet(0);
  sheet.set_cell_value(0U, 0U, Value::number(1.0));
  RowLayout hidden;
  hidden.row = 1U;
  hidden.hidden = true;
  sheet.mutable_layout().row_overrides.push_back(hidden);
  sheet.set_cell_value(1U, 0U, Value::number(2.0));
  const Workbook loaded = RoundTrip(wb);
  EXPECT_EQ(FindRow(loaded.sheet(0), 0U), nullptr);
  const RowLayout* row = FindRow(loaded.sheet(0), 1U);
  ASSERT_NE(row, nullptr);
  EXPECT_TRUE(row->hidden);
  EXPECT_FALSE(row->has_height);
  EXPECT_FALSE(row->custom_height);
}

}  // namespace
}  // namespace xlsb
}  // namespace io
}  // namespace formulon
