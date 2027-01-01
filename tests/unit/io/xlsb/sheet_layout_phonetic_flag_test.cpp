// The phonetic-guide flag of a column span (BrtColInfo fPhonetic) survives an
// .xlsb save and reload, from a model built here and from one that came through .xlsx.

#include <cstdint>
#include <string>
#include <vector>

#include "gtest/gtest.h"
#include "io/ooxml_reader.h"
#include "io/ooxml_writer.h"
#include "io/xlsb/reader.h"
#include "io/xlsb/writer.h"
#include "sheet.h"
#include "sheet_layout.h"
#include "support/roundtrip_symmetry.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace io {
namespace xlsb {
namespace {

ByteSpan Span(const std::vector<std::uint8_t>& v) {
  return ByteSpan{v.data(), v.size()};
}

Workbook PhoneticLayoutBook() {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  Sheet& sheet = wb.sheet(0);
  sheet.set_cell_value(2U, 1U, Value::number(1.0));
  ColumnLayout col;
  col.first = 1U;
  col.last = 3U;
  col.width = 12.0;
  col.has_width = true;
  col.custom_width = true;
  col.show_phonetic = true;
  sheet.mutable_layout().columns.push_back(col);
  return wb;
}

Workbook ViaXlsb(const Workbook& wb) {
  auto saved = write_xlsb(wb);
  EXPECT_TRUE(static_cast<bool>(saved)) << (saved ? "" : saved.error().message());
  if (!saved) {
    return Workbook::create_empty();
  }
  auto loaded = read_xlsb(Span(saved.value()));
  EXPECT_TRUE(static_cast<bool>(loaded)) << (loaded ? "" : loaded.error().message());
  return loaded ? std::move(loaded.value().workbook) : Workbook::create_empty();
}

Workbook ViaXlsx(const Workbook& wb) {
  auto saved = write_ooxml(wb);
  EXPECT_TRUE(static_cast<bool>(saved)) << (saved ? "" : saved.error().message());
  if (!saved) {
    return Workbook::create_empty();
  }
  auto loaded = read_ooxml(Span(saved.value()));
  EXPECT_TRUE(static_cast<bool>(loaded)) << (loaded ? "" : loaded.error().message());
  return loaded ? std::move(loaded.value().workbook) : Workbook::create_empty();
}

void ExpectPhoneticFlags(const Workbook& wb, const std::string& label) {
  SCOPED_TRACE(label);
  const SheetLayout& layout = wb.sheet(0).layout();
  ASSERT_EQ(layout.columns.size(), 1U);
  EXPECT_EQ(layout.columns[0].first, 1U);
  EXPECT_EQ(layout.columns[0].last, 3U);
  EXPECT_TRUE(layout.columns[0].show_phonetic);
}

TEST(XlsbSheetLayoutPhonetic, ColumnFlagSurvivesXlsbSaveAndReload) {
  ExpectPhoneticFlags(ViaXlsb(PhoneticLayoutBook()), "model -> xlsb");
}

TEST(XlsbSheetLayoutPhonetic, ColumnFlagSurvivesXlsxToXlsbAndXlsbResave) {
  const Workbook from_xlsx = ViaXlsx(PhoneticLayoutBook());
  ExpectPhoneticFlags(from_xlsx, "model -> xlsx");
  const Workbook first = ViaXlsb(from_xlsx);
  ExpectPhoneticFlags(first, "xlsx -> xlsb");
  ExpectPhoneticFlags(ViaXlsb(first), "xlsb -> xlsb");
}

TEST(XlsbSheetLayoutPhonetic, ExcelSavedColumnFlagReadsAsPhonetic) {
  // BrtColInfo bit 3 (0x0008) is the column phonetic flag, the xlsb form of `<col phonetic="1">`.
  const std::vector<std::uint8_t> bytes =
      test::read_file_bytes(std::string(FORMULON_FIXTURES_DIR) + "/excel/sheet_view_selection.xlsb");
  auto loaded = read_xlsb(Span(bytes));
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
  const SheetLayout& layout = loaded.value().workbook.sheet(0).layout();
  ASSERT_EQ(layout.columns.size(), 1U);
  EXPECT_EQ(layout.columns[0].first, 2U);
  EXPECT_EQ(layout.columns[0].last, 2U);
  EXPECT_TRUE(layout.columns[0].show_phonetic);
}

TEST(XlsbSheetLayoutPhonetic, ClearColumnFlagStaysClear) {
  Workbook wb = PhoneticLayoutBook();
  wb.sheet(0).mutable_layout().columns[0].show_phonetic = false;
  const Workbook loaded = ViaXlsb(wb);
  ASSERT_EQ(loaded.sheet(0).layout().columns.size(), 1U);
  EXPECT_FALSE(loaded.sheet(0).layout().columns[0].show_phonetic);
}

}  // namespace
}  // namespace xlsb
}  // namespace io
}  // namespace formulon
