// A `<phoneticPr fontId>` past what the 16-bit font index holds reads as 0 on
// both sheet readers, never as the index's low bits.

#include <cstdint>
#include <deque>
#include <string>
#include <string_view>
#include <vector>

#include "cell.h"
#include "gtest/gtest.h"
#include "io/sheet_reader.h"
#include "io/xml_utils.h"
#include "pugixml.hpp"
#include "sheet.h"
#include "utils/error.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace io {
namespace {

Workbook MakeHost() {
  Workbook wb = Workbook::create_empty();
  wb.set_styles(StylesTable{});
  wb.add_sheet("Sheet1");
  return wb;
}

std::string InlinePhoneticSheet(std::string_view font_id) {
  return std::string(
             "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetData>"
             "<row r=\"1\"><c r=\"A1\" t=\"inlineStr\"><is><t>surface</t><rPh sb=\"0\" eb=\"1\"><t>kana</t></rPh>"
             "<phoneticPr fontId=\"")
      .append(font_id)
      .append("\"/></is></c></row></sheetData></worksheet>");
}

std::uint16_t FontIdOfA1(const Workbook& wb) {
  const Cell* cell = wb.sheet(0).cell_at(0U, 0U);
  if (cell == nullptr) {
    ADD_FAILURE() << "A1 missing";
    return 0xFFFFU;
  }
  return cell->phonetic_props.font_id;
}

std::uint16_t FontIdViaDom(std::string_view font_id) {
  const std::string xml = InlinePhoneticSheet(font_id);
  pugi::xml_document doc;
  const std::vector<std::uint8_t> bytes(xml.begin(), xml.end());
  if (!load_xml_buffer(doc, bytes, "phonetic_font_id", "sheet.xml")) {
    ADD_FAILURE() << "xml did not load";
    return 0xFFFFU;
  }
  Workbook wb = MakeHost();
  SheetReadContext ctx;
  auto rs = read_sheet_data(doc, 0U, wb, ctx, wb.mutable_text_storage());
  EXPECT_TRUE(static_cast<bool>(rs)) << (rs ? "" : rs.error().message());
  return FontIdOfA1(wb);
}

std::uint16_t FontIdViaSax(std::string_view font_id) {
  const std::string xml = InlinePhoneticSheet(font_id);
  Workbook wb = MakeHost();
  SheetReadContext ctx;
  const ByteSpan span{reinterpret_cast<const std::uint8_t*>(xml.data()), xml.size()};
  auto rs = read_sheet_data_sax(span, 0U, wb, ctx, wb.mutable_text_storage());
  EXPECT_TRUE(static_cast<bool>(rs)) << (rs ? "" : rs.error().message());
  return FontIdOfA1(wb);
}

TEST(PhoneticFontIdRange, DomReaderTakesAnIndexPastSixteenBitsAsZero) {
  EXPECT_EQ(FontIdViaDom("65535"), 65535U);
  EXPECT_EQ(FontIdViaDom("65536"), 0U);
  EXPECT_EQ(FontIdViaDom("65537"), 0U);
  EXPECT_EQ(FontIdViaDom("4294967295"), 0U);
}

TEST(PhoneticFontIdRange, SaxReaderTakesAnIndexPastSixteenBitsAsZero) {
  EXPECT_EQ(FontIdViaSax("65535"), 65535U);
  EXPECT_EQ(FontIdViaSax("65536"), 0U);
  EXPECT_EQ(FontIdViaSax("65537"), 0U);
  EXPECT_EQ(FontIdViaSax("4294967295"), 0U);
}

}  // namespace
}  // namespace io
}  // namespace formulon
