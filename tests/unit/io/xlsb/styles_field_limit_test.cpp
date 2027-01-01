// A BrtXF stores its parent, font, fill and border indices as u16 fields, with
// 0xFFFF as the parent of a style xf; a BrtDXF property stores its size as a
// u16. A value those fields cannot hold refuses the save rather than being
// written as a different index or a truncated record.
// On load, a BrtXF, BrtFont, BrtBorder, gradient BrtFill, BrtDXF, BrtStyle or
// BrtTableStyleElement cut short refuses with the error of the first field it cuts.

#include <cstddef>
#include <cstdint>
#include <string>
#include <vector>

#include "cf/cf_types.h"
#include "field_read_message.h"
#include "gtest/gtest.h"
#include "io/xlsb/dxf_props.h"
#include "io/xlsb/record.h"
#include "io/xlsb/record_ids.h"
#include "io/xlsb/record_writer.h"
#include "io/xlsb/styles_reader.h"
#include "io/xlsb/styles_writer.h"
#include "io/xlsb/writer.h"
#include "sheet.h"
#include "styles.h"
#include "utils/error.h"
#include "workbook.h"

namespace formulon {
namespace io {
namespace xlsb {
namespace {

StylesTable TableWithCellXf(const CellXf& xf) {
  StylesTable table;
  table.cell_style_xfs.push_back(CellXf{});
  table.cell_xfs.push_back(CellXf{});
  table.cell_xfs.push_back(xf);
  return table;
}

StylesTable TableWithDxfFontName(std::size_t length) {
  StylesTable table;
  DifferentialFormat dxf;
  dxf.has_font = true;
  dxf.font.name = std::string(length, 'F');
  table.dxfs.push_back(dxf);
  return table;
}

// `table` written, with its last record of `type` cut to its first `size` payload bytes.
std::vector<std::uint8_t> PartWithShortRecord(const StylesTable& table, XlsbRecordType type, std::size_t size) {
  const std::vector<std::uint8_t> bytes = write_styles_bin(table).value();
  const std::vector<FramedRecord> records = split_records(bytes);
  std::size_t last = records.size();
  for (std::size_t i = 0; i < records.size(); ++i) {
    if (records[i].type == static_cast<std::uint16_t>(type)) {
      last = i;
    }
  }
  EXPECT_LT(last, records.size());
  EXPECT_LE(size, last < records.size() ? records[last].payload.size : 0U);
  std::vector<std::uint8_t> out;
  for (std::size_t i = 0; i < records.size(); ++i) {
    if (i == last) {
      emit_record(out, records[i].type, ByteSpan{records[i].payload.data, size});
    } else {
      append_record(out, bytes, records[i]);
    }
  }
  return out;
}

std::vector<std::uint8_t> PartWithShortXf(std::size_t size) {
  return PartWithShortRecord(TableWithCellXf(CellXf{}), XlsbRecordType::BrtXF, size);
}

StylesTable TableWithFont() {
  StylesTable table;
  FontRecord font;
  font.name = "Calibri";
  table.fonts.push_back(font);
  return table;
}

StylesTable TableWithBorder() {
  StylesTable table;
  table.borders.push_back(BorderRecord{});
  return table;
}

StylesTable TableWithGradientFill() {
  StylesTable table;
  FillRecord fill;
  fill.has_gradient = true;
  fill.gradient.degree = 90.0;
  table.fills.push_back(fill);
  return table;
}

// The error a load of `part` refuses with; empty when it loads.
std::string LoadError(const std::vector<std::uint8_t>& part) {
  auto loaded = read_styles_bin(ByteSpan{part.data(), part.size()});
  if (loaded.has_value()) {
    return "";
  }
  EXPECT_EQ(loaded.error().code, FormulonErrorCode::kIoXlsbRecordTruncated);
  return loaded.error().message();
}

TEST(XlsbStylesFieldLimit, ParentBelowTheSentinelIsWritten) {
  CellXf xf;
  xf.xf_id = 0xFFFEU;
  EXPECT_TRUE(write_styles_bin(TableWithCellXf(xf)).has_value());
}

TEST(XlsbStylesFieldLimit, ParentAtTheSentinelRefuses) {
  CellXf xf;
  xf.xf_id = 0xFFFFU;
  auto written = write_styles_bin(TableWithCellXf(xf));
  ASSERT_FALSE(written.has_value());
  EXPECT_EQ(written.error().code, FormulonErrorCode::kIoFeatureNotWritable);
}

TEST(XlsbStylesFieldLimit, IndexAtTheFieldMaximumIsWritten) {
  CellXf xf;
  xf.font_index = 0xFFFFU;
  xf.fill_index = 0xFFFFU;
  xf.border_index = 0xFFFFU;
  EXPECT_TRUE(write_styles_bin(TableWithCellXf(xf)).has_value());
}

TEST(XlsbStylesFieldLimit, IndexPastTheFieldRefuses) {
  for (int field = 0; field < 3; ++field) {
    CellXf xf;
    (field == 0 ? xf.font_index : field == 1 ? xf.fill_index : xf.border_index) = 0x10000U;
    auto written = write_styles_bin(TableWithCellXf(xf));
    ASSERT_FALSE(written.has_value()) << field;
    EXPECT_EQ(written.error().code, FormulonErrorCode::kIoFeatureNotWritable) << field;
  }
}

// The font-name property is 4 header bytes, a u16 length and two bytes per character.
TEST(XlsbStylesFieldLimit, DxfPropertyAtTheSizeMaximumIsWritten) {
  EXPECT_TRUE(write_styles_bin(TableWithDxfFontName(32764U)).has_value());
}

TEST(XlsbStylesFieldLimit, DxfPropertyPastTheSizeRefuses) {
  auto written = write_styles_bin(TableWithDxfFontName(32765U));
  ASSERT_FALSE(written.has_value());
  EXPECT_EQ(written.error().code, FormulonErrorCode::kIoFeatureNotWritable);
}

// The save path reaches the refusal through a conditional format's dxf.
TEST(XlsbStylesFieldLimit, WorkbookSaveRefusesADxfPropertyPastTheSize) {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("S");
  StylesTable& styles = wb.mutable_styles();
  styles.dxfs.push_back(TableWithDxfFontName(32765U).dxfs[0]);
  cf::ConditionalFormat block;
  block.sqref = {cf::CFCellRange{{0, 0}, {0, 0}}};
  cf::CFRule rule;
  rule.type = cf::RuleType::Expression;
  rule.priority = 1;
  rule.formula1 = "TRUE";
  rule.dxf_id = static_cast<std::uint32_t>(styles.dxfs.size() - 1U);
  block.rules.push_back(rule);
  wb.sheet(0).mutable_conditional_formats().push_back(block);
  auto saved = write_xlsb_with_result(wb);
  ASSERT_FALSE(static_cast<bool>(saved));
  EXPECT_EQ(saved.error().code, FormulonErrorCode::kIoFeatureNotWritable);
  EXPECT_NE(saved.error().context().find("kind=dxf_text"), std::string::npos) << saved.error().context();
}

TEST(XlsbStylesFieldLimit, ShortXfFailsAtTheFirstFieldItCuts) {
  for (std::size_t size = 0; size < 16U; ++size) {
    const std::vector<std::uint8_t> part = PartWithShortXf(size);
    auto loaded = read_styles_bin(ByteSpan{part.data(), part.size()});
    ASSERT_FALSE(loaded.has_value()) << size;
    EXPECT_EQ(loaded.error().code, FormulonErrorCode::kIoXlsbRecordTruncated) << size;
    const char* expected = size == 10U || size == 11U ? "xlsb u8 read out of range" : "xlsb u16 read out of range";
    EXPECT_EQ(loaded.error().message(), expected) << size;
  }
}

TEST(XlsbStylesFieldLimit, FullLengthXfReads) {
  const std::vector<std::uint8_t> part = PartWithShortXf(16U);
  auto loaded = read_styles_bin(ByteSpan{part.data(), part.size()});
  ASSERT_TRUE(loaded.has_value()) << loaded.error().message();
  EXPECT_EQ(loaded.value().cell_xfs.size(), 2U);
}

TEST(XlsbStylesFieldLimit, ShortFontFailsAtThePartItCuts) {
  // Twelve head bytes, the eight-byte colour, the scheme byte, then the name.
  for (std::size_t size = 0; size < 21U; ++size) {
    const char* expected = size < 12U   ? "xlsb BrtFont fields truncated"
                           : size < 20U ? "xlsb BrtColor truncated"
                                        : "xlsb BrtFont scheme truncated";
    EXPECT_EQ(LoadError(PartWithShortRecord(TableWithFont(), XlsbRecordType::BrtFont, size)), expected) << size;
  }
}

TEST(XlsbStylesFieldLimit, ShortBorderFailsAtThePartItCuts) {
  // The flags byte, then five sides of a style byte, a reserved byte and an eight-byte colour.
  for (std::size_t size = 1; size < 51U; ++size) {
    const char* expected = (size - 1U) % 10U < 2U ? "xlsb BrtBorder side truncated" : "xlsb BrtColor truncated";
    EXPECT_EQ(LoadError(PartWithShortRecord(TableWithBorder(), XlsbRecordType::BrtBorder, size)), expected) << size;
  }
  EXPECT_EQ(LoadError(PartWithShortRecord(TableWithBorder(), XlsbRecordType::BrtBorder, 51U)), "");
}

TEST(XlsbStylesFieldLimit, ShortDxfFailsAtTheFirstFieldItCuts) {
  // Flags, reserved and the property count, then the font name property's type and size before its data.
  const StylesTable table = TableWithDxfFontName(3U);
  for (std::size_t size = 0; size <= 10U; ++size) {
    const char* expected = size < 10U ? "xlsb u16 read out of range" : "xlsb BrtDXF property truncated";
    EXPECT_EQ(LoadError(PartWithShortRecord(table, static_cast<XlsbRecordType>(kBrtDxf), size)), expected) << size;
  }
}

TEST(XlsbStylesFieldLimit, ShortGradientFillFailsAtTheFirstFieldItCuts) {
  // The pattern, two ignored colours, the u32 type and five doubles of the geometry, then the u32 stop count.
  for (std::size_t size = 4; size < 68U; ++size) {
    const std::size_t geometry = size - 20U;
    const char* expected = size < 20U       ? "xlsb BrtColor truncated"
                           : geometry < 4U  ? "xlsb u32 read out of range"
                           : geometry < 44U ? "xlsb double read out of range"
                                            : "xlsb u32 read out of range";
    EXPECT_EQ(LoadError(PartWithShortRecord(TableWithGradientFill(), XlsbRecordType::BrtFill, size)), expected) << size;
  }
}

TEST(XlsbStylesFieldLimit, ShortStyleFailsAtTheFirstFieldItCuts) {
  StylesTable table;
  CellStyleRecord style;
  style.name = "Total";
  style.xf_id = 1U;
  style.builtin_id = 25U;
  style.i_level = 3U;
  style.hidden = true;
  table.cell_styles.push_back(style);
  // Two style xfs, so the load keeps the parent index.
  table.cell_style_xfs.resize(2U);
  const auto type = static_cast<XlsbRecordType>(kBrtStyle);
  for (std::size_t size = 0; size < 8U; ++size) {
    EXPECT_EQ(LoadError(PartWithShortRecord(table, type, size)), CutFieldMessage({4, 2, 1, 1}, size)) << size;
  }
  const std::vector<std::uint8_t> part = write_styles_bin(table).value();
  auto loaded = read_styles_bin(ByteSpan{part.data(), part.size()});
  ASSERT_TRUE(loaded.has_value()) << loaded.error().message();
  ASSERT_EQ(loaded.value().cell_styles.size(), 1U);
  const CellStyleRecord& read = loaded.value().cell_styles[0];
  EXPECT_EQ(read.name, "Total");
  EXPECT_EQ(read.xf_id, 1U);
  EXPECT_EQ(read.builtin_id, 25U);
  EXPECT_EQ(read.i_level, 3U);
  EXPECT_TRUE(read.hidden);
  EXPECT_FALSE(read.custom_builtin);
}

TEST(XlsbStylesFieldLimit, ShortTableStyleElementFailsAtTheFirstFieldItCuts) {
  StylesTable table;
  table.table_styles.present = true;
  CustomTableStyle style;
  style.name = "Banded";
  TableStyleElement element;
  element.type = std::string(kTableStyleElementTypes[5]);
  element.size = 4U;
  element.dxf_id = 0U;
  style.elements.push_back(element);
  table.table_styles.styles.push_back(style);
  table.dxfs.push_back(DifferentialFormat{});
  const auto type = static_cast<XlsbRecordType>(kBrtTableStyleElement);
  for (std::size_t size = 0; size < 12U; ++size) {
    EXPECT_EQ(LoadError(PartWithShortRecord(table, type, size)), CutFieldMessage({4, 4, 4}, size)) << size;
  }
  const std::vector<std::uint8_t> part = write_styles_bin(table).value();
  auto loaded = read_styles_bin(ByteSpan{part.data(), part.size()});
  ASSERT_TRUE(loaded.has_value()) << loaded.error().message();
  ASSERT_EQ(loaded.value().table_styles.styles.size(), 1U);
  ASSERT_EQ(loaded.value().table_styles.styles[0].elements.size(), 1U);
  const TableStyleElement& read = loaded.value().table_styles.styles[0].elements[0];
  EXPECT_EQ(read.type, element.type);
  EXPECT_EQ(read.size, 4U);
  EXPECT_EQ(read.dxf_id, 0U);
}

}  // namespace
}  // namespace xlsb
}  // namespace io
}  // namespace formulon
