// A BrtXF stores its parent, font, fill and border indices as u16 fields, with
// 0xFFFF as the parent of a style xf; a BrtDXF property stores its size as a
// u16. A value those fields cannot hold refuses the save rather than being
// written as a different index or a truncated record.

#include <cstddef>
#include <cstdint>
#include <string>
#include <vector>

#include "cf/cf_types.h"
#include "gtest/gtest.h"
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
  EXPECT_NE(saved.error().context.find("kind=dxf_text"), std::string::npos) << saved.error().context;
}

}  // namespace
}  // namespace xlsb
}  // namespace io
}  // namespace formulon
