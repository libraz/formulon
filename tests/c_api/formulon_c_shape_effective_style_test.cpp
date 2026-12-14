//
// C ABI tests for fm_sheet_get_shape_effective_style: the paint and font of shapes
// resolved against the theme, absent objects, argument validation and chartsheets.

#include <cstddef>
#include <cstdint>
#include <fstream>
#include <iterator>
#include <string>
#include <vector>

#include "c_api/formulon_c.h"
#include "formulon_c_test_helpers.h"
#include "gtest/gtest.h"
#include "utils/error.h"

namespace {

constexpr fm_status_t kInvalidArgument = static_cast<fm_status_t>(formulon::FormulonErrorCode::kInvalidArgument);
constexpr fm_status_t kBindingNullPointer = static_cast<fm_status_t>(formulon::FormulonErrorCode::kBindingNullPointer);
constexpr fm_status_t kSheetIndexOutOfRange =
    static_cast<fm_status_t>(formulon::FormulonErrorCode::kSheetIndexOutOfRange);

// A two-cell box at B2:E6 with the geometry `preset` (NULL for a rectangle).
fm_shape_spec_t Spec(const char* preset) {
  fm_shape_spec_t s = FM_STRUCT_INIT(fm_shape_spec_t);
  s.placement = FM_STRUCT_INIT(fm_drawing_placement_spec_t);
  s.placement.anchor.kind = FM_ANCHOR_KIND_TWO_CELL;
  s.placement.anchor.from_row = 1;
  s.placement.anchor.from_col = 1;
  s.placement.anchor.to_row = 5;
  s.placement.anchor.to_col = 4;
  s.preset_geometry = preset;
  return s;
}

std::uint32_t Add(fm_workbook_t* wb, const fm_shape_spec_t& spec) {
  std::uint32_t id = 0;
  EXPECT_EQ(fm_sheet_add_shape(wb, 0, &spec, &id), 0) << fm_get_last_error_message();
  return id;
}

// Reads the effective style of `id` on sheet 0 of `wb`; the object must be present.
fm_shape_effective_style_info_t Read(const fm_workbook_t* wb, std::uint32_t id) {
  fm_shape_effective_style_info_t out = FM_STRUCT_INIT(fm_shape_effective_style_info_t);
  int32_t present = 0;
  EXPECT_EQ(fm_sheet_get_shape_effective_style(wb, 0, id, &present, &out), 0) << fm_get_last_error_message();
  EXPECT_EQ(present, 1);
  return out;
}

void ExpectResolved(const fm_drawing_color_t& color, std::uint32_t argb) {
  ASSERT_EQ(color.has_resolved, 1);
  EXPECT_EQ(color.resolved, argb);
}

TEST(FormulonCApiShapeEffectiveStyle, ReadsResolvedPaintOfAStyleOnlyRect) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  const fm_shape_effective_style_info_t out = Read(wb.handle, Add(wb.handle, Spec(nullptr)));
  EXPECT_EQ(out.fill.none, 0);
  EXPECT_EQ(out.fill.other, 0);
  ExpectResolved(out.fill.color, 0xFF156082U);
  EXPECT_EQ(out.line.none, 0);
  ExpectResolved(out.line.color, 0xFF042433U);
  ASSERT_EQ(out.line.has_width_pt, 1);
  EXPECT_DOUBLE_EQ(out.line.width_pt, 1.5);
  EXPECT_EQ(out.font_scheme, FM_FONT_SCHEME_MINOR);
  ExpectResolved(out.font_color, 0xFFFFFFFFU);
  EXPECT_DOUBLE_EQ(out.font_size_pt, 11.0);
}

TEST(FormulonCApiShapeEffectiveStyle, ReadsATextBox) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  fm_shape_spec_t spec = Spec(nullptr);
  spec.text_box = 1;
  const fm_shape_effective_style_info_t out = Read(wb.handle, Add(wb.handle, spec));
  ExpectResolved(out.fill.color, 0xFFFFFFFFU);
  ExpectResolved(out.line.color, 0xFFBCBCBCU);
  ASSERT_EQ(out.line.has_width_pt, 1);
  EXPECT_DOUBLE_EQ(out.line.width_pt, 0.75);
}

TEST(FormulonCApiShapeEffectiveStyle, ReadsAConnector) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  const fm_shape_effective_style_info_t out = Read(wb.handle, Add(wb.handle, Spec("straightConnector1")));
  EXPECT_EQ(out.fill.none, 1);
  EXPECT_EQ(out.line.none, 0);
  ExpectResolved(out.line.color, 0xFF156082U);
  ASSERT_EQ(out.line.has_width_pt, 1);
  EXPECT_DOUBLE_EQ(out.line.width_pt, 1.5);
}

TEST(FormulonCApiShapeEffectiveStyle, ExplicitPaintOverridesTheStyle) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  fm_shape_spec_t spec = Spec(nullptr);
  spec.fill.color.base.kind = FM_COLOR_KIND_RGB;
  spec.fill.color.base.argb = 0xFFFF0000U;
  spec.line.none = 1;
  const fm_shape_effective_style_info_t out = Read(wb.handle, Add(wb.handle, spec));
  ExpectResolved(out.fill.color, 0xFFFF0000U);
  EXPECT_EQ(out.line.none, 1);
  EXPECT_EQ(out.line.has_width_pt, 0);
}

TEST(FormulonCApiShapeEffectiveStyle, MissingAndNonShapeObjectsAreNotPresent) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  const std::uint32_t shape_id = Add(wb.handle, Spec(nullptr));

  fm_shape_effective_style_info_t out = FM_STRUCT_INIT(fm_shape_effective_style_info_t);
  int32_t present = 1;
  EXPECT_EQ(fm_sheet_get_shape_effective_style(wb.handle, 0, shape_id + 100U, &present, &out), 0);
  EXPECT_EQ(present, 0);
  EXPECT_EQ(out.font_size_pt, 0.0);

  // A PNG header is enough for the reader to place the picture.
  std::vector<std::uint8_t> png = {0x89, 'P', 'N', 'G', 0x0D, 0x0A, 0x1A, 0x0A, 0, 0, 0, 13, 'I',  'H',  'D',  'R', 0,
                                   0,    0,   4,   0,   0,    0,    4,    8,    6, 0, 0, 0,  0x1F, 0x15, 0xC4, 0x89};
  fm_drawing_placement_spec_t placement = Spec(nullptr).placement;
  std::uint32_t picture_id = 0;
  ASSERT_EQ(fm_sheet_add_picture(wb.handle, 0, png.data(), png.size(), &placement, &picture_id), 0)
      << fm_get_last_error_message();
  present = 1;
  out = FM_STRUCT_INIT(fm_shape_effective_style_info_t);
  EXPECT_EQ(fm_sheet_get_shape_effective_style(wb.handle, 0, picture_id, &present, &out), 0);
  EXPECT_EQ(present, 0);
}

TEST(FormulonCApiShapeEffectiveStyle, RefusesNullArgumentsAndASmallRecord) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  const std::uint32_t id = Add(wb.handle, Spec(nullptr));
  fm_shape_effective_style_info_t out = FM_STRUCT_INIT(fm_shape_effective_style_info_t);
  int32_t present = 0;
  EXPECT_EQ(fm_sheet_get_shape_effective_style(nullptr, 0, id, &present, &out), kBindingNullPointer);
  EXPECT_EQ(fm_sheet_get_shape_effective_style(wb.handle, 0, id, nullptr, &out), kBindingNullPointer);
  EXPECT_EQ(fm_sheet_get_shape_effective_style(wb.handle, 0, id, &present, nullptr), kBindingNullPointer);
  EXPECT_EQ(fm_sheet_get_shape_effective_style(wb.handle, 9, id, &present, &out), kSheetIndexOutOfRange);
  out.struct_size = 4;
  EXPECT_EQ(fm_sheet_get_shape_effective_style(wb.handle, 0, id, &present, &out), kInvalidArgument);
}

TEST(FormulonCApiShapeEffectiveStyle, AcceptsAChartsheet) {
  std::string dir = __FILE__;
  dir = dir.substr(0, dir.find_last_of("/\\"));
  std::ifstream in(dir + "/../fixtures/excel/chartsheet_twins/tab_color_rgb_red.xlsx", std::ios::binary);
  ASSERT_TRUE(in.good());
  const std::vector<std::uint8_t> bytes((std::istreambuf_iterator<char>(in)), std::istreambuf_iterator<char>());
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_load(bytes.data(), bytes.size(), nullptr, &wb.handle), 0) << fm_get_last_error_message();

  fm_shape_effective_style_info_t out = FM_STRUCT_INIT(fm_shape_effective_style_info_t);
  int32_t present = 1;
  EXPECT_EQ(fm_sheet_get_shape_effective_style(wb.handle, 1, 2, &present, &out), 0) << fm_get_last_error_message();
  EXPECT_EQ(present, 0);
}

}  // namespace
