// A refused record member is named by its C path from the entry point's parameter.

#include <cstdint>
#include <limits>
#include <string>

#include "formulon_c_pivot_test_helpers.h"
#include "utils/error.h"

namespace {

constexpr fm_status_t kInvalidArgument = static_cast<fm_status_t>(formulon::FormulonErrorCode::kInvalidArgument);
constexpr fm_status_t kNullPointer = static_cast<fm_status_t>(formulon::FormulonErrorCode::kBindingNullPointer);
constexpr double kNan = std::numeric_limits<double>::quiet_NaN();
constexpr fm_cell_rect_t kRange = {0, 0, 1, 0};

void ExpectRefused(fm_status_t status, const std::string& message, fm_status_t expected = kInvalidArgument) {
  EXPECT_EQ(status, expected) << message;
  EXPECT_EQ(std::string(fm_get_last_error_message()), message);
}

}  // namespace

TEST(FormulonCApiRefusalPaths, StyleRecords) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::uint32_t index = 0;

  fm_font_t font{};
  font.size_pt = kNan;
  ExpectRefused(fm_workbook_add_font(wb.handle, &font, &index), "record.size_pt must be finite and not negative");

  fm_border_t border{};
  border.left.style = 99;
  ExpectRefused(fm_workbook_add_border(wb.handle, &border, &index), "record.left.style 99 is out of range");

  fm_cell_xf_t xf{};
  xf.has_alignment = 1;
  xf.alignment.has_horizontal = 1;
  xf.alignment.horizontal = 99;
  ExpectRefused(fm_workbook_add_cell_xf(wb.handle, &xf, &index), "record.alignment.horizontal must be in 0..7");

  fm_dxf_t dxf{};
  dxf.has_font = 1;
  dxf.font.has_size_pt = 1;
  dxf.font.size_pt = kNan;
  ExpectRefused(fm_workbook_add_dxf(wb.handle, &dxf, &index), "record.font.size_pt must be finite and not negative");

  fm_cf_rule_t rule = FM_STRUCT_INIT(fm_cf_rule_t);
  rule.ranges = &kRange;
  rule.range_count = 1;
  rule.format = &dxf;
  const char* rule_id = nullptr;
  ExpectRefused(fm_sheet_add_cf_rule(wb.handle, 0, &rule, &rule_id),
                "rule.format.font.size_pt must be finite and not negative");
}

TEST(FormulonCApiRefusalPaths, SheetRecords) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);

  fm_data_validation_t validation = FM_STRUCT_INIT(fm_data_validation_t);
  validation.ranges = &kRange;
  validation.range_count = 1;
  validation.type = 99;
  const char* id = nullptr;
  ExpectRefused(fm_sheet_add_validation(wb.handle, 0, &validation, &id), "v.type 99 is out of range");

  fm_hyperlink_t link = FM_STRUCT_INIT(fm_hyperlink_t);
  link.target = "";
  ExpectRefused(fm_sheet_set_hyperlink(wb.handle, 0, &link), "hl.target must not be empty");

  fm_row_break_t brk = FM_STRUCT_INIT(fm_row_break_t);
  brk.first = 5;
  brk.last = 2;
  ExpectRefused(fm_sheet_set_row_break(wb.handle, 0, 3, &brk), "brk.first and last must be within the break span");

  fm_protected_range_t range = FM_STRUCT_INIT(fm_protected_range_t);
  range.algorithm_name = "";
  const char* name = nullptr;
  ExpectRefused(fm_sheet_add_protected_range(wb.handle, 0, &range, &name), "range.algorithm_name must not be empty");

  fm_value_t value{};
  value.kind = FM_VALUE_KIND_NUMBER;
  value.u.number = kNan;
  ExpectRefused(fm_sheet_set_value(wb.handle, 0, 0, 0, &value), "value.u.number must be finite");

  fm_phonetic_run_t run{};
  ExpectRefused(fm_sheet_set_cell_phonetic_runs(wb.handle, 0, 0, 0, FM_TEXT_OFFSET_UNIT_UTF16, &run, 1),
                "runs[0].text must not be NULL", kNullPointer);

  fm_filter_column_t column{};
  column.kind = 99;
  fm_auto_filter_t filter = FM_STRUCT_INIT(fm_auto_filter_t);
  filter.range = kRange;
  filter.columns = &column;
  filter.column_count = 1;
  ExpectRefused(fm_sheet_set_auto_filter(wb.handle, 0, &filter), "filter.columns[0].kind 99 is out of range");
}

TEST(FormulonCApiRefusalPaths, DrawingAndSparklineRecords) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::uint32_t object_id = 0;

  fm_shape_spec_t shape = FM_STRUCT_INIT(fm_shape_spec_t);
  shape.placement = FM_STRUCT_INIT(fm_drawing_placement_spec_t);
  shape.placement.anchor.kind = FM_ANCHOR_KIND_TWO_CELL;
  shape.placement.anchor.to_row = 4;
  shape.placement.anchor.to_col = 4;
  shape.flip_h = 7;
  ExpectRefused(fm_sheet_add_shape(wb.handle, 0, &shape, &object_id), "spec.flip_h 7 is out of range");

  const std::uint8_t bytes[] = {0U};
  fm_drawing_placement_spec_t placement = FM_STRUCT_INIT(fm_drawing_placement_spec_t);
  placement.hidden = 7;
  ExpectRefused(fm_sheet_add_picture(wb.handle, 0, bytes, sizeof(bytes), &placement, &object_id),
                "opts.hidden 7 is out of range");

  fm_sparkline_group_t group = FM_STRUCT_INIT(fm_sparkline_group_t);
  group.date_axis_ref = "";
  const fm_sparkline_t items[] = {{"Sheet1!A1:C1", "D1"}};
  const char* group_id = nullptr;
  ExpectRefused(fm_sheet_add_sparkline_group(wb.handle, 0, &group, items, 1, &group_id),
                "group.date_axis_ref must not be empty");
}

TEST(FormulonCApiRefusalPaths, PivotAndNotationRecords) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::size_t index = 0;

  fm_pivot_filter_t filter = FM_STRUCT_INIT(fm_pivot_filter_t);
  filter.kind = 999;
  ExpectRefused(fm_sheet_add_pivot_filter(wb.handle, 0, 0, &filter, &index), "spec.kind 999 is out of range");

  fm_pivot_data_field_t data_field = FM_STRUCT_INIT(fm_pivot_data_field_t);
  data_field.aggregation = 999;
  ExpectRefused(fm_sheet_add_pivot_data_field(wb.handle, 0, 0, &data_field, &index),
                "spec.aggregation 999 is out of range");

  fm_pivot_date_group_t dates = FM_STRUCT_INIT(fm_pivot_date_group_t);
  dates.auto_start = 7;
  ExpectRefused(fm_sheet_set_pivot_field_date_group(wb.handle, 0, 0, 0, &dates), "group.auto_start 7 is out of range");

  fm_reference_notation_spec_t notation = FM_STRUCT_INIT(fm_reference_notation_spec_t);
  notation.r1c1 = 7;
  const char* formula = nullptr;
  ExpectRefused(fm_canonicalize_formula("=A1", "mac-365-ja_JP", &notation, &formula), "spec.r1c1 7 is out of range");
}
