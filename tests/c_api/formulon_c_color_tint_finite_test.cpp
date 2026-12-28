// Every write that takes an `fm_color_t` refuses a NaN or infinite `tint`,
// naming the colour by its path from the entry's parameter.

#include <cstdint>
#include <functional>
#include <limits>
#include <string>

#include "c_api/formulon_c.h"
#include "formulon_c_test_helpers.h"
#include "gtest/gtest.h"

namespace {

fm_color_t Theme(double tint) {
  fm_color_t c{};
  c.kind = FM_COLOR_KIND_THEME;
  c.theme = 4;
  c.tint = tint;
  return c;
}

fm_color_t Rgb(double tint) {
  fm_color_t c{};
  c.kind = FM_COLOR_KIND_RGB;
  c.argb = 0xFF336699U;
  c.tint = tint;
  return c;
}

fm_font_t Font(double tint) {
  fm_font_t font{};
  font.color = Theme(tint);
  return font;
}

fm_fill_t Fill(double foreground, double background) {
  fm_fill_t fill{};
  fill.pattern = FM_FILL_PATTERN_SOLID;
  fill.foreground = Theme(foreground);
  fill.background = Theme(background);
  return fill;
}

// ---- style tables -----------------------------------------------------------

fm_status_t AddFont(fm_workbook_t* wb, double tint) {
  const fm_font_t font = Font(tint);
  uint32_t index = 0;
  return fm_workbook_add_font(wb, &font, &index);
}

fm_status_t SetFont(fm_workbook_t* wb, double tint) {
  const fm_font_t font = Font(tint);
  return fm_workbook_set_font(wb, 0, &font);
}

fm_status_t SetDefaultFont(fm_workbook_t* wb, double tint) {
  const fm_font_t font = Font(tint);
  return fm_workbook_set_default_font(wb, &font);
}

fm_status_t AddFillForeground(fm_workbook_t* wb, double tint) {
  const fm_fill_t fill = Fill(tint, 0.0);
  uint32_t index = 0;
  return fm_workbook_add_fill(wb, &fill, &index);
}

fm_status_t AddFillBackground(fm_workbook_t* wb, double tint) {
  const fm_fill_t fill = Fill(0.0, tint);
  uint32_t index = 0;
  return fm_workbook_add_fill(wb, &fill, &index);
}

fm_status_t SetFillGradientStop(fm_workbook_t* wb, double tint) {
  fm_gradient_stop_t stops[2]{};
  stops[0].color = Theme(0.0);
  stops[1].position = 1.0;
  stops[1].color = Theme(tint);
  fm_fill_t fill{};
  fill.has_gradient = 1;
  fill.gradient_stops = stops;
  fill.gradient_stop_count = 2;
  return fm_workbook_set_fill(wb, 0, &fill);
}

fm_status_t AddBorder(fm_workbook_t* wb, double tint) {
  fm_border_t border{};
  border.left.color = Theme(tint);
  uint32_t index = 0;
  return fm_workbook_add_border(wb, &border, &index);
}

fm_status_t SetBorder(fm_workbook_t* wb, double tint) {
  fm_border_t border{};
  border.diagonal.color = Theme(tint);
  return fm_workbook_set_border(wb, 0, &border);
}

fm_status_t AddBatch(fm_workbook_t* wb, const fm_font_t& font, const fm_fill_t& fill, const fm_border_t& border) {
  uint32_t font_index = 0;
  uint32_t fill_index = 0;
  uint32_t border_index = 0;
  fm_styles_batch_spec_t batch = FM_STRUCT_INIT(fm_styles_batch_spec_t);
  batch.fonts = &font;
  batch.font_count = 1;
  batch.font_indices = &font_index;
  batch.fills = &fill;
  batch.fill_count = 1;
  batch.fill_indices = &fill_index;
  batch.borders = &border;
  batch.border_count = 1;
  batch.border_indices = &border_index;
  return fm_workbook_add_batch(wb, &batch);
}

fm_status_t BatchFont(fm_workbook_t* wb, double tint) {
  return AddBatch(wb, Font(tint), Fill(0.0, 0.0), fm_border_t{});
}

fm_status_t BatchFill(fm_workbook_t* wb, double tint) {
  return AddBatch(wb, Font(0.0), Fill(tint, 0.0), fm_border_t{});
}

fm_status_t BatchBorder(fm_workbook_t* wb, double tint) {
  fm_border_t border{};
  border.top.color = Theme(tint);
  return AddBatch(wb, Font(0.0), Fill(0.0, 0.0), border);
}

fm_status_t AddDxfFont(fm_workbook_t* wb, double tint) {
  fm_dxf_t dxf{};
  dxf.has_font = 1;
  dxf.font = Font(tint);
  uint32_t index = 0;
  return fm_workbook_add_dxf(wb, &dxf, &index);
}

fm_status_t AddDxfFill(fm_workbook_t* wb, double tint) {
  fm_dxf_t dxf{};
  dxf.has_fill = 1;
  dxf.fill = Fill(0.0, tint);
  uint32_t index = 0;
  return fm_workbook_add_dxf(wb, &dxf, &index);
}

fm_status_t SetDxfBorder(fm_workbook_t* wb, double tint) {
  fm_dxf_t dxf{};
  dxf.has_border = 1;
  uint32_t index = 0;
  EXPECT_EQ(fm_workbook_add_dxf(wb, &dxf, &index), 0) << fm_get_last_error_message();
  dxf.border.bottom.color = Theme(tint);
  return fm_workbook_set_dxf(wb, index, &dxf);
}

// ---- cell format patch ------------------------------------------------------

fm_status_t UpdateFormat(fm_workbook_t* wb, const fm_cell_format_patch_t& patch) {
  const fm_cell_rect_t range{0, 0, 0, 0};
  return fm_sheet_update_cell_format(wb, 0, &range, &patch);
}

fm_status_t PatchFont(fm_workbook_t* wb, double tint) {
  fm_cell_format_patch_t patch = FM_STRUCT_INIT(fm_cell_format_patch_t);
  patch.font.color_op = FM_PATCH_OP_SET;
  patch.font.color = Theme(tint);
  return UpdateFormat(wb, patch);
}

fm_status_t PatchForeground(fm_workbook_t* wb, double tint) {
  fm_cell_format_patch_t patch = FM_STRUCT_INIT(fm_cell_format_patch_t);
  patch.fill.foreground_op = FM_PATCH_OP_SET;
  patch.fill.foreground = Theme(tint);
  return UpdateFormat(wb, patch);
}

fm_status_t PatchBackground(fm_workbook_t* wb, double tint) {
  fm_cell_format_patch_t patch = FM_STRUCT_INIT(fm_cell_format_patch_t);
  patch.fill.background_op = FM_PATCH_OP_SET;
  patch.fill.background = Theme(tint);
  return UpdateFormat(wb, patch);
}

fm_status_t PatchGradient(fm_workbook_t* wb, double tint) {
  fm_gradient_stop_t stop{};
  stop.color = Theme(tint);
  fm_fill_t gradient{};
  gradient.has_gradient = 1;
  gradient.gradient_stops = &stop;
  gradient.gradient_stop_count = 1;
  fm_cell_format_patch_t patch = FM_STRUCT_INIT(fm_cell_format_patch_t);
  patch.fill.gradient_op = FM_PATCH_OP_SET;
  patch.fill.gradient = &gradient;
  return UpdateFormat(wb, patch);
}

fm_status_t PatchBorder(fm_workbook_t* wb, double tint) {
  fm_cell_format_patch_t patch = FM_STRUCT_INIT(fm_cell_format_patch_t);
  patch.border.right.color_op = FM_PATCH_OP_SET;
  patch.border.right.color = Theme(tint);
  return UpdateFormat(wb, patch);
}

// ---- conditional formats ----------------------------------------------------

fm_status_t AddColorScale(fm_workbook_t* wb, double tint, const char** out_id) {
  const fm_cell_rect_t range{0, 0, 9, 0};
  fm_cfvo_t thresholds[2]{};
  thresholds[0].type = FM_CF_VALUE_OBJECT_TYPE_MIN;
  thresholds[1].type = FM_CF_VALUE_OBJECT_TYPE_MAX;
  const fm_color_t colors[2]{Theme(0.0), Theme(tint)};
  fm_cf_rule_t rule = FM_STRUCT_INIT(fm_cf_rule_t);
  rule.type = FM_CF_RULE_TYPE_COLOR_SCALE;
  rule.ranges = &range;
  rule.range_count = 1;
  rule.color_scale_thresholds = thresholds;
  rule.color_scale_colors = colors;
  rule.color_scale_count = 2;
  return fm_sheet_add_cf_rule(wb, 0, &rule, out_id);
}

fm_cf_rule_t DataBarRule(const fm_cell_rect_t* range) {
  fm_cf_rule_t rule = FM_STRUCT_INIT(fm_cf_rule_t);
  rule.type = FM_CF_RULE_TYPE_DATA_BAR;
  rule.ranges = range;
  rule.range_count = 1;
  rule.has_data_bar = 1;
  rule.data_bar_min.type = FM_CF_VALUE_OBJECT_TYPE_MIN;
  rule.data_bar_max.type = FM_CF_VALUE_OBJECT_TYPE_MAX;
  rule.data_bar_fill = Theme(0.0);
  return rule;
}

fm_status_t AddDataBar(fm_workbook_t* wb, fm_color_t fm_cf_rule_t::*member, double tint) {
  const fm_cell_rect_t range{0, 0, 9, 0};
  fm_cf_rule_t rule = DataBarRule(&range);
  rule.*member = Theme(tint);
  const char* id = nullptr;
  return fm_sheet_add_cf_rule(wb, 0, &rule, &id);
}

fm_status_t AddRuleFormat(fm_workbook_t* wb, double tint) {
  const fm_cell_rect_t range{0, 0, 9, 0};
  fm_dxf_t format{};
  format.has_font = 1;
  format.font = Font(tint);
  fm_cf_rule_t rule = FM_STRUCT_INIT(fm_cf_rule_t);
  rule.type = FM_CF_RULE_TYPE_CELL_IS;
  rule.has_op = 1;
  rule.op = FM_COMPARISON_OPERATOR_GREATER_THAN;
  rule.formula1 = "1";
  rule.format = &format;
  rule.ranges = &range;
  rule.range_count = 1;
  const char* id = nullptr;
  return fm_sheet_add_cf_rule(wb, 0, &rule, &id);
}

fm_status_t UpdateColorScale(fm_workbook_t* wb, double tint) {
  const char* id = nullptr;
  EXPECT_EQ(AddColorScale(wb, 0.0, &id), 0) << fm_get_last_error_message();
  const std::string rule_id = id == nullptr ? "" : id;
  const fm_color_t colors[2]{Theme(tint), Theme(0.0)};
  fm_cf_rule_patch_t patch = FM_STRUCT_INIT(fm_cf_rule_patch_t);
  patch.color_scale.colors_op = FM_PATCH_OP_SET;
  patch.color_scale.colors = colors;
  patch.color_scale.colors_count = 2;
  return fm_sheet_update_cf_rule(wb, 0, rule_id.c_str(), &patch);
}

fm_status_t UpdateDataBarFill(fm_workbook_t* wb, double tint) {
  EXPECT_EQ(AddDataBar(wb, &fm_cf_rule_t::data_bar_fill, 0.0), 0) << fm_get_last_error_message();
  fm_cf_rule_patch_t patch = FM_STRUCT_INIT(fm_cf_rule_patch_t);
  patch.data_bar.fill_op = FM_PATCH_OP_SET;
  patch.data_bar.fill = Theme(tint);
  return fm_sheet_update_cf_rule_at(wb, 0, 0, &patch);
}

// ---- tab, resolution, sparklines --------------------------------------------

fm_status_t SetTabColor(fm_workbook_t* wb, double tint) {
  const fm_color_t color = Theme(tint);
  return fm_sheet_set_tab_color(wb, 0, &color);
}

fm_status_t ResolveColor(fm_workbook_t* wb, double tint) {
  const fm_color_t color = Theme(tint);
  uint32_t argb = 0;
  int32_t resolution = 0;
  return fm_workbook_resolve_color(wb, &color, 0, &argb, &resolution);
}

fm_status_t AddSparklines(fm_workbook_t* wb, double tint, const char** out_id) {
  const fm_sparkline_t item{"Sheet1!A1:D1", "F1"};
  fm_sparkline_group_t group = FM_STRUCT_INIT(fm_sparkline_group_t);
  group.line_width_pt = 0.75;
  group.empty_cells_as = FM_BLANKS_AS_GAP;
  group.color_low = Theme(tint);
  return fm_sheet_add_sparkline_group(wb, 0, &group, &item, 1, out_id);
}

fm_status_t AddSparklineGroup(fm_workbook_t* wb, double tint) {
  const char* id = nullptr;
  return AddSparklines(wb, tint, &id);
}

fm_status_t UpdateSparklineGroup(fm_workbook_t* wb, double tint) {
  const char* id = nullptr;
  EXPECT_EQ(AddSparklines(wb, 0.0, &id), 0) << fm_get_last_error_message();
  const std::string group_id = id == nullptr ? "" : id;
  fm_sparkline_group_patch_t patch = FM_STRUCT_INIT(fm_sparkline_group_patch_t);
  patch.color_high_op = FM_PATCH_OP_SET;
  patch.color_high = Theme(tint);
  return fm_sheet_update_sparkline_group(wb, 0, group_id.c_str(), &patch);
}

// ---- shapes -----------------------------------------------------------------

fm_shape_spec_t RectSpec() {
  fm_shape_spec_t spec = FM_STRUCT_INIT(fm_shape_spec_t);
  spec.placement = FM_STRUCT_INIT(fm_drawing_placement_spec_t);
  spec.placement.anchor.kind = FM_ANCHOR_KIND_TWO_CELL;
  spec.placement.anchor.from_row = 1;
  spec.placement.anchor.from_col = 1;
  spec.placement.anchor.to_row = 5;
  spec.placement.anchor.to_col = 4;
  spec.preset_geometry = "rect";
  return spec;
}

fm_status_t AddShape(fm_workbook_t* wb, const fm_shape_spec_t& spec) {
  uint32_t id = 0;
  return fm_sheet_add_shape(wb, 0, &spec, &id);
}

fm_status_t AddShapeFill(fm_workbook_t* wb, double tint) {
  fm_shape_spec_t spec = RectSpec();
  spec.fill.color.base = Rgb(tint);
  return AddShape(wb, spec);
}

fm_status_t AddShapeLine(fm_workbook_t* wb, double tint) {
  fm_shape_spec_t spec = RectSpec();
  spec.line.color.base = Theme(tint);
  return AddShape(wb, spec);
}

fm_status_t AddShapeFontColor(fm_workbook_t* wb, double tint) {
  fm_shape_spec_t spec = RectSpec();
  spec.font_color.base = Theme(tint);
  return AddShape(wb, spec);
}

fm_status_t AddShapeOmittedFillColor(fm_workbook_t* wb, double tint) {
  fm_shape_spec_t spec = RectSpec();
  spec.fill.color.base.tint = tint;
  return AddShape(wb, spec);
}

fm_status_t AddShapeOmittedFontColor(fm_workbook_t* wb, double tint) {
  fm_shape_spec_t spec = RectSpec();
  spec.font_color.base.tint = tint;
  return AddShape(wb, spec);
}

fm_status_t UpdateShape(fm_workbook_t* wb, const fm_shape_patch_t& patch) {
  const fm_shape_spec_t spec = RectSpec();
  uint32_t id = 0;
  EXPECT_EQ(fm_sheet_add_shape(wb, 0, &spec, &id), 0) << fm_get_last_error_message();
  return fm_sheet_update_shape(wb, 0, id, nullptr, &patch);
}

fm_status_t UpdateShapeFill(fm_workbook_t* wb, double tint) {
  fm_shape_patch_t patch = FM_STRUCT_INIT(fm_shape_patch_t);
  patch.fill.color_op = FM_PATCH_OP_SET;
  patch.fill.color.base = Theme(tint);
  return UpdateShape(wb, patch);
}

fm_status_t UpdateShapeLine(fm_workbook_t* wb, double tint) {
  fm_shape_patch_t patch = FM_STRUCT_INIT(fm_shape_patch_t);
  patch.line.color_op = FM_PATCH_OP_SET;
  patch.line.color.base = Rgb(tint);
  return UpdateShape(wb, patch);
}

fm_status_t UpdateShapeFontColor(fm_workbook_t* wb, double tint) {
  fm_shape_patch_t patch = FM_STRUCT_INIT(fm_shape_patch_t);
  patch.font_color_op = FM_PATCH_OP_SET;
  patch.font_color.base = Theme(tint);
  return UpdateShape(wb, patch);
}

// ---- charts -----------------------------------------------------------------

// A line chart over a 5 x 4 data grid.
uint32_t InsertChart(fm_workbook_t* wb) {
  for (uint32_t col = 1; col < 4; ++col) {
    EXPECT_EQ(fm_sheet_set_text(wb, 0, 0, col, "S"), 0);
  }
  for (uint32_t row = 1; row < 5; ++row) {
    EXPECT_EQ(fm_sheet_set_text(wb, 0, row, 0, "c"), 0);
    for (uint32_t col = 1; col < 4; ++col) {
      EXPECT_EQ(fm_sheet_set_number(wb, 0, row, col, static_cast<double>(row * col)), 0);
    }
  }
  fm_chart_spec_t spec = FM_STRUCT_INIT(fm_chart_spec_t);
  spec.type = FM_CHART_PLOT_TYPE_LINE;
  spec.source = "Sheet1!$A$1:$D$5";
  spec.placement = FM_STRUCT_INIT(fm_drawing_placement_spec_t);
  spec.placement.anchor.kind = FM_ANCHOR_KIND_TWO_CELL;
  spec.placement.anchor.from_row = 6;
  uint32_t id = 0;
  EXPECT_EQ(fm_sheet_add_chart(wb, 0, &spec, &id), 0) << fm_get_last_error_message();
  return id;
}

fm_status_t ChartAreaFill(fm_workbook_t* wb, double tint) {
  const uint32_t id = InsertChart(wb);
  fm_chart_display_patch_t patch = FM_STRUCT_INIT(fm_chart_display_patch_t);
  patch.chart_area.fill.color_op = FM_PATCH_OP_SET;
  patch.chart_area.fill.color.base = Theme(tint);
  return fm_sheet_update_chart_display(wb, 0, id, &patch);
}

fm_status_t PlotAreaLine(fm_workbook_t* wb, double tint) {
  const uint32_t id = InsertChart(wb);
  fm_chart_display_patch_t patch = FM_STRUCT_INIT(fm_chart_display_patch_t);
  patch.plot_area.line.color_op = FM_PATCH_OP_SET;
  patch.plot_area.line.color.base = Rgb(tint);
  return fm_sheet_update_chart_display(wb, 0, id, &patch);
}

fm_status_t SeriesFill(fm_workbook_t* wb, double tint) {
  const uint32_t id = InsertChart(wb);
  fm_chart_series_patch_t patch = FM_STRUCT_INIT(fm_chart_series_patch_t);
  patch.fill.color_op = FM_PATCH_OP_SET;
  patch.fill.color.base = Rgb(tint);
  return fm_sheet_update_chart_series(wb, 0, id, 0, 0, &patch);
}

fm_status_t SeriesLabelColor(fm_workbook_t* wb, double tint) {
  const uint32_t id = InsertChart(wb);
  fm_chart_series_patch_t patch = FM_STRUCT_INIT(fm_chart_series_patch_t);
  patch.labels_op = FM_PATCH_OP_SET;
  patch.labels.font_color_op = FM_PATCH_OP_SET;
  patch.labels.font_color = Rgb(tint);
  return fm_sheet_update_chart_series(wb, 0, id, 0, 0, &patch);
}

fm_status_t PointLine(fm_workbook_t* wb, double tint) {
  const uint32_t id = InsertChart(wb);
  fm_chart_point_patch_t patch = FM_STRUCT_INIT(fm_chart_point_patch_t);
  patch.line.color_op = FM_PATCH_OP_SET;
  patch.line.color.base = Theme(tint);
  return fm_sheet_update_chart_point(wb, 0, id, 0, 0, 0, &patch);
}

fm_status_t AddSeriesFill(fm_workbook_t* wb, double tint) {
  const uint32_t id = InsertChart(wb);
  fm_chart_series_patch_t patch = FM_STRUCT_INIT(fm_chart_series_patch_t);
  patch.fill.color_op = FM_PATCH_OP_SET;
  patch.fill.color.base = Theme(tint);
  uint32_t series_id = 0;
  return fm_sheet_add_chart_series(wb, 0, id, 0, &patch, &series_id);
}

// ---- table ------------------------------------------------------------------

struct Case {
  const char* path;
  std::function<fm_status_t(fm_workbook_t*, double)> write;
};

TEST(FormulonCApiColorTintFinite, EveryColorWriteRefusesANonFiniteTint) {
  const Case cases[] = {
      {"record.color", AddFont},
      {"record.color", SetFont},
      {"record.color", SetDefaultFont},
      {"record.foreground", AddFillForeground},
      {"record.background", AddFillBackground},
      {"record.gradient_stops[1].color", SetFillGradientStop},
      {"record.left.color", AddBorder},
      {"record.diagonal.color", SetBorder},
      {"batch.fonts[0].color", BatchFont},
      {"batch.fills[0].foreground", BatchFill},
      {"batch.borders[0].top.color", BatchBorder},
      {"record.font.color", AddDxfFont},
      {"record.fill.background", AddDxfFill},
      {"record.border.bottom.color", SetDxfBorder},
      {"font.color", PatchFont},
      {"fill.foreground", PatchForeground},
      {"fill.background", PatchBackground},
      {"fill.gradient_stops[0].color", PatchGradient},
      {"border.right.color", PatchBorder},
      {"rule.color_scale_colors[1]",
       [](fm_workbook_t* wb, double tint) {
         const char* id = nullptr;
         return AddColorScale(wb, tint, &id);
       }},
      {"rule.data_bar_fill",
       [](fm_workbook_t* wb, double tint) { return AddDataBar(wb, &fm_cf_rule_t::data_bar_fill, tint); }},
      {"rule.data_bar_negative_fill",
       [](fm_workbook_t* wb, double tint) { return AddDataBar(wb, &fm_cf_rule_t::data_bar_negative_fill, tint); }},
      {"rule.data_bar_border",
       [](fm_workbook_t* wb, double tint) { return AddDataBar(wb, &fm_cf_rule_t::data_bar_border, tint); }},
      {"rule.data_bar_negative_border",
       [](fm_workbook_t* wb, double tint) { return AddDataBar(wb, &fm_cf_rule_t::data_bar_negative_border, tint); }},
      {"rule.data_bar_axis_color",
       [](fm_workbook_t* wb, double tint) { return AddDataBar(wb, &fm_cf_rule_t::data_bar_axis_color, tint); }},
      {"rule.format.font.color", AddRuleFormat},
      {"color_scale.colors[0]", UpdateColorScale},
      {"data_bar.fill", UpdateDataBarFill},
      {"color", SetTabColor},
      {"spec", ResolveColor},
      {"group.color_low", AddSparklineGroup},
      {"color_high", UpdateSparklineGroup},
      {"spec.fill.color.base", AddShapeFill},
      {"spec.fill.color.base", AddShapeOmittedFillColor},
      {"spec.line.color.base", AddShapeLine},
      {"spec.font_color.base", AddShapeFontColor},
      {"spec.font_color.base", AddShapeOmittedFontColor},
      {"fill.color.base", UpdateShapeFill},
      {"line.color.base", UpdateShapeLine},
      {"font_color.base", UpdateShapeFontColor},
      {"chart_area.fill.color.base", ChartAreaFill},
      {"plot_area.line.color.base", PlotAreaLine},
      {"fill.color.base", SeriesFill},
      {"labels.font_color", SeriesLabelColor},
      {"line.color.base", PointLine},
      {"fill.color.base", AddSeriesFill},
  };
  const double values[] = {std::numeric_limits<double>::quiet_NaN(), std::numeric_limits<double>::infinity()};
  for (const Case& c : cases) {
    for (const double tint : values) {
      WorkbookGuard wb;
      ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
      const std::string message = std::string(c.path) + ".tint must be finite";
      EXPECT_EQ(c.write(wb.handle, tint), FM_STATUS_INVALID_ARGUMENT) << message << " tint=" << tint;
      EXPECT_EQ(std::string(fm_get_last_error_message()), message) << "tint=" << tint;
    }
  }
}

TEST(FormulonCApiColorTintFinite, AHugeFiniteTintStaysFinite) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  const fm_font_t font = Font(1e308);
  uint32_t index = 0;
  ASSERT_EQ(fm_workbook_add_font(wb.handle, &font, &index), 0) << fm_get_last_error_message();
  fm_font_t got{};
  ASSERT_EQ(fm_workbook_get_font_at(wb.handle, index, &got), 0) << fm_get_last_error_message();
  EXPECT_EQ(got.color.tint, 1e308);
}

}  // namespace
