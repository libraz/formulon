// C ABI chart edits through patch records: per-role series inputs (reference
// and literal), the axis / labels / display / legend members, the plot-type
// vocabulary with its bar direction, and the point override rules.

#include <cstddef>
#include <cstdint>
#include <limits>
#include <string>
#include <utility>
#include <vector>

#include "c_api/formulon_c.h"
#include "c_api/parts/common.h"
#include "formulon_c_test_helpers.h"
#include "gtest/gtest.h"
#include "io/zip_reader.h"
#include "passthrough_part.h"
#include "workbook.h"

namespace {

struct ChartGuard {
  fm_chart_t* handle = nullptr;
  ~ChartGuard() { fm_chart_destroy(handle); }
};

/// Sheet1: B1:D1 names, A2:A5 text categories, B2:D5 numbers.
void FillGrid(fm_workbook_t* wb) {
  const char* names[] = {"S1", "S2", "S3"};
  const char* cats[] = {"a", "b", "c", "d"};
  for (std::uint32_t c = 0; c < 3; ++c) {
    ASSERT_EQ(fm_sheet_set_text(wb, 0, 0, c + 1, names[c]), FM_STATUS_OK);
  }
  for (std::uint32_t r = 0; r < 4; ++r) {
    ASSERT_EQ(fm_sheet_set_text(wb, 0, r + 1, 0, cats[r]), FM_STATUS_OK);
    for (std::uint32_t c = 0; c < 3; ++c) {
      ASSERT_EQ(fm_sheet_set_number(wb, 0, r + 1, c + 1, static_cast<double>((r + 1) * (c + 2))), FM_STATUS_OK);
    }
  }
}

fm_chart_spec_t InsertOptions(int32_t type, int32_t bar_direction) {
  fm_chart_spec_t o = FM_STRUCT_INIT(fm_chart_spec_t);
  o.type = type;
  o.bar_direction = bar_direction;
  o.source = "Sheet1!$A$1:$D$5";
  o.has_legend = 1;
  o.legend = FM_CHART_LEGEND_POSITION_RIGHT;
  o.placement = FM_STRUCT_INIT(fm_drawing_placement_spec_t);
  o.placement.anchor.kind = FM_ANCHOR_KIND_TWO_CELL;
  o.placement.anchor.edit_as = FM_ANCHOR_EDIT_AS_TWO_CELL;
  o.placement.anchor.from_row = 6;
  return o;
}

std::uint32_t InsertChart(fm_workbook_t* wb, int32_t type = FM_CHART_PLOT_TYPE_BAR,
                          int32_t bar_direction = FM_CHART_BAR_DIRECTION_COLUMN) {
  const fm_chart_spec_t o = InsertOptions(type, bar_direction);
  std::uint32_t id = 0;
  EXPECT_EQ(fm_sheet_add_chart(wb, 0, &o, &id), FM_STATUS_OK) << fm_get_last_error_message();
  return id;
}

void OpenChart(fm_workbook_t* wb, std::uint32_t id, ChartGuard* out) {
  fm_chart_destroy(out->handle);
  out->handle = nullptr;
  std::int32_t present = 0;
  ASSERT_EQ(fm_sheet_get_chart(wb, 0, id, &present, &out->handle), FM_STATUS_OK) << fm_get_last_error_message();
  ASSERT_EQ(present, 1);
}

fm_chart_info_t Info(const ChartGuard& chart) {
  fm_chart_info_t info = FM_STRUCT_INIT(fm_chart_info_t);
  EXPECT_EQ(fm_chart_get_info(chart.handle, &info), FM_STATUS_OK);
  return info;
}

fm_chart_series_info_t Series(const ChartGuard& chart, std::size_t plot, std::size_t series) {
  fm_chart_series_info_t s = FM_STRUCT_INIT(fm_chart_series_info_t);
  EXPECT_EQ(fm_chart_get_series_at(chart.handle, plot, series, &s), FM_STATUS_OK) << fm_get_last_error_message();
  return s;
}

fm_chart_plot_info_t Plot(const ChartGuard& chart, std::size_t plot) {
  fm_chart_plot_info_t p = FM_STRUCT_INIT(fm_chart_plot_info_t);
  EXPECT_EQ(fm_chart_get_plot_at(chart.handle, plot, &p), FM_STATUS_OK);
  return p;
}

std::uint32_t AxisId(const ChartGuard& chart, std::int32_t kind) {
  const fm_chart_info_t info = Info(chart);
  for (std::size_t i = 0; i < info.axis_count; ++i) {
    fm_chart_axis_info_t a = FM_STRUCT_INIT(fm_chart_axis_info_t);
    EXPECT_EQ(fm_chart_get_axis_at(chart.handle, i, &a), FM_STATUS_OK);
    if (a.kind == kind) {
      return a.id;
    }
  }
  ADD_FAILURE() << "no axis of kind " << kind;
  return 0;
}

fm_chart_axis_info_t Axis(const ChartGuard& chart, std::uint32_t id) {
  const fm_chart_info_t info = Info(chart);
  for (std::size_t i = 0; i < info.axis_count; ++i) {
    fm_chart_axis_info_t a = FM_STRUCT_INIT(fm_chart_axis_info_t);
    EXPECT_EQ(fm_chart_get_axis_at(chart.handle, i, &a), FM_STATUS_OK);
    if (a.id == id) {
      return a;
    }
  }
  ADD_FAILURE() << "no axis with id " << id;
  return FM_STRUCT_INIT(fm_chart_axis_info_t);
}

void SaveAndReload(const WorkbookGuard& source, WorkbookGuard* out) {
  BufferGuard saved;
  ASSERT_EQ(fm_workbook_save(source.handle, FM_WORKBOOK_FORMAT_XLSX, &saved.data, &saved.len), FM_STATUS_OK)
      << fm_get_last_error_message();
  ASSERT_EQ(fm_workbook_load(saved.data, saved.len, nullptr, &out->handle), FM_STATUS_OK)
      << fm_get_last_error_message();
}

fm_chart_data_source_spec_t Ref(const char* formula) {
  return fm_chart_data_source_spec_t{FM_CHART_SOURCE_KIND_REF, formula, nullptr, 0};
}

fm_chart_data_source_spec_t Literal(const std::vector<fm_chart_literal_info_t>& points) {
  return fm_chart_data_source_spec_t{FM_CHART_SOURCE_KIND_LITERAL, nullptr, points.data(),
                                     static_cast<uint32_t>(points.size())};
}

fm_chart_literal_info_t NumberPoint(std::uint32_t idx, double number) {
  fm_chart_literal_info_t p = FM_STRUCT_INIT(fm_chart_literal_info_t);
  p.idx = idx;
  p.is_text = 0;
  p.number = number;
  return p;
}

fm_chart_literal_info_t TextPoint(std::uint32_t idx, const char* text) {
  fm_chart_literal_info_t p = FM_STRUCT_INIT(fm_chart_literal_info_t);
  p.idx = idx;
  p.is_text = 1;
  p.text = text;
  return p;
}

// ---------------------------------------------------------------------------
// Series inputs
// ---------------------------------------------------------------------------

TEST(FormulonCApiChartPatch, SeriesPatchWritesLiteralNameAndValuesAndTheyRoundTrip) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  FillGrid(wb.handle);
  const std::uint32_t id = InsertChart(wb.handle);

  const std::vector<fm_chart_literal_info_t> name = {TextPoint(0, "Total")};
  const std::vector<fm_chart_literal_info_t> values = {NumberPoint(0, 1.5), NumberPoint(1, 2.5), NumberPoint(2, 4.0)};
  fm_chart_series_patch_t patch = FM_STRUCT_INIT(fm_chart_series_patch_t);
  patch.name_op = FM_PATCH_OP_SET;
  patch.name = Literal(name);
  patch.values_op = FM_PATCH_OP_SET;
  patch.values = Literal(values);
  ASSERT_EQ(fm_sheet_update_chart_series(wb.handle, 0, id, 0, 0, &patch), FM_STATUS_OK) << fm_get_last_error_message();

  const auto check = [&](const ChartGuard& chart) {
    const fm_chart_series_info_t s = Series(chart, 0, 0);
    EXPECT_EQ(s.name.kind, FM_CHART_SOURCE_KIND_LITERAL);
    ASSERT_EQ(s.name.literal_count, 1U);
    fm_chart_literal_info_t point = FM_STRUCT_INIT(fm_chart_literal_info_t);
    ASSERT_EQ(fm_chart_get_series_literal_at(chart.handle, 0, 0, FM_CHART_ROLE_NAME, 0, &point), FM_STATUS_OK);
    EXPECT_EQ(point.is_text, 1);
    EXPECT_STREQ(point.text, "Total");

    EXPECT_EQ(s.values.kind, FM_CHART_SOURCE_KIND_LITERAL);
    ASSERT_EQ(s.values.literal_count, 3U);
    const double expected[] = {1.5, 2.5, 4.0};
    for (std::size_t i = 0; i < 3U; ++i) {
      ASSERT_EQ(fm_chart_get_series_literal_at(chart.handle, 0, 0, FM_CHART_ROLE_VALUES, i, &point), FM_STATUS_OK);
      EXPECT_EQ(point.is_text, 0) << i;
      EXPECT_EQ(point.number, expected[i]) << i;
    }
    // The other series keep their references.
    EXPECT_EQ(Series(chart, 0, 1).values.kind, FM_CHART_SOURCE_KIND_REF);
  };

  ChartGuard chart;
  OpenChart(wb.handle, id, &chart);
  check(chart);

  WorkbookGuard reloaded;
  SaveAndReload(wb, &reloaded);
  ChartGuard reloaded_chart;
  OpenChart(reloaded.handle, id, &reloaded_chart);
  check(reloaded_chart);
}

TEST(FormulonCApiChartPatch, SeriesPatchOpsKeepSetAndRemovePerRole) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  FillGrid(wb.handle);
  const std::uint32_t id = InsertChart(wb.handle);
  ChartGuard chart;
  OpenChart(wb.handle, id, &chart);
  ASSERT_EQ(Series(chart, 0, 0).name.kind, FM_CHART_SOURCE_KIND_REF);
  ASSERT_EQ(Series(chart, 0, 0).categories.kind, FM_CHART_SOURCE_KIND_REF);

  // KEEP leaves every role alone whatever the spec beside it holds.
  fm_chart_series_patch_t patch = FM_STRUCT_INIT(fm_chart_series_patch_t);
  patch.values = Ref("Nope!$A$1:$A$2");
  ASSERT_EQ(fm_sheet_update_chart_series(wb.handle, 0, id, 0, 0, &patch), FM_STATUS_OK) << fm_get_last_error_message();
  OpenChart(wb.handle, id, &chart);
  EXPECT_STREQ(Series(chart, 0, 0).values.formula, "=Sheet1!$B$2:$B$5");

  // CLEAR removes name; SET with NONE removes categories.
  patch = FM_STRUCT_INIT(fm_chart_series_patch_t);
  patch.name_op = FM_PATCH_OP_CLEAR;
  patch.categories_op = FM_PATCH_OP_SET;
  patch.categories = fm_chart_data_source_spec_t{FM_CHART_SOURCE_KIND_NONE, nullptr, nullptr, 0};
  ASSERT_EQ(fm_sheet_update_chart_series(wb.handle, 0, id, 0, 0, &patch), FM_STATUS_OK) << fm_get_last_error_message();
  OpenChart(wb.handle, id, &chart);
  EXPECT_EQ(Series(chart, 0, 0).name.kind, FM_CHART_SOURCE_KIND_NONE);
  EXPECT_EQ(Series(chart, 0, 0).categories.kind, FM_CHART_SOURCE_KIND_NONE);
  EXPECT_EQ(Series(chart, 0, 0).values.kind, FM_CHART_SOURCE_KIND_REF);

  // A required role cannot be removed; nothing changes.
  for (const fm_patch_op_t op : {FM_PATCH_OP_CLEAR, FM_PATCH_OP_SET}) {
    patch = FM_STRUCT_INIT(fm_chart_series_patch_t);
    patch.values_op = op;
    patch.values = fm_chart_data_source_spec_t{FM_CHART_SOURCE_KIND_NONE, nullptr, nullptr, 0};
    EXPECT_EQ(fm_sheet_update_chart_series(wb.handle, 0, id, 0, 0, &patch), FM_STATUS_INVALID_ARGUMENT) << op;
  }
  // A value role is refused CLEAR under its own name, before the plot type is consulted.
  const struct {
    fm_patch_op_t fm_chart_series_patch_t::*op;
    const char* message;
    const char* context;
  } required[] = {{&fm_chart_series_patch_t::values_op, "values must not be null", "values_op=1"},
                  {&fm_chart_series_patch_t::y_op, "y must not be null", "y_op=1"},
                  {&fm_chart_series_patch_t::size_op, "size must not be null", "size_op=1"}};
  for (const auto& role : required) {
    patch = FM_STRUCT_INIT(fm_chart_series_patch_t);
    patch.*role.op = FM_PATCH_OP_CLEAR;
    EXPECT_EQ(fm_sheet_update_chart_series(wb.handle, 0, id, 0, 0, &patch), FM_STATUS_INVALID_ARGUMENT);
    EXPECT_STREQ(fm_get_last_error_message(), role.message);
    EXPECT_STREQ(fm_get_last_error_context(), role.context);
  }
  // A flag cannot be cleared either.
  patch = FM_STRUCT_INIT(fm_chart_series_patch_t);
  patch.smooth_op = FM_PATCH_OP_CLEAR;
  EXPECT_EQ(fm_sheet_update_chart_series(wb.handle, 0, id, 0, 0, &patch), FM_STATUS_INVALID_ARGUMENT);
  EXPECT_STREQ(fm_get_last_error_message(), "smooth must not be null");
  EXPECT_STREQ(fm_get_last_error_context(), "smooth_op=1");
  OpenChart(wb.handle, id, &chart);
  EXPECT_STREQ(Series(chart, 0, 0).values.formula, "=Sheet1!$B$2:$B$5");

  // An op outside KEEP / CLEAR / SET is refused under the field's own name.
  patch = FM_STRUCT_INIT(fm_chart_series_patch_t);
  patch.name_op = static_cast<fm_patch_op_t>(3);
  EXPECT_EQ(fm_sheet_update_chart_series(wb.handle, 0, id, 0, 0, &patch), FM_STATUS_INVALID_ARGUMENT);
  EXPECT_STREQ(fm_get_last_error_message(), "name_op is not a patch op");
  EXPECT_STREQ(fm_get_last_error_context(), "name_op=3");
  patch = FM_STRUCT_INIT(fm_chart_series_patch_t);
  patch.labels_op = FM_PATCH_OP_SET;
  patch.labels.position_op = static_cast<fm_patch_op_t>(3);
  EXPECT_EQ(fm_sheet_update_chart_series(wb.handle, 0, id, 0, 0, &patch), FM_STATUS_INVALID_ARGUMENT);
  EXPECT_STREQ(fm_get_last_error_message(), "labels.position_op is not a patch op");
  EXPECT_STREQ(fm_get_last_error_context(), "labels.position_op=3");

  // A reference input needs a formula; a literal input needs points.
  patch = FM_STRUCT_INIT(fm_chart_series_patch_t);
  patch.values_op = FM_PATCH_OP_SET;
  patch.values = Ref(nullptr);
  EXPECT_EQ(fm_sheet_update_chart_series(wb.handle, 0, id, 0, 0, &patch), FM_STATUS_BINDING_NULL_POINTER);
  patch.values = Ref("");
  EXPECT_EQ(fm_sheet_update_chart_series(wb.handle, 0, id, 0, 0, &patch), FM_STATUS_INVALID_ARGUMENT);
  patch.values = fm_chart_data_source_spec_t{FM_CHART_SOURCE_KIND_LITERAL, nullptr, nullptr, 0};
  EXPECT_EQ(fm_sheet_update_chart_series(wb.handle, 0, id, 0, 0, &patch), FM_STATUS_INVALID_ARGUMENT);
  OpenChart(wb.handle, id, &chart);
  EXPECT_STREQ(Series(chart, 0, 0).values.formula, "=Sheet1!$B$2:$B$5");
}

TEST(FormulonCApiChartPatch, AddedSeriesTakesALiteralValuesInput) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  FillGrid(wb.handle);
  const std::uint32_t id = InsertChart(wb.handle);
  ChartGuard chart;
  OpenChart(wb.handle, id, &chart);
  const std::uint32_t before = Plot(chart, 0).series_count;

  const std::vector<fm_chart_literal_info_t> values = {NumberPoint(0, 7.0), NumberPoint(1, 8.0)};
  fm_chart_series_patch_t patch = FM_STRUCT_INIT(fm_chart_series_patch_t);
  patch.values_op = FM_PATCH_OP_SET;
  patch.values = Literal(values);
  std::uint32_t added = 0;
  ASSERT_EQ(fm_sheet_add_chart_series(wb.handle, 0, id, 0, &patch, &added), FM_STATUS_OK)
      << fm_get_last_error_message();
  OpenChart(wb.handle, id, &chart);
  EXPECT_EQ(Plot(chart, 0).series_count, before + 1U);
  const fm_chart_series_info_t s = Series(chart, 0, before);
  EXPECT_EQ(s.values.kind, FM_CHART_SOURCE_KIND_LITERAL);
  EXPECT_EQ(s.values.literal_count, 2U);

  // A series without values is refused and adds nothing.
  fm_chart_series_patch_t empty = FM_STRUCT_INIT(fm_chart_series_patch_t);
  EXPECT_NE(fm_sheet_add_chart_series(wb.handle, 0, id, 0, &empty, &added), FM_STATUS_OK);
  OpenChart(wb.handle, id, &chart);
  EXPECT_EQ(Plot(chart, 0).series_count, before + 1U);
}

// ---------------------------------------------------------------------------
// Axis, labels, display, legend
// ---------------------------------------------------------------------------

TEST(FormulonCApiChartPatch, SeriesReferenceWithRefusedWhitespaceIsRefusedAndALineFeedIsTaken) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  FillGrid(wb.handle);
  const std::uint32_t id = InsertChart(wb.handle);
  ChartGuard chart;
  fm_chart_series_patch_t patch = FM_STRUCT_INIT(fm_chart_series_patch_t);
  patch.values_op = FM_PATCH_OP_SET;
  for (const char* formula : {"=Sheet1!$C$2:\t$C$5", "=\tSheet1!$C$2:$C$5", "=OFFSET(\tSheet1!$C$2,0,0,4,1)",
                              "=OFFSET (Sheet1!$C$2,0,0,4,1)"}) {
    SCOPED_TRACE(formula);
    patch.values = Ref(formula);
    EXPECT_EQ(fm_sheet_update_chart_series(wb.handle, 0, id, 0, 0, &patch), FM_STATUS_IO_CHART_INVALID_REFERENCE);
    EXPECT_STREQ(fm_get_last_error_context(), "field=values.formula");
    std::uint32_t series_id = 99;
    EXPECT_EQ(fm_sheet_add_chart_series(wb.handle, 0, id, 0, &patch, &series_id), FM_STATUS_IO_CHART_INVALID_REFERENCE);
    OpenChart(wb.handle, id, &chart);
    EXPECT_STREQ(Series(chart, 0, 0).values.formula, "=Sheet1!$B$2:$B$5");
    EXPECT_EQ(Plot(chart, 0).series_count, 3U);
  }

  // A reference the operation leaves alone is not looked at.
  patch.values_op = FM_PATCH_OP_KEEP;
  EXPECT_EQ(fm_sheet_update_chart_series(wb.handle, 0, id, 0, 0, &patch), FM_STATUS_OK) << fm_get_last_error_message();

  patch.values_op = FM_PATCH_OP_SET;
  patch.values = Ref("=Sheet1!$C$2:\n$C$5");
  ASSERT_EQ(fm_sheet_update_chart_series(wb.handle, 0, id, 0, 0, &patch), FM_STATUS_OK) << fm_get_last_error_message();
  OpenChart(wb.handle, id, &chart);
  EXPECT_STREQ(Series(chart, 0, 0).values.formula, "=Sheet1!$C$2:$C$5");
}

TEST(FormulonCApiChartPatch, TitleReferenceWithRefusedWhitespaceIsRefused) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  FillGrid(wb.handle);
  const std::uint32_t id = InsertChart(wb.handle);
  ChartGuard chart;
  OpenChart(wb.handle, id, &chart);
  const std::uint32_t value_axis = AxisId(chart, FM_CHART_AXIS_KIND_VALUE);
  const std::int32_t title_kind = Info(chart).title.kind;
  const std::int32_t axis_title_kind = Axis(chart, value_axis).title.kind;

  fm_chart_title_t title{FM_CHART_TITLE_KIND_REF, nullptr, nullptr};
  for (const char* formula : {"=Sheet1!\t$B$1", "=INDEX (Sheet1!$B$1,1)"}) {
    SCOPED_TRACE(formula);
    title.formula = formula;
    EXPECT_EQ(fm_sheet_set_chart_title(wb.handle, 0, id, &title), FM_STATUS_IO_CHART_INVALID_REFERENCE);
    EXPECT_STREQ(fm_get_last_error_context(), "field=title.formula");
    fm_chart_axis_patch_t axis = FM_STRUCT_INIT(fm_chart_axis_patch_t);
    axis.title_op = FM_PATCH_OP_SET;
    axis.title = title;
    EXPECT_EQ(fm_sheet_update_chart_axis(wb.handle, 0, id, value_axis, &axis), FM_STATUS_IO_CHART_INVALID_REFERENCE);
    EXPECT_STREQ(fm_get_last_error_context(), "field=title.formula");
    fm_chart_spec_t spec = InsertOptions(FM_CHART_PLOT_TYPE_BAR, FM_CHART_BAR_DIRECTION_COLUMN);
    spec.has_title = 1;
    spec.title = title;
    std::uint32_t added = 0;
    EXPECT_EQ(fm_sheet_add_chart(wb.handle, 0, &spec, &added), FM_STATUS_IO_CHART_INVALID_REFERENCE);
    EXPECT_STREQ(fm_get_last_error_context(), "field=spec.title.formula");
  }
  OpenChart(wb.handle, id, &chart);
  EXPECT_EQ(Info(chart).title.kind, title_kind);
  EXPECT_EQ(Axis(chart, value_axis).title.kind, axis_title_kind);

  // A line feed is taken and dropped; the formula of another title kind is not looked at.
  title.formula = "=\nSheet1!$B$1";
  EXPECT_EQ(fm_sheet_set_chart_title(wb.handle, 0, id, &title), FM_STATUS_OK) << fm_get_last_error_message();
  title = fm_chart_title_t{FM_CHART_TITLE_KIND_TEXT, "a\tb", "\tx"};
  EXPECT_EQ(fm_sheet_set_chart_title(wb.handle, 0, id, &title), FM_STATUS_OK) << fm_get_last_error_message();
}

TEST(FormulonCApiChartPatch, ChartSourceTakesALineFeedAndRefusesATab) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  FillGrid(wb.handle);
  const std::uint32_t id = InsertChart(wb.handle);
  const auto set_source = [&](const char* source) {
    return fm_sheet_set_chart_source(wb.handle, 0, id, source, FM_CHART_SERIES_DIRECTION_AUTO, FM_TRISTATE_DEFAULT,
                                     FM_TRISTATE_DEFAULT);
  };
  ASSERT_EQ(set_source("Sheet1!$A$1:$C$5"), FM_STATUS_OK) << fm_get_last_error_message();
  ChartGuard chart;
  for (const char* source : {"Sheet1!$A$1:\t$D$5", "\tSheet1!$A$1:$D$5", "INDEX (Sheet1!$A$1:$D$5,0)"}) {
    SCOPED_TRACE(source);
    EXPECT_EQ(set_source(source), FM_STATUS_IO_CHART_INVALID_REFERENCE);
    OpenChart(wb.handle, id, &chart);
    EXPECT_EQ(Plot(chart, 0).series_count, 2U);
  }
  EXPECT_EQ(set_source("Sheet1!$A$1:\n$D$5"), FM_STATUS_OK) << fm_get_last_error_message();
  OpenChart(wb.handle, id, &chart);
  ASSERT_EQ(Plot(chart, 0).series_count, 3U);
  EXPECT_STREQ(Series(chart, 0, 2).values.formula, "=Sheet1!$D$2:$D$5");
}

TEST(FormulonCApiChartPatch, FlagsOutsideZeroOrOneAreRefusedAndChangeNothing) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  FillGrid(wb.handle);
  const std::uint32_t id = InsertChart(wb.handle);
  ChartGuard chart;
  OpenChart(wb.handle, id, &chart);
  const std::uint32_t value_axis = AxisId(chart, FM_CHART_AXIS_KIND_VALUE);
  const std::int32_t gridlines = Axis(chart, value_axis).major_gridlines;

  fm_chart_axis_patch_t axis = FM_STRUCT_INIT(fm_chart_axis_patch_t);
  axis.major_gridlines_op = FM_PATCH_OP_SET;
  axis.major_gridlines = 2;
  EXPECT_EQ(fm_sheet_update_chart_axis(wb.handle, 0, id, value_axis, &axis), FM_STATUS_INVALID_ARGUMENT);
  fm_chart_plot_patch_t plot = FM_STRUCT_INIT(fm_chart_plot_patch_t);
  plot.vary_colors_op = FM_PATCH_OP_SET;
  plot.vary_colors = -1;
  EXPECT_EQ(fm_sheet_update_chart_plot(wb.handle, 0, id, 0, &plot), FM_STATUS_INVALID_ARGUMENT);
  OpenChart(wb.handle, id, &chart);
  EXPECT_EQ(Axis(chart, value_axis).major_gridlines, gridlines);

  axis.major_gridlines = 1;
  EXPECT_EQ(fm_sheet_update_chart_axis(wb.handle, 0, id, value_axis, &axis), FM_STATUS_OK)
      << fm_get_last_error_message();
}

TEST(FormulonCApiChartPatch, AxisPatchSetsMinorUnitGridlinesPositionAndSourceLinking) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  FillGrid(wb.handle);
  const std::uint32_t id = InsertChart(wb.handle);
  ChartGuard chart;
  OpenChart(wb.handle, id, &chart);
  const std::uint32_t value_axis = AxisId(chart, FM_CHART_AXIS_KIND_VALUE);

  fm_chart_axis_patch_t patch = FM_STRUCT_INIT(fm_chart_axis_patch_t);
  patch.minor_unit_op = FM_PATCH_OP_SET;
  patch.minor_unit = 2.5;
  patch.minor_gridlines_op = FM_PATCH_OP_SET;
  patch.minor_gridlines = 1;
  patch.position_op = FM_PATCH_OP_SET;
  patch.position = FM_CHART_AXIS_POSITION_RIGHT;
  patch.source_linked_op = FM_PATCH_OP_SET;
  patch.source_linked = 1;
  ASSERT_EQ(fm_sheet_update_chart_axis(wb.handle, 0, id, value_axis, &patch), FM_STATUS_OK)
      << fm_get_last_error_message();
  OpenChart(wb.handle, id, &chart);
  fm_chart_axis_info_t a = Axis(chart, value_axis);
  EXPECT_EQ(a.has_minor_unit, 1);
  EXPECT_EQ(a.minor_unit, 2.5);
  EXPECT_EQ(a.minor_gridlines, 1);
  EXPECT_EQ(a.position, FM_CHART_AXIS_POSITION_RIGHT);
  EXPECT_EQ(a.source_linked, 1);

  // KEEP leaves them; CLEAR on the unit makes it automatic.
  patch = FM_STRUCT_INIT(fm_chart_axis_patch_t);
  patch.minor_unit_op = FM_PATCH_OP_CLEAR;
  ASSERT_EQ(fm_sheet_update_chart_axis(wb.handle, 0, id, value_axis, &patch), FM_STATUS_OK)
      << fm_get_last_error_message();
  OpenChart(wb.handle, id, &chart);
  a = Axis(chart, value_axis);
  EXPECT_EQ(a.has_minor_unit, 0);
  EXPECT_EQ(a.minor_gridlines, 1);
  EXPECT_EQ(a.position, FM_CHART_AXIS_POSITION_RIGHT);
  EXPECT_EQ(a.source_linked, 1);

  // The three that always have a value reject CLEAR and leave the axis as it was.
  for (int member = 0; member < 3; ++member) {
    patch = FM_STRUCT_INIT(fm_chart_axis_patch_t);
    patch.minor_unit_op = FM_PATCH_OP_SET;
    patch.minor_unit = 9.0;
    (member == 0   ? patch.minor_gridlines_op
     : member == 1 ? patch.position_op
                   : patch.source_linked_op) = FM_PATCH_OP_CLEAR;
    EXPECT_EQ(fm_sheet_update_chart_axis(wb.handle, 0, id, value_axis, &patch), FM_STATUS_INVALID_ARGUMENT) << member;
  }
  OpenChart(wb.handle, id, &chart);
  EXPECT_EQ(Axis(chart, value_axis).has_minor_unit, 0);

  // A value outside the enumeration is refused as well.
  patch = FM_STRUCT_INIT(fm_chart_axis_patch_t);
  patch.position_op = FM_PATCH_OP_SET;
  patch.position = FM_CHART_AXIS_POSITION_RIGHT + 1;
  EXPECT_EQ(fm_sheet_update_chart_axis(wb.handle, 0, id, value_axis, &patch), FM_STATUS_INVALID_ARGUMENT);
}

TEST(FormulonCApiChartPatch, LabelsPatchSetsSourceLinkedAndDeleted) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  FillGrid(wb.handle);
  const std::uint32_t id = InsertChart(wb.handle);

  fm_chart_series_patch_t patch = FM_STRUCT_INIT(fm_chart_series_patch_t);
  patch.labels_op = FM_PATCH_OP_SET;
  patch.labels.show_value_op = FM_PATCH_OP_SET;
  patch.labels.show_value = 1;
  patch.labels.source_linked_op = FM_PATCH_OP_SET;
  patch.labels.source_linked = 0;
  ASSERT_EQ(fm_sheet_update_chart_series(wb.handle, 0, id, 0, 0, &patch), FM_STATUS_OK) << fm_get_last_error_message();
  ChartGuard chart;
  OpenChart(wb.handle, id, &chart);
  fm_chart_series_info_t s = Series(chart, 0, 0);
  ASSERT_EQ(s.has_labels, 1);
  EXPECT_EQ(s.labels.source_linked, 0);
  EXPECT_EQ(s.labels.deleted, 0);

  patch = FM_STRUCT_INIT(fm_chart_series_patch_t);
  patch.labels_op = FM_PATCH_OP_SET;
  patch.labels.source_linked_op = FM_PATCH_OP_SET;
  patch.labels.source_linked = 1;
  ASSERT_EQ(fm_sheet_update_chart_series(wb.handle, 0, id, 0, 0, &patch), FM_STATUS_OK) << fm_get_last_error_message();
  OpenChart(wb.handle, id, &chart);
  s = Series(chart, 0, 0);
  EXPECT_EQ(s.labels.source_linked, 1);
  EXPECT_EQ(s.labels.deleted, 0);

  // Deleted labels keep nothing beside `c:delete`, the number format included.
  patch = FM_STRUCT_INIT(fm_chart_series_patch_t);
  patch.labels_op = FM_PATCH_OP_SET;
  patch.labels.deleted_op = FM_PATCH_OP_SET;
  patch.labels.deleted = 1;
  ASSERT_EQ(fm_sheet_update_chart_series(wb.handle, 0, id, 0, 0, &patch), FM_STATUS_OK) << fm_get_last_error_message();
  OpenChart(wb.handle, id, &chart);
  s = Series(chart, 0, 0);
  EXPECT_EQ(s.labels.source_linked, 0);
  EXPECT_EQ(s.labels.deleted, 1);

  // CLEAR is refused on both flags and leaves the labels as they were.
  for (int member = 0; member < 2; ++member) {
    patch = FM_STRUCT_INIT(fm_chart_series_patch_t);
    patch.labels_op = FM_PATCH_OP_SET;
    (member == 0 ? patch.labels.source_linked_op : patch.labels.deleted_op) = FM_PATCH_OP_CLEAR;
    EXPECT_EQ(fm_sheet_update_chart_series(wb.handle, 0, id, 0, 0, &patch), FM_STATUS_INVALID_ARGUMENT) << member;
  }
  OpenChart(wb.handle, id, &chart);
  s = Series(chart, 0, 0);
  EXPECT_EQ(s.labels.deleted, 1);
}

TEST(FormulonCApiChartPatch, DisplayPatchSetsAndRemovesTheChartStyle) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  FillGrid(wb.handle);
  const std::uint32_t id = InsertChart(wb.handle);

  fm_chart_display_patch_t patch = FM_STRUCT_INIT(fm_chart_display_patch_t);
  patch.style_op = FM_PATCH_OP_SET;
  patch.style = 26;
  ASSERT_EQ(fm_sheet_update_chart_display(wb.handle, 0, id, &patch), FM_STATUS_OK) << fm_get_last_error_message();
  ChartGuard chart;
  OpenChart(wb.handle, id, &chart);
  EXPECT_EQ(Info(chart).has_style, 1);
  EXPECT_EQ(Info(chart).style, 26);

  WorkbookGuard reloaded;
  SaveAndReload(wb, &reloaded);
  ChartGuard reloaded_chart;
  OpenChart(reloaded.handle, id, &reloaded_chart);
  EXPECT_EQ(Info(reloaded_chart).style, 26);

  // ST_Style is 1..48.
  for (const std::int32_t bad : {0, 49}) {
    patch = FM_STRUCT_INIT(fm_chart_display_patch_t);
    patch.style_op = FM_PATCH_OP_SET;
    patch.style = bad;
    EXPECT_EQ(fm_sheet_update_chart_display(wb.handle, 0, id, &patch), FM_STATUS_INVALID_ARGUMENT) << bad;
  }
  OpenChart(wb.handle, id, &chart);
  EXPECT_EQ(Info(chart).style, 26);

  patch = FM_STRUCT_INIT(fm_chart_display_patch_t);
  patch.style_op = FM_PATCH_OP_CLEAR;
  ASSERT_EQ(fm_sheet_update_chart_display(wb.handle, 0, id, &patch), FM_STATUS_OK) << fm_get_last_error_message();
  OpenChart(wb.handle, id, &chart);
  EXPECT_EQ(Info(chart).has_style, 0);
}

TEST(FormulonCApiChartPatch, LegendPatchHidesEntriesIndependentlyOfTheChartFilter) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  FillGrid(wb.handle);
  const std::uint32_t id = InsertChart(wb.handle);

  const std::uint32_t entries[] = {1U, 2U};
  fm_chart_legend_patch_t patch = FM_STRUCT_INIT(fm_chart_legend_patch_t);
  patch.position_op = FM_PATCH_OP_SET;
  patch.position = FM_CHART_LEGEND_POSITION_TOP;
  patch.hidden_entries_op = FM_PATCH_OP_SET;
  patch.hidden_entries = entries;
  patch.hidden_entries_count = 2;
  ASSERT_EQ(fm_sheet_update_chart_legend(wb.handle, 0, id, &patch), FM_STATUS_OK) << fm_get_last_error_message();
  ChartGuard chart;
  OpenChart(wb.handle, id, &chart);
  ASSERT_EQ(Info(chart).legend_hidden_count, 2U);
  std::uint32_t entry = 0;
  ASSERT_EQ(fm_chart_get_legend_hidden_at(chart.handle, 0, &entry), FM_STATUS_OK);
  EXPECT_EQ(entry, 1U);
  ASSERT_EQ(fm_chart_get_legend_hidden_at(chart.handle, 1, &entry), FM_STATUS_OK);
  EXPECT_EQ(entry, 2U);
  EXPECT_EQ(Info(chart).hidden_category_count, 0U);

  // The filter hides a series and a category without touching the legend entries.
  const std::uint32_t hidden_series[] = {0U};
  const std::uint32_t hidden_categories[] = {3U};
  ASSERT_EQ(fm_sheet_set_chart_filter(wb.handle, 0, id, hidden_series, 1, hidden_categories, 1), FM_STATUS_OK)
      << fm_get_last_error_message();
  OpenChart(wb.handle, id, &chart);
  EXPECT_EQ(Info(chart).legend_hidden_count, 2U);
  EXPECT_EQ(Info(chart).hidden_category_count, 1U);

  // KEEP leaves the entries; a non-zero count needs an array.
  patch = FM_STRUCT_INIT(fm_chart_legend_patch_t);
  patch.position_op = FM_PATCH_OP_SET;
  patch.position = FM_CHART_LEGEND_POSITION_LEFT;
  ASSERT_EQ(fm_sheet_update_chart_legend(wb.handle, 0, id, &patch), FM_STATUS_OK) << fm_get_last_error_message();
  OpenChart(wb.handle, id, &chart);
  EXPECT_EQ(Info(chart).legend_position, FM_CHART_LEGEND_POSITION_LEFT);
  EXPECT_EQ(Info(chart).legend_hidden_count, 2U);
  patch.hidden_entries_op = FM_PATCH_OP_SET;
  patch.hidden_entries = nullptr;
  patch.hidden_entries_count = 1;
  EXPECT_EQ(fm_sheet_update_chart_legend(wb.handle, 0, id, &patch), FM_STATUS_BINDING_NULL_POINTER);
}

// ---------------------------------------------------------------------------
// Plot type and bar direction
// ---------------------------------------------------------------------------

TEST(FormulonCApiChartPatch, InsertAndSetTypeCarryTheBarDirection) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  FillGrid(wb.handle);
  const std::uint32_t id = InsertChart(wb.handle, FM_CHART_PLOT_TYPE_BAR, FM_CHART_BAR_DIRECTION_BAR);
  ChartGuard chart;
  OpenChart(wb.handle, id, &chart);
  EXPECT_EQ(Plot(chart, 0).type, FM_CHART_PLOT_TYPE_BAR);
  EXPECT_EQ(Plot(chart, 0).bar_direction, FM_CHART_BAR_DIRECTION_BAR);

  // Back to columns, then to a line plot: zero is accepted for a type without a direction.
  ASSERT_EQ(fm_sheet_set_chart_type(wb.handle, 0, id, 0, FM_CHART_PLOT_TYPE_BAR, FM_CHART_BAR_DIRECTION_COLUMN,
                                    FM_CHART_GROUPING_STACKED),
            FM_STATUS_OK)
      << fm_get_last_error_message();
  OpenChart(wb.handle, id, &chart);
  EXPECT_EQ(Plot(chart, 0).type, FM_CHART_PLOT_TYPE_BAR);
  EXPECT_EQ(Plot(chart, 0).bar_direction, FM_CHART_BAR_DIRECTION_COLUMN);
  EXPECT_EQ(Plot(chart, 0).grouping, FM_CHART_GROUPING_STACKED);

  ASSERT_EQ(fm_sheet_set_chart_type(wb.handle, 0, id, 0, FM_CHART_PLOT_TYPE_LINE, 0, FM_CHART_GROUPING_STANDARD),
            FM_STATUS_OK)
      << fm_get_last_error_message();
  OpenChart(wb.handle, id, &chart);
  EXPECT_EQ(Plot(chart, 0).type, FM_CHART_PLOT_TYPE_LINE);
  EXPECT_EQ(Plot(chart, 0).bar_direction, FM_CHART_BAR_DIRECTION_ABSENT);

  // A bar direction of BAR on any other type is refused and changes nothing.
  EXPECT_EQ(fm_sheet_set_chart_type(wb.handle, 0, id, 0, FM_CHART_PLOT_TYPE_AREA, FM_CHART_BAR_DIRECTION_BAR,
                                    FM_CHART_GROUPING_STANDARD),
            FM_STATUS_INVALID_ARGUMENT);
  OpenChart(wb.handle, id, &chart);
  EXPECT_EQ(Plot(chart, 0).type, FM_CHART_PLOT_TYPE_LINE);

  // A round trip of the read plot through the setter changes nothing.
  const fm_chart_plot_info_t read = Plot(chart, 0);
  ASSERT_EQ(fm_sheet_set_chart_type(wb.handle, 0, id, 0, read.type,
                                    read.bar_direction == FM_CHART_BAR_DIRECTION_BAR ? 1 : 0, read.grouping),
            FM_STATUS_OK)
      << fm_get_last_error_message();
  OpenChart(wb.handle, id, &chart);
  EXPECT_EQ(Plot(chart, 0).type, read.type);
  EXPECT_EQ(Plot(chart, 0).grouping, read.grouping);
  EXPECT_EQ(Plot(chart, 0).series_count, read.series_count);
}

TEST(FormulonCApiChartPatch, InsertRefusesABarDirectionOnAnotherTypeAndCreatesNothing) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  FillGrid(wb.handle);
  const fm_chart_spec_t o = InsertOptions(FM_CHART_PLOT_TYPE_PIE, FM_CHART_BAR_DIRECTION_BAR);
  std::uint32_t id = 0;
  EXPECT_EQ(fm_sheet_add_chart(wb.handle, 0, &o, &id), FM_STATUS_INVALID_ARGUMENT);
  const fm_chart_spec_t zero = InsertOptions(FM_CHART_PLOT_TYPE_PIE, 0);
  EXPECT_EQ(fm_sheet_add_chart(wb.handle, 0, &zero, &id), FM_STATUS_OK) << fm_get_last_error_message();
  const fm_chart_spec_t stock = InsertOptions(FM_CHART_PLOT_TYPE_STOCK, 0);
  EXPECT_EQ(fm_sheet_add_chart(wb.handle, 0, &stock, &id), FM_STATUS_INVALID_ARGUMENT);
  std::size_t count = 0;
  ASSERT_EQ(fm_sheet_get_drawing_object_count(wb.handle, 0, &count), FM_STATUS_OK);
  EXPECT_EQ(count, 1U);
}

// ---------------------------------------------------------------------------
// Point override
// ---------------------------------------------------------------------------

fm_chart_point_patch_t SetPointColor() {
  fm_chart_point_patch_t point = FM_STRUCT_INIT(fm_chart_point_patch_t);
  point.line.color_op = FM_PATCH_OP_SET;
  point.line.color.base.kind = FM_COLOR_KIND_RGB;
  point.line.color.base.argb = 0xFF123456U;
  point.marker_op = FM_PATCH_OP_SET;
  point.marker.symbol_op = FM_PATCH_OP_SET;
  point.marker.symbol = FM_CHART_MARKER_SYMBOL_TRIANGLE;
  return point;
}

fm_chart_point_patch_t ClearEveryMember() {
  fm_chart_point_patch_t point = FM_STRUCT_INIT(fm_chart_point_patch_t);
  point.fill.color_op = FM_PATCH_OP_CLEAR;
  point.fill.transparency_pct_op = FM_PATCH_OP_CLEAR;
  point.fill.none_op = FM_PATCH_OP_SET;
  point.line.color_op = FM_PATCH_OP_CLEAR;
  point.line.transparency_pct_op = FM_PATCH_OP_CLEAR;
  point.line.width_pt_op = FM_PATCH_OP_CLEAR;
  point.line.dash_op = FM_PATCH_OP_CLEAR;
  point.line.none_op = FM_PATCH_OP_SET;
  point.marker_op = FM_PATCH_OP_CLEAR;
  return point;
}

TEST(FormulonCApiChartPatch, AllKeepPointPatchLeavesTheOverrideAndClearingEveryMemberRemovesIt) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  FillGrid(wb.handle);
  const std::uint32_t id = InsertChart(wb.handle, FM_CHART_PLOT_TYPE_LINE);

  const fm_chart_point_patch_t set = SetPointColor();
  ASSERT_EQ(fm_sheet_update_chart_point(wb.handle, 0, id, 0, 1, 2, &set), FM_STATUS_OK) << fm_get_last_error_message();
  ChartGuard chart;
  OpenChart(wb.handle, id, &chart);
  ASSERT_EQ(Series(chart, 0, 1).point_count, 1U);

  const fm_chart_point_patch_t keep = FM_STRUCT_INIT(fm_chart_point_patch_t);
  ASSERT_EQ(fm_sheet_update_chart_point(wb.handle, 0, id, 0, 1, 2, &keep), FM_STATUS_OK) << fm_get_last_error_message();
  OpenChart(wb.handle, id, &chart);
  ASSERT_EQ(Series(chart, 0, 1).point_count, 1U);
  fm_chart_point_info_t point = FM_STRUCT_INIT(fm_chart_point_info_t);
  ASSERT_EQ(fm_chart_get_series_point_at(chart.handle, 0, 1, 0, &point), FM_STATUS_OK);
  EXPECT_EQ(point.idx, 2U);
  EXPECT_EQ(point.line.color.base.argb, 0xFF123456U);
  EXPECT_EQ(point.has_marker, 1);
  EXPECT_EQ(point.marker.symbol, FM_CHART_MARKER_SYMBOL_TRIANGLE);

  const fm_chart_point_patch_t clear = ClearEveryMember();
  ASSERT_EQ(fm_sheet_update_chart_point(wb.handle, 0, id, 0, 1, 2, &clear), FM_STATUS_OK)
      << fm_get_last_error_message();
  OpenChart(wb.handle, id, &chart);
  EXPECT_EQ(Series(chart, 0, 1).point_count, 0U);

  // Removing the override of a point that has none does nothing.
  ASSERT_EQ(fm_sheet_update_chart_point(wb.handle, 0, id, 0, 1, 3, &clear), FM_STATUS_OK)
      << fm_get_last_error_message();
  OpenChart(wb.handle, id, &chart);
  EXPECT_EQ(Series(chart, 0, 1).point_count, 0U);
  // So does an all-KEEP patch on it.
  ASSERT_EQ(fm_sheet_update_chart_point(wb.handle, 0, id, 0, 1, 3, &keep), FM_STATUS_OK) << fm_get_last_error_message();
  OpenChart(wb.handle, id, &chart);
  EXPECT_EQ(Series(chart, 0, 1).point_count, 0U);
}

TEST(FormulonCApiChartPatch, PointOverrideEmptiedByClearsDisappearsOnlyWhenNothingRemains) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  FillGrid(wb.handle);
  const std::uint32_t id = InsertChart(wb.handle, FM_CHART_PLOT_TYPE_LINE);
  const fm_chart_point_patch_t set = SetPointColor();
  ASSERT_EQ(fm_sheet_update_chart_point(wb.handle, 0, id, 0, 0, 1, &set), FM_STATUS_OK) << fm_get_last_error_message();

  // Clearing the marker alone leaves the line colour, so the override stays.
  fm_chart_point_patch_t partial = FM_STRUCT_INIT(fm_chart_point_patch_t);
  partial.marker_op = FM_PATCH_OP_CLEAR;
  ASSERT_EQ(fm_sheet_update_chart_point(wb.handle, 0, id, 0, 0, 1, &partial), FM_STATUS_OK)
      << fm_get_last_error_message();
  ChartGuard chart;
  OpenChart(wb.handle, id, &chart);
  ASSERT_EQ(Series(chart, 0, 0).point_count, 1U);
  fm_chart_point_info_t point = FM_STRUCT_INIT(fm_chart_point_info_t);
  ASSERT_EQ(fm_chart_get_series_point_at(chart.handle, 0, 0, 0, &point), FM_STATUS_OK);
  EXPECT_EQ(point.has_marker, 0);
  EXPECT_EQ(point.line.color.base.argb, 0xFF123456U);

  // A new point repeats the series line, so its width stays after the colour goes.
  fm_chart_point_patch_t colour = FM_STRUCT_INIT(fm_chart_point_patch_t);
  colour.line.color_op = FM_PATCH_OP_CLEAR;
  ASSERT_EQ(fm_sheet_update_chart_point(wb.handle, 0, id, 0, 0, 1, &colour), FM_STATUS_OK)
      << fm_get_last_error_message();
  OpenChart(wb.handle, id, &chart);
  ASSERT_EQ(Series(chart, 0, 0).point_count, 1U);

  // Clearing the remaining fill and line members empties the override.
  fm_chart_point_patch_t rest = ClearEveryMember();
  rest.marker_op = FM_PATCH_OP_KEEP;
  ASSERT_EQ(fm_sheet_update_chart_point(wb.handle, 0, id, 0, 0, 1, &rest), FM_STATUS_OK) << fm_get_last_error_message();
  OpenChart(wb.handle, id, &chart);
  EXPECT_EQ(Series(chart, 0, 0).point_count, 0U);
}

// ---------------------------------------------------------------------------
// Series paint
// ---------------------------------------------------------------------------

TEST(FormulonCApiChartPaintClear, ClearFillToStyle) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  FillGrid(wb.handle);
  const std::uint32_t id = InsertChart(wb.handle);

  // A fresh bar series carries the template's theme fill, as Excel writes it.
  ChartGuard chart;
  OpenChart(wb.handle, id, &chart);
  const fm_chart_series_info_t fresh = Series(chart, 0, 0);
  EXPECT_EQ(fresh.fill.color.base.kind, FM_COLOR_KIND_THEME);
  EXPECT_EQ(fresh.fill.none, 0);
  EXPECT_EQ(fresh.fill.other, 0);

  fm_chart_series_patch_t no_fill = FM_STRUCT_INIT(fm_chart_series_patch_t);
  no_fill.fill.none_op = FM_PATCH_OP_SET;
  no_fill.fill.none = 1;
  ASSERT_EQ(fm_sheet_update_chart_series(wb.handle, 0, id, 0, 0, &no_fill), FM_STATUS_OK)
      << fm_get_last_error_message();
  WorkbookGuard reloaded;
  SaveAndReload(wb, &reloaded);
  ChartGuard after;
  OpenChart(reloaded.handle, id, &after);
  EXPECT_EQ(Series(after, 0, 0).fill.none, 1);

  // A colour given with no-fill is refused and changes nothing.
  fm_chart_series_patch_t both = no_fill;
  both.fill.color_op = FM_PATCH_OP_SET;
  both.fill.color.base.kind = FM_COLOR_KIND_RGB;
  both.fill.color.base.argb = 0xFF336699U;
  EXPECT_EQ(fm_sheet_update_chart_series(reloaded.handle, 0, id, 0, 0, &both), FM_STATUS_INVALID_ARGUMENT);
  OpenChart(reloaded.handle, id, &after);
  EXPECT_EQ(Series(after, 0, 0).fill.none, 1);

  // Clearing every fill member returns the series to the style's fill.
  fm_chart_series_patch_t clear = FM_STRUCT_INIT(fm_chart_series_patch_t);
  clear.fill.color_op = FM_PATCH_OP_CLEAR;
  clear.fill.transparency_pct_op = FM_PATCH_OP_CLEAR;
  clear.fill.none_op = FM_PATCH_OP_SET;
  ASSERT_EQ(fm_sheet_update_chart_series(reloaded.handle, 0, id, 0, 0, &clear), FM_STATUS_OK)
      << fm_get_last_error_message();
  OpenChart(reloaded.handle, id, &after);
  const fm_chart_series_info_t cleared = Series(after, 0, 0);
  EXPECT_EQ(cleared.fill.none, 0);
  EXPECT_EQ(cleared.fill.color.base.kind, FM_COLOR_KIND_NONE);
  EXPECT_EQ(cleared.fill.has_transparency_pct, 0);
}

// `none` is a flag, not a clearable member: CLEAR is refused under the nested name and changes nothing.
TEST(FormulonCApiChartPaintClear, NoneCannotBeCleared) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  FillGrid(wb.handle);
  const std::uint32_t id = InsertChart(wb.handle);

  fm_chart_series_patch_t fill = FM_STRUCT_INIT(fm_chart_series_patch_t);
  fill.fill.color_op = FM_PATCH_OP_CLEAR;
  fill.fill.none_op = FM_PATCH_OP_CLEAR;
  EXPECT_EQ(fm_sheet_update_chart_series(wb.handle, 0, id, 0, 0, &fill), FM_STATUS_INVALID_ARGUMENT);
  EXPECT_STREQ(fm_get_last_error_message(), "fill.none must not be null");
  EXPECT_STREQ(fm_get_last_error_context(), "fill.none_op=1");

  fm_chart_point_patch_t line = FM_STRUCT_INIT(fm_chart_point_patch_t);
  line.line.none_op = FM_PATCH_OP_CLEAR;
  EXPECT_EQ(fm_sheet_update_chart_point(wb.handle, 0, id, 0, 0, 1, &line), FM_STATUS_INVALID_ARGUMENT);
  EXPECT_STREQ(fm_get_last_error_message(), "line.none must not be null");
  EXPECT_STREQ(fm_get_last_error_context(), "line.none_op=1");

  ChartGuard chart;
  OpenChart(wb.handle, id, &chart);
  EXPECT_EQ(Series(chart, 0, 0).fill.color.base.kind, FM_COLOR_KIND_THEME);
  EXPECT_EQ(Series(chart, 0, 0).point_count, 0U);
}

// ---------------------------------------------------------------------------
// Clearing what is absent
// ---------------------------------------------------------------------------

std::vector<std::uint8_t> ChartPart(const WorkbookGuard& wb) {
  BufferGuard saved;
  EXPECT_EQ(fm_workbook_save(wb.handle, FM_WORKBOOK_FORMAT_XLSX, &saved.data, &saved.len), FM_STATUS_OK)
      << fm_get_last_error_message();
  formulon::io::ZipReader zip;
  EXPECT_TRUE(static_cast<bool>(zip.open(formulon::io::ByteSpan{saved.data, saved.len})));
  auto entry = zip.read_entry("xl/charts/chart1.xml");
  EXPECT_TRUE(static_cast<bool>(entry));
  return entry ? std::move(entry.value()) : std::vector<std::uint8_t>{};
}

TEST(FormulonCApiChartPatch, ClearingAbsentMarkerPaintAndLabelFontWritesNothing) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  FillGrid(wb.handle);
  const std::uint32_t id = InsertChart(wb.handle, FM_CHART_PLOT_TYPE_LINE);

  fm_chart_series_patch_t set = FM_STRUCT_INIT(fm_chart_series_patch_t);
  set.marker_op = FM_PATCH_OP_SET;
  set.marker.symbol_op = FM_PATCH_OP_SET;
  set.marker.symbol = FM_CHART_MARKER_SYMBOL_CIRCLE;
  set.labels_op = FM_PATCH_OP_SET;
  set.labels.show_value_op = FM_PATCH_OP_SET;
  set.labels.show_value = 1;
  ASSERT_EQ(fm_sheet_update_chart_series(wb.handle, 0, id, 0, 0, &set), FM_STATUS_OK) << fm_get_last_error_message();
  // Deleting and restoring the labels leaves them without text properties.
  for (const std::int32_t deleted : {1, 0}) {
    fm_chart_series_patch_t patch = FM_STRUCT_INIT(fm_chart_series_patch_t);
    patch.labels_op = FM_PATCH_OP_SET;
    patch.labels.deleted_op = FM_PATCH_OP_SET;
    patch.labels.deleted = deleted;
    ASSERT_EQ(fm_sheet_update_chart_series(wb.handle, 0, id, 0, 0, &patch), FM_STATUS_OK)
        << fm_get_last_error_message();
  }
  const std::vector<std::uint8_t> before = ChartPart(wb);

  fm_chart_series_patch_t clear = FM_STRUCT_INIT(fm_chart_series_patch_t);
  clear.marker_op = FM_PATCH_OP_SET;
  clear.marker.fill.color_op = FM_PATCH_OP_CLEAR;
  clear.marker.fill.transparency_pct_op = FM_PATCH_OP_CLEAR;
  clear.marker.fill.none_op = FM_PATCH_OP_SET;
  clear.marker.line.color_op = FM_PATCH_OP_CLEAR;
  clear.marker.line.width_pt_op = FM_PATCH_OP_CLEAR;
  clear.marker.line.dash_op = FM_PATCH_OP_CLEAR;
  clear.marker.line.none_op = FM_PATCH_OP_SET;
  clear.labels_op = FM_PATCH_OP_SET;
  clear.labels.font_color_op = FM_PATCH_OP_CLEAR;
  clear.labels.font_size_pt_op = FM_PATCH_OP_CLEAR;
  ASSERT_EQ(fm_sheet_update_chart_series(wb.handle, 0, id, 0, 0, &clear), FM_STATUS_OK) << fm_get_last_error_message();
  // A point without an override gains none.
  fm_chart_point_patch_t point = FM_STRUCT_INIT(fm_chart_point_patch_t);
  point.line.color_op = FM_PATCH_OP_CLEAR;
  ASSERT_EQ(fm_sheet_update_chart_point(wb.handle, 0, id, 0, 0, 1, &point), FM_STATUS_OK)
      << fm_get_last_error_message();
  EXPECT_EQ(ChartPart(wb), before);
}

TEST(FormulonCApiChartPatch, ClearingAPresentLabelFontSizeRemovesIt) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  FillGrid(wb.handle);
  const std::uint32_t id = InsertChart(wb.handle);

  fm_chart_series_patch_t patch = FM_STRUCT_INIT(fm_chart_series_patch_t);
  patch.labels_op = FM_PATCH_OP_SET;
  patch.labels.font_size_pt_op = FM_PATCH_OP_SET;
  patch.labels.font_size_pt = 14.0;
  ASSERT_EQ(fm_sheet_update_chart_series(wb.handle, 0, id, 0, 0, &patch), FM_STATUS_OK) << fm_get_last_error_message();
  ChartGuard chart;
  OpenChart(wb.handle, id, &chart);
  ASSERT_EQ(Series(chart, 0, 0).labels.has_font_size_pt, 1);

  patch.labels.font_size_pt_op = FM_PATCH_OP_CLEAR;
  ASSERT_EQ(fm_sheet_update_chart_series(wb.handle, 0, id, 0, 0, &patch), FM_STATUS_OK) << fm_get_last_error_message();
  OpenChart(wb.handle, id, &chart);
  EXPECT_EQ(Series(chart, 0, 0).labels.has_font_size_pt, 0);
}

TEST(FormulonCApiChartPatch, PictureSymbolIsWrittenBackOnlyOntoAPictureMarker) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  FillGrid(wb.handle);
  const std::uint32_t id = InsertChart(wb.handle, FM_CHART_PLOT_TYPE_LINE);

  // Give the first series a picture marker; the second keeps the template's `none`.
  const std::vector<std::uint8_t> part = ChartPart(wb);
  std::string xml(part.begin(), part.end());
  const std::string none = "<c:marker><c:symbol val=\"none\"/></c:marker>";
  const std::size_t at = xml.find(none);
  ASSERT_NE(at, std::string::npos);
  xml.replace(at, none.size(),
              "<c:marker><c:symbol val=\"picture\"/><c:size val=\"7\"/>"
              "<c:spPr><a:blipFill><a:stretch><a:fillRect/></a:stretch></a:blipFill></c:spPr></c:marker>");
  ASSERT_TRUE(static_cast<bool>(wb.handle->workbook().replace_passthrough_part(
      "xl/charts/chart1.xml", std::vector<std::uint8_t>(xml.begin(), xml.end()))));
  const std::vector<std::uint8_t> before = ChartPart(wb);

  fm_chart_series_patch_t patch = FM_STRUCT_INIT(fm_chart_series_patch_t);
  patch.marker_op = FM_PATCH_OP_SET;
  patch.marker.symbol_op = FM_PATCH_OP_SET;
  patch.marker.symbol = FM_CHART_MARKER_SYMBOL_PICTURE;
  ASSERT_EQ(fm_sheet_update_chart_series(wb.handle, 0, id, 0, 0, &patch), FM_STATUS_OK) << fm_get_last_error_message();
  EXPECT_EQ(ChartPart(wb), before);
  EXPECT_EQ(fm_sheet_update_chart_series(wb.handle, 0, id, 0, 1, &patch), FM_STATUS_INVALID_ARGUMENT);
  EXPECT_EQ(ChartPart(wb), before);
}

/// A marker patch that restates what `m` reads: present members are set, absent ones cleared.
fm_chart_marker_patch_t SameMarker(const fm_chart_marker_t& m) {
  const auto op = [](bool present) { return present ? FM_PATCH_OP_SET : FM_PATCH_OP_CLEAR; };
  fm_chart_marker_patch_t p{};
  p.symbol_op = FM_PATCH_OP_SET;
  p.symbol = m.symbol;
  p.size_pt_op = op(m.has_size_pt != 0);
  p.size_pt = m.size_pt;
  p.fill.color_op = op(m.fill.color.base.kind != FM_COLOR_KIND_NONE);
  p.fill.color = m.fill.color;
  p.fill.transparency_pct_op = op(m.fill.has_transparency_pct != 0);
  p.fill.transparency_pct = m.fill.transparency_pct;
  p.fill.none_op = FM_PATCH_OP_SET;
  p.fill.none = m.fill.none;
  p.line.color_op = op(m.line.color.base.kind != FM_COLOR_KIND_NONE);
  p.line.color = m.line.color;
  p.line.transparency_pct_op = op(m.line.has_transparency_pct != 0);
  p.line.transparency_pct = m.line.transparency_pct;
  p.line.width_pt_op = op(m.line.has_width_pt != 0);
  p.line.width_pt = m.line.width_pt;
  p.line.dash_op = op(m.line.has_dash != 0);
  p.line.dash = m.line.dash;
  p.line.head_end_op = op(m.line.has_head_end != 0);
  p.line.head_end = m.line.head_end;
  p.line.tail_end_op = op(m.line.has_tail_end != 0);
  p.line.tail_end = m.line.tail_end;
  p.line.none_op = FM_PATCH_OP_SET;
  p.line.none = m.line.none;
  return p;
}

TEST(FormulonCApiChartPatch, RestatingWhatAStyledMarkerReadsWritesNothing) {
  WorkbookGuard source;
  ASSERT_EQ(fm_workbook_create_default(&source.handle), FM_STATUS_OK);
  FillGrid(source.handle);
  const std::uint32_t id = InsertChart(source.handle, FM_CHART_PLOT_TYPE_LINE);
  // A chart style part is what makes a changed marker take a fill and an outline.
  const std::string rels =
      "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
      "<Relationship Id=\"rId1\" Type=\"http://schemas.microsoft.com/office/2011/relationships/chartStyle\" "
      "Target=\"style1.xml\"/></Relationships>";
  ASSERT_TRUE(static_cast<bool>(source.handle->workbook().add_passthrough_part(formulon::PassthroughPart(
      "xl/charts/_rels/chart1.xml.rels", "", std::vector<std::uint8_t>(rels.begin(), rels.end())))));

  const std::vector<std::uint8_t> part = ChartPart(source);
  std::string xml(part.begin(), part.end());
  const std::string none = "<c:marker><c:symbol val=\"none\"/></c:marker>";
  const std::size_t at = xml.find(none);
  ASSERT_NE(at, std::string::npos);
  xml.replace(
      at, none.size(),
      "<c:marker><c:symbol val=\"circle\"/></c:marker>"
      "<c:dPt><c:idx val=\"0\"/><c:marker><c:size val=\"6\"/></c:marker><c:bubble3D val=\"0\"/></c:dPt>"
      "<c:dPt><c:idx val=\"1\"/><c:marker><c:symbol val=\"diamond\"/></c:marker><c:bubble3D val=\"0\"/></c:dPt>");
  ASSERT_TRUE(static_cast<bool>(source.handle->workbook().replace_passthrough_part(
      "xl/charts/chart1.xml", std::vector<std::uint8_t>(xml.begin(), xml.end()))));
  WorkbookGuard wb;
  SaveAndReload(source, &wb);
  const std::vector<std::uint8_t> before = ChartPart(wb);

  ChartGuard chart;
  OpenChart(wb.handle, id, &chart);
  const fm_chart_series_info_t s = Series(chart, 0, 0);
  ASSERT_EQ(s.has_marker, 1);
  EXPECT_EQ(s.marker.has_size_pt, 0);
  // A marker without a symbol reads as automatic, which restating it keeps.
  fm_chart_point_info_t unnamed = FM_STRUCT_INIT(fm_chart_point_info_t);
  ASSERT_EQ(fm_chart_get_series_point_at(chart.handle, 0, 0, 0, &unnamed), FM_STATUS_OK);
  ASSERT_EQ(unnamed.has_marker, 1);
  EXPECT_EQ(unnamed.marker.symbol, FM_CHART_MARKER_SYMBOL_AUTO);
  fm_chart_point_info_t pt = FM_STRUCT_INIT(fm_chart_point_info_t);
  ASSERT_EQ(fm_chart_get_series_point_at(chart.handle, 0, 0, 1, &pt), FM_STATUS_OK);
  ASSERT_EQ(pt.has_marker, 1);

  fm_chart_series_patch_t series = FM_STRUCT_INIT(fm_chart_series_patch_t);
  series.marker_op = FM_PATCH_OP_SET;
  series.marker = SameMarker(s.marker);
  fm_chart_point_patch_t point = FM_STRUCT_INIT(fm_chart_point_patch_t);
  point.marker_op = FM_PATCH_OP_SET;
  point.marker = SameMarker(pt.marker);
  ASSERT_EQ(fm_sheet_update_chart_series(wb.handle, 0, id, 0, 0, &series), FM_STATUS_OK) << fm_get_last_error_message();
  ASSERT_EQ(fm_sheet_update_chart_point(wb.handle, 0, id, 0, 0, pt.idx, &point), FM_STATUS_OK)
      << fm_get_last_error_message();
  point.marker = SameMarker(unnamed.marker);
  ASSERT_EQ(fm_sheet_update_chart_point(wb.handle, 0, id, 0, 0, unnamed.idx, &point), FM_STATUS_OK)
      << fm_get_last_error_message();
  EXPECT_EQ(ChartPart(wb), before);

  // Empty patches change nothing either, on a series, a point without an override and the labels.
  fm_chart_series_patch_t empty = FM_STRUCT_INIT(fm_chart_series_patch_t);
  empty.marker_op = FM_PATCH_OP_SET;
  empty.labels_op = FM_PATCH_OP_SET;
  ASSERT_EQ(fm_sheet_update_chart_series(wb.handle, 0, id, 0, 0, &empty), FM_STATUS_OK) << fm_get_last_error_message();
  fm_chart_point_patch_t empty_point = FM_STRUCT_INIT(fm_chart_point_patch_t);
  empty_point.marker_op = FM_PATCH_OP_SET;
  ASSERT_EQ(fm_sheet_update_chart_point(wb.handle, 0, id, 0, 0, 2, &empty_point), FM_STATUS_OK)
      << fm_get_last_error_message();
  EXPECT_EQ(ChartPart(wb), before);

  series.marker.size_pt_op = FM_PATCH_OP_SET;
  series.marker.size_pt = 7.0;
  ASSERT_EQ(fm_sheet_update_chart_series(wb.handle, 0, id, 0, 0, &series), FM_STATUS_OK) << fm_get_last_error_message();
  OpenChart(wb.handle, id, &chart);
  const fm_chart_series_info_t sized = Series(chart, 0, 0);
  EXPECT_EQ(sized.marker.size_pt, 7U);
  EXPECT_NE(sized.marker.fill.color.base.kind, FM_COLOR_KIND_NONE);
  EXPECT_NE(sized.marker.line.color.base.kind, FM_COLOR_KIND_NONE);
}

}  // namespace
