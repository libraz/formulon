// A built-in id's code reads the same in a book this engine saved and loaded again as before the save.

#include <cstddef>
#include <cstdint>
#include <iterator>
#include <ostream>
#include <string>
#include <vector>

#include "formulon_c_pivot_test_helpers.h"
#include "formulon_c_record_arg.h"

namespace {

struct ReadingRow {
  const char* locale;
  std::uint32_t id;
  // Range.NumberFormat of a cell on `id` in a book that declares no record for it.
  const char* reading;
};

constexpr ReadingRow kReadingRows[] = {
#include "num_fmt_reading_rows.inc"
};

// Column the per-id cells sit in, one row per id; the chart grid is H1:J5 and the scratch pivot is fed by A1:B5.
constexpr std::uint32_t kIdColumn = 11;

std::string Text(const char* text) {
  return text != nullptr ? text : "<null>";
}

// Every getter that reads a built-in id's code, and formatValue over that code.
struct Views {
  std::string code;
  std::string style;
  std::string category;
  std::string values;
  std::string x_values;
  std::string scatter_values;
  std::string pivot_field;
  std::string format_value;
  std::string shown;

  bool operator==(const Views& o) const {
    return code == o.code && style == o.style && category == o.category && values == o.values &&
           x_values == o.x_values && scatter_values == o.scatter_values && pivot_field == o.pivot_field &&
           format_value == o.format_value && shown == o.shown;
  }
};

std::ostream& operator<<(std::ostream& os, const Views& v) {
  return os << "code=" << v.code << " style=" << v.style << " category=" << v.category << " values=" << v.values
            << " x=" << v.x_values << " y=" << v.scatter_values << " pivot=" << v.pivot_field
            << " formatValue=" << v.format_value << " shown=" << v.shown;
}

fm_chart_spec_t ChartSpec(int32_t type, const char* source) {
  fm_chart_spec_t o = FM_STRUCT_INIT(fm_chart_spec_t);
  o.type = type;
  o.bar_direction = FM_CHART_BAR_DIRECTION_COLUMN;
  o.source = source;
  o.placement = FM_STRUCT_INIT(fm_drawing_placement_spec_t);
  o.placement.anchor.kind = FM_ANCHOR_KIND_TWO_CELL;
  o.placement.anchor.edit_as = FM_ANCHOR_EDIT_AS_TWO_CELL;
  o.placement.anchor.from_row = 6;
  return o;
}

struct Charts {
  std::uint32_t column = 0;
  std::uint32_t scatter = 0;
};

// H2:H5 text categories, I1:I5 and J1:J5 numbers with headers; a column chart over H1:I5, a scatter over I1:J5.
Charts AddCharts(fm_workbook_t* wb) {
  Charts out;
  const fm_chart_spec_t column = ChartSpec(FM_CHART_PLOT_TYPE_BAR, "Sheet1!$H$1:$I$5");
  EXPECT_EQ(fm_sheet_add_chart(wb, 0, &column, &out.column), 0) << fm_get_last_error_message();
  const fm_chart_spec_t scatter = ChartSpec(FM_CHART_PLOT_TYPE_SCATTER, "Sheet1!$I$1:$J$5");
  EXPECT_EQ(fm_sheet_add_chart(wb, 0, &scatter, &out.scatter), 0) << fm_get_last_error_message();
  return out;
}

void FillChartGrid(fm_workbook_t* wb) {
  ASSERT_EQ(fm_sheet_set_text(wb, 0, 0, 8, "S"), 0);
  ASSERT_EQ(fm_sheet_set_text(wb, 0, 0, 9, "Y"), 0);
  const char* cats[] = {"a", "b", "c", "d"};
  for (std::uint32_t r = 0; r < 4; ++r) {
    ASSERT_EQ(fm_sheet_set_text(wb, 0, r + 1, 7, cats[r]), 0);
    ASSERT_EQ(fm_sheet_set_number(wb, 0, r + 1, 8, 45356.0 + r), 0);
    ASSERT_EQ(fm_sheet_set_number(wb, 0, r + 1, 9, static_cast<double>(r * r)), 0);
  }
}

struct ChartData {
  fm_chart_data_t* handle = nullptr;
  ~ChartData() { fm_chart_data_destroy(handle); }
};

// The views of `id`, whose cell is row `row` of `kIdColumn` on xf `xf`; the chart grid and, when `pivot`, the
// scratch pivot's field take it.
Views Read(fm_workbook_t* wb, const Charts& charts, std::uint32_t id, std::uint32_t row, std::uint32_t xf, bool pivot) {
  Views v;
  int32_t present = 0;
  const char* code = nullptr;
  EXPECT_EQ(fm_workbook_get_number_format(wb, id, &present, &code), 0);
  v.code = present == 1 ? Text(code) : "<absent>";

  fm_effective_style_info_t style = FM_STRUCT_INIT(fm_effective_style_info_t);
  EXPECT_EQ(fm_sheet_get_effective_style(wb, 0, row, kIdColumn, &style), 0);
  v.style = Text(style.number_format);

  EXPECT_EQ(fm_sheet_set_range_xf_index(wb, 0, record_arg(fm_cell_rect_t{1, 7, 4, 9}), xf), 0);
  {
    ChartData data;
    EXPECT_EQ(fm_sheet_get_chart_data(wb, 0, charts.column, &present, &data.handle), 0) << fm_get_last_error_message();
    fm_chart_data_info_t info = FM_STRUCT_INIT(fm_chart_data_info_t);
    EXPECT_EQ(fm_chart_data_get_info(data.handle, &info), 0);
    v.category = Text(info.category_number_format);
    fm_chart_data_series_info_t series = FM_STRUCT_INIT(fm_chart_data_series_info_t);
    EXPECT_EQ(fm_chart_data_get_series_at(data.handle, 0, &series), 0);
    v.values = Text(series.number_format);
  }
  {
    ChartData data;
    EXPECT_EQ(fm_sheet_get_chart_data(wb, 0, charts.scatter, &present, &data.handle), 0) << fm_get_last_error_message();
    fm_chart_data_series_info_t series = FM_STRUCT_INIT(fm_chart_data_series_info_t);
    EXPECT_EQ(fm_chart_data_get_series_at(data.handle, 0, &series), 0);
    v.x_values = Text(series.x_number_format);
    v.scatter_values = Text(series.number_format);
  }

  if (pivot) {
    EXPECT_EQ(SetPivotFieldNumberFormat(wb, 0, 0, 1, v.code.c_str()), 0) << fm_get_last_error_message();
    fm_pivot_field_info_t field = FM_STRUCT_INIT(fm_pivot_field_info_t);
    EXPECT_EQ(fm_sheet_get_pivot_field_at(wb, 0, 0, 1, &field), 0) << fm_get_last_error_message();
    v.pivot_field = Text(field.number_format);
  }

  for (const double number : {45356.25, -1234.5}) {
    fm_value_t value{};
    value.kind = FM_VALUE_KIND_NUMBER;
    value.u.number = number;
    const char* text = nullptr;
    int32_t status = 0;
    EXPECT_EQ(fm_workbook_format_value(wb, &value, v.code.c_str(), &text, &status), 0);
    v.format_value += Text(text) + "|";
    EXPECT_EQ(fm_sheet_set_number(wb, 0, row, kIdColumn, number), 0);
    EXPECT_EQ(fm_sheet_get_display_text(wb, 0, row, kIdColumn, &text, &status), 0);
    v.shown += Text(text) + "|";
  }
  return v;
}

std::uint32_t CellXf(const fm_workbook_t* wb, std::uint32_t row) {
  int32_t present = 0;
  std::uint32_t xf = 0;
  EXPECT_EQ(fm_sheet_get_cell_xf_index(wb, 0, row, kIdColumn, &present, &xf), 0);
  return xf;
}

}  // namespace

// Every getter reading a built-in id's code, and formatValue over that code, return the same text in a book saved as
// .xlsx or .xlsb and loaded again as before the save.
TEST(FormulonCApiNumFmtReadingSave, BuiltinIdReadsTheSameAfterSaveAndReload) {
  std::size_t begin = 0;
  while (begin < std::size(kReadingRows)) {
    const std::string locale = kReadingRows[begin].locale;
    std::size_t end = begin;
    while (end < std::size(kReadingRows) && locale == kReadingRows[end].locale) {
      ++end;
    }
    SCOPED_TRACE(locale);
    const std::string profile = "mac-365-" + locale;
    WorkbookGuard wb;
    ASSERT_EQ(fm_workbook_create_for_profile(profile.c_str(), &wb.handle), 0);
    ASSERT_EQ(fm_workbook_rename_sheet(wb.handle, 0, "Sheet1"), 0);  // the pivot and chart sources name Sheet1
    std::uint32_t cache_id = 0;
    std::size_t pivot_index = 0;
    ASSERT_EQ(BuildScratchPivot(wb.handle, &cache_id, &pivot_index), 0) << fm_get_last_error_message();
    ASSERT_EQ(pivot_index, 0U);
    FillScratchSource(wb.handle);
    FillChartGrid(wb.handle);
    const Charts charts = AddCharts(wb.handle);

    std::vector<Views> before;
    for (std::size_t i = begin; i < end; ++i) {
      const std::uint32_t row = static_cast<std::uint32_t>(i - begin);
      fm_cell_xf_t xf{};
      xf.num_fmt_id = kReadingRows[i].id;
      std::uint32_t xf_index = 0;
      ASSERT_EQ(fm_workbook_add_cell_xf(wb.handle, &xf, &xf_index), 0);
      ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, row, kIdColumn, 0.0), 0);
      ASSERT_EQ(fm_sheet_set_cell_xf_index(wb.handle, 0, row, kIdColumn, xf_index), 0);
    }
    for (std::size_t i = begin; i < end; ++i) {
      const std::uint32_t row = static_cast<std::uint32_t>(i - begin);
      before.push_back(Read(wb.handle, charts, kReadingRows[i].id, row, CellXf(wb.handle, row), true));
      EXPECT_EQ(before.back().code, kReadingRows[i].reading) << kReadingRows[i].id;
    }

    for (const fm_workbook_format_t format : {FM_WORKBOOK_FORMAT_XLSX, FM_WORKBOOK_FORMAT_XLSB}) {
      SCOPED_TRACE(format);
      BufferGuard saved;
      fm_save_diagnostics_info_t diagnostics = FM_STRUCT_INIT(fm_save_diagnostics_info_t);
      ASSERT_EQ(fm_workbook_save_with_diagnostics(wb.handle, format, &saved.data, &saved.len, &diagnostics), 0)
          << fm_get_last_error_message();
      const bool pivot = format == FM_WORKBOOK_FORMAT_XLSX;
      // An .xlsb save leaves the scratch pivot's cache out as one it cannot write (`pivot_cache_to_xlsb`) and counts it
      // as deferred; .xlsb compares the other views.
      EXPECT_EQ(diagnostics.deferred_feature_count, pivot ? 0U : 1U);
      WorkbookGuard reloaded;
      ASSERT_EQ(fm_workbook_load(saved.data, saved.len, nullptr, &reloaded.handle), 0) << fm_get_last_error_message();
      ASSERT_EQ(fm_workbook_set_profile_id(reloaded.handle, profile.c_str()), 0);  // the profile is not saved
      const Charts again = AddCharts(reloaded.handle);
      std::size_t pivots = 0;
      ASSERT_EQ(fm_sheet_get_pivot_count(reloaded.handle, 0, &pivots), 0);
      EXPECT_EQ(pivots, pivot ? 1U : 0U);
      for (std::size_t i = begin; i < end; ++i) {
        const std::uint32_t row = static_cast<std::uint32_t>(i - begin);
        Views after = Read(reloaded.handle, again, kReadingRows[i].id, row, CellXf(reloaded.handle, row), pivot);
        if (!pivot) {
          after.pivot_field = before[i - begin].pivot_field;
        }
        EXPECT_EQ(after, before[i - begin]) << kReadingRows[i].id;
      }
    }
    begin = end;
  }
}
