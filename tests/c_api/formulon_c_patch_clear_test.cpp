// The CLEAR rule of every patch record of `tools/api/patch_clear_cases.json`, through the C ABI: CLEAR on a
// clearable key is accepted, CLEAR on any other key is INVALID_ARGUMENT worded `<c_field> must not be null`, and an
// op outside KEEP / CLEAR / SET is worded `<c_field>_op is not a patch op`. The rows come from
// `patch_clear_cases.inc` (generated); the drivers below build the record's target through public calls.

#include <array>
#include <cstddef>
#include <cstdint>
#include <cstring>
#include <map>
#include <set>
#include <string>
#include <vector>

#include "c_api/formulon_c.h"
#include "formulon_c_pivot_test_helpers.h"
#include "gtest/gtest.h"

namespace {

/// One address per C struct, so a row can name the struct its offsets index.
template <typename T>
struct TypeTag {
  static const char kId;
};
template <typename T>
const char TypeTag<T>::kId = 0;

struct ClearOp {
  std::size_t offset;
  const char* c_field;
};

/// The ops one row sets, in a fixed array (a vector of these trips GCC's stringop-overflow); unused slots have no
/// `c_field`.
struct ClearOps {
  std::array<ClearOp, 8> items;

  const ClearOp* begin() const { return items.data(); }
  const ClearOp* end() const {
    const ClearOp* p = items.data();
    while (p != items.data() + items.size() && p->c_field != nullptr) {
      ++p;
    }
    return p;
  }
  const ClearOp& front() const { return items.front(); }
};

struct ClearCase {
  const char* record;
  const char* c_struct;
  const char* type;
  const char* key;
  bool clearable;
  ClearOps ops;
};

#define FM_CLEAR_OP(offset, c_field) \
  ClearOp {                          \
    offset, c_field                  \
  }
#define FM_CLEAR_CASE(record, c_struct, key, clearable, ...) \
  ClearCase{#record, #c_struct, &TypeTag<c_struct>::kId, key, (clearable) != 0, ClearOps{{{__VA_ARGS__}}}},

const std::vector<ClearCase>& Cases() {
  static const std::vector<ClearCase> cases = {
#include "patch_clear_cases.inc"
  };
  return cases;
}

#undef FM_CLEAR_CASE
#undef FM_CLEAR_OP

/// Writes `op` into each op of `ops`, inside the record struct the driver hands over.
struct Poke {
  const ClearCase* row;
  ClearOps ops;
  fm_patch_op_t op;

  template <typename T>
  void operator()(T* record) const {
    if (row->type != &TypeTag<T>::kId) {
      ADD_FAILURE() << row->record << " rows index " << row->c_struct << ", not the struct its driver passed";
      return;
    }
    unsigned char* bytes = static_cast<unsigned char*>(static_cast<void*>(record));
    for (const ClearOp& o : ops) {
      std::memcpy(bytes + o.offset, &op, sizeof op);
    }
  }
};

/// What a driver's setup leaves for its apply: the workbook and the ids of the patched target.
struct Target {
  WorkbookGuard wb;
  std::string id;
  std::uint32_t object = 0;
  std::uint32_t cache = 0;
  std::uint32_t axis = 0;
  std::size_t index = 0;
};

using Setup = void (*)(Target&);
using Apply = fm_status_t (*)(Target&, const Poke&);

struct Driver {
  Setup setup;
  Apply apply;
  // A clearable key whose clear needs another state than `setup` builds.
  std::map<std::string, Setup> setup_for;
  // A clearable key every buildable state refuses to clear: the refusal message.
  std::map<std::string, std::string> refused;
};

// ---------------------------------------------------------------------------
// Setups
// ---------------------------------------------------------------------------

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

/// A two-cell box at B2:E6.
fm_drawing_placement_spec_t Placement(std::uint32_t from_row) {
  fm_drawing_placement_spec_t p = FM_STRUCT_INIT(fm_drawing_placement_spec_t);
  p.anchor.kind = FM_ANCHOR_KIND_TWO_CELL;
  p.anchor.edit_as = FM_ANCHOR_EDIT_AS_TWO_CELL;
  p.anchor.from_row = from_row;
  p.anchor.from_col = 1;
  p.anchor.to_row = from_row + 4;
  p.anchor.to_col = 4;
  return p;
}

void AddChartOf(Target& t, std::int32_t type) {
  ASSERT_EQ(fm_workbook_create_default(&t.wb.handle), FM_STATUS_OK);
  FillGrid(t.wb.handle);
  fm_chart_spec_t spec = FM_STRUCT_INIT(fm_chart_spec_t);
  spec.type = type;
  spec.bar_direction = FM_CHART_BAR_DIRECTION_COLUMN;
  spec.source = "Sheet1!$A$1:$D$5";
  spec.has_legend = 1;
  spec.legend = FM_CHART_LEGEND_POSITION_RIGHT;
  spec.placement = Placement(6);
  ASSERT_EQ(fm_sheet_add_chart(t.wb.handle, 0, &spec, &t.object), FM_STATUS_OK) << fm_get_last_error_message();
}

void BarChart(Target& t) {
  AddChartOf(t, FM_CHART_PLOT_TYPE_BAR);
}

void LineChart(Target& t) {
  AddChartOf(t, FM_CHART_PLOT_TYPE_LINE);
}

void ScatterChart(Target& t) {
  AddChartOf(t, FM_CHART_PLOT_TYPE_SCATTER);
}

/// A bar chart and the id of its value axis.
void ValueAxis(Target& t) {
  BarChart(t);
  fm_chart_t* chart = nullptr;
  std::int32_t present = 0;
  ASSERT_EQ(fm_sheet_get_chart(t.wb.handle, 0, t.object, &present, &chart), FM_STATUS_OK);
  fm_chart_info_t info = FM_STRUCT_INIT(fm_chart_info_t);
  EXPECT_EQ(fm_chart_get_info(chart, &info), FM_STATUS_OK);
  bool found = false;
  for (std::size_t i = 0; i < info.axis_count && !found; ++i) {
    fm_chart_axis_info_t axis = FM_STRUCT_INIT(fm_chart_axis_info_t);
    EXPECT_EQ(fm_chart_get_axis_at(chart, i, &axis), FM_STATUS_OK);
    if (axis.kind == FM_CHART_AXIS_KIND_VALUE) {
      t.axis = axis.id;
      found = true;
    }
  }
  fm_chart_destroy(chart);
  ASSERT_TRUE(found) << "the bar chart has no value axis";
}

void AddCfRule(Target& t, fm_cf_rule_t rule) {
  const fm_cell_rect_t range{0, 0, 2, 0};
  rule.ranges = &range;
  rule.range_count = 1;
  const char* id = nullptr;
  ASSERT_EQ(fm_sheet_add_cf_rule(t.wb.handle, 0, &rule, &id), FM_STATUS_OK) << fm_get_last_error_message();
  t.id = id;
}

/// A cell-is greater-than rule on A1:A3: formula1 is required, formula2 is optional.
void CellIsCf(Target& t) {
  ASSERT_EQ(fm_workbook_create_default(&t.wb.handle), FM_STATUS_OK);
  fm_cf_rule_t rule = FM_STRUCT_INIT(fm_cf_rule_t);
  rule.type = 1;  // CellIs
  rule.has_op = 1;
  rule.op = FM_COMPARISON_OPERATOR_GREATER_THAN;
  rule.formula1 = "3";
  AddCfRule(t, rule);
}

void DataBarCf(Target& t) {
  ASSERT_EQ(fm_workbook_create_default(&t.wb.handle), FM_STATUS_OK);
  fm_cf_rule_t rule = FM_STRUCT_INIT(fm_cf_rule_t);
  rule.type = 3;  // DataBar
  rule.has_data_bar = 1;
  rule.data_bar_min.type = 3;  // Min
  rule.data_bar_min.gte = FM_TRISTATE_TRUE;
  rule.data_bar_max.type = 4;  // Max
  rule.data_bar_max.gte = FM_TRISTATE_TRUE;
  rule.data_bar_fill.kind = FM_COLOR_KIND_RGB;
  rule.data_bar_fill.argb = 0xFF0000FFU;
  AddCfRule(t, rule);
}

void IconSetCf(Target& t) {
  ASSERT_EQ(fm_workbook_create_default(&t.wb.handle), FM_STATUS_OK);
  fm_cfvo_t thresholds[2]{};
  thresholds[0].type = 1;  // Percent
  thresholds[0].value = "33";
  thresholds[0].gte = FM_TRISTATE_TRUE;
  thresholds[1].type = 1;
  thresholds[1].value = "67";
  thresholds[1].gte = FM_TRISTATE_TRUE;
  fm_cf_rule_t rule = FM_STRUCT_INIT(fm_cf_rule_t);
  rule.type = 4;  // IconSet
  rule.has_icon_set = 1;
  rule.icon_set = FM_ICON_SET_NAME_THREE_ARROWS;
  rule.icon_set_thresholds = thresholds;
  rule.icon_set_threshold_count = 2;
  AddCfRule(t, rule);
}

/// A whole-number between 1 and 10 rule on A1:A3.
void Validation(Target& t) {
  ASSERT_EQ(fm_workbook_create_default(&t.wb.handle), FM_STATUS_OK);
  const fm_cell_rect_t range{0, 0, 2, 0};
  fm_data_validation_t v = FM_STRUCT_INIT(fm_data_validation_t);
  v.ranges = &range;
  v.range_count = 1;
  v.type = 1;  // Whole
  v.op = 0;    // Between
  v.formula1 = "1";
  v.formula2 = "10";
  const char* id = nullptr;
  ASSERT_EQ(fm_sheet_add_validation(t.wb.handle, 0, &v, &id), FM_STATUS_OK) << fm_get_last_error_message();
  t.id = id;
}

/// A 1x1 PNG with only its header chunk, as the drawing tests build it.
std::vector<std::uint8_t> Png() {
  std::vector<std::uint8_t> b = {0x89, 'P', 'N', 'G', 0x0D, 0x0A, 0x1A, 0x0A, 0, 0, 0, 13, 'I',  'H',  'D',  'R', 0,
                                 0,    0,   1,   0,   0,    0,    1,    8,    6, 0, 0, 0,  0x1F, 0x15, 0xC4, 0x89};
  return b;
}

void Picture(Target& t) {
  ASSERT_EQ(fm_workbook_create_default(&t.wb.handle), FM_STATUS_OK);
  const std::vector<std::uint8_t> png = Png();
  const fm_drawing_placement_spec_t placement = Placement(1);
  ASSERT_EQ(fm_sheet_add_picture(t.wb.handle, 0, png.data(), png.size(), &placement, &t.object), FM_STATUS_OK)
      << fm_get_last_error_message();
}

/// A shape with text, so the character keys have a run.
void Shape(Target& t) {
  ASSERT_EQ(fm_workbook_create_default(&t.wb.handle), FM_STATUS_OK);
  fm_shape_spec_t spec = FM_STRUCT_INIT(fm_shape_spec_t);
  spec.placement = Placement(1);
  spec.text = "Text";
  ASSERT_EQ(fm_sheet_add_shape(t.wb.handle, 0, &spec, &t.object), FM_STATUS_OK) << fm_get_last_error_message();
}

/// Table "Tbl" over A1:B3 (headers Region / Amount, two data rows); `totals` adds a totals row on row 4.
void TableOf(Target& t, bool totals) {
  ASSERT_EQ(fm_workbook_create_default(&t.wb.handle), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_text(t.wb.handle, 0, 0, 0, "Region"), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_text(t.wb.handle, 0, 0, 1, "Amount"), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_text(t.wb.handle, 0, 1, 0, "East"), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_number(t.wb.handle, 0, 1, 1, 10.0), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_text(t.wb.handle, 0, 2, 0, "West"), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_number(t.wb.handle, 0, 2, 1, 30.0), FM_STATUS_OK);
  const char* columns[] = {"Region", "Amount"};
  const fm_cell_rect_t rect{0, 0, totals ? 3U : 2U, 1};
  ASSERT_EQ(AddTable(t.wb.handle, 0, &rect, "Tbl", columns, 2, "TableStyleMedium2", 1, totals ? 1 : 0, &t.index),
            FM_STATUS_OK)
      << fm_get_last_error_message();
}

void Table(Target& t) {
  TableOf(t, false);
}

void TotalsTable(Target& t) {
  TableOf(t, true);
}

void Slicer(Target& t) {
  TableOf(t, false);
  fm_slicer_spec_t spec = FM_STRUCT_INIT(fm_slicer_spec_t);
  spec.placement = Placement(10);
  ASSERT_EQ(fm_sheet_add_slicer(t.wb.handle, 0, 0, t.index, 0, &spec, &t.object), FM_STATUS_OK)
      << fm_get_last_error_message();
}

/// A pivot over a scratch cache: Region (field 0, items North and South) on rows, Sum of Amount.
void Pivot(Target& t) {
  ASSERT_EQ(fm_workbook_create_default(&t.wb.handle), FM_STATUS_OK);
  ASSERT_EQ(BuildScratchPivot(t.wb.handle, &t.cache, &t.index), FM_STATUS_OK) << fm_get_last_error_message();
}

void Sparkline(Target& t) {
  ASSERT_EQ(fm_workbook_create_default(&t.wb.handle), FM_STATUS_OK);
  FillGrid(t.wb.handle);
  fm_sparkline_group_t group = FM_STRUCT_INIT(fm_sparkline_group_t);
  group.type = FM_SPARKLINE_TYPE_LINE;
  group.line_width_pt = 0.75;
  group.empty_cells_as = FM_BLANKS_AS_GAP;
  const fm_sparkline_t items[] = {{"Sheet1!A2:D2", "F2"}};
  const char* id = nullptr;
  ASSERT_EQ(fm_sheet_add_sparkline_group(t.wb.handle, 0, &group, items, 1, &id), FM_STATUS_OK)
      << fm_get_last_error_message();
  t.id = id;
}

void ThreadedComment(Target& t) {
  ASSERT_EQ(fm_workbook_create_default(&t.wb.handle), FM_STATUS_OK);
  fm_person_t person = FM_STRUCT_INIT(fm_person_t);
  person.id = "{00000000-0000-4000-8000-0000000000A1}";
  person.display_name = "Alice";
  person.user_id = "alice";
  person.provider_id = "None";
  const char* person_id = nullptr;
  ASSERT_EQ(fm_workbook_add_person(t.wb.handle, &person, &person_id), FM_STATUS_OK) << fm_get_last_error_message();
  fm_threaded_comment_t comment = FM_STRUCT_INIT(fm_threaded_comment_t);
  comment.id = "{00000000-0000-4000-8000-000000000001}";
  comment.row = 4;
  comment.col = 2;
  comment.person_id = person.id;
  comment.created = "2026-01-02T03:04:05.00";
  comment.text = "hello world";
  const char* id = nullptr;
  ASSERT_EQ(fm_sheet_add_threaded_comment(t.wb.handle, 0, FM_TEXT_OFFSET_UNIT_UTF16, &comment, &id), FM_STATUS_OK)
      << fm_get_last_error_message();
  t.id = id;
}

void ProtectedSheet(Target& t) {
  ASSERT_EQ(fm_workbook_create_default(&t.wb.handle), FM_STATUS_OK);
  const fm_sheet_protection_t in = FM_STRUCT_INIT(fm_sheet_protection_t);
  ASSERT_EQ(fm_sheet_set_sheet_protection(t.wb.handle, 0, &in), FM_STATUS_OK) << fm_get_last_error_message();
}

void ProtectedRange(Target& t) {
  ASSERT_EQ(fm_workbook_create_default(&t.wb.handle), FM_STATUS_OK);
  const fm_cell_rect_t range{1, 1, 2, 2};
  fm_protected_range_t r = FM_STRUCT_INIT(fm_protected_range_t);
  r.name = "Totals";
  r.ranges = &range;
  r.range_count = 1;
  ASSERT_EQ(fm_sheet_add_protected_range(t.wb.handle, 0, &r, nullptr), FM_STATUS_OK) << fm_get_last_error_message();
  t.id = "Totals";
}

void BlankBook(Target& t) {
  ASSERT_EQ(fm_workbook_create_default(&t.wb.handle), FM_STATUS_OK);
}

// ---------------------------------------------------------------------------
// Applies
// ---------------------------------------------------------------------------

/// A cell-format group on B2.
template <typename T, T fm_cell_format_patch_t::*Group>
fm_status_t CellFormat(Target& t, const Poke& poke) {
  fm_cell_format_patch_t p = FM_STRUCT_INIT(fm_cell_format_patch_t);
  poke(&(p.*Group));
  const fm_cell_rect_t b2{1, 1, 1, 1};
  return fm_sheet_update_cell_format(t.wb.handle, 0, &b2, &p);
}

fm_status_t CfRule(Target& t, const Poke& poke) {
  fm_cf_rule_patch_t p = FM_STRUCT_INIT(fm_cf_rule_patch_t);
  poke(&p);
  return fm_sheet_update_cf_rule(t.wb.handle, 0, t.id.c_str(), &p);
}

fm_status_t CfDataBar(Target& t, const Poke& poke) {
  fm_cf_rule_patch_t p = FM_STRUCT_INIT(fm_cf_rule_patch_t);
  poke(&p.data_bar);
  return fm_sheet_update_cf_rule(t.wb.handle, 0, t.id.c_str(), &p);
}

fm_status_t CfIconSet(Target& t, const Poke& poke) {
  fm_cf_rule_patch_t p = FM_STRUCT_INIT(fm_cf_rule_patch_t);
  poke(&p.icon_set);
  return fm_sheet_update_cf_rule(t.wb.handle, 0, t.id.c_str(), &p);
}

fm_status_t ChartAxis(Target& t, const Poke& poke) {
  fm_chart_axis_patch_t p = FM_STRUCT_INIT(fm_chart_axis_patch_t);
  poke(&p);
  return fm_sheet_update_chart_axis(t.wb.handle, 0, t.object, t.axis, &p);
}

fm_status_t ChartDisplay(Target& t, const Poke& poke) {
  fm_chart_display_patch_t p = FM_STRUCT_INIT(fm_chart_display_patch_t);
  poke(&p);
  return fm_sheet_update_chart_display(t.wb.handle, 0, t.object, &p);
}

fm_status_t ChartAreaPaint(Target& t, const Poke& poke) {
  fm_chart_display_patch_t p = FM_STRUCT_INIT(fm_chart_display_patch_t);
  poke(&p.chart_area);
  return fm_sheet_update_chart_display(t.wb.handle, 0, t.object, &p);
}

fm_status_t ChartLegend(Target& t, const Poke& poke) {
  fm_chart_legend_patch_t p = FM_STRUCT_INIT(fm_chart_legend_patch_t);
  poke(&p);
  return fm_sheet_update_chart_legend(t.wb.handle, 0, t.object, &p);
}

fm_status_t ChartPlot(Target& t, const Poke& poke) {
  fm_chart_plot_patch_t p = FM_STRUCT_INIT(fm_chart_plot_patch_t);
  poke(&p);
  return fm_sheet_update_chart_plot(t.wb.handle, 0, t.object, 0, &p);
}

fm_status_t ChartPoint(Target& t, const Poke& poke) {
  fm_chart_point_patch_t p = FM_STRUCT_INIT(fm_chart_point_patch_t);
  poke(&p);
  return fm_sheet_update_chart_point(t.wb.handle, 0, t.object, 0, 0, 0, &p);
}

fm_status_t UpdateSeries(Target& t, const fm_chart_series_patch_t& p) {
  return fm_sheet_update_chart_series(t.wb.handle, 0, t.object, 0, 0, &p);
}

fm_status_t ChartSeries(Target& t, const Poke& poke) {
  fm_chart_series_patch_t p = FM_STRUCT_INIT(fm_chart_series_patch_t);
  poke(&p);
  return UpdateSeries(t, p);
}

fm_status_t ChartFill(Target& t, const Poke& poke) {
  fm_chart_series_patch_t p = FM_STRUCT_INIT(fm_chart_series_patch_t);
  poke(&p.fill);
  return UpdateSeries(t, p);
}

fm_status_t ChartLine(Target& t, const Poke& poke) {
  fm_chart_series_patch_t p = FM_STRUCT_INIT(fm_chart_series_patch_t);
  poke(&p.line);
  return UpdateSeries(t, p);
}

// The series reads its labels and marker only under a SET parent op.
fm_status_t ChartLabels(Target& t, const Poke& poke) {
  fm_chart_series_patch_t p = FM_STRUCT_INIT(fm_chart_series_patch_t);
  p.labels_op = FM_PATCH_OP_SET;
  poke(&p.labels);
  return UpdateSeries(t, p);
}

fm_status_t ChartMarker(Target& t, const Poke& poke) {
  fm_chart_series_patch_t p = FM_STRUCT_INIT(fm_chart_series_patch_t);
  p.marker_op = FM_PATCH_OP_SET;
  poke(&p.marker);
  return UpdateSeries(t, p);
}

fm_status_t DataValidation(Target& t, const Poke& poke) {
  fm_data_validation_patch_t p = FM_STRUCT_INIT(fm_data_validation_patch_t);
  poke(&p);
  return fm_sheet_update_validation(t.wb.handle, 0, t.id.c_str(), &p);
}

fm_status_t Drawing(Target& t, const Poke& poke) {
  fm_drawing_patch_t p = FM_STRUCT_INIT(fm_drawing_patch_t);
  poke(&p);
  return fm_sheet_update_drawing(t.wb.handle, 0, t.object, &p);
}

fm_status_t PicturePatch(Target& t, const Poke& poke) {
  fm_picture_patch_t p = FM_STRUCT_INIT(fm_picture_patch_t);
  poke(&p);
  return fm_sheet_update_picture(t.wb.handle, 0, t.object, nullptr, &p);
}

fm_status_t ShapePatch(Target& t, const Poke& poke) {
  fm_shape_patch_t p = FM_STRUCT_INIT(fm_shape_patch_t);
  poke(&p);
  return fm_sheet_update_shape(t.wb.handle, 0, t.object, nullptr, &p);
}

fm_status_t SlicerPatch(Target& t, const Poke& poke) {
  fm_slicer_patch_t p = FM_STRUCT_INIT(fm_slicer_patch_t);
  poke(&p);
  return fm_sheet_update_slicer(t.wb.handle, 0, t.object, nullptr, &p);
}

fm_status_t HeaderFooter(Target& t, const Poke& poke) {
  fm_header_footer_patch_t p = FM_STRUCT_INIT(fm_header_footer_patch_t);
  poke(&p);
  return fm_sheet_update_header_footer(t.wb.handle, 0, &p);
}

fm_status_t PageMargins(Target& t, const Poke& poke) {
  fm_page_margins_patch_t p = FM_STRUCT_INIT(fm_page_margins_patch_t);
  poke(&p);
  return fm_sheet_update_page_margins(t.wb.handle, 0, &p);
}

fm_status_t PageSetup(Target& t, const Poke& poke) {
  fm_page_setup_patch_t p = FM_STRUCT_INIT(fm_page_setup_patch_t);
  poke(&p);
  return fm_sheet_update_page_setup(t.wb.handle, 0, &p);
}

fm_status_t PrintOptions(Target& t, const Poke& poke) {
  fm_print_options_patch_t p = FM_STRUCT_INIT(fm_print_options_patch_t);
  poke(&p);
  return fm_sheet_update_print_options(t.wb.handle, 0, &p);
}

fm_status_t Iterative(Target& t, const Poke& poke) {
  fm_iterative_settings_patch_t p = FM_STRUCT_INIT(fm_iterative_settings_patch_t);
  poke(&p);
  return fm_workbook_update_iterative(t.wb.handle, &p);
}

fm_status_t PivotCacheOptions(Target& t, const Poke& poke) {
  fm_pivot_cache_options_patch_t p = FM_STRUCT_INIT(fm_pivot_cache_options_patch_t);
  poke(&p);
  return fm_workbook_update_pivot_cache_options(t.wb.handle, t.cache, &p);
}

fm_status_t PivotField(Target& t, const Poke& poke) {
  fm_pivot_field_patch_t p = FM_STRUCT_INIT(fm_pivot_field_patch_t);
  poke(&p);
  return fm_sheet_update_pivot_field(t.wb.handle, 0, t.index, 0, &p);
}

fm_status_t PivotItem(Target& t, const Poke& poke) {
  fm_pivot_item_patch_t p = FM_STRUCT_INIT(fm_pivot_item_patch_t);
  poke(&p);
  return fm_sheet_update_pivot_field_item(t.wb.handle, 0, t.index, 0, 0, &p);
}

fm_status_t PivotGrandTotals(Target& t, const Poke& poke) {
  fm_pivot_grand_totals_patch_t p = FM_STRUCT_INIT(fm_pivot_grand_totals_patch_t);
  poke(&p);
  return fm_sheet_update_pivot_grand_totals(t.wb.handle, 0, t.index, &p);
}

fm_status_t PivotOptions(Target& t, const Poke& poke) {
  fm_pivot_options_patch_t p = FM_STRUCT_INIT(fm_pivot_options_patch_t);
  poke(&p);
  return fm_sheet_update_pivot_options(t.wb.handle, 0, t.index, &p);
}

fm_status_t PivotStyleOptions(Target& t, const Poke& poke) {
  fm_pivot_style_options_patch_t p = FM_STRUCT_INIT(fm_pivot_style_options_patch_t);
  poke(&p);
  return fm_sheet_update_pivot_style_options(t.wb.handle, 0, t.index, &p);
}

fm_status_t ProtectedRangePatch(Target& t, const Poke& poke) {
  fm_protected_range_patch_t p = FM_STRUCT_INIT(fm_protected_range_patch_t);
  poke(&p);
  return fm_sheet_update_protected_range(t.wb.handle, 0, t.id.c_str(), &p);
}

fm_status_t SheetProtection(Target& t, const Poke& poke) {
  fm_sheet_protection_patch_t p = FM_STRUCT_INIT(fm_sheet_protection_patch_t);
  poke(&p);
  return fm_sheet_update_sheet_protection(t.wb.handle, 0, &p);
}

fm_status_t FormatDefaults(Target& t, const Poke& poke) {
  fm_sheet_format_defaults_patch_t p = FM_STRUCT_INIT(fm_sheet_format_defaults_patch_t);
  poke(&p);
  return fm_sheet_update_format_defaults(t.wb.handle, 0, &p);
}

fm_status_t SheetView(Target& t, const Poke& poke) {
  fm_sheet_view_patch_t p = FM_STRUCT_INIT(fm_sheet_view_patch_t);
  poke(&p);
  return fm_sheet_update_view(t.wb.handle, 0, &p);
}

fm_status_t SparklineGroup(Target& t, const Poke& poke) {
  fm_sparkline_group_patch_t p = FM_STRUCT_INIT(fm_sparkline_group_patch_t);
  poke(&p);
  return fm_sheet_update_sparkline_group(t.wb.handle, 0, t.id.c_str(), &p);
}

fm_status_t TablePatch(Target& t, const Poke& poke) {
  fm_table_patch_t p = FM_STRUCT_INIT(fm_table_patch_t);
  poke(&p);
  return fm_sheet_update_table(t.wb.handle, 0, t.index, &p);
}

fm_status_t TableColumn(Target& t, const Poke& poke) {
  fm_table_column_patch_t column{};
  poke(&column);
  fm_table_patch_t p = FM_STRUCT_INIT(fm_table_patch_t);
  p.columns_op = FM_PATCH_OP_SET;
  p.columns = &column;
  p.columns_count = 1;
  return fm_sheet_update_table(t.wb.handle, 0, t.index, &p);
}

fm_status_t TableStyleDefaults(Target& t, const Poke& poke) {
  fm_table_style_defaults_patch_t p = FM_STRUCT_INIT(fm_table_style_defaults_patch_t);
  poke(&p);
  return fm_workbook_update_table_style_defaults(t.wb.handle, &p);
}

fm_status_t TableStyleOptions(Target& t, const Poke& poke) {
  fm_table_style_options_patch_t p = FM_STRUCT_INIT(fm_table_style_options_patch_t);
  poke(&p);
  return fm_sheet_update_table_style_options(t.wb.handle, 0, t.index, &p);
}

fm_status_t ThreadedCommentPatch(Target& t, const Poke& poke) {
  fm_threaded_comment_patch_t p = FM_STRUCT_INIT(fm_threaded_comment_patch_t);
  poke(&p);
  return fm_sheet_update_threaded_comment(t.wb.handle, 0, t.id.c_str(), FM_TEXT_OFFSET_UNIT_UTF16, &p);
}

const std::map<std::string, Driver>& Drivers() {
  static const std::map<std::string, Driver> drivers = {
      {"AlignmentPatch", {BlankBook, CellFormat<fm_alignment_patch_t, &fm_cell_format_patch_t::alignment>, {}, {}}},
      {"CellProtectionPatch",
       {BlankBook, CellFormat<fm_cell_protection_patch_t, &fm_cell_format_patch_t::protection>, {}, {}}},
      {"FillPatch", {BlankBook, CellFormat<fm_fill_patch_t, &fm_cell_format_patch_t::fill>, {}, {}}},
      {"FontPatch", {BlankBook, CellFormat<fm_font_patch_t, &fm_cell_format_patch_t::font>, {}, {}}},
      // formula1 is required by every rule type that uses it, so no state accepts its clear.
      {"ConditionalFormatPatch", {CellIsCf, CfRule, {}, {{"formula1", "formula1 is required by the rule type"}}}},
      {"CfDataBarPatch", {DataBarCf, CfDataBar, {}, {}}},
      {"CfIconSetPatch", {IconSetCf, CfIconSet, {}, {}}},
      {"ChartAxisPatch", {ValueAxis, ChartAxis, {}, {}}},
      {"ChartDisplayPatch", {BarChart, ChartDisplay, {}, {}}},
      {"ChartAreaPaintPatch", {BarChart, ChartAreaPaint, {}, {}}},
      {"ChartLegendPatch", {BarChart, ChartLegend, {}, {}}},
      {"ChartPlotPatch", {BarChart, ChartPlot, {}, {}}},
      {"ChartPointPatch", {LineChart, ChartPoint, {{"fill", BarChart}}, {}}},
      // x is a scatter input; a fill is a bar series' paint.
      {"ChartSeriesPatch", {LineChart, ChartSeries, {{"x", ScatterChart}, {"fill", BarChart}}, {}}},
      {"ChartFillPatch", {BarChart, ChartFill, {}, {}}},
      {"ChartLinePatch", {LineChart, ChartLine, {}, {}}},
      {"ChartLabelsPatch", {LineChart, ChartLabels, {}, {}}},
      {"ChartMarkerPatch", {LineChart, ChartMarker, {}, {}}},
      {"DataValidationPatch", {Validation, DataValidation, {}, {}}},
      {"DrawingPatch", {Picture, Drawing, {}, {}}},
      {"PicturePatch", {Picture, PicturePatch, {}, {}}},
      {"ShapePatch", {Shape, ShapePatch, {}, {}}},
      {"SlicerPatch", {Slicer, SlicerPatch, {}, {}}},
      {"HeaderFooterPatch", {BlankBook, HeaderFooter, {}, {}}},
      {"PageMarginsPatch", {BlankBook, PageMargins, {}, {}}},
      {"PageSetupPatch", {BlankBook, PageSetup, {}, {}}},
      {"PrintOptionsPatch", {BlankBook, PrintOptions, {}, {}}},
      {"IterativeSettingsPatch", {BlankBook, Iterative, {}, {}}},
      {"PivotCacheOptionsPatch", {Pivot, PivotCacheOptions, {}, {}}},
      {"PivotFieldPatch", {Pivot, PivotField, {}, {}}},
      {"PivotItemPatch", {Pivot, PivotItem, {}, {}}},
      {"PivotGrandTotalsPatch", {Pivot, PivotGrandTotals, {}, {}}},
      {"PivotOptionsPatch", {Pivot, PivotOptions, {}, {}}},
      {"PivotStyleOptionsPatch", {Pivot, PivotStyleOptions, {}, {}}},
      {"ProtectedRangePatch", {ProtectedRange, ProtectedRangePatch, {}, {}}},
      {"SheetProtectionPatch", {ProtectedSheet, SheetProtection, {}, {}}},
      {"SheetFormatDefaultsPatch", {BlankBook, FormatDefaults, {}, {}}},
      {"SheetViewPatch", {BlankBook, SheetView, {}, {}}},
      {"SparklineGroupPatch", {Sparkline, SparklineGroup, {}, {}}},
      {"TablePatch", {Table, TablePatch, {}, {}}},
      {"TableColumnPatch", {TotalsTable, TableColumn, {}, {}}},
      {"TableStyleDefaultsPatch", {BlankBook, TableStyleDefaults, {}, {}}},
      {"TableStyleOptionsPatch", {Table, TableStyleOptions, {}, {}}},
      {"ThreadedCommentPatch", {ThreadedComment, ThreadedCommentPatch, {}, {}}},
  };
  return drivers;
}

std::vector<std::string> Records() {
  std::set<std::string> names;
  for (const ClearCase& c : Cases()) {
    names.insert(c.record);
  }
  return std::vector<std::string>(names.begin(), names.end());
}

// ---------------------------------------------------------------------------
// Tests
// ---------------------------------------------------------------------------

TEST(FormulonCApiPatchClear, EveryRecordHasADriverAndEveryDriverHasRows) {
  const std::vector<std::string> records = Records();
  ASSERT_FALSE(records.empty());
  const std::set<std::string> with_rows(records.begin(), records.end());
  for (const std::string& record : records) {
    EXPECT_EQ(Drivers().count(record), 1U) << "a record of patch_clear_cases.inc has no driver: " << record;
  }
  for (const auto& [record, driver] : Drivers()) {
    EXPECT_EQ(with_rows.count(record), 1U) << "a driver has no row in patch_clear_cases.inc: " << record;
    std::map<std::string, bool> clearable;
    for (const ClearCase& c : Cases()) {
      if (record == c.record) {
        clearable[c.key] = c.clearable;
      }
    }
    for (const auto& [key, setup] : driver.setup_for) {
      EXPECT_TRUE(clearable[key]) << record << "." << key << " has a setup but is not a clearable row";
    }
    for (const auto& [key, message] : driver.refused) {
      EXPECT_TRUE(clearable[key]) << record << "." << key << " is refused but is not a clearable row";
    }
  }
}

class PatchClearTest : public testing::TestWithParam<std::string> {};

TEST_P(PatchClearTest, ClearIsAcceptedOnlyWhereTheTableAllowsIt) {
  const auto found = Drivers().find(GetParam());
  ASSERT_NE(found, Drivers().end());
  const Driver& driver = found->second;
  for (const ClearCase& c : Cases()) {
    if (GetParam() != c.record) {
      continue;
    }
    SCOPED_TRACE(std::string(c.record) + "." + c.key + " (" + c.ops.front().c_field + ")");
    Target t;
    const auto setup = driver.setup_for.find(c.key);
    (setup != driver.setup_for.end() ? setup->second : driver.setup)(t);
    ASSERT_FALSE(HasFatalFailure());
    const fm_status_t rc = driver.apply(t, Poke{&c, c.ops, FM_PATCH_OP_CLEAR});
    const auto refused = driver.refused.find(c.key);
    if (refused != driver.refused.end()) {
      EXPECT_EQ(rc, FM_STATUS_INVALID_ARGUMENT);
      EXPECT_EQ(std::string(fm_get_last_error_message()), refused->second);
    } else if (c.clearable) {
      EXPECT_EQ(rc, FM_STATUS_OK) << fm_get_last_error_message() << " [" << fm_get_last_error_context() << "]";
    } else {
      const std::string field = c.ops.front().c_field;
      EXPECT_EQ(rc, FM_STATUS_INVALID_ARGUMENT);
      EXPECT_EQ(std::string(fm_get_last_error_message()), field + " must not be null");
      EXPECT_EQ(std::string(fm_get_last_error_context()), field + "_op=1");
    }
  }
}

TEST_P(PatchClearTest, AnOpOutsideThePatchOpsIsRefusedUnderTheFieldName) {
  const auto found = Drivers().find(GetParam());
  ASSERT_NE(found, Drivers().end());
  const ClearCase* row = nullptr;
  for (const ClearCase& c : Cases()) {
    if (GetParam() == c.record) {
      row = &c;
      break;
    }
  }
  ASSERT_NE(row, nullptr);
  const ClearOp first = row->ops.front();
  SCOPED_TRACE(std::string(row->record) + "." + row->key + " (" + first.c_field + ")");
  Target t;
  found->second.setup(t);
  ASSERT_FALSE(HasFatalFailure());
  const fm_patch_op_t bad = RawEnumValue<fm_patch_op_t>(3);
  EXPECT_EQ(found->second.apply(t, Poke{row, ClearOps{{{first}}}, bad}), FM_STATUS_INVALID_ARGUMENT);
  const std::string field = first.c_field;
  EXPECT_EQ(std::string(fm_get_last_error_message()), field + "_op is not a patch op");
  EXPECT_EQ(std::string(fm_get_last_error_context()), field + "_op=3");
}

INSTANTIATE_TEST_SUITE_P(EveryRecord, PatchClearTest, testing::ValuesIn(Records()),
                         [](const testing::TestParamInfo<std::string>& param_info) { return param_info.param; });

}  // namespace
