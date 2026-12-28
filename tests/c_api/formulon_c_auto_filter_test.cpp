//
// Stable C ABI tests for the typed sheet and table AutoFilter: the record
// shapes, get/set/remove, apply/clear/evaluate over the filtered rows, and
// the state surviving a save and reload.

#include <array>
#include <cstddef>
#include <cstdint>
#include <cstring>
#include <limits>
#include <set>
#include <string>
#include <utility>
#include <vector>

#include "auto_filter.h"
#include "c_api/formulon_c.h"
#include "c_api/parts/common.h"
#include "formulon_c_count_of.h"
#include "formulon_c_record_arg.h"
#include "formulon_c_setters.h"
#include "gtest/gtest.h"
#include "io/auto_filter_xml.h"
#include "utils/error.h"
#include "utils/number_text.h"
#include "workbook.h"

namespace {

constexpr bool kWasm32 = sizeof(void*) == 4U;
static_assert(sizeof(fm_date_group_item_t) == 24U, "fm_date_group_item_t ABI layout changed");
static_assert(sizeof(fm_filter_column_t) == (kWasm32 ? 144U : 168U), "fm_filter_column_t ABI layout changed");
static_assert(sizeof(fm_sort_condition_t) == (kWasm32 ? 48U : 56U), "fm_sort_condition_t ABI layout changed");
static_assert(sizeof(fm_auto_filter_t) == (kWasm32 ? 68U : 88U), "fm_auto_filter_t ABI layout changed");

constexpr fm_status_t kInvalidArgument = static_cast<fm_status_t>(formulon::FormulonErrorCode::kInvalidArgument);
constexpr fm_status_t kNotFound = static_cast<fm_status_t>(formulon::FormulonErrorCode::kNotFound);
constexpr fm_status_t kAutoFilterInvalid = static_cast<fm_status_t>(formulon::FormulonErrorCode::kAutoFilterInvalid);
constexpr fm_status_t kBindingNullPointer = static_cast<fm_status_t>(formulon::FormulonErrorCode::kBindingNullPointer);

struct WorkbookGuard {
  fm_workbook_t* handle = nullptr;
  ~WorkbookGuard() { fm_workbook_destroy(handle); }
  WorkbookGuard() = default;
  WorkbookGuard(const WorkbookGuard&) = delete;
  WorkbookGuard& operator=(const WorkbookGuard&) = delete;
};

void SaveAndReload(fm_workbook_t* wb, WorkbookGuard* out, fm_workbook_format_t format = FM_WORKBOOK_FORMAT_XLSX) {
  std::uint8_t* bytes = nullptr;
  std::size_t len = 0;
  ASSERT_EQ(fm_workbook_save(wb, format, &bytes, &len), 0) << fm_get_last_error_message();
  const fm_status_t rc = fm_workbook_load(bytes, len, nullptr, &out->handle);
  fm_buffer_destroy(bytes);
  ASSERT_EQ(rc, 0) << fm_get_last_error_message();
}

std::set<std::uint32_t> HiddenRows(const fm_workbook_t* wb) {
  std::set<std::uint32_t> rows;
  std::size_t count = 0;
  EXPECT_EQ(fm_sheet_get_row_layout_count(wb, 0, &count), 0);
  for (std::size_t i = 0; i < count; ++i) {
    fm_row_layout_info_t layout = FM_STRUCT_INIT(fm_row_layout_info_t);
    EXPECT_EQ(fm_sheet_get_row_layout_at(wb, 0, i, &layout), 0);
    if (layout.hidden != 0) {
      rows.insert(layout.row);
    }
  }
  return rows;
}

bool HasDefinedName(const fm_workbook_t* wb, const std::string& wanted) {
  const std::size_t count = count_of(fm_workbook_get_defined_name_count, wb);
  for (std::size_t i = 0; i < count; ++i) {
    fm_defined_name_t entry = FM_STRUCT_INIT(fm_defined_name_t);
    EXPECT_EQ(fm_workbook_get_defined_name_at(wb, i, &entry), 0);
    if (wanted == entry.name) {
      return true;
    }
  }
  return false;
}

/// Header "N" in A1 and the numbers 1..5 in A2:A6.
void FillNumbers(fm_workbook_t* wb) {
  ASSERT_EQ(fm_sheet_set_text(wb, 0, 0, 0, "N"), 0);
  for (std::uint32_t i = 1; i <= 5; ++i) {
    ASSERT_EQ(fm_sheet_set_number(wb, 0, i, 0, static_cast<double>(i)), 0);
  }
}

fm_filter_column_t ValuesColumn(std::uint32_t column_offset, const char* const* values, std::uint32_t count) {
  fm_filter_column_t c{};
  c.column_offset = column_offset;
  c.show_button = 1;
  c.kind = 1;
  c.values = values;
  c.value_count = count;
  return c;
}

/// Copy of an AutoFilter record whose views may die with the next read.
struct ColumnCopy {
  fm_filter_column_t record{};
  std::vector<std::string> values;
  std::vector<fm_date_group_item_t> date_groups;
  std::vector<fm_filter_condition_t> conditions;
  std::vector<std::string> condition_values;
  std::string val_iso, max_val_iso;
};

struct FilterCopy {
  fm_auto_filter_t record = FM_STRUCT_INIT(fm_auto_filter_t);
  std::vector<ColumnCopy> columns;
  std::vector<fm_sort_condition_t> conditions;
  std::vector<std::string> custom_lists;
};

std::string Str(const char* text) {
  return text != nullptr ? std::string(text) : std::string();
}

FilterCopy Copy(const fm_auto_filter_t& in) {
  FilterCopy out;
  out.record = in;
  for (std::uint32_t i = 0; i < in.column_count; ++i) {
    const fm_filter_column_t& c = in.columns[i];
    ColumnCopy col;
    col.record = c;
    for (std::uint32_t v = 0; v < c.value_count; ++v) {
      col.values.push_back(Str(c.values[v]));
    }
    col.date_groups.assign(c.date_groups, c.date_groups + c.date_group_count);
    for (std::uint32_t k = 0; k < c.condition_count; ++k) {
      col.conditions.push_back(c.conditions[k]);
      col.condition_values.push_back(Str(c.conditions[k].value));
    }
    col.val_iso = Str(c.val_iso);
    col.max_val_iso = Str(c.max_val_iso);
    out.columns.push_back(col);
  }
  for (std::uint32_t i = 0; i < in.condition_count; ++i) {
    out.conditions.push_back(in.conditions[i]);
    out.custom_lists.push_back(Str(in.conditions[i].custom_list));
  }
  return out;
}

FilterCopy GetSheetFilter(const fm_workbook_t* wb) {
  fm_auto_filter_t out = FM_STRUCT_INIT(fm_auto_filter_t);
  int32_t present = 0;
  EXPECT_EQ(fm_sheet_get_auto_filter(wb, 0, &present, &out), 0) << fm_get_last_error_message();
  EXPECT_EQ(present, 1);
  return Copy(out);
}

/// One column of every criterion kind plus a two-key sort state.
class EveryKind {
 public:
  EveryKind() {
    columns_[0] = ValuesColumn(0, values_, 2);
    columns_[0].filter_blank = 1;
    groups_[0] = fm_date_group_item_t{2024, 3, 0, 0, 0, 0, 1};
    columns_[0].date_groups = groups_;
    columns_[0].date_group_count = 1;

    columns_[1].column_offset = 1;
    columns_[1].show_button = 1;
    columns_[1].kind = 2;
    columns_[1].custom_and = 1;
    custom_[0] = fm_filter_condition_t{FM_COMPARISON_OPERATOR_GREATER_THAN_OR_EQUAL, "10"};
    custom_[1] = fm_filter_condition_t{FM_COMPARISON_OPERATOR_NOT_EQUAL, "a*"};
    columns_[1].conditions = custom_;
    columns_[1].condition_count = 2;

    columns_[2].column_offset = 2;
    columns_[2].show_button = 1;
    columns_[2].kind = 3;
    columns_[2].top = 0;
    columns_[2].percent = 1;
    columns_[2].top_val = 25.0;
    columns_[2].has_filter_val = 1;
    columns_[2].filter_val = 3.5;

    columns_[3].column_offset = 3;
    columns_[3].show_button = 1;
    columns_[3].kind = 4;
    columns_[3].dynamic_type = 1;
    columns_[3].has_dyn_val = 1;
    columns_[3].dyn_val = 12.5;

    columns_[4].column_offset = 4;
    columns_[4].show_button = 1;
    columns_[4].kind = 5;
    columns_[4].has_dxf_index = 0;
    columns_[4].cell_color = 0;

    columns_[5].column_offset = 5;
    columns_[5].hidden_button = 1;
    columns_[5].show_button = 1;
    columns_[5].kind = 6;
    columns_[5].icon_set = 13;
    columns_[5].icon_index = 2;
    columns_[5].has_icon_index = 1;

    conditions_[0].ref = fm_cell_rect_t{1, 0, 19, 0};
    conditions_[0].descending = 1;
    conditions_[1].ref = fm_cell_rect_t{1, 1, 19, 1};
    conditions_[1].sort_by = 3;
    conditions_[1].icon_set = 4;
    conditions_[1].icon_index = 1;
    conditions_[1].has_icon_index = 1;
    conditions_[1].custom_list = "";

    filter_.range = fm_cell_rect_t{0, 0, 19, 6};
    filter_.columns = columns_;
    filter_.column_count = 6;
    filter_.has_sort = 1;
    filter_.sort_ref = fm_cell_rect_t{1, 0, 19, 6};
    filter_.case_sensitive = 1;
    filter_.conditions = conditions_;
    filter_.condition_count = 2;
  }

  const fm_auto_filter_t& record() const { return filter_; }

 private:
  const char* values_[2] = {"x", "10"};
  fm_date_group_item_t groups_[1]{};
  fm_filter_condition_t custom_[2]{};
  fm_filter_column_t columns_[6]{};
  fm_sort_condition_t conditions_[2]{};
  fm_auto_filter_t filter_ = FM_STRUCT_INIT(fm_auto_filter_t);
};

/// `saved`: read back after a save, which drops the blank beside the date groups as Excel's saves do.
void ExpectEveryKind(const FilterCopy& got, bool saved) {
  EXPECT_EQ(got.record.range.first_row, 0U);
  EXPECT_EQ(got.record.range.last_row, 19U);
  EXPECT_EQ(got.record.range.last_col, 6U);
  ASSERT_EQ(got.columns.size(), 6U);

  const ColumnCopy& values = got.columns[0];
  EXPECT_EQ(values.record.kind, 1);
  EXPECT_EQ(values.record.filter_blank, saved ? 0 : 1);
  EXPECT_EQ(values.values, (std::vector<std::string>{"x", "10"}));
  ASSERT_EQ(values.date_groups.size(), 1U);
  EXPECT_EQ(values.date_groups[0].year, 2024);
  EXPECT_EQ(values.date_groups[0].month, 3);
  EXPECT_EQ(values.date_groups[0].grouping, 1);

  const ColumnCopy& custom = got.columns[1];
  EXPECT_EQ(custom.record.kind, 2);
  EXPECT_EQ(custom.record.column_offset, 1U);
  EXPECT_EQ(custom.record.custom_and, 1);
  ASSERT_EQ(custom.record.condition_count, 2U);
  ASSERT_EQ(custom.conditions.size(), 2U);
  EXPECT_EQ(custom.conditions[0].op, FM_COMPARISON_OPERATOR_GREATER_THAN_OR_EQUAL);
  EXPECT_EQ(custom.condition_values[0], "10");
  EXPECT_EQ(custom.conditions[1].op, FM_COMPARISON_OPERATOR_NOT_EQUAL);
  EXPECT_EQ(custom.condition_values[1], "a*");

  const ColumnCopy& top = got.columns[2];
  EXPECT_EQ(top.record.kind, 3);
  EXPECT_EQ(top.record.top, 0);
  EXPECT_EQ(top.record.percent, 1);
  EXPECT_EQ(top.record.top_val, 25.0);
  EXPECT_EQ(top.record.has_filter_val, 1);
  EXPECT_EQ(top.record.filter_val, 3.5);

  const ColumnCopy& dynamic = got.columns[3];
  EXPECT_EQ(dynamic.record.kind, 4);
  EXPECT_EQ(dynamic.record.dynamic_type, 1);
  EXPECT_EQ(dynamic.record.has_dyn_val, 1);
  EXPECT_EQ(dynamic.record.dyn_val, 12.5);
  EXPECT_EQ(dynamic.record.has_dyn_max_val, 0);

  const ColumnCopy& color = got.columns[4];
  EXPECT_EQ(color.record.kind, 5);
  EXPECT_EQ(color.record.has_dxf_index, 0);
  EXPECT_EQ(color.record.cell_color, 0);

  const ColumnCopy& icon = got.columns[5];
  EXPECT_EQ(icon.record.kind, 6);
  EXPECT_EQ(icon.record.hidden_button, 1);
  EXPECT_EQ(icon.record.icon_set, 13);
  EXPECT_EQ(icon.record.has_icon_index, 1);
  EXPECT_EQ(icon.record.icon_index, 2);

  EXPECT_EQ(got.record.has_sort, 1);
  EXPECT_EQ(got.record.sort_ref.first_row, 1U);
  EXPECT_EQ(got.record.case_sensitive, 1);
  ASSERT_EQ(got.conditions.size(), 2U);
  EXPECT_EQ(got.conditions[0].descending, 1);
  EXPECT_EQ(got.conditions[0].ref.last_row, 19U);
  EXPECT_EQ(got.conditions[1].sort_by, 3);
  EXPECT_EQ(got.conditions[1].icon_set, 4);
  EXPECT_EQ(got.conditions[1].has_icon_index, 1);
  EXPECT_EQ(got.conditions[1].icon_index, 1);
}

TEST(FormulonCApiAutoFilter, AbsentFilterReadsAsNotPresent) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  fm_auto_filter_t out = FM_STRUCT_INIT(fm_auto_filter_t);
  out.column_count = 7U;
  int32_t present = 1;
  ASSERT_EQ(fm_sheet_get_auto_filter(wb.handle, 0, &present, &out), 0);
  EXPECT_EQ(present, 0);
  EXPECT_EQ(out.column_count, 0U);
  EXPECT_EQ(out.columns, nullptr);

  std::size_t len = 0;
  std::uint32_t first_row = 0;
  EXPECT_EQ(fm_sheet_apply_auto_filter(wb.handle, 0), kNotFound);
  EXPECT_EQ(fm_sheet_clear_auto_filter_criteria(wb.handle, 0), kNotFound);
  EXPECT_EQ(fm_sheet_evaluate_auto_filter(wb.handle, 0, nullptr, 0, &len, &first_row), kNotFound);
  EXPECT_EQ(fm_sheet_set_auto_filter(wb.handle, 0, nullptr), 0);
  EXPECT_EQ(fm_sheet_get_auto_filter(wb.handle, 5, &present, &out), FM_STATUS_SHEET_INDEX_OUT_OF_RANGE);
  EXPECT_EQ(fm_sheet_get_auto_filter(wb.handle, 0, &present, nullptr), kBindingNullPointer);
}

TEST(FormulonCApiAutoFilter, AnEmptyValueBesideDateGroupsIsRefused) {
  // Excel refuses to open a date-group column that also lists an empty text value.
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  fm_date_group_item_t group{2024, 0, 0, 0, 0, 0, 0};
  for (const char* value : {"", "x"}) {
    SCOPED_TRACE(value);
    const char* values[] = {value};
    fm_filter_column_t column = ValuesColumn(0, values, 1);
    column.date_groups = &group;
    column.date_group_count = 1;
    fm_auto_filter_t filter = FM_STRUCT_INIT(fm_auto_filter_t);
    filter.range = fm_cell_rect_t{0, 0, 9, 0};
    filter.columns = &column;
    filter.column_count = 1;
    const fm_status_t status = fm_sheet_set_auto_filter(wb.handle, 0, &filter);
    fm_auto_filter_t out = FM_STRUCT_INIT(fm_auto_filter_t);
    int32_t present = 0;
    ASSERT_EQ(fm_sheet_get_auto_filter(wb.handle, 0, &present, &out), 0);
    if (*value == '\0') {
      EXPECT_EQ(status, kInvalidArgument);
      EXPECT_EQ(present, 0);
    } else {
      EXPECT_EQ(status, 0) << fm_get_last_error_message();
      EXPECT_EQ(present, 1);
    }
  }
}

TEST(FormulonCApiAutoFilter, EveryCriterionKindRoundTrips) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  const EveryKind every;
  ASSERT_EQ(fm_sheet_set_auto_filter(wb.handle, 0, &every.record()), 0) << fm_get_last_error_message();
  ExpectEveryKind(GetSheetFilter(wb.handle), false);
  EXPECT_TRUE(HasDefinedName(wb.handle, "_xlnm._FilterDatabase"));

  fm_auto_filter_t raw = FM_STRUCT_INIT(fm_auto_filter_t);
  int32_t raw_present = 0;
  ASSERT_EQ(fm_sheet_get_auto_filter(wb.handle, 0, &raw_present, &raw), 0);
  ASSERT_EQ(raw_present, 1);
  ASSERT_EQ(raw.condition_count, 2U);
  EXPECT_EQ(raw.conditions[0].custom_list, nullptr);
  EXPECT_EQ(raw.conditions[1].custom_list, nullptr);
  ASSERT_GT(raw.column_count, 0U);
  EXPECT_EQ(raw.columns[0].val_iso, nullptr);
  EXPECT_EQ(raw.columns[0].max_val_iso, nullptr);

  WorkbookGuard reloaded;
  SaveAndReload(wb.handle, &reloaded);
  ExpectEveryKind(GetSheetFilter(reloaded.handle), true);

  ASSERT_EQ(fm_sheet_set_auto_filter(reloaded.handle, 0, nullptr), 0);
  fm_auto_filter_t out = FM_STRUCT_INIT(fm_auto_filter_t);
  int32_t present = 1;
  ASSERT_EQ(fm_sheet_get_auto_filter(reloaded.handle, 0, &present, &out), 0);
  EXPECT_EQ(present, 0);
  EXPECT_FALSE(HasDefinedName(reloaded.handle, "_xlnm._FilterDatabase"));
}

TEST(FormulonCApiAutoFilter, ApplyHidesRowsAndClearShowsThem) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  FillNumbers(wb.handle);
  const char* values[] = {"2", "4"};
  const fm_filter_column_t column = ValuesColumn(0, values, 2);
  fm_auto_filter_t filter = FM_STRUCT_INIT(fm_auto_filter_t);
  filter.range = fm_cell_rect_t{0, 0, 5, 0};
  filter.columns = &column;
  filter.column_count = 1;
  ASSERT_EQ(fm_sheet_set_auto_filter(wb.handle, 0, &filter), 0) << fm_get_last_error_message();
  EXPECT_TRUE(HiddenRows(wb.handle).empty());

  std::size_t len = 0;
  std::uint32_t first_row = 0;
  ASSERT_EQ(fm_sheet_evaluate_auto_filter(wb.handle, 0, nullptr, 0, &len, &first_row), 0);
  EXPECT_EQ(len, 5U);
  EXPECT_EQ(first_row, 1U);
  std::vector<std::uint8_t> match(len, 9U);
  ASSERT_EQ(fm_sheet_evaluate_auto_filter(wb.handle, 0, match.data(), match.size(), &len, &first_row), 0);
  EXPECT_EQ(match, (std::vector<std::uint8_t>{0, 1, 0, 1, 0}));
  EXPECT_EQ(fm_sheet_evaluate_auto_filter(wb.handle, 0, nullptr, 1, &len, &first_row), kBindingNullPointer);

  ASSERT_EQ(fm_sheet_apply_auto_filter(wb.handle, 0), 0) << fm_get_last_error_message();
  EXPECT_EQ(HiddenRows(wb.handle), (std::set<std::uint32_t>{1, 3, 5}));

  WorkbookGuard reloaded;
  SaveAndReload(wb.handle, &reloaded);
  EXPECT_EQ(HiddenRows(reloaded.handle), (std::set<std::uint32_t>{1, 3, 5}));
  const FilterCopy kept = GetSheetFilter(reloaded.handle);
  ASSERT_EQ(kept.columns.size(), 1U);
  EXPECT_EQ(kept.columns[0].values, (std::vector<std::string>{"2", "4"}));

  ASSERT_EQ(fm_sheet_clear_auto_filter_criteria(reloaded.handle, 0), 0) << fm_get_last_error_message();
  EXPECT_TRUE(HiddenRows(reloaded.handle).empty());
  const FilterCopy cleared = GetSheetFilter(reloaded.handle);
  EXPECT_EQ(cleared.columns.size(), 0U);
  EXPECT_EQ(cleared.record.range.last_row, 5U);
}

// A custom condition takes the shared comparison table; each relational
// member keeps the rows it names.
TEST(FormulonCApiAutoFilter, CustomConditionComparesAsEachSharedOperatorNames) {
  const struct {
    int32_t op;
    std::vector<std::uint8_t> match;
  } kCases[] = {
      {FM_COMPARISON_OPERATOR_EQUAL, {0, 0, 1, 0, 0}},
      {FM_COMPARISON_OPERATOR_NOT_EQUAL, {1, 1, 0, 1, 1}},
      {FM_COMPARISON_OPERATOR_LESS_THAN, {1, 1, 0, 0, 0}},
      {FM_COMPARISON_OPERATOR_LESS_THAN_OR_EQUAL, {1, 1, 1, 0, 0}},
      {FM_COMPARISON_OPERATOR_GREATER_THAN, {0, 0, 0, 1, 1}},
      {FM_COMPARISON_OPERATOR_GREATER_THAN_OR_EQUAL, {0, 0, 1, 1, 1}},
  };
  for (const auto& c : kCases) {
    WorkbookGuard wb;
    ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
    FillNumbers(wb.handle);
    fm_filter_column_t column{};
    column.kind = 2;
    column.show_button = 1;
    const fm_filter_condition_t condition{c.op, "3"};
    column.conditions = &condition;
    column.condition_count = 1;
    fm_auto_filter_t filter = FM_STRUCT_INIT(fm_auto_filter_t);
    filter.range = fm_cell_rect_t{0, 0, 5, 0};
    filter.columns = &column;
    filter.column_count = 1;
    ASSERT_EQ(fm_sheet_set_auto_filter(wb.handle, 0, &filter), 0) << fm_get_last_error_message();
    std::vector<std::uint8_t> match(5U, 9U);
    std::size_t len = 0;
    std::uint32_t first_row = 0;
    ASSERT_EQ(fm_sheet_evaluate_auto_filter(wb.handle, 0, match.data(), match.size(), &len, &first_row), 0);
    EXPECT_EQ(match, c.match) << c.op;
  }
}

TEST(FormulonCApiAutoFilter, ClearKeepsColumnsThatHideTheirButton) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  FillNumbers(wb.handle);
  const char* values[] = {"3"};
  fm_filter_column_t column = ValuesColumn(0, values, 1);
  column.hidden_button = 1;
  fm_auto_filter_t filter = FM_STRUCT_INIT(fm_auto_filter_t);
  filter.range = fm_cell_rect_t{0, 0, 5, 0};
  filter.columns = &column;
  filter.column_count = 1;
  ASSERT_EQ(fm_sheet_set_auto_filter(wb.handle, 0, &filter), 0);
  ASSERT_EQ(fm_sheet_apply_auto_filter(wb.handle, 0), 0);
  EXPECT_EQ(HiddenRows(wb.handle).size(), 4U);
  ASSERT_EQ(fm_sheet_clear_auto_filter_criteria(wb.handle, 0), 0);
  EXPECT_TRUE(HiddenRows(wb.handle).empty());
  const FilterCopy cleared = GetSheetFilter(wb.handle);
  ASSERT_EQ(cleared.columns.size(), 1U);
  EXPECT_EQ(cleared.columns[0].record.kind, 0);
  EXPECT_EQ(cleared.columns[0].record.hidden_button, 1);
}

TEST(FormulonCApiAutoFilter, RejectsMalformedRecords) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  const char* values[] = {"1"};
  fm_filter_column_t column = ValuesColumn(3, values, 1);
  fm_auto_filter_t filter = FM_STRUCT_INIT(fm_auto_filter_t);
  filter.range = fm_cell_rect_t{0, 0, 5, 1};
  filter.columns = &column;
  filter.column_count = 1;
  EXPECT_EQ(fm_sheet_set_auto_filter(wb.handle, 0, &filter), kInvalidArgument);

  column.column_offset = 0;
  column.kind = 7;
  EXPECT_EQ(fm_sheet_set_auto_filter(wb.handle, 0, &filter), kInvalidArgument);

  column.kind = 1;
  column.values = nullptr;
  EXPECT_EQ(fm_sheet_set_auto_filter(wb.handle, 0, &filter), kBindingNullPointer);

  column.kind = 2;
  fm_filter_condition_t conditions[3] = {
      {FM_COMPARISON_OPERATOR_EQUAL, "1"}, {FM_COMPARISON_OPERATOR_EQUAL, "2"}, {FM_COMPARISON_OPERATOR_EQUAL, "3"}};
  column.conditions = conditions;
  // A custom column holds one or two conditions.
  column.condition_count = 0;
  EXPECT_EQ(fm_sheet_set_auto_filter(wb.handle, 0, &filter), kInvalidArgument);
  column.condition_count = 3;
  EXPECT_EQ(fm_sheet_set_auto_filter(wb.handle, 0, &filter), kInvalidArgument);
  column.condition_count = 1;
  conditions[0].op = FM_COMPARISON_OPERATOR_GREATER_THAN_OR_EQUAL + 1;
  EXPECT_EQ(fm_sheet_set_auto_filter(wb.handle, 0, &filter), kInvalidArgument);
  // A custom condition always states a relational operator; the range members are rejected.
  conditions[0].op = FM_COMPARISON_OPERATOR_BETWEEN;
  EXPECT_EQ(fm_sheet_set_auto_filter(wb.handle, 0, &filter), kInvalidArgument);
  conditions[0].op = FM_COMPARISON_OPERATOR_NOT_BETWEEN;
  EXPECT_EQ(fm_sheet_set_auto_filter(wb.handle, 0, &filter), kInvalidArgument);
  conditions[0].op = FM_COMPARISON_OPERATOR_EQUAL;
  column.condition_count = 2;
  conditions[1].op = FM_COMPARISON_OPERATOR_BETWEEN;
  EXPECT_EQ(fm_sheet_set_auto_filter(wb.handle, 0, &filter), kInvalidArgument);
  column.condition_count = 1;
  conditions[1].op = FM_COMPARISON_OPERATOR_EQUAL;

  filter.has_sort = 1;
  filter.sort_method = 3;
  EXPECT_EQ(fm_sheet_set_auto_filter(wb.handle, 0, &filter), kInvalidArgument);
  filter.sort_method = 0;
  // A sort range and each sort key range are in-grid rectangles.
  filter.sort_ref = fm_cell_rect_t{5, 0, 1, 1};
  EXPECT_EQ(fm_sheet_set_auto_filter(wb.handle, 0, &filter), kInvalidArgument);
  filter.sort_ref = fm_cell_rect_t{1, 0, 1048576, 1};
  EXPECT_EQ(fm_sheet_set_auto_filter(wb.handle, 0, &filter), kInvalidArgument);
  filter.sort_ref = fm_cell_rect_t{1, 0, 5, 1};
  fm_sort_condition_t key{};
  key.ref = fm_cell_rect_t{1, 1, 5, 0};
  key.custom_list = "";
  filter.conditions = &key;
  filter.condition_count = 1;
  EXPECT_EQ(fm_sheet_set_auto_filter(wb.handle, 0, &filter), kInvalidArgument);
  key.ref = fm_cell_rect_t{1, 16384, 5, 16384};
  EXPECT_EQ(fm_sheet_set_auto_filter(wb.handle, 0, &filter), kInvalidArgument);
  filter.conditions = nullptr;
  filter.condition_count = 0;

  // A NULL column array with a non-zero count is a NULL pointer.
  filter.columns = nullptr;
  filter.column_count = 1;
  filter.has_sort = 0;
  EXPECT_EQ(fm_sheet_set_auto_filter(wb.handle, 0, &filter), kBindingNullPointer);
  fm_auto_filter_t out = FM_STRUCT_INIT(fm_auto_filter_t);
  int32_t present = 1;
  ASSERT_EQ(fm_sheet_get_auto_filter(wb.handle, 0, &present, &out), 0);
  EXPECT_EQ(present, 0);
}

// A top 10 amount is stored truncated, as Excel stores it, and refused where Excel's entry refuses it: below 1, and
// past 500 items. A percent has no upper bound.
TEST(FormulonCApiAutoFilter, TopAmountIsTruncatedAndRefusedOutsideExcelsEntryBounds) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  fm_filter_column_t column{};
  fm_auto_filter_t filter = FM_STRUCT_INIT(fm_auto_filter_t);
  filter.range = fm_cell_rect_t{0, 0, 5, 1};
  filter.columns = &column;
  filter.column_count = 1;
  const auto set = [&](int32_t percent, double amount) {
    column = fm_filter_column_t{};
    column.show_button = 1;
    column.kind = 3;
    column.percent = percent;
    column.top_val = amount;
    return fm_sheet_set_auto_filter(wb.handle, 0, &filter);
  };
  const auto stored = [&]() {
    int32_t present = 0;
    fm_auto_filter_t got = FM_STRUCT_INIT(fm_auto_filter_t);
    EXPECT_EQ(fm_sheet_get_auto_filter(wb.handle, 0, &present, &got), 0);
    return got.column_count == 1 ? got.columns[0].top_val : -1.0;
  };
  const std::pair<int32_t, double> refused[] = {{0, 0.0}, {0, -1.0}, {0, 0.5}, {0, 501.0}, {1, 0.0}, {1, 0.5}};
  for (const auto& [percent, amount] : refused) {
    EXPECT_EQ(set(percent, amount), kInvalidArgument) << percent << " " << amount;
  }
  const struct {
    int32_t percent;
    double amount;
    double want;
  } kept[] = {{0, 2.5, 2.0},   {0, 500.0, 500.0}, {0, 500.9, 500.0},
              {1, 12.5, 12.0}, {1, 101.0, 101.0}, {1, 250.0, 250.0}};
  for (const auto& k : kept) {
    ASSERT_EQ(set(k.percent, k.amount), 0) << fm_get_last_error_message();
    EXPECT_EQ(stored(), k.want) << k.percent << " " << k.amount;
  }
}

// Applying a top 10 column stores the value it compared against as its filter_val; a column over no numbers keeps the
// one it had.
TEST(FormulonCApiAutoFilter, ApplyStoresTheTop10ComparedValue) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  ASSERT_EQ(fm_sheet_set_text(wb.handle, 0, 0, 0, "N"), 0);
  ASSERT_EQ(fm_sheet_set_text(wb.handle, 0, 0, 1, "T"), 0);
  const double numbers[] = {3.0, 9.0, 1.0, 7.0};
  for (uint32_t i = 0; i < 4U; ++i) {
    ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, i + 1U, 0, numbers[i]), 0);
    ASSERT_EQ(fm_sheet_set_text(wb.handle, 0, i + 1U, 1, "t"), 0);
  }
  fm_filter_column_t columns[2] = {};
  for (uint32_t i = 0; i < 2U; ++i) {
    columns[i].column_offset = i;
    columns[i].show_button = 1;
    columns[i].kind = 3;
    columns[i].top = 1;
    columns[i].top_val = 2.0;
  }
  columns[1].has_filter_val = 1;
  columns[1].filter_val = 42.0;
  fm_auto_filter_t filter = FM_STRUCT_INIT(fm_auto_filter_t);
  filter.range = fm_cell_rect_t{0, 0, 4, 1};
  filter.columns = columns;
  filter.column_count = 2;
  ASSERT_EQ(fm_sheet_set_auto_filter(wb.handle, 0, &filter), 0) << fm_get_last_error_message();
  const auto stored = [&wb](uint32_t column, int32_t* has) {
    int32_t present = 0;
    fm_auto_filter_t got = FM_STRUCT_INIT(fm_auto_filter_t);
    EXPECT_EQ(fm_sheet_get_auto_filter(wb.handle, 0, &present, &got), 0);
    EXPECT_EQ(got.column_count, 2U);
    *has = got.columns[column].has_filter_val;
    return got.columns[column].filter_val;
  };
  int32_t has = -1;
  stored(0, &has);
  EXPECT_EQ(has, 0);
  ASSERT_EQ(fm_sheet_apply_auto_filter(wb.handle, 0), 0) << fm_get_last_error_message();
  EXPECT_EQ(stored(0, &has), 7.0);
  EXPECT_EQ(has, 1);
  EXPECT_EQ(stored(1, &has), 42.0);
  EXPECT_EQ(has, 1);
  // Reapplied after an edit, the column takes the new second largest number.
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 1, 0, 8.0), 0);
  ASSERT_EQ(fm_sheet_apply_auto_filter(wb.handle, 0), 0) << fm_get_last_error_message();
  EXPECT_EQ(stored(0, &has), 8.0);
}

// A loaded filter the entry rule refuses (an empty value beside date groups) still applies, and its top 10 column
// keeps the filter_val it was read with.
TEST(FormulonCApiAutoFilter, ApplyKeepsALoadedEntryRefusedFilterAsRead) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  ASSERT_EQ(fm_sheet_set_text(wb.handle, 0, 0, 0, "N"), 0);
  ASSERT_EQ(fm_sheet_set_text(wb.handle, 0, 0, 1, "T"), 0);
  const double numbers[] = {3.0, 9.0, 1.0, 7.0};
  for (uint32_t i = 0; i < 4U; ++i) {
    ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, i + 1U, 0, numbers[i]), 0);
    ASSERT_EQ(fm_sheet_set_text(wb.handle, 0, i + 1U, 1, "t"), 0);
  }
  formulon::AutoFilter model;
  model.range = formulon::MergeRange{0, 0, 4, 1};
  formulon::FilterColumn top;
  top.col_id = 0;
  top.kind = formulon::FilterKind::kTop10;
  top.top10.val = 2.0;
  formulon::FilterColumn values;
  values.col_id = 1;
  values.kind = formulon::FilterKind::kValues;
  values.values.values = {"t", ""};
  values.values.date_groups.push_back(formulon::DateGroupItem{2024, 0, 0, 0, 0, 0, formulon::DateTimeGrouping::kYear});
  model.columns = {top, values};
  ASSERT_FALSE(formulon::validate_auto_filter_entry(model));
  wb.handle->workbook().sheet(0).set_auto_filter(model);
  ASSERT_EQ(fm_sheet_apply_auto_filter(wb.handle, 0), 0) << fm_get_last_error_message();
  EXPECT_EQ(HiddenRows(wb.handle), (std::set<std::uint32_t>{1U, 3U}));
  const formulon::AutoFilter* kept = wb.handle->workbook().sheet(0).auto_filter();
  ASSERT_NE(kept, nullptr);
  EXPECT_FALSE(kept->columns[0].top10.filter_val.has_value());
  EXPECT_EQ(kept->columns[1].values.values, (std::vector<std::string>{"t", ""}));
}

// A top 10 amount read from a file is set back as stored, untruncated, even outside the entry bounds; another amount on
// that column, or the same one under the other percent flag, meets the bounds.
TEST(FormulonCApiAutoFilter, ReadTopAmountSetBackIsKeptAsStored) {
  const struct {
    int32_t percent;
    double amount;
    double other;
  } cases[] = {{0, 0.3, 0.4}, {0, 0.0, 0.5}, {0, -2.0, -3.0}, {0, 1000.0, 1001.0}, {1, 0.5, 0.25}, {0, 2.5, 0.5}};
  for (const auto& c : cases) {
    WorkbookGuard wb;
    ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
    const std::string top =
        std::string(c.percent != 0 ? "percent=\"1\" " : "") + "val=\"" + formulon::fixed_string(c.amount, 1) + "\"";
    wb.handle->workbook().sheet(0).set_auto_filter(formulon::io::auto_filter_from_xml(
        "<autoFilter ref=\"A1:A6\"><filterColumn colId=\"0\"><top10 " + top + "/></filterColumn></autoFilter>"));
    const auto read = [&wb](fm_filter_column_t* column) {
      int32_t present = 0;
      fm_auto_filter_t got = FM_STRUCT_INIT(fm_auto_filter_t);
      EXPECT_EQ(fm_sheet_get_auto_filter(wb.handle, 0, &present, &got), 0);
      EXPECT_EQ(got.column_count, 1U);
      *column = got.columns[0];
      got.columns = column;
      return got;
    };
    fm_filter_column_t column{};
    fm_auto_filter_t filter = read(&column);
    EXPECT_EQ(column.top_val, c.amount) << top;
    ASSERT_EQ(fm_sheet_set_auto_filter(wb.handle, 0, &filter), 0) << top << " " << fm_get_last_error_message();
    fm_filter_column_t again{};
    read(&again);
    EXPECT_EQ(again.top_val, c.amount) << top;
    column.top_val = c.other;
    EXPECT_EQ(fm_sheet_set_auto_filter(wb.handle, 0, &filter), kInvalidArgument) << top;
    column.top_val = c.amount;
    column.percent = c.percent != 0 ? 0 : 1;
    if (c.amount < 1.0) {
      EXPECT_EQ(fm_sheet_set_auto_filter(wb.handle, 0, &filter), kInvalidArgument) << top << " percent flipped";
    }
    column.percent = c.percent;
    column.top = column.top != 0 ? 0 : 1;
    if (c.amount < 1.0) {
      EXPECT_EQ(fm_sheet_set_auto_filter(wb.handle, 0, &filter), kInvalidArgument) << top << " side flipped";
    }
  }
}

// A top-10 rank or threshold and a dynamic bound have no file spelling when not finite, so the setter refuses one and
// leaves the sheet as it was.
TEST(FormulonCApiAutoFilter, NonFiniteNumbersAreRefused) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  fm_filter_column_t column{};
  column.show_button = 1;
  fm_auto_filter_t filter = FM_STRUCT_INIT(fm_auto_filter_t);
  filter.range = fm_cell_rect_t{0, 0, 5, 1};
  filter.columns = &column;
  filter.column_count = 1;
  const double kBad[] = {std::numeric_limits<double>::quiet_NaN(), std::numeric_limits<double>::infinity(),
                         -std::numeric_limits<double>::infinity()};
  for (const double bad : kBad) {
    column = fm_filter_column_t{};
    column.show_button = 1;
    column.kind = 3;
    column.top_val = bad;
    EXPECT_EQ(fm_sheet_set_auto_filter(wb.handle, 0, &filter), kInvalidArgument) << "top_val";
    column.top_val = 10.0;
    column.has_filter_val = 1;
    column.filter_val = bad;
    EXPECT_EQ(fm_sheet_set_auto_filter(wb.handle, 0, &filter), kInvalidArgument) << "filter_val";
    column = fm_filter_column_t{};
    column.show_button = 1;
    column.kind = 4;
    column.dynamic_type = 1;
    column.has_dyn_val = 1;
    column.dyn_val = bad;
    EXPECT_EQ(fm_sheet_set_auto_filter(wb.handle, 0, &filter), kInvalidArgument) << "dyn_val";
    column.dyn_val = 1.0;
    column.has_dyn_max_val = 1;
    column.dyn_max_val = bad;
    EXPECT_EQ(fm_sheet_set_auto_filter(wb.handle, 0, &filter), kInvalidArgument) << "dyn_max_val";
  }
  fm_auto_filter_t out = FM_STRUCT_INIT(fm_auto_filter_t);
  int32_t present = 1;
  ASSERT_EQ(fm_sheet_get_auto_filter(wb.handle, 0, &present, &out), 0);
  EXPECT_EQ(present, 0);
}

// A string the typed setter stores is checked as UTF-8 before anything changes, as the XML setter checks its
// fragment; the context names the field.
TEST(FormulonCApiAutoFilter, MalformedUtf8InAStoredStringIsRefused) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  const char* const kBad = "\xC0\xAF";
  fm_filter_column_t column{};
  fm_filter_condition_t condition{};
  fm_sort_condition_t sort{};
  fm_auto_filter_t filter = FM_STRUCT_INIT(fm_auto_filter_t);
  const auto reset = [&] {
    column = fm_filter_column_t{};
    column.show_button = 1;
    condition = fm_filter_condition_t{};
    sort = fm_sort_condition_t{};
    sort.ref = fm_cell_rect_t{1, 0, 5, 0};
    filter = FM_STRUCT_INIT(fm_auto_filter_t);
    filter.range = fm_cell_rect_t{0, 0, 5, 1};
    filter.columns = &column;
    filter.column_count = 1;
  };
  const auto refused = [&](const char* field) {
    EXPECT_EQ(fm_sheet_set_auto_filter(wb.handle, 0, &filter), FM_STATUS_BINDING_UTF8ENCODING_ERROR) << field;
    EXPECT_EQ(std::string(fm_get_last_error_context()), std::string("field=") + field);
    EXPECT_EQ(wb.handle->workbook().sheet(0).auto_filter(), nullptr) << field;
  };

  reset();
  const char* values[] = {"ok", kBad};
  column.kind = 1;
  column.values = values;
  column.value_count = 2;
  refused("filter.columns[0].values[1]");

  reset();
  condition.op = FM_COMPARISON_OPERATOR_EQUAL;
  condition.value = kBad;
  column.kind = 2;
  column.conditions = &condition;
  column.condition_count = 1;
  refused("filter.columns[0].conditions[0].value");

  reset();
  column.kind = 4;
  column.dynamic_type = 1;
  column.val_iso = kBad;
  refused("filter.columns[0].val_iso");

  reset();
  column.kind = 4;
  column.dynamic_type = 1;
  column.max_val_iso = kBad;
  refused("filter.columns[0].max_val_iso");

  reset();
  sort.custom_list = kBad;
  filter.column_count = 0;
  filter.columns = nullptr;
  filter.has_sort = 1;
  filter.sort_ref = fm_cell_rect_t{1, 0, 5, 0};
  filter.conditions = &sort;
  filter.condition_count = 1;
  refused("filter.conditions[0].custom_list");
}

// The core iconFilter and sortCondition name only the ECMA-376 sets: the same
// record that takes Five_Quarters refuses an x14-only set and leaves the filter as it was.
TEST(FormulonCApiAutoFilter, IconCriteriaRefuseAnX14OnlySet) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  fm_filter_column_t column{};
  column.show_button = 1;
  column.kind = 6;
  column.icon_set = FM_ICON_SET_NAME_FIVE_QUARTERS;
  column.has_icon_index = 1;
  column.icon_index = 1;
  fm_sort_condition_t by_icon{};
  by_icon.ref = fm_cell_rect_t{1, 1, 5, 1};
  by_icon.sort_by = 3;
  by_icon.icon_set = FM_ICON_SET_NAME_FIVE_QUARTERS;
  by_icon.has_icon_index = 1;
  by_icon.custom_list = "";
  fm_auto_filter_t filter = FM_STRUCT_INIT(fm_auto_filter_t);
  filter.range = fm_cell_rect_t{0, 0, 5, 1};
  filter.columns = &column;
  filter.column_count = 1;
  filter.has_sort = 1;
  filter.sort_ref = fm_cell_rect_t{1, 0, 5, 1};
  filter.conditions = &by_icon;
  filter.condition_count = 1;
  ASSERT_EQ(fm_sheet_set_auto_filter(wb.handle, 0, &filter), 0) << fm_get_last_error_message();

  for (int32_t set :
       {static_cast<int32_t>(FM_ICON_SET_NAME_THREE_STARS), static_cast<int32_t>(FM_ICON_SET_NAME_FIVE_BOXES)}) {
    column.icon_set = set;
    EXPECT_EQ(fm_sheet_set_auto_filter(wb.handle, 0, &filter), kInvalidArgument) << "filter " << set;
    column.icon_set = FM_ICON_SET_NAME_FIVE_QUARTERS;
    by_icon.icon_set = set;
    EXPECT_EQ(fm_sheet_set_auto_filter(wb.handle, 0, &filter), kInvalidArgument) << "sort " << set;
    by_icon.icon_set = FM_ICON_SET_NAME_FIVE_QUARTERS;
  }
  const FilterCopy got = GetSheetFilter(wb.handle);
  ASSERT_EQ(got.columns.size(), 1U);
  EXPECT_EQ(got.columns[0].record.icon_set, FM_ICON_SET_NAME_FIVE_QUARTERS);
  ASSERT_EQ(got.conditions.size(), 1U);
  EXPECT_EQ(got.conditions[0].icon_set, FM_ICON_SET_NAME_FIVE_QUARTERS);
}

// A file can store an icon index past int32: the record reads it saturated, and setting the record back keeps the
// stored index.
TEST(FormulonCApiAutoFilter, IconIndexPastInt32ReadsSaturatedAndSurvivesTheRoundTrip) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  ASSERT_EQ(fm_sheet_set_auto_filter_xml(wb.handle, 0,
                                         "<autoFilter ref=\"A1:B5\"><filterColumn colId=\"0\">"
                                         "<iconFilter iconSet=\"3Arrows\" iconId=\"3000000000\"/></filterColumn>"
                                         "<sortState ref=\"A2:B5\"><sortCondition sortBy=\"icon\" ref=\"A2:A5\" "
                                         "iconSet=\"3Arrows\" iconId=\"3000000000\"/></sortState></autoFilter>"),
            0)
      << fm_get_last_error_message();
  fm_auto_filter_t out = FM_STRUCT_INIT(fm_auto_filter_t);
  int32_t present = 0;
  ASSERT_EQ(fm_sheet_get_auto_filter(wb.handle, 0, &present, &out), 0) << fm_get_last_error_message();
  ASSERT_EQ(out.column_count, 1U);
  ASSERT_EQ(out.condition_count, 1U);
  EXPECT_EQ(out.columns[0].has_icon_index, 1);
  EXPECT_EQ(out.columns[0].icon_index, std::numeric_limits<std::int32_t>::max());
  EXPECT_EQ(out.conditions[0].has_icon_index, 1);
  EXPECT_EQ(out.conditions[0].icon_index, std::numeric_limits<std::int32_t>::max());

  ASSERT_EQ(fm_sheet_set_auto_filter(wb.handle, 0, &out), 0) << fm_get_last_error_message();
  const char* view = nullptr;
  ASSERT_EQ(fm_sheet_get_auto_filter_xml(wb.handle, 0, &view), 0);
  const std::string xml = Str(view);
  const std::string stored = "iconId=\"3000000000\"";
  const std::size_t first = xml.find(stored);
  ASSERT_NE(first, std::string::npos) << xml;
  EXPECT_NE(xml.find(stored, first + 1U), std::string::npos) << xml;
}

namespace {

constexpr std::int32_t kI32Max = std::numeric_limits<std::int32_t>::max();
constexpr std::int32_t kI32Min = std::numeric_limits<std::int32_t>::min();

bool SameDateGroup(const fm_date_group_item_t& a, const fm_date_group_item_t& b) {
  return a.year == b.year && a.month == b.month && a.day == b.day && a.hour == b.hour && a.minute == b.minute &&
         a.second == b.second && a.grouping == b.grouping;
}

std::string Describe(const fm_date_group_item_t& g) {
  return std::to_string(g.year) + "-" + std::to_string(g.month) + "-" + std::to_string(g.day) + " " +
         std::to_string(g.hour) + ":" + std::to_string(g.minute) + ":" + std::to_string(g.second) + " grouping " +
         std::to_string(g.grouping);
}

fm_status_t SetDateGroup(fm_workbook_t* wb, const fm_date_group_item_t& item) {
  fm_filter_column_t column = ValuesColumn(0, nullptr, 0);
  column.date_groups = &item;
  column.date_group_count = 1;
  fm_auto_filter_t filter = FM_STRUCT_INIT(fm_auto_filter_t);
  filter.range = fm_cell_rect_t{0, 0, 5, 0};
  filter.columns = &column;
  filter.column_count = 1;
  return fm_sheet_set_auto_filter(wb, 0, &filter);
}

}  // namespace

TEST(FormulonCApiAutoFilter, DateGroupFieldOutsideItsRangeIsRefusedBeforeTheEdit) {
  // {year, month, day, hour, minute, second, grouping} and the field the refusal names.
  const std::vector<std::pair<fm_date_group_item_t, const char*>> refused = {
      {{2026, 1, 1, 0, 0, 0, 6}, "grouping"}, {{2026, 1, 1, 0, 0, 0, -1}, "grouping"},
      {{-1, 0, 0, 0, 0, 0, 0}, "year"},       {{kI32Min, 0, 0, 0, 0, 0, 0}, "year"},
      {{32768, 0, 0, 0, 0, 0, 0}, "year"},    {{65536, 0, 0, 0, 0, 0, 0}, "year"},
      {{kI32Max, 0, 0, 0, 0, 0, 0}, "year"},  {{2026, 0, 0, 0, 0, 0, 1}, "month"},
      {{2026, 13, 0, 0, 0, 0, 1}, "month"},   {{2026, 13, 1, 0, 0, 0, 2}, "month"},
      {{2026, 1, 0, 0, 0, 0, 2}, "day"},      {{2026, 1, 32, 0, 0, 0, 2}, "day"},
      {{2026, 1, 1, 24, 0, 0, 3}, "hour"},    {{2026, 1, 1, 0, 60, 0, 4}, "minute"},
      {{2026, 1, 1, 0, 0, 60, 5}, "second"},
  };
  for (const auto& [item, field] : refused) {
    WorkbookGuard wb;
    ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
    FillNumbers(wb.handle);
    EXPECT_EQ(SetDateGroup(wb.handle, item), kInvalidArgument) << Describe(item);
    EXPECT_NE(std::string(fm_get_last_error_message()).find(std::string("date_groups[0].") + field), std::string::npos)
        << Describe(item) << ": " << fm_get_last_error_message();
    std::int32_t present = 1;
    fm_auto_filter_t out = FM_STRUCT_INIT(fm_auto_filter_t);
    ASSERT_EQ(fm_sheet_get_auto_filter(wb.handle, 0, &present, &out), 0);
    EXPECT_EQ(present, 0) << Describe(item);
  }
}

namespace {

// Records the setter accepts, from each field's bounds to values no calendar holds.
const std::vector<fm_date_group_item_t>& AcceptedDateGroups() {
  static const std::vector<fm_date_group_item_t> accepted = {
      {0, 0, 0, 0, 0, 0, 0},
      {32767, 0, 0, 0, 0, 0, 0},
      {2026, 2, 30, 0, 0, 0, 2},
      {2023, 2, 29, 0, 0, 0, 2},
      {1900, 2, 29, 0, 0, 0, 2},
      {2026, 13, 0, 0, 0, 0, 0},
      {2026, 65535, 0, 0, 0, 0, 0},
      {2026, 5, 10, 0, 0, 0, 0},
      {2026, 1, 1, 0, 0, 0, 0},
      {2026, 3, 4, 99, 0, 0, 2},
      {2026, 12, 31, 23, 59, 59, 5},
      {2026, 7, 0xFFFFFFFFU, 0, 0, 0, 1},
      {2026, 7, 4, 65535, 65535, 65535, 2},
      {2026, 65535, 0xFFFFFFFFU, 65535, 65535, 65535, 0},
  };
  return accepted;
}

}  // namespace

TEST(FormulonCApiAutoFilter, DateGroupReadsBackAsSetAndSurvivesAnXlsxSave) {
  for (const fm_date_group_item_t& item : AcceptedDateGroups()) {
    WorkbookGuard wb;
    ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
    FillNumbers(wb.handle);
    ASSERT_EQ(SetDateGroup(wb.handle, item), 0) << Describe(item) << ": " << fm_get_last_error_message();
    FilterCopy read = GetSheetFilter(wb.handle);
    ASSERT_EQ(read.columns.size(), 1U);
    ASSERT_EQ(read.columns[0].date_groups.size(), 1U);
    EXPECT_TRUE(SameDateGroup(read.columns[0].date_groups[0], item)) << Describe(read.columns[0].date_groups[0]);
    // A read record is accepted back as it is.
    EXPECT_EQ(SetDateGroup(wb.handle, read.columns[0].date_groups[0]), 0) << Describe(item);

    WorkbookGuard reloaded;
    SaveAndReload(wb.handle, &reloaded, FM_WORKBOOK_FORMAT_XLSX);
    const FilterCopy again = GetSheetFilter(reloaded.handle);
    ASSERT_EQ(again.columns.size(), 1U) << Describe(item);
    ASSERT_EQ(again.columns[0].date_groups.size(), 1U);
    // xlsx keeps only the stated fields, as Excel's xlsx save does.
    fm_date_group_item_t expected = item;
    if (item.grouping < 1) {
      expected.month = 0;
    }
    if (item.grouping < 2) {
      expected.day = 0;
    }
    if (item.grouping < 3) {
      expected.hour = 0;
    }
    if (item.grouping < 4) {
      expected.minute = 0;
    }
    if (item.grouping < 5) {
      expected.second = 0;
    }
    const fm_date_group_item_t& got = again.columns[0].date_groups[0];
    EXPECT_TRUE(SameDateGroup(got, expected)) << Describe(item) << " read " << Describe(got);
    EXPECT_EQ(SetDateGroup(reloaded.handle, got), 0) << Describe(got);
  }
}

TEST(FormulonCApiAutoFilter, DateGroupSurvivesAnXlsbSaveWithEveryField) {
  for (const fm_date_group_item_t& item : AcceptedDateGroups()) {
    WorkbookGuard wb;
    ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
    FillNumbers(wb.handle);
    ASSERT_EQ(SetDateGroup(wb.handle, item), 0) << Describe(item) << ": " << fm_get_last_error_message();

    WorkbookGuard reloaded;
    SaveAndReload(wb.handle, &reloaded, FM_WORKBOOK_FORMAT_XLSB);
    const FilterCopy again = GetSheetFilter(reloaded.handle);
    ASSERT_EQ(again.columns.size(), 1U) << Describe(item);
    ASSERT_EQ(again.columns[0].date_groups.size(), 1U) << Describe(item);
    // xlsb stores every field, as Excel's xlsb save does; a month or day of 0 is written as 1.
    fm_date_group_item_t expected = item;
    if (expected.month == 0) {
      expected.month = 1;
    }
    if (expected.day == 0U) {
      expected.day = 1U;
    }
    const fm_date_group_item_t& got = again.columns[0].date_groups[0];
    EXPECT_TRUE(SameDateGroup(got, expected)) << Describe(item) << " read " << Describe(got);
    EXPECT_EQ(SetDateGroup(reloaded.handle, got), 0) << Describe(got);
  }
}

TEST(FormulonCApiAutoFilter, OpaqueFilterStaysOnTheXmlView) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  const char* xml =
      "<autoFilter ref=\"A1:B5\"><filterColumn colId=\"0\"><customFilters>"
      "<customFilter operator=\"bogus\" val=\"1\"/></customFilters></filterColumn></autoFilter>";
  ASSERT_EQ(fm_sheet_set_auto_filter_xml(wb.handle, 0, xml), 0) << fm_get_last_error_message();
  fm_auto_filter_t out = FM_STRUCT_INIT(fm_auto_filter_t);
  int32_t present = 0;
  EXPECT_EQ(fm_sheet_get_auto_filter(wb.handle, 0, &present, &out), kAutoFilterInvalid);
  EXPECT_EQ(fm_sheet_apply_auto_filter(wb.handle, 0), kAutoFilterInvalid);
  const char* view = nullptr;
  ASSERT_EQ(fm_sheet_get_auto_filter_xml(wb.handle, 0, &view), 0);
  EXPECT_STREQ(view, xml);
}

TEST(FormulonCApiAutoFilter, PrefixedFragmentReadsAsExcelsSpelling) {
  const auto view_after = [](const std::string& xml) {
    WorkbookGuard wb;
    EXPECT_EQ(fm_workbook_create_default(&wb.handle), 0);
    EXPECT_EQ(fm_sheet_set_auto_filter_xml(wb.handle, 0, xml.c_str()), 0) << xml << ": " << fm_get_last_error_message();
    const char* view = nullptr;
    EXPECT_EQ(fm_sheet_get_auto_filter_xml(wb.handle, 0, &view), 0);
    return view == nullptr ? std::string() : std::string(view);
  };
  const std::string excel = view_after(
      "<autoFilter ref=\"A1:B5\"><filterColumn colId=\"1\"><filters><filter val=\"x\"/></filters>"
      "</filterColumn></autoFilter>");
  EXPECT_NE(excel.find("filterColumn"), std::string::npos) << excel;
  // The respelled declaration stays on the root, after the modelled attributes.
  std::string expected = excel;
  const std::string ref = "<autoFilter ref=\"A1:B5\"";
  ASSERT_EQ(expected.rfind(ref, 0), 0U) << excel;
  expected.insert(ref.size(), " xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"");
  EXPECT_EQ(view_after("<s:autoFilter xmlns:s=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" "
                       "ref=\"A1:B5\"><s:filterColumn colId=\"1\"><s:filters><s:filter val=\"x\"/></s:filters>"
                       "</s:filterColumn></s:autoFilter>"),
            expected);
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  EXPECT_EQ(fm_sheet_set_auto_filter_xml(wb.handle, 0, "<autoFilter xmlns=\"urn:foreign\" ref=\"A1:B5\"/>"),
            kInvalidArgument);
}

TEST(FormulonCApiAutoFilter, TableFilterAppliesAndRoundTrips) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  FillNumbers(wb.handle);
  const char* names[] = {"N"};
  std::size_t table = 0;
  ASSERT_EQ(AddTable(wb.handle, 0, record_arg(fm_cell_rect_t{0, 0, 5, 0}), "Nums", names, 1, nullptr, 1, 0, &table), 0)
      << fm_get_last_error_message();

  fm_auto_filter_t out = FM_STRUCT_INIT(fm_auto_filter_t);
  int32_t present = 0;
  ASSERT_EQ(fm_sheet_get_table_auto_filter(wb.handle, 0, table, &present, &out), 0);
  EXPECT_EQ(present, 1);
  EXPECT_EQ(out.range.last_row, 5U);
  EXPECT_EQ(out.column_count, 0U);

  fm_filter_column_t column{};
  column.kind = 2;
  column.show_button = 1;
  const fm_filter_condition_t greater_than_three{FM_COMPARISON_OPERATOR_GREATER_THAN, "3"};
  column.conditions = &greater_than_three;
  column.condition_count = 1;
  fm_auto_filter_t filter = FM_STRUCT_INIT(fm_auto_filter_t);
  filter.range = fm_cell_rect_t{0, 0, 5, 0};
  filter.columns = &column;
  filter.column_count = 1;
  ASSERT_EQ(fm_sheet_set_table_auto_filter(wb.handle, 0, table, &filter), 0) << fm_get_last_error_message();
  EXPECT_FALSE(HasDefinedName(wb.handle, "_xlnm._FilterDatabase"));

  std::vector<std::uint8_t> match(5U);
  std::size_t len = 0;
  std::uint32_t first_row = 0;
  ASSERT_EQ(fm_sheet_evaluate_table_auto_filter(wb.handle, 0, table, match.data(), match.size(), &len, &first_row), 0);
  EXPECT_EQ(match, (std::vector<std::uint8_t>{0, 0, 0, 1, 1}));
  ASSERT_EQ(fm_sheet_apply_table_auto_filter(wb.handle, 0, table), 0) << fm_get_last_error_message();
  EXPECT_EQ(HiddenRows(wb.handle), (std::set<std::uint32_t>{1, 2, 3}));

  WorkbookGuard reloaded;
  SaveAndReload(wb.handle, &reloaded);
  ASSERT_EQ(fm_sheet_get_table_auto_filter(reloaded.handle, 0, 0, &present, &out), 0) << fm_get_last_error_message();
  EXPECT_EQ(present, 1);
  ASSERT_EQ(out.column_count, 1U);
  EXPECT_EQ(out.columns[0].kind, 2);
  ASSERT_EQ(out.columns[0].condition_count, 1U);
  EXPECT_EQ(out.columns[0].conditions[0].op, FM_COMPARISON_OPERATOR_GREATER_THAN);
  EXPECT_STREQ(out.columns[0].conditions[0].value, "3");
  EXPECT_EQ(HiddenRows(reloaded.handle), (std::set<std::uint32_t>{1, 2, 3}));

  ASSERT_EQ(fm_sheet_clear_table_auto_filter_criteria(reloaded.handle, 0, 0), 0);
  EXPECT_TRUE(HiddenRows(reloaded.handle).empty());
  ASSERT_EQ(fm_sheet_set_table_auto_filter(reloaded.handle, 0, 0, nullptr), 0);
  ASSERT_EQ(fm_sheet_get_table_auto_filter(reloaded.handle, 0, 0, &present, &out), 0);
  EXPECT_EQ(present, 0);
  EXPECT_EQ(fm_sheet_apply_table_auto_filter(reloaded.handle, 0, 0), kNotFound);
  EXPECT_EQ(fm_sheet_get_table_auto_filter(reloaded.handle, 0, 4, &present, &out), FM_STATUS_INDEX_OUT_OF_RANGE);
  EXPECT_EQ(fm_sheet_set_table_auto_filter(reloaded.handle, 0, 4, &filter), FM_STATUS_INDEX_OUT_OF_RANGE);
}

/// Unmodelled content on every level: an `xr:uid` and an unknown attribute,
/// a `calendarType`, an unknown child, column and filter extensions, and a
/// sort state with an attribute and extension of its own.
constexpr const char* kUnmodelledXml =
    "<autoFilter ref=\"A1:C9\" xr:uid=\"{00000000-0000-0000-0000-000000000001}\" x:future=\"1\">"
    "<filterColumn colId=\"0\" x:col=\"2\"><filters calendarType=\"japan\"><filter val=\"x\"/></filters>"
    "<futureChild a=\"1\"/><extLst><ext uri=\"{00000000-0000-0000-0000-00000000FFFF}\"><y:other/></ext></extLst>"
    "</filterColumn>"
    "<filterColumn colId=\"2\"><customFilters><customFilter operator=\"greaterThan\" val=\"3\"/>"
    "</customFilters></filterColumn>"
    "<sortState ref=\"A2:C9\" x:sort=\"3\"><sortCondition ref=\"A2:A9\"/>"
    "<extLst><ext uri=\"{00000000-0000-0000-0000-00000000DDDD}\"/></extLst></sortState>"
    "<extLst><ext uri=\"{00000000-0000-0000-0000-00000000EEEE}\"/></extLst></autoFilter>";

/// A settable record rebuilt over the owned strings and arrays of `copy`,
/// which must outlive it.
class OwnedRecord {
 public:
  explicit OwnedRecord(const FilterCopy& copy) : conditions_(copy.conditions), record_(copy.record) {
    values_.resize(copy.columns.size());
    filter_conditions_.resize(copy.columns.size());
    for (std::size_t i = 0; i < copy.columns.size(); ++i) {
      const ColumnCopy& c = copy.columns[i];
      for (const std::string& v : c.values) {
        values_[i].push_back(v.c_str());
      }
      fm_filter_column_t column = c.record;
      column.values = values_[i].empty() ? nullptr : values_[i].data();
      column.date_groups = c.date_groups.empty() ? nullptr : c.date_groups.data();
      filter_conditions_[i] = c.conditions;
      for (std::size_t k = 0; k < c.conditions.size(); ++k) {
        filter_conditions_[i][k].value = c.condition_values[k].c_str();
      }
      column.conditions = filter_conditions_[i].empty() ? nullptr : filter_conditions_[i].data();
      column.val_iso = c.val_iso.c_str();
      column.max_val_iso = c.max_val_iso.c_str();
      columns_.push_back(column);
    }
    for (std::size_t i = 0; i < conditions_.size(); ++i) {
      conditions_[i].custom_list = copy.custom_lists[i].c_str();
    }
    record_.columns = columns_.empty() ? nullptr : columns_.data();
    record_.conditions = conditions_.empty() ? nullptr : conditions_.data();
  }

  const fm_auto_filter_t* get() const { return &record_; }

 private:
  std::vector<std::vector<const char*>> values_;
  std::vector<std::vector<fm_filter_condition_t>> filter_conditions_;
  std::vector<fm_filter_column_t> columns_;
  std::vector<fm_sort_condition_t> conditions_;
  fm_auto_filter_t record_ = FM_STRUCT_INIT(fm_auto_filter_t);
};

TEST(FormulonCApiAutoFilter, GetThenSetKeepsUnmodelledContent) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  ASSERT_EQ(fm_sheet_set_auto_filter_xml(wb.handle, 0, kUnmodelledXml), 0) << fm_get_last_error_message();
  const std::string before = formulon::io::auto_filter_xml(wb.handle->workbook().sheet(0).auto_filter());
  ASSERT_NE(before.find("calendarType"), std::string::npos);
  ASSERT_NE(before.find("x:future"), std::string::npos);
  const FilterCopy copy = GetSheetFilter(wb.handle);
  const OwnedRecord record(copy);
  ASSERT_EQ(fm_sheet_set_auto_filter(wb.handle, 0, record.get()), 0) << fm_get_last_error_message();
  EXPECT_EQ(formulon::io::auto_filter_xml(wb.handle->workbook().sheet(0).auto_filter()), before);

  const char* names[] = {"A", "B", "C"};
  std::size_t table = 0;
  ASSERT_EQ(AddTable(wb.handle, 0, record_arg(fm_cell_rect_t{0, 4, 8, 6}), "T", names, 3, nullptr, 1, 0, &table), 0);
  std::string table_xml = kUnmodelledXml;
  table_xml.replace(table_xml.find("A1:C9"), 5, "E1:G9");
  table_xml.replace(table_xml.find("A2:C9"), 5, "E2:G9");
  table_xml.replace(table_xml.find("A2:A9"), 5, "E2:E9");
  wb.handle->workbook().mutable_tables()[table].auto_filter_xml.set(formulon::io::auto_filter_from_xml(table_xml));
  const std::string table_before =
      formulon::io::auto_filter_xml(wb.handle->workbook().tables()[table].auto_filter_xml.get());
  fm_auto_filter_t out = FM_STRUCT_INIT(fm_auto_filter_t);
  int32_t present = 0;
  ASSERT_EQ(fm_sheet_get_table_auto_filter(wb.handle, 0, table, &present, &out), 0) << fm_get_last_error_message();
  ASSERT_EQ(present, 1);
  const FilterCopy table_copy = Copy(out);
  const OwnedRecord table_record(table_copy);
  ASSERT_EQ(fm_sheet_set_table_auto_filter(wb.handle, 0, table, table_record.get()), 0) << fm_get_last_error_message();
  EXPECT_EQ(formulon::io::auto_filter_xml(wb.handle->workbook().tables()[table].auto_filter_xml.get()), table_before);
}

}  // namespace

// Date groups read as plain children of `<filters>` are written back in that form after a get-then-set.
TEST(FormulonCApiAutoFilter, GetThenSetKeepsPlainDateGroupsPlain) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  ASSERT_EQ(fm_sheet_set_auto_filter_xml(wb.handle, 0,
                                         "<autoFilter ref=\"A1:A9\"><filterColumn colId=\"0\"><filters>"
                                         "<dateGroupItem year=\"2024\" month=\"3\" dateTimeGrouping=\"month\"/>"
                                         "</filters></filterColumn></autoFilter>"),
            0)
      << fm_get_last_error_message();
  const std::string before = formulon::io::auto_filter_xml(wb.handle->workbook().sheet(0).auto_filter());
  ASSERT_NE(before.find("<dateGroupItem"), std::string::npos) << before;
  const FilterCopy copy = GetSheetFilter(wb.handle);
  const OwnedRecord record(copy);
  ASSERT_EQ(fm_sheet_set_auto_filter(wb.handle, 0, record.get()), 0) << fm_get_last_error_message();
  EXPECT_EQ(formulon::io::auto_filter_xml(wb.handle->workbook().sheet(0).auto_filter()), before);
}

TEST(FormulonCApiAutoFilter, EnteredCriterionComparesLiterallyWithoutAWildcard) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  ASSERT_EQ(
      fm_sheet_set_auto_filter_xml(wb.handle, 0,
                                   "<autoFilter ref=\"A1:D5\">"
                                   "<filterColumn colId=\"0\"><customFilters>"
                                   "<customFilter operator=\"notEqual\" val=\"x\"/></customFilters></filterColumn>"
                                   "<filterColumn colId=\"1\"><customFilters>"
                                   "<customFilter operator=\"notEqual\" val=\"x\"/></customFilters></filterColumn>"
                                   "<filterColumn colId=\"2\"><customFilters>"
                                   "<customFilter operator=\"notEqual\" val=\"x\"/></customFilters></filterColumn>"
                                   "<filterColumn colId=\"3\"><customFilters>"
                                   "<customFilter operator=\"notEqual\" val=\"x\"/></customFilters></filterColumn>"
                                   "</autoFilter>"),
      0)
      << fm_get_last_error_message();
  FilterCopy copy = GetSheetFilter(wb.handle);
  const struct {
    int32_t op;
    const char* val;
    bool literal;
  } kCases[] = {
      {FM_COMPARISON_OPERATOR_NOT_EQUAL, "~B", true},
      {FM_COMPARISON_OPERATOR_EQUAL, "~B", false},
      {FM_COMPARISON_OPERATOR_NOT_EQUAL, "B~*", false},
      {FM_COMPARISON_OPERATOR_GREATER_THAN, "~~B", true},
  };
  for (std::size_t i = 0; i < 4; ++i) {
    copy.columns[i].conditions[0].op = kCases[i].op;
    copy.columns[i].condition_values[0] = kCases[i].val;
  }
  const OwnedRecord record(copy);
  ASSERT_EQ(fm_sheet_set_auto_filter(wb.handle, 0, record.get()), 0) << fm_get_last_error_message();
  for (std::size_t i = 0; i < 4; ++i) {
    SCOPED_TRACE(kCases[i].val);
    EXPECT_EQ(wb.handle->workbook().sheet(0).auto_filter()->columns[i].custom.filters[0].literal, kCases[i].literal);
  }
}

TEST(FormulonCApiAutoFilter, SetKeepsTheStoredComparisonOfAnUnchangedCriterion) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  ASSERT_EQ(
      fm_sheet_set_auto_filter_xml(wb.handle, 0,
                                   "<autoFilter ref=\"A1:C5\">"
                                   "<filterColumn colId=\"0\"><customFilters>"
                                   "<customFilter operator=\"notEqual\" val=\"~B\"/></customFilters></filterColumn>"
                                   "<filterColumn colId=\"1\"><customFilters>"
                                   "<customFilter operator=\"notEqual\" val=\"x\"/></customFilters></filterColumn>"
                                   "<filterColumn colId=\"2\"><customFilters>"
                                   "<customFilter operator=\"greaterThan\" val=\"~B\"/></customFilters></filterColumn>"
                                   "</autoFilter>"),
      0)
      << fm_get_last_error_message();
  const auto literal = [&](std::size_t column) {
    return wb.handle->workbook().sheet(0).auto_filter()->columns[column].custom.filters[0].literal;
  };
  // xlsx stores no flag: Excel loads <> as a pattern and an ordering operator as literal.
  EXPECT_FALSE(literal(0));
  EXPECT_TRUE(literal(2));
  FilterCopy copy = GetSheetFilter(wb.handle);
  const auto set = [&]() {
    const OwnedRecord record(copy);
    ASSERT_EQ(fm_sheet_set_auto_filter(wb.handle, 0, record.get()), 0) << fm_get_last_error_message();
  };
  copy.columns[1].condition_values[0] = "y";
  set();
  EXPECT_FALSE(literal(0));
  EXPECT_TRUE(literal(1));
  // Changing the operand and changing it back re-enters the criterion.
  copy.columns[0].condition_values[0] = "~C";
  set();
  EXPECT_TRUE(literal(0));
  copy.columns[0].condition_values[0] = "~B";
  set();
  EXPECT_TRUE(literal(0));
}

TEST(FormulonCApiAutoFilter, SettingNullRemovesTheFilterAndItsHiddenName) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  FillNumbers(wb.handle);
  fm_auto_filter_t filter = FM_STRUCT_INIT(fm_auto_filter_t);
  filter.range = fm_cell_rect_t{0, 0, 5, 0};
  ASSERT_EQ(fm_sheet_set_auto_filter(wb.handle, 0, &filter), 0);
  ASSERT_TRUE(HasDefinedName(wb.handle, "_xlnm._FilterDatabase"));

  ASSERT_EQ(fm_sheet_set_auto_filter(wb.handle, 0, nullptr), 0);
  fm_auto_filter_t out = FM_STRUCT_INIT(fm_auto_filter_t);
  int32_t present = 1;
  ASSERT_EQ(fm_sheet_get_auto_filter(wb.handle, 0, &present, &out), 0);
  EXPECT_EQ(present, 0);
  EXPECT_FALSE(HasDefinedName(wb.handle, "_xlnm._FilterDatabase"));

  // A second removal finds nothing to do and succeeds.
  EXPECT_EQ(fm_sheet_set_auto_filter(wb.handle, 0, nullptr), 0);
}

TEST(FormulonCApiAutoFilter, SettingNullRejectsAnOutOfRangeSheet) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  EXPECT_EQ(fm_sheet_set_auto_filter(wb.handle, 5, nullptr), FM_STATUS_SHEET_INDEX_OUT_OF_RANGE);
  EXPECT_EQ(fm_sheet_set_auto_filter(nullptr, 0, nullptr), kBindingNullPointer);
}

TEST(FormulonCApiAutoFilter, ClearCriteriaEmptiesCriteriaButKeepsTheFilter) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  FillNumbers(wb.handle);
  const char* values[] = {"2"};
  const fm_filter_column_t column = ValuesColumn(0, values, 1);
  fm_auto_filter_t filter = FM_STRUCT_INIT(fm_auto_filter_t);
  filter.range = fm_cell_rect_t{0, 0, 5, 0};
  filter.columns = &column;
  filter.column_count = 1;
  ASSERT_EQ(fm_sheet_set_auto_filter(wb.handle, 0, &filter), 0);

  ASSERT_EQ(fm_sheet_clear_auto_filter_criteria(wb.handle, 0), 0);
  fm_auto_filter_t out = FM_STRUCT_INIT(fm_auto_filter_t);
  int32_t present = 0;
  ASSERT_EQ(fm_sheet_get_auto_filter(wb.handle, 0, &present, &out), 0);
  EXPECT_EQ(present, 1);
  EXPECT_EQ(out.range.last_row, 5U);
  const FilterCopy cleared = GetSheetFilter(wb.handle);
  for (const ColumnCopy& kept : cleared.columns) {
    EXPECT_EQ(kept.record.kind, 0);
  }
  EXPECT_TRUE(HasDefinedName(wb.handle, "_xlnm._FilterDatabase"));
}

TEST(FormulonCApiAutoFilter, ClearCriteriaOnAFilterWithoutCriteriaIsANoOp) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  FillNumbers(wb.handle);
  fm_auto_filter_t filter = FM_STRUCT_INIT(fm_auto_filter_t);
  filter.range = fm_cell_rect_t{0, 0, 5, 0};
  ASSERT_EQ(fm_sheet_set_auto_filter(wb.handle, 0, &filter), 0);

  ASSERT_EQ(fm_sheet_clear_auto_filter_criteria(wb.handle, 0), 0);
  ASSERT_EQ(fm_sheet_clear_auto_filter_criteria(wb.handle, 0), 0);
  fm_auto_filter_t out = FM_STRUCT_INIT(fm_auto_filter_t);
  int32_t present = 0;
  ASSERT_EQ(fm_sheet_get_auto_filter(wb.handle, 0, &present, &out), 0);
  EXPECT_EQ(present, 1);
  EXPECT_EQ(out.column_count, 0U);
  EXPECT_TRUE(HiddenRows(wb.handle).empty());
}

TEST(FormulonCApiAutoFilter, ColumnOffsetAndIconIndexRoundTripThroughTheRecord) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  FillNumbers(wb.handle);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 1, 1, 10.0), 0);
  const char* values[] = {"10"};
  const fm_filter_column_t column = ValuesColumn(1, values, 1);
  fm_auto_filter_t filter = FM_STRUCT_INIT(fm_auto_filter_t);
  filter.range = fm_cell_rect_t{0, 0, 5, 1};
  filter.columns = &column;
  filter.column_count = 1;
  ASSERT_EQ(fm_sheet_set_auto_filter(wb.handle, 0, &filter), 0) << fm_get_last_error_message();

  const FilterCopy got = GetSheetFilter(wb.handle);
  ASSERT_EQ(got.columns.size(), 1U);
  EXPECT_EQ(got.columns[0].record.column_offset, 1U);
  EXPECT_EQ(got.columns[0].record.has_icon_index, 0);
}

TEST(FormulonCApiAutoFilter, DxfIndexRangeRefusesColorFilterAndSortCondition) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  fm_dxf_t dxf{};
  std::uint32_t registered = 0;
  ASSERT_EQ(fm_workbook_add_dxf(wb.handle, &dxf, &registered), 0);
  const std::size_t count = count_of(fm_workbook_get_dxf_count, wb.handle);
  ASSERT_GT(count, 0U);

  fm_filter_column_t column{};
  column.show_button = 1;
  column.kind = 5;
  column.has_dxf_index = 1;
  fm_sort_condition_t condition{};
  condition.ref = fm_cell_rect_t{1, 0, 5, 0};
  condition.sort_by = 1;
  condition.has_dxf_index = 1;
  fm_auto_filter_t by_color = FM_STRUCT_INIT(fm_auto_filter_t);
  by_color.range = fm_cell_rect_t{0, 0, 5, 0};
  by_color.columns = &column;
  by_color.column_count = 1;
  fm_auto_filter_t by_sort = FM_STRUCT_INIT(fm_auto_filter_t);
  by_sort.range = fm_cell_rect_t{0, 0, 5, 0};
  by_sort.has_sort = 1;
  by_sort.sort_ref = fm_cell_rect_t{1, 0, 5, 0};
  by_sort.conditions = &condition;
  by_sort.condition_count = 1;

  for (const std::uint32_t bad : {static_cast<std::uint32_t>(count), std::numeric_limits<std::uint32_t>::max()}) {
    column.dxf_index = bad;
    condition.dxf_index = bad;
    EXPECT_EQ(fm_sheet_set_auto_filter(wb.handle, 0, &by_color), FM_STATUS_INDEX_OUT_OF_RANGE);
    EXPECT_EQ(fm_sheet_set_auto_filter(wb.handle, 0, &by_sort), FM_STATUS_INDEX_OUT_OF_RANGE);
    EXPECT_EQ(wb.handle->workbook().sheet(0).auto_filter(), nullptr);
  }
  column.dxf_index = static_cast<std::uint32_t>(count - 1U);
  condition.dxf_index = static_cast<std::uint32_t>(count - 1U);
  EXPECT_EQ(fm_sheet_set_auto_filter(wb.handle, 0, &by_color), 0) << fm_get_last_error_message();
  EXPECT_EQ(fm_sheet_set_auto_filter(wb.handle, 0, &by_sort), 0) << fm_get_last_error_message();
}

TEST(FormulonCApiAutoFilter, DxfIndexRangeReadsADanglingStoredIdAsAbsent) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  const std::uint32_t dangling = static_cast<std::uint32_t>(count_of(fm_workbook_get_dxf_count, wb.handle)) + 7U;
  formulon::AutoFilter model;
  model.range = formulon::MergeRange{0, 0, 5, 0};
  formulon::FilterColumn column;
  column.kind = formulon::FilterKind::kColor;
  column.color.dxf_id = dangling;
  model.columns.push_back(column);
  formulon::SortState sort;
  sort.ref = formulon::MergeRange{1, 0, 5, 0};
  formulon::SortCondition condition;
  condition.ref = formulon::MergeRange{1, 0, 5, 0};
  condition.dxf_id = dangling;
  sort.conditions.push_back(condition);
  model.sort = std::move(sort);
  ASSERT_TRUE(wb.handle->workbook().set_sheet_auto_filter(0, std::move(model)).has_value());

  fm_auto_filter_t out = FM_STRUCT_INIT(fm_auto_filter_t);
  int32_t present = 0;
  ASSERT_EQ(fm_sheet_get_auto_filter(wb.handle, 0, &present, &out), 0);
  ASSERT_EQ(present, 1);
  ASSERT_EQ(out.column_count, 1U);
  EXPECT_EQ(out.columns[0].has_dxf_index, 0);
  ASSERT_EQ(out.condition_count, 1U);
  EXPECT_EQ(out.conditions[0].has_dxf_index, 0);
  EXPECT_EQ(fm_sheet_set_auto_filter(wb.handle, 0, &out), 0) << fm_get_last_error_message();
}

TEST(FormulonCApiAutoFilter, AColumnFlagOutsideZeroOrOneIsRefused) {
  const char* values[] = {"1"};
  const fm_filter_condition_t conditions[] = {{FM_COMPARISON_OPERATOR_EQUAL, "1"}};
  auto column_of = [&](int32_t kind) {
    fm_filter_column_t c{};
    c.show_button = 1;
    c.kind = kind;
    c.values = values;
    c.value_count = 1;
    c.conditions = conditions;
    c.condition_count = 1;
    c.top_val = 3.0;
    c.dynamic_type = 1;
    return c;
  };
  const struct {
    int32_t kind;
    int32_t fm_filter_column_t::*flag;
    const char* name;
  } cases[] = {
      {FM_FILTER_KIND_NONE, &fm_filter_column_t::hidden_button, "hidden_button"},
      {FM_FILTER_KIND_NONE, &fm_filter_column_t::show_button, "show_button"},
      {FM_FILTER_KIND_VALUES, &fm_filter_column_t::filter_blank, "filter_blank"},
      {FM_FILTER_KIND_CUSTOM, &fm_filter_column_t::custom_and, "custom_and"},
      {FM_FILTER_KIND_TOP10, &fm_filter_column_t::top, "top"},
      {FM_FILTER_KIND_TOP10, &fm_filter_column_t::percent, "percent"},
      {FM_FILTER_KIND_TOP10, &fm_filter_column_t::has_filter_val, "has_filter_val"},
      {FM_FILTER_KIND_DYNAMIC, &fm_filter_column_t::has_dyn_val, "has_dyn_val"},
      {FM_FILTER_KIND_DYNAMIC, &fm_filter_column_t::has_dyn_max_val, "has_dyn_max_val"},
      {FM_FILTER_KIND_COLOR, &fm_filter_column_t::has_dxf_index, "has_dxf_index"},
      {FM_FILTER_KIND_COLOR, &fm_filter_column_t::cell_color, "cell_color"},
      {FM_FILTER_KIND_ICON, &fm_filter_column_t::has_icon_index, "has_icon_index"},
  };
  for (const auto& c : cases) {
    SCOPED_TRACE(c.name);
    WorkbookGuard wb;
    ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
    wb.handle->workbook().mutable_styles().dxfs.resize(1);  // the colour filter's dxf_index 0
    fm_filter_column_t column = column_of(c.kind);
    column.*c.flag = 2;
    fm_auto_filter_t filter = FM_STRUCT_INIT(fm_auto_filter_t);
    filter.range = fm_cell_rect_t{0, 0, 5, 0};
    filter.columns = &column;
    filter.column_count = 1;
    EXPECT_EQ(fm_sheet_set_auto_filter(wb.handle, 0, &filter), kInvalidArgument);
    fm_auto_filter_t out = FM_STRUCT_INIT(fm_auto_filter_t);
    int32_t present = 1;
    ASSERT_EQ(fm_sheet_get_auto_filter(wb.handle, 0, &present, &out), 0);
    EXPECT_EQ(present, 0);
    column.*c.flag = 1;
    EXPECT_EQ(fm_sheet_set_auto_filter(wb.handle, 0, &filter), 0) << fm_get_last_error_message();
  }

  // Members another kind reads are not checked.
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  fm_filter_column_t column = column_of(FM_FILTER_KIND_VALUES);
  column.custom_and = column.top = column.percent = column.cell_color = 7;
  column.has_filter_val = column.has_dyn_val = column.has_dyn_max_val = 7;
  column.has_dxf_index = column.has_icon_index = 7;
  fm_auto_filter_t filter = FM_STRUCT_INIT(fm_auto_filter_t);
  filter.range = fm_cell_rect_t{0, 0, 5, 0};
  filter.columns = &column;
  filter.column_count = 1;
  EXPECT_EQ(fm_sheet_set_auto_filter(wb.handle, 0, &filter), 0) << fm_get_last_error_message();
}

TEST(FormulonCApiAutoFilter, ASortFlagOutsideZeroOrOneIsRefused) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  fm_sort_condition_t condition{};
  condition.ref = fm_cell_rect_t{1, 0, 5, 0};
  fm_auto_filter_t filter = FM_STRUCT_INIT(fm_auto_filter_t);
  filter.range = fm_cell_rect_t{0, 0, 5, 0};
  filter.has_sort = 1;
  filter.sort_ref = fm_cell_rect_t{1, 0, 5, 0};
  filter.conditions = &condition;
  filter.condition_count = 1;

  const auto expect_refused = [&](int32_t& flag, const char* name) {
    SCOPED_TRACE(name);
    const int32_t held = flag;
    flag = 2;
    EXPECT_EQ(fm_sheet_set_auto_filter(wb.handle, 0, &filter), kInvalidArgument);
    fm_auto_filter_t out = FM_STRUCT_INIT(fm_auto_filter_t);
    int32_t present = 1;
    ASSERT_EQ(fm_sheet_get_auto_filter(wb.handle, 0, &present, &out), 0);
    EXPECT_EQ(present, 0);
    flag = held;
  };
  expect_refused(filter.has_sort, "has_sort");
  expect_refused(filter.column_sort, "column_sort");
  expect_refused(filter.case_sensitive, "case_sensitive");
  expect_refused(condition.descending, "descending");
  expect_refused(condition.has_dxf_index, "has_dxf_index");
  expect_refused(condition.has_icon_index, "has_icon_index");

  filter.case_sensitive = 1;
  condition.descending = 1;
  EXPECT_EQ(fm_sheet_set_auto_filter(wb.handle, 0, &filter), 0) << fm_get_last_error_message();

  // Without a sort state its members are not read.
  filter.has_sort = 0;
  filter.column_sort = filter.case_sensitive = 7;
  condition.descending = 7;
  EXPECT_EQ(fm_sheet_set_auto_filter(wb.handle, 0, &filter), 0) << fm_get_last_error_message();
}
