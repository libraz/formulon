//
// Edge values of the sparkline group add and update: the location is one
// cell, and a source or date-axis reference is one reference or name on any
// sheet, a 3-D span or another workbook, or `#REF!`.

#include <cstddef>
#include <iterator>
#include <limits>
#include <string>
#include <vector>

#include "c_api/formulon_c.h"
#include "formulon_c_out_index.h"
#include "formulon_c_test_helpers.h"
#include "gtest/gtest.h"
#include "utils/error.h"

namespace {

constexpr fm_status_t kInvalidArgument = static_cast<fm_status_t>(formulon::FormulonErrorCode::kInvalidArgument);

// Sources Excel refuses to open a workbook with.
const char* const kRefusedSources[] = {
    "(Sheet1!E1:E3,Sheet1!E5:E6)",
    "tblData[Val]",
    "Sheet1!E1:E6*2",
    "SUM(Sheet1!E1:E6)",
    "Sheet1!#REF!",
    "E1:E6",
    "$B$2:$B$5",
};
// Shapes no Excel save holds; refused with them.
const char* const kOtherRefusedSources[] = {
    "Sheet1!E1:E6 Sheet1!E2:E3", "(Sheet1!E1:E6)", "Sheet1!E1:", "1", "E1", "E:E"};
// Sources Excel stores.
const char* const kAcceptedSources[] = {
    "Sheet1!E1:E6",        "=Sheet1!E1:E6",   "Sheet1!E1", "Data!A1:A6",
    "Sheet1:Sheet2!E1:E6", "[1]Sheet1!E1:E6", "Rates",     "#REF!",
};

fm_sparkline_group_t LineGroup() {
  fm_sparkline_group_t g = FM_STRUCT_INIT(fm_sparkline_group_t);
  g.type = FM_SPARKLINE_TYPE_LINE;
  g.line_width_pt = 0.75;
  g.empty_cells_as = FM_BLANKS_AS_GAP;
  return g;
}

size_t GroupCount(const fm_workbook_t* wb) {
  size_t count = 99;
  EXPECT_EQ(fm_sheet_get_sparkline_group_count(wb, 0, &count), 0);
  return count;
}

// Adds a one-sparkline group over Sheet1!E1:E6 at G1 and returns its id.
std::string AddGroup(fm_workbook_t* wb) {
  const fm_sparkline_t items[] = {{"Sheet1!E1:E6", "G1"}};
  const fm_sparkline_group_t g = LineGroup();
  const char* id = nullptr;
  EXPECT_EQ(fm_sheet_add_sparkline_group(wb, 0, &g, items, 1, &id), 0) << fm_get_last_error_message();
  return id != nullptr ? std::string(id) : std::string();
}

std::string FormulaAt(const fm_workbook_t* wb, size_t group, size_t index) {
  fm_sparkline_t sp{};
  EXPECT_EQ(fm_sheet_get_sparkline_at(wb, 0, group, index, &sp), 0);
  return sp.formula != nullptr ? std::string(sp.formula) : std::string();
}

TEST(ApiEdge, SparklineLocationMultiCell) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  const fm_sparkline_group_t g = LineGroup();
  const fm_sparkline_t one[] = {{"Sheet1!E1:E6", "G1"}};
  for (const char* location : {"G1:G2", "G1,G3"}) {
    SCOPED_TRACE(location);
    const fm_sparkline_t items[] = {{"Sheet1!E1:E6", location}};
    EXPECT_EQ(fm_sheet_add_sparkline_group(wb.handle, 0, &g, items, 1, ignored_id()), kInvalidArgument);
    EXPECT_EQ(GroupCount(wb.handle), 0U);
  }
  EXPECT_EQ(fm_sheet_add_sparkline_group(wb.handle, 0, &g, one, 1, ignored_id()), 0) << fm_get_last_error_message();

  const std::string id = AddGroup(wb.handle);
  const fm_sparkline_t wide[] = {{"Sheet1!E1:E6", "H1:H2"}};
  fm_sparkline_group_patch_t patch = FM_STRUCT_INIT(fm_sparkline_group_patch_t);
  patch.items_op = FM_PATCH_OP_SET;
  patch.items = wide;
  patch.items_count = 1;
  EXPECT_EQ(fm_sheet_update_sparkline_group(wb.handle, 0, id.c_str(), &patch), kInvalidArgument);
  fm_sparkline_t sp{};
  ASSERT_EQ(fm_sheet_get_sparkline_at(wb.handle, 0, 1, 0, &sp), 0);
  EXPECT_STREQ(sp.location, "G1");
}

TEST(ApiEdge, SparklineNonFiniteNumbersNameTheField) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  const std::string id = AddGroup(wb.handle);
  const fm_sparkline_t items[] = {{"Sheet1!E1:E6", "H1"}};
  const double nan = std::numeric_limits<double>::quiet_NaN();
  const double inf = std::numeric_limits<double>::infinity();

  struct Case {
    double fm_sparkline_group_t::*field;
    fm_patch_op_t fm_sparkline_group_patch_t::*op;
    double fm_sparkline_group_patch_t::*value;
    double bad;
    const char* name;
    const char* constraint;
  };
  const Case cases[] = {
      {&fm_sparkline_group_t::manual_min, &fm_sparkline_group_patch_t::manual_min_op,
       &fm_sparkline_group_patch_t::manual_min, nan, "manual_min", " must be finite"},
      {&fm_sparkline_group_t::manual_max, &fm_sparkline_group_patch_t::manual_max_op,
       &fm_sparkline_group_patch_t::manual_max, inf, "manual_max", " must be finite"},
      {&fm_sparkline_group_t::line_width_pt, &fm_sparkline_group_patch_t::line_width_pt_op,
       &fm_sparkline_group_patch_t::line_width_pt, nan, "line_width_pt", " must be finite and not negative"},
      {&fm_sparkline_group_t::line_width_pt, &fm_sparkline_group_patch_t::line_width_pt_op,
       &fm_sparkline_group_patch_t::line_width_pt, -1.0, "line_width_pt", " must be finite and not negative"}};
  for (const Case& entry : cases) {
    SCOPED_TRACE(entry.name);
    fm_sparkline_group_t g = LineGroup();
    g.*entry.field = entry.bad;
    EXPECT_EQ(fm_sheet_add_sparkline_group(wb.handle, 0, &g, items, 1, ignored_id()), kInvalidArgument);
    EXPECT_EQ(std::string(fm_get_last_error_message()), std::string("group.") + entry.name + entry.constraint);

    fm_sparkline_group_patch_t patch = FM_STRUCT_INIT(fm_sparkline_group_patch_t);
    patch.*entry.op = FM_PATCH_OP_SET;
    patch.*entry.value = entry.bad;
    EXPECT_EQ(fm_sheet_update_sparkline_group(wb.handle, 0, id.c_str(), &patch), kInvalidArgument);
    EXPECT_EQ(std::string(fm_get_last_error_message()), std::string(entry.name) + entry.constraint);
  }
  EXPECT_EQ(GroupCount(wb.handle), 1U);

  // A kept field's value is not read.
  fm_sparkline_group_patch_t kept = FM_STRUCT_INIT(fm_sparkline_group_patch_t);
  kept.manual_min = nan;
  kept.manual_max = inf;
  kept.line_width_pt = -1.0;
  EXPECT_EQ(fm_sheet_update_sparkline_group(wb.handle, 0, id.c_str(), &kept), 0) << fm_get_last_error_message();
}

TEST(ApiEdge, SparklineColourKindOutsideTheEnumerationIsRefused) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  const std::string id = AddGroup(wb.handle);
  const fm_sparkline_t items[] = {{"Sheet1!E1:E6", "H1"}};

  fm_color_t fm_sparkline_group_t::*const group_colors[] = {
      &fm_sparkline_group_t::color_series,  &fm_sparkline_group_t::color_negative, &fm_sparkline_group_t::color_axis,
      &fm_sparkline_group_t::color_markers, &fm_sparkline_group_t::color_first,    &fm_sparkline_group_t::color_last,
      &fm_sparkline_group_t::color_high,    &fm_sparkline_group_t::color_low};
  for (std::size_t i = 0; i < std::size(group_colors); ++i) {
    SCOPED_TRACE(i);
    fm_sparkline_group_t g = LineGroup();
    (g.*group_colors[i]).kind = 99;
    EXPECT_EQ(fm_sheet_add_sparkline_group(wb.handle, 0, &g, items, 1, ignored_id()), kInvalidArgument);
  }
  EXPECT_EQ(GroupCount(wb.handle), 1U);

  fm_sparkline_group_patch_t patch = FM_STRUCT_INIT(fm_sparkline_group_patch_t);
  struct PatchColor {
    fm_patch_op_t fm_sparkline_group_patch_t::*op;
    fm_color_t fm_sparkline_group_patch_t::*color;
  };
  const PatchColor patch_colors[] = {
      {&fm_sparkline_group_patch_t::color_series_op, &fm_sparkline_group_patch_t::color_series},
      {&fm_sparkline_group_patch_t::color_negative_op, &fm_sparkline_group_patch_t::color_negative},
      {&fm_sparkline_group_patch_t::color_axis_op, &fm_sparkline_group_patch_t::color_axis},
      {&fm_sparkline_group_patch_t::color_markers_op, &fm_sparkline_group_patch_t::color_markers},
      {&fm_sparkline_group_patch_t::color_first_op, &fm_sparkline_group_patch_t::color_first},
      {&fm_sparkline_group_patch_t::color_last_op, &fm_sparkline_group_patch_t::color_last},
      {&fm_sparkline_group_patch_t::color_high_op, &fm_sparkline_group_patch_t::color_high},
      {&fm_sparkline_group_patch_t::color_low_op, &fm_sparkline_group_patch_t::color_low}};
  for (const PatchColor& entry : patch_colors) {
    patch = FM_STRUCT_INIT(fm_sparkline_group_patch_t);
    patch.*entry.op = FM_PATCH_OP_SET;
    (patch.*entry.color).kind = 99;
    EXPECT_EQ(fm_sheet_update_sparkline_group(wb.handle, 0, id.c_str(), &patch), kInvalidArgument);
  }
  fm_sparkline_group_t read = FM_STRUCT_INIT(fm_sparkline_group_t);
  ASSERT_EQ(fm_sheet_get_sparkline_group_at(wb.handle, 0, 0, &read), 0);
  for (fm_color_t fm_sparkline_group_t::*color : group_colors) {
    EXPECT_EQ((read.*color).kind, FM_COLOR_KIND_NONE);
  }
}

TEST(ApiEdge, SparklineSourceRefused) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  const std::string id = AddGroup(wb.handle);
  const fm_sparkline_group_t g = LineGroup();
  std::vector<const char*> sources(std::begin(kRefusedSources), std::end(kRefusedSources));
  sources.insert(sources.end(), std::begin(kOtherRefusedSources), std::end(kOtherRefusedSources));
  for (const char* source : sources) {
    SCOPED_TRACE(source);
    const fm_sparkline_t items[] = {{source, "G2"}};
    EXPECT_EQ(fm_sheet_add_sparkline_group(wb.handle, 0, &g, items, 1, ignored_id()), kInvalidArgument);
    EXPECT_EQ(std::string(fm_get_last_error_context()).rfind("formula=", 0), 0U) << fm_get_last_error_context();
    EXPECT_EQ(GroupCount(wb.handle), 1U);

    fm_sparkline_group_patch_t patch = FM_STRUCT_INIT(fm_sparkline_group_patch_t);
    patch.items_op = FM_PATCH_OP_SET;
    patch.items = items;
    patch.items_count = 1;
    EXPECT_EQ(fm_sheet_update_sparkline_group(wb.handle, 0, id.c_str(), &patch), kInvalidArgument);
    EXPECT_EQ(FormulaAt(wb.handle, 0, 0), "=Sheet1!E1:E6");
  }
}

TEST(ApiEdge, SparklineSourceAccepted) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  const fm_sparkline_group_t g = LineGroup();
  for (const char* source : kAcceptedSources) {
    SCOPED_TRACE(source);
    const fm_sparkline_t items[] = {{source, "G1"}};
    EXPECT_EQ(fm_sheet_add_sparkline_group(wb.handle, 0, &g, items, 1, ignored_id()), 0) << fm_get_last_error_message();
  }
  EXPECT_EQ(GroupCount(wb.handle), std::size(kAcceptedSources));
}

TEST(ApiEdge, SparklineDeletedSourceIsStoredAbsent) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  const fm_sparkline_t items[] = {{"#REF!", "G1"}};
  const fm_sparkline_group_t g = LineGroup();
  ASSERT_EQ(fm_sheet_add_sparkline_group(wb.handle, 0, &g, items, 1, ignored_id()), 0) << fm_get_last_error_message();
  const std::string before = FormulaAt(wb.handle, 0, 0);
  for (const fm_workbook_format_t format : {FM_WORKBOOK_FORMAT_XLSX, FM_WORKBOOK_FORMAT_XLSB}) {
    SCOPED_TRACE(format);
    BufferGuard buf;
    ASSERT_EQ(fm_workbook_save(wb.handle, format, &buf.data, &buf.len), 0) << fm_get_last_error_message();
    WorkbookGuard again;
    ASSERT_EQ(fm_workbook_load(buf.data, buf.len, nullptr, &again.handle), 0) << fm_get_last_error_message();
    ASSERT_EQ(GroupCount(again.handle), 1U);
    EXPECT_EQ(FormulaAt(again.handle, 0, 0), before);
  }
}

TEST(ApiEdge, SparklineDateAxisShape) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  const fm_sparkline_t items[] = {{"Sheet1!E1:E6", "G1"}};
  fm_sparkline_group_t g = LineGroup();
  g.date_axis_ref = "(Sheet1!A1:D1,Sheet1!A3:D3)";
  EXPECT_EQ(fm_sheet_add_sparkline_group(wb.handle, 0, &g, items, 1, ignored_id()), kInvalidArgument);
  EXPECT_EQ(std::string(fm_get_last_error_context()).rfind("date_axis_ref=", 0), 0U) << fm_get_last_error_context();
  EXPECT_EQ(GroupCount(wb.handle), 0U);
  // Excel refuses to open a date range without its sheet; a defined name is stored as written.
  for (const char* unqualified : {"A1:D1", "$A$1:$D$1"}) {
    g.date_axis_ref = unqualified;
    EXPECT_EQ(fm_sheet_add_sparkline_group(wb.handle, 0, &g, items, 1, ignored_id()), kInvalidArgument) << unqualified;
  }
  EXPECT_EQ(GroupCount(wb.handle), 0U);
  g.date_axis_ref = "Sheet1:Sheet2!A1:D1";
  EXPECT_EQ(fm_sheet_add_sparkline_group(wb.handle, 0, &g, items, 1, ignored_id()), 0) << fm_get_last_error_message();

  // A deleted date range is stored absent.
  g.date_axis_ref = "#REF!";
  const char* added = nullptr;
  ASSERT_EQ(fm_sheet_add_sparkline_group(wb.handle, 0, &g, items, 1, &added), 0) << fm_get_last_error_message();
  const std::string id = added;
  fm_sparkline_group_t out = FM_STRUCT_INIT(fm_sparkline_group_t);
  ASSERT_EQ(fm_sheet_get_sparkline_group_at(wb.handle, 0, 1, &out), 0);
  EXPECT_EQ(out.date_axis_ref, nullptr);

  fm_sparkline_group_patch_t patch = FM_STRUCT_INIT(fm_sparkline_group_patch_t);
  patch.date_axis_ref_op = FM_PATCH_OP_SET;
  patch.date_axis_ref = "SUM(Sheet1!A1:D1)";
  EXPECT_EQ(fm_sheet_update_sparkline_group(wb.handle, 0, id.c_str(), &patch), kInvalidArgument);
  patch.date_axis_ref = "A1:D1";
  EXPECT_EQ(fm_sheet_update_sparkline_group(wb.handle, 0, id.c_str(), &patch), kInvalidArgument);
  patch.date_axis_ref = "Dates";
  EXPECT_EQ(fm_sheet_update_sparkline_group(wb.handle, 0, id.c_str(), &patch), 0) << fm_get_last_error_message();
  patch.date_axis_ref = "Sheet1!A1:D1";
  EXPECT_EQ(fm_sheet_update_sparkline_group(wb.handle, 0, id.c_str(), &patch), 0) << fm_get_last_error_message();
  ASSERT_EQ(fm_sheet_get_sparkline_group_at(wb.handle, 0, 1, &out), 0);
  ASSERT_NE(out.date_axis_ref, nullptr);
  EXPECT_STREQ(out.date_axis_ref, "=Sheet1!A1:D1");
}

TEST(ApiEdge, SparklineReferenceWithRefusedWhitespaceIsRefused) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  const std::string id = AddGroup(wb.handle);
  const fm_sparkline_t good[] = {{"Sheet1!E1:E6", "G2"}};
  for (const char* formula : {"Sheet1!E1:\tE6", "OFFSET (Sheet1!E1,0,0,6,1)"}) {
    SCOPED_TRACE(formula);
    const fm_sparkline_t refused[] = {{formula, "G2"}};
    fm_sparkline_group_t g = LineGroup();
    EXPECT_EQ(fm_sheet_add_sparkline_group(wb.handle, 0, &g, refused, 1, ignored_id()), kInvalidArgument);
    EXPECT_STREQ(fm_get_last_error_context(), "field=items[0].formula");
    g.date_axis_ref = formula;
    EXPECT_EQ(fm_sheet_add_sparkline_group(wb.handle, 0, &g, good, 1, ignored_id()), kInvalidArgument);
    EXPECT_STREQ(fm_get_last_error_context(), "field=group.date_axis_ref");
    EXPECT_EQ(GroupCount(wb.handle), 1U);

    fm_sparkline_group_patch_t patch = FM_STRUCT_INIT(fm_sparkline_group_patch_t);
    patch.items_op = FM_PATCH_OP_SET;
    patch.items = refused;
    patch.items_count = 1;
    EXPECT_EQ(fm_sheet_update_sparkline_group(wb.handle, 0, id.c_str(), &patch), kInvalidArgument);
    EXPECT_STREQ(fm_get_last_error_context(), "field=items[0].formula");
    patch = FM_STRUCT_INIT(fm_sparkline_group_patch_t);
    patch.date_axis_ref_op = FM_PATCH_OP_SET;
    patch.date_axis_ref = formula;
    EXPECT_EQ(fm_sheet_update_sparkline_group(wb.handle, 0, id.c_str(), &patch), kInvalidArgument);
    EXPECT_STREQ(fm_get_last_error_context(), "field=date_axis_ref");
    EXPECT_EQ(FormulaAt(wb.handle, 0, 0), "=Sheet1!E1:E6");
  }

  const fm_sparkline_t line_feed[] = {{"Sheet1!E1:\nE6", "G2"}};
  fm_sparkline_group_t g = LineGroup();
  EXPECT_EQ(fm_sheet_add_sparkline_group(wb.handle, 0, &g, line_feed, 1, ignored_id()), 0)
      << fm_get_last_error_message();
}

TEST(ApiEdge, SparklineFlagOutsideZeroOrOneIsRefused) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  const fm_sparkline_t items[] = {{"Sheet1!E1:E6", "H1"}};
  int32_t fm_sparkline_group_t::*const record_flags[] = {&fm_sparkline_group_t::markers,
                                                         &fm_sparkline_group_t::high,
                                                         &fm_sparkline_group_t::low,
                                                         &fm_sparkline_group_t::first,
                                                         &fm_sparkline_group_t::last,
                                                         &fm_sparkline_group_t::negative,
                                                         &fm_sparkline_group_t::display_x_axis,
                                                         &fm_sparkline_group_t::display_hidden,
                                                         &fm_sparkline_group_t::right_to_left,
                                                         &fm_sparkline_group_t::date_axis,
                                                         &fm_sparkline_group_t::has_manual_min,
                                                         &fm_sparkline_group_t::has_manual_max};
  for (std::size_t i = 0; i < std::size(record_flags); ++i) {
    SCOPED_TRACE(i);
    fm_sparkline_group_t g = LineGroup();
    g.*record_flags[i] = 2;
    EXPECT_EQ(fm_sheet_add_sparkline_group(wb.handle, 0, &g, items, 1, ignored_id()), kInvalidArgument);
    EXPECT_EQ(GroupCount(wb.handle), i);
    g.*record_flags[i] = 1;
    EXPECT_EQ(fm_sheet_add_sparkline_group(wb.handle, 0, &g, items, 1, ignored_id()), 0) << fm_get_last_error_message();
  }

  using Patch = fm_sparkline_group_patch_t;
  using Record = fm_sparkline_group_t;
  const struct {
    fm_patch_op_t Patch::*op;
    int32_t Patch::*value;
    int32_t Record::*read;
  } patch_flags[] = {
      {&Patch::markers_op, &Patch::markers, &Record::markers},
      {&Patch::high_op, &Patch::high, &Record::high},
      {&Patch::low_op, &Patch::low, &Record::low},
      {&Patch::first_op, &Patch::first, &Record::first},
      {&Patch::last_op, &Patch::last, &Record::last},
      {&Patch::negative_op, &Patch::negative, &Record::negative},
      {&Patch::display_x_axis_op, &Patch::display_x_axis, &Record::display_x_axis},
      {&Patch::display_hidden_op, &Patch::display_hidden, &Record::display_hidden},
      {&Patch::right_to_left_op, &Patch::right_to_left, &Record::right_to_left},
      {&Patch::date_axis_op, &Patch::date_axis, &Record::date_axis},
  };
  WorkbookGuard patched;
  ASSERT_EQ(fm_workbook_create_default(&patched.handle), 0);
  const std::string id = AddGroup(patched.handle);
  for (std::size_t i = 0; i < std::size(patch_flags); ++i) {
    SCOPED_TRACE(i);
    const auto& flag = patch_flags[i];
    Patch patch = FM_STRUCT_INIT(fm_sparkline_group_patch_t);
    patch.*flag.op = FM_PATCH_OP_SET;
    patch.*flag.value = 2;
    EXPECT_EQ(fm_sheet_update_sparkline_group(patched.handle, 0, id.c_str(), &patch), kInvalidArgument);
    fm_sparkline_group_t out = FM_STRUCT_INIT(fm_sparkline_group_t);
    ASSERT_EQ(fm_sheet_get_sparkline_group_at(patched.handle, 0, 0, &out), 0);
    EXPECT_EQ(out.*flag.read, 0);
    patch.*flag.op = FM_PATCH_OP_KEEP;
    patch.*flag.value = 7;
    EXPECT_EQ(fm_sheet_update_sparkline_group(patched.handle, 0, id.c_str(), &patch), 0) << fm_get_last_error_message();
    patch.*flag.op = FM_PATCH_OP_SET;
    patch.*flag.value = 1;
    EXPECT_EQ(fm_sheet_update_sparkline_group(patched.handle, 0, id.c_str(), &patch), 0) << fm_get_last_error_message();
  }
}

}  // namespace
