// Stable C ABI conditional-format authoring tests.

#include <algorithm>
#include <cctype>
#include <iterator>
#include <limits>

#include "formulon_c_cf_test_helpers.h"

TEST(FormulonCApiCfMutate, AddCellIsRuleRoundTrips) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  SeedDxfs(wb.handle, 1);

  fm_cell_rect_t sqref{};
  sqref.first_row = 0;
  sqref.first_col = 0;
  sqref.last_row = 9;
  sqref.last_col = 0;

  fm_cf_rule_t rule = FM_STRUCT_INIT(fm_cf_rule_t);
  rule.type = 1;  // CellIs
  rule.has_op = 1;
  rule.op = FM_COMPARISON_OPERATOR_GREATER_THAN;
  std::string formula = "50";
  rule.formula1 = formula.c_str();
  rule.has_dxf_index = 1;
  rule.dxf_index = 0;
  rule.ranges = &sqref;
  rule.range_count = 1;
  const char* rule_id = nullptr;
  ASSERT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &rule, &rule_id), 0);
  EXPECT_EQ(CfRuleIdAt(wb.handle, 0, 0), rule_id);

  std::size_t count = 0;
  ASSERT_EQ(fm_sheet_get_cf_rule_count(wb.handle, 0, &count), 0);
  EXPECT_EQ(count, 1U);

  fm_cf_rule_t out = FM_STRUCT_INIT(fm_cf_rule_t);
  ASSERT_EQ(fm_sheet_get_cf_rule_at(wb.handle, 0, 0, &out), 0);
  EXPECT_EQ(out.type, 1U);
  EXPECT_EQ(out.has_op, 1);
  EXPECT_EQ(out.op, FM_COMPARISON_OPERATOR_GREATER_THAN);
  EXPECT_EQ(out.priority, 1);  // auto-assigned since input <= 0
  EXPECT_EQ(out.has_dxf_index, 1);
  EXPECT_EQ(out.dxf_index, 0U);
  ASSERT_NE(out.formula1, nullptr);
  EXPECT_STREQ(out.formula1, "=50");
  ASSERT_NE(out.ranges, nullptr);
  EXPECT_EQ(out.range_count, 1U);
  EXPECT_EQ(out.ranges[0].first_row, 0U);
  EXPECT_EQ(out.ranges[0].last_row, 9U);
  ASSERT_NE(out.id, nullptr);
  EXPECT_FALSE(std::string(out.id).empty());
}

TEST(FormulonCApiCfMutate, AddRuleWithoutRangesNamesTheEmptyList) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  const fm_cell_rect_t range = {0, 0, 9, 0};
  fm_cf_rule_t rule = FM_STRUCT_INIT(fm_cf_rule_t);
  rule.type = 1;  // CellIs
  rule.ranges = &range;
  rule.range_count = 0;
  const char* rule_id = nullptr;
  EXPECT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &rule, &rule_id), FM_STATUS_INVALID_ARGUMENT);
  EXPECT_STREQ(fm_get_last_error_message(), "rule.ranges needs at least one range");
  EXPECT_STREQ(fm_get_last_error_context(), "rule.ranges=[] count=0");
}

// A `cellIs` rule takes the shared comparison table; each member reaches the
// model as the operator it names, and reads back as the same member.
TEST(FormulonCApiCfMutate, CellIsRuleTakesEachComparisonOperatorAsNamed) {
  using formulon::cf::CellIsOperator;
  const struct {
    int32_t op;
    CellIsOperator model;
  } kCases[] = {
      {FM_COMPARISON_OPERATOR_BETWEEN, CellIsOperator::Between},
      {FM_COMPARISON_OPERATOR_NOT_BETWEEN, CellIsOperator::NotBetween},
      {FM_COMPARISON_OPERATOR_EQUAL, CellIsOperator::Equal},
      {FM_COMPARISON_OPERATOR_NOT_EQUAL, CellIsOperator::NotEqual},
      {FM_COMPARISON_OPERATOR_LESS_THAN, CellIsOperator::LessThan},
      {FM_COMPARISON_OPERATOR_LESS_THAN_OR_EQUAL, CellIsOperator::LessThanOrEqual},
      {FM_COMPARISON_OPERATOR_GREATER_THAN, CellIsOperator::GreaterThan},
      {FM_COMPARISON_OPERATOR_GREATER_THAN_OR_EQUAL, CellIsOperator::GreaterThanOrEqual},
  };
  for (const auto& c : kCases) {
    WorkbookGuard wb;
    ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
    fm_cell_rect_t sqref{0, 0, 9, 0};
    fm_cf_rule_t rule = FM_STRUCT_INIT(fm_cf_rule_t);
    rule.type = 1;  // CellIs
    rule.has_op = 1;
    rule.op = static_cast<std::uint8_t>(c.op);
    rule.formula1 = "1";
    rule.formula2 = "10";
    rule.ranges = &sqref;
    rule.range_count = 1;
    const char* rule_id = nullptr;
    ASSERT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &rule, &rule_id), 0) << fm_get_last_error_message();
    const auto& blocks = wb.handle->workbook().sheet(0).conditional_formats();
    ASSERT_EQ(blocks.size(), 1U);
    ASSERT_TRUE(blocks[0].rules[0].op.has_value()) << c.op;
    EXPECT_EQ(blocks[0].rules[0].op.value(), c.model) << c.op;
    fm_cf_rule_t out = FM_STRUCT_INIT(fm_cf_rule_t);
    ASSERT_EQ(fm_sheet_get_cf_rule_at(wb.handle, 0, 0, &out), 0);
    EXPECT_EQ(out.op, c.op);
  }
}

TEST(FormulonCApiCfMutate, AddRuleRejectsDxfIdPastTheStylesTable) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  SeedDxfs(wb.handle, 2);

  fm_cell_rect_t sqref{0, 0, 9, 0};
  fm_cf_rule_t rule = FM_STRUCT_INIT(fm_cf_rule_t);
  rule.type = 1;  // CellIs
  rule.has_op = 1;
  rule.op = FM_COMPARISON_OPERATOR_GREATER_THAN;
  rule.formula1 = "50";
  rule.has_dxf_index = 1;
  rule.dxf_index = 2;  // one past the last registered `<dxf>`
  rule.ranges = &sqref;
  rule.range_count = 1;

  const char* rule_id = nullptr;
  EXPECT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &rule, &rule_id),
            static_cast<fm_status_t>(formulon::FormulonErrorCode::kIndexOutOfRange));
  EXPECT_STREQ(fm_get_last_error_message(), "rule.dxf_index 2 is out of range (2 items)");

  // The rejected rule is not appended, so a workbook saved after the failed
  // call carries no `<cfRule>` whose `dxfId` Excel cannot resolve.
  std::size_t count = 99U;
  ASSERT_EQ(fm_sheet_get_cf_rule_count(wb.handle, 0, &count), 0);
  EXPECT_EQ(count, 0U);

  // The last in-range index is still accepted.
  rule.dxf_index = 1;
  ASSERT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &rule, &rule_id), 0) << fm_get_last_error_message();
  ASSERT_EQ(fm_sheet_get_cf_rule_count(wb.handle, 0, &count), 0);
  EXPECT_EQ(count, 1U);
}

TEST(FormulonCApiCfMutate, AddRuleWithoutDxfIdIgnoresTheEmptyStylesTable) {
  // A rule that engages no differential format must stay addable on a
  // workbook that has registered no `<dxf>` at all.
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);

  fm_cell_rect_t sqref{0, 0, 9, 0};
  fm_cf_rule_t rule = FM_STRUCT_INIT(fm_cf_rule_t);
  rule.type = 1;  // CellIs
  rule.has_op = 1;
  rule.op = FM_COMPARISON_OPERATOR_GREATER_THAN;
  rule.formula1 = "50";
  rule.ranges = &sqref;
  rule.range_count = 1;

  const char* rule_id = nullptr;
  ASSERT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &rule, &rule_id), 0) << fm_get_last_error_message();
  EXPECT_EQ(CfRuleIdAt(wb.handle, 0, 0), rule_id);

  fm_cf_rule_t out = FM_STRUCT_INIT(fm_cf_rule_t);
  ASSERT_EQ(fm_sheet_get_cf_rule_at(wb.handle, 0, 0, &out), 0);
  EXPECT_EQ(out.has_dxf_index, 0);
}

TEST(FormulonCApiCfMutate, AddMultipleRulesAutoIncrementsPriority) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);

  fm_cell_rect_t sqref{0, 0, 0, 0};
  for (int i = 0; i < 3; ++i) {
    fm_cf_rule_t rule = FM_STRUCT_INIT(fm_cf_rule_t);
    rule.type = 0;  // Expression
    std::string f = "TRUE";
    rule.formula1 = f.c_str();
    rule.ranges = &sqref;
    rule.range_count = 1;
    const char* rule_id = nullptr;
    ASSERT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &rule, &rule_id), 0);
    EXPECT_EQ(CfRuleIdAt(wb.handle, 0, static_cast<std::size_t>(i)), rule_id);
  }

  std::size_t count = 0;
  ASSERT_EQ(fm_sheet_get_cf_rule_count(wb.handle, 0, &count), 0);
  EXPECT_EQ(count, 3U);
  for (std::size_t i = 0; i < 3; ++i) {
    fm_cf_rule_t out = FM_STRUCT_INIT(fm_cf_rule_t);
    ASSERT_EQ(fm_sheet_get_cf_rule_at(wb.handle, 0, i, &out), 0);
    EXPECT_EQ(out.priority, static_cast<int32_t>(i + 1));
  }
}

TEST(FormulonCApiCfMutate, AutoPriorityRejectsExhaustedInt32RangeAtomically) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);

  fm_cell_rect_t sqref{0, 0, 0, 0};
  fm_cf_rule_t rule = FM_STRUCT_INIT(fm_cf_rule_t);
  rule.type = 0;  // Expression
  rule.formula1 = "TRUE";
  rule.ranges = &sqref;
  rule.range_count = 1;
  rule.priority = std::numeric_limits<std::int32_t>::max();

  const char* rule_id = nullptr;
  ASSERT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &rule, &rule_id), 0) << fm_get_last_error_message();
  EXPECT_EQ(CfRuleIdAt(wb.handle, 0, 0), rule_id);

  std::size_t count = 0U;
  ASSERT_EQ(fm_sheet_get_cf_rule_count(wb.handle, 0, &count), 0);
  ASSERT_EQ(count, 1U);
  for (const std::int32_t auto_priority : {0, -1, std::numeric_limits<std::int32_t>::min()}) {
    rule.priority = auto_priority;
    rule_id = nullptr;
    EXPECT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &rule, &rule_id),
              static_cast<fm_status_t>(formulon::FormulonErrorCode::kInvalidArgument));
    EXPECT_EQ(rule_id, nullptr);
    ASSERT_EQ(fm_sheet_get_cf_rule_count(wb.handle, 0, &count), 0);
    EXPECT_EQ(count, 1U);
  }
}

TEST(FormulonCApiCfMutate, AutoPriorityMayReachMaxThenExplicitPriorityStillWorks) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);

  fm_cell_rect_t sqref{0, 0, 0, 0};
  fm_cf_rule_t rule = FM_STRUCT_INIT(fm_cf_rule_t);
  rule.type = 0;  // Expression
  rule.formula1 = "TRUE";
  rule.ranges = &sqref;
  rule.range_count = 1;
  rule.priority = std::numeric_limits<std::int32_t>::max() - 1;

  const char* rule_id = nullptr;
  ASSERT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &rule, &rule_id), 0) << fm_get_last_error_message();
  EXPECT_EQ(CfRuleIdAt(wb.handle, 0, 0), rule_id);

  rule.priority = 0;
  ASSERT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &rule, &rule_id), 0) << fm_get_last_error_message();
  EXPECT_EQ(CfRuleIdAt(wb.handle, 0, 1), rule_id);
  fm_cf_rule_t out = FM_STRUCT_INIT(fm_cf_rule_t);
  ASSERT_EQ(fm_sheet_get_cf_rule_at(wb.handle, 0, 1, &out), 0);
  EXPECT_EQ(out.priority, std::numeric_limits<std::int32_t>::max());

  rule.priority = -1;
  rule_id = nullptr;
  EXPECT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &rule, &rule_id),
            static_cast<fm_status_t>(formulon::FormulonErrorCode::kInvalidArgument));
  EXPECT_EQ(rule_id, nullptr);

  std::size_t count = 0U;
  ASSERT_EQ(fm_sheet_get_cf_rule_count(wb.handle, 0, &count), 0);
  EXPECT_EQ(count, 2U);

  // Explicit positive priorities remain usable even when automatic assignment
  // has reached its limit.
  rule.priority = 7;
  ASSERT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &rule, &rule_id), 0) << fm_get_last_error_message();
  EXPECT_EQ(CfRuleIdAt(wb.handle, 0, 2), rule_id);
  ASSERT_EQ(fm_sheet_get_cf_rule_at(wb.handle, 0, 2, &out), 0);
  EXPECT_EQ(out.priority, 7);
}

TEST(FormulonCApiCfMutate, RemoveAtFlattensIndices) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);

  fm_cell_rect_t sqref{0, 0, 0, 0};
  std::vector<std::string> formulas{"A1", "A2", "A3"};
  std::size_t expected_index = 0;
  for (const auto& f : formulas) {
    fm_cf_rule_t rule = FM_STRUCT_INIT(fm_cf_rule_t);
    rule.type = 0;  // Expression
    rule.formula1 = f.c_str();
    rule.ranges = &sqref;
    rule.range_count = 1;
    const char* rule_id = nullptr;
    ASSERT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &rule, &rule_id), 0);
    EXPECT_EQ(CfRuleIdAt(wb.handle, 0, expected_index), rule_id);
    ++expected_index;
  }
  std::size_t count = 0;
  ASSERT_EQ(fm_sheet_get_cf_rule_count(wb.handle, 0, &count), 0);
  ASSERT_EQ(count, 3U);

  ASSERT_EQ(fm_sheet_remove_cf_rule(wb.handle, 0, CfRuleIdAt(wb.handle, 0, 1).c_str()), 0);
  ASSERT_EQ(fm_sheet_get_cf_rule_count(wb.handle, 0, &count), 0);
  EXPECT_EQ(count, 2U);

  // A record's storage belongs to the handle and the next get takes it
  // back, so each rule is read before the following one is fetched.
  fm_cf_rule_t out0 = FM_STRUCT_INIT(fm_cf_rule_t);
  ASSERT_EQ(fm_sheet_get_cf_rule_at(wb.handle, 0, 0, &out0), 0);
  EXPECT_STREQ(out0.formula1, "=A1");
  fm_cf_rule_t out1 = FM_STRUCT_INIT(fm_cf_rule_t);
  ASSERT_EQ(fm_sheet_get_cf_rule_at(wb.handle, 0, 1, &out1), 0);
  EXPECT_STREQ(out1.formula1, "=A3");
}

TEST(FormulonCApiCfMutate, ClearRemovesAllBlocks) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  fm_cell_rect_t sqref{0, 0, 0, 0};
  fm_cf_rule_t rule = FM_STRUCT_INIT(fm_cf_rule_t);
  rule.type = 0;
  std::string f = "TRUE";
  rule.formula1 = f.c_str();
  rule.ranges = &sqref;
  rule.range_count = 1;
  const char* rule_id = nullptr;
  ASSERT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &rule, &rule_id), 0);
  EXPECT_EQ(CfRuleIdAt(wb.handle, 0, 0), rule_id);

  ASSERT_EQ(fm_sheet_clear_cf_rules(wb.handle, 0), 0);
  std::size_t count = 0;
  ASSERT_EQ(fm_sheet_get_cf_rule_count(wb.handle, 0, &count), 0);
  EXPECT_EQ(count, 0U);
}

TEST(FormulonCApiCfMutate, AddsVisualRuleTypesAndPreservesThroughSaveLoad) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  fm_cell_rect_t sqref{0, 0, 0, 0};

  fm_cf_rule_t rule = FM_STRUCT_INIT(fm_cf_rule_t);
  rule.type = 2;  // ColorScale
  rule.ranges = &sqref;
  rule.range_count = 1;
  fm_cfvo_t thresholds[3]{};
  thresholds[0].type = 3;  // Min
  thresholds[0].gte = FM_TRISTATE_TRUE;
  thresholds[1].type = 1;  // Percent
  thresholds[1].value = "50";
  thresholds[1].gte = FM_TRISTATE_TRUE;
  thresholds[2].type = 4;  // Max
  thresholds[2].gte = FM_TRISTATE_TRUE;
  fm_color_t colors[3]{CfRgb(255, 0, 0, 255), CfRgb(255, 255, 0, 255), CfRgb(0, 255, 0, 255)};
  rule.color_scale_thresholds = thresholds;
  rule.color_scale_colors = colors;
  rule.color_scale_count = 3;
  const char* color_rule_id = nullptr;
  ASSERT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &rule, &color_rule_id), 0);
  EXPECT_EQ(CfRuleIdAt(wb.handle, 0, 0), color_rule_id);

  fm_cell_rect_t db_sqref{1, 0, 1, 0};
  fm_cf_rule_t db_rule = FM_STRUCT_INIT(fm_cf_rule_t);
  db_rule.type = 3;  // DataBar
  db_rule.ranges = &db_sqref;
  db_rule.range_count = 1;
  db_rule.has_data_bar = 1;
  db_rule.data_bar_min.type = 3;  // Min
  db_rule.data_bar_min.gte = FM_TRISTATE_TRUE;
  db_rule.data_bar_max.type = 4;  // Max
  db_rule.data_bar_max.gte = FM_TRISTATE_TRUE;
  db_rule.data_bar_fill = CfRgb(99, 142, 198, 255);
  db_rule.data_bar_show_value = FM_TRISTATE_TRUE;
  db_rule.has_data_bar_min_length_pct = 1;
  db_rule.data_bar_min_length_pct = 10;
  db_rule.has_data_bar_max_length_pct = 1;
  db_rule.data_bar_max_length_pct = 90;
  const char* data_bar_rule_id = nullptr;
  ASSERT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &db_rule, &data_bar_rule_id), 0);
  EXPECT_EQ(CfRuleIdAt(wb.handle, 0, 1), data_bar_rule_id);

  fm_cell_rect_t icon_sqref{2, 0, 2, 0};
  fm_cf_rule_t icon_rule = FM_STRUCT_INIT(fm_cf_rule_t);
  icon_rule.type = 4;  // IconSet
  icon_rule.ranges = &icon_sqref;
  icon_rule.range_count = 1;
  icon_rule.has_icon_set = 1;
  icon_rule.icon_set = 0;  // Three_Arrows
  fm_cfvo_t icon_thresholds[2]{};
  icon_thresholds[0].type = 1;  // Percent
  icon_thresholds[0].value = "33";
  icon_thresholds[0].gte = FM_TRISTATE_TRUE;
  icon_thresholds[1].type = 1;  // Percent
  icon_thresholds[1].value = "67";
  icon_thresholds[1].gte = FM_TRISTATE_TRUE;
  icon_rule.icon_set_thresholds = icon_thresholds;
  icon_rule.icon_set_threshold_count = 2;
  icon_rule.icon_set_show_value = FM_TRISTATE_TRUE;
  icon_rule.icon_set_percent = FM_TRISTATE_TRUE;
  const char* icon_rule_id = nullptr;
  ASSERT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &icon_rule, &icon_rule_id), 0);
  EXPECT_EQ(CfRuleIdAt(wb.handle, 0, 2), icon_rule_id);

  const auto& blocks = wb.handle->workbook().sheet(0).conditional_formats();
  ASSERT_EQ(blocks.size(), 3U);
  ASSERT_EQ(blocks[0].rules.size(), 1U);
  ASSERT_TRUE(blocks[0].rules[0].color_scale.has_value());
  ASSERT_EQ(blocks[0].rules[0].color_scale->thresholds.size(), 3U);
  EXPECT_EQ(blocks[0].rules[0].color_scale->thresholds[1].value, "50");
  EXPECT_EQ(blocks[0].rules[0].color_scale->colors[2].g, 255U);
  ASSERT_TRUE(blocks[1].rules[0].data_bar.has_value());
  EXPECT_EQ(blocks[1].rules[0].data_bar->fill.b, 198U);
  ASSERT_TRUE(blocks[2].rules[0].icon_set.has_value());
  EXPECT_EQ(blocks[2].rules[0].icon_set->thresholds[1].value, "67");

  fm_cf_rule_t out_color = FM_STRUCT_INIT(fm_cf_rule_t);
  ASSERT_EQ(fm_sheet_get_cf_rule_at(wb.handle, 0, 0, &out_color), 0);
  ASSERT_EQ(out_color.color_scale_count, 3U);
  ASSERT_NE(out_color.color_scale_thresholds, nullptr);
  ASSERT_NE(out_color.color_scale_colors, nullptr);
  EXPECT_EQ(out_color.color_scale_thresholds[1].type, 1U);
  EXPECT_STREQ(out_color.color_scale_thresholds[1].value, "50");
  EXPECT_EQ(CfG(out_color.color_scale_colors[2]), 255U);

  fm_cf_rule_t out_bar = FM_STRUCT_INIT(fm_cf_rule_t);
  ASSERT_EQ(fm_sheet_get_cf_rule_at(wb.handle, 0, 1, &out_bar), 0);
  EXPECT_EQ(out_bar.has_data_bar, 1);
  EXPECT_EQ(CfB(out_bar.data_bar_fill), 198U);
  EXPECT_EQ(out_bar.data_bar_min_length_pct, 10U);
  EXPECT_EQ(out_bar.data_bar_max_length_pct, 90U);

  fm_cf_rule_t out_icon = FM_STRUCT_INIT(fm_cf_rule_t);
  ASSERT_EQ(fm_sheet_get_cf_rule_at(wb.handle, 0, 2, &out_icon), 0);
  EXPECT_EQ(out_icon.has_icon_set, 1);
  EXPECT_EQ(out_icon.icon_set_threshold_count, 2U);
  ASSERT_NE(out_icon.icon_set_thresholds, nullptr);
  EXPECT_STREQ(out_icon.icon_set_thresholds[1].value, "67");

  BufferGuard saved;
  ASSERT_EQ(fm_workbook_save(wb.handle, FM_WORKBOOK_FORMAT_XLSX, &saved.data, &saved.len), 0);
  ASSERT_GT(saved.len, 0U);

  WorkbookGuard reloaded;
  ASSERT_EQ(fm_workbook_load(saved.data, saved.len, nullptr, &reloaded.handle), 0);
  const auto& reloaded_blocks = reloaded.handle->workbook().sheet(0).conditional_formats();
  ASSERT_EQ(reloaded_blocks.size(), 3U);
  ASSERT_EQ(reloaded_blocks[0].rules.size(), 1U);
  ASSERT_TRUE(reloaded_blocks[0].rules[0].color_scale.has_value());
  EXPECT_EQ(reloaded_blocks[0].rules[0].color_scale->colors[0].r, 255U);
  ASSERT_TRUE(reloaded_blocks[1].rules[0].data_bar.has_value());
  EXPECT_EQ(reloaded_blocks[1].rules[0].data_bar->fill.g, 142U);
  ASSERT_TRUE(reloaded_blocks[2].rules[0].icon_set.has_value());
  EXPECT_EQ(reloaded_blocks[2].rules[0].icon_set->thresholds.size(), 2U);
}

// One leading '=' is accepted and dropped, so the stored rule matches the
// one a reader builds from the saved file.
TEST(FormulonCApiCfMutate, AddRuleStoresFormulasWithoutTheLeadingEquals) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  fm_cell_rect_t sqref{0, 0, 9, 0};
  fm_cf_rule_t rule = FM_STRUCT_INIT(fm_cf_rule_t);
  rule.type = 1;  // CellIs
  rule.has_op = 1;
  rule.op = FM_COMPARISON_OPERATOR_BETWEEN;
  rule.formula1 = "=$B1>100";
  rule.formula2 = "=SUM($C$1:$C$2)";
  rule.ranges = &sqref;
  rule.range_count = 1;
  const char* rule_id = nullptr;
  ASSERT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &rule, &rule_id), 0) << fm_get_last_error_message();

  fm_cfvo_t thresholds[2]{};
  thresholds[0].type = 5;  // Formula
  thresholds[0].value = "=$D$1";
  thresholds[0].gte = FM_TRISTATE_TRUE;
  thresholds[1].type = 4;  // Max
  thresholds[1].gte = FM_TRISTATE_TRUE;
  fm_color_t colors[2]{CfRgb(255, 0, 0, 255), CfRgb(0, 255, 0, 255)};
  fm_cf_rule_t scale = FM_STRUCT_INIT(fm_cf_rule_t);
  scale.type = 2;  // ColorScale
  scale.ranges = &sqref;
  scale.range_count = 1;
  scale.color_scale_thresholds = thresholds;
  scale.color_scale_colors = colors;
  scale.color_scale_count = 2;
  ASSERT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &scale, &rule_id), 0) << fm_get_last_error_message();

  fm_cf_rule_t out = FM_STRUCT_INIT(fm_cf_rule_t);
  ASSERT_EQ(fm_sheet_get_cf_rule_at(wb.handle, 0, 0, &out), 0);
  EXPECT_STREQ(out.formula1, "=$B1>100");
  EXPECT_STREQ(out.formula2, "=SUM($C$1:$C$2)");
  ASSERT_EQ(fm_sheet_get_cf_rule_at(wb.handle, 0, 1, &out), 0);
  ASSERT_EQ(out.color_scale_count, 2U);
  EXPECT_STREQ(out.color_scale_thresholds[0].value, "=$D$1");

  BufferGuard saved;
  ASSERT_EQ(fm_workbook_save(wb.handle, FM_WORKBOOK_FORMAT_XLSX, &saved.data, &saved.len), 0);
  WorkbookGuard reloaded;
  ASSERT_EQ(fm_workbook_load(saved.data, saved.len, nullptr, &reloaded.handle), 0);
  ASSERT_EQ(fm_sheet_get_cf_rule_at(reloaded.handle, 0, 0, &out), 0);
  EXPECT_STREQ(out.formula1, "=$B1>100");
  EXPECT_STREQ(out.formula2, "=SUM($C$1:$C$2)");

  // Only one '=' is the entry marker; a formula that still starts with one
  // after it does not parse.
  rule.formula1 = "==$B1>100";
  EXPECT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &rule, &rule_id),
            static_cast<fm_status_t>(formulon::FormulonErrorCode::kParserUnexpectedToken));
  thresholds[0].value = "=SUM(";
  EXPECT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &scale, &rule_id),
            static_cast<fm_status_t>(formulon::FormulonErrorCode::kParserUnexpectedToken));
}

// A formula threshold reads with a leading `=` and takes either spelling.
TEST(FormulonCApiCfMutate, FormulaThresholdsReadWithALeadingEquals) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  fm_cell_rect_t sqref{0, 0, 9, 0};
  fm_cfvo_t thresholds[2]{};
  thresholds[0].type = 5;  // Formula
  thresholds[0].value = "$D$1";
  thresholds[0].gte = FM_TRISTATE_TRUE;
  thresholds[1].type = 5;  // Formula
  thresholds[1].value = "=$D$2";
  thresholds[1].gte = FM_TRISTATE_TRUE;
  fm_color_t colors[2]{CfRgb(255, 0, 0, 255), CfRgb(0, 255, 0, 255)};
  fm_cf_rule_t scale = FM_STRUCT_INIT(fm_cf_rule_t);
  scale.type = 2;  // ColorScale
  scale.ranges = &sqref;
  scale.range_count = 1;
  scale.color_scale_thresholds = thresholds;
  scale.color_scale_colors = colors;
  scale.color_scale_count = 2;
  const char* rule_id = nullptr;
  ASSERT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &scale, &rule_id), 0) << fm_get_last_error_message();

  BufferGuard saved;
  ASSERT_EQ(fm_workbook_save(wb.handle, FM_WORKBOOK_FORMAT_XLSX, &saved.data, &saved.len), 0);
  WorkbookGuard reloaded;
  ASSERT_EQ(fm_workbook_load(saved.data, saved.len, nullptr, &reloaded.handle), 0);
  for (fm_workbook_t* book : {wb.handle, reloaded.handle}) {
    fm_cf_rule_t out = FM_STRUCT_INIT(fm_cf_rule_t);
    ASSERT_EQ(fm_sheet_get_cf_rule_at(book, 0, 0, &out), 0);
    ASSERT_EQ(out.color_scale_count, 2U);
    EXPECT_STREQ(out.color_scale_thresholds[0].value, "=$D$1");
    EXPECT_STREQ(out.color_scale_thresholds[1].value, "=$D$2");
  }
  // The model keeps the formula without the entry marker.
  const auto& blocks = wb.handle->workbook().sheet(0).conditional_formats();
  ASSERT_TRUE(blocks[0].rules[0].color_scale.has_value());
  EXPECT_EQ(blocks[0].rules[0].color_scale->thresholds[0].value, "$D$1");
  EXPECT_EQ(blocks[0].rules[0].color_scale->thresholds[1].value, "$D$2");
}

// An N-icon set carries exactly N-1 thresholds; the floor is separate.
TEST(FormulonCApiCfMutate, AddRuleRejectsIconThresholdCountsOtherThanIconsMinusOne) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  fm_cell_rect_t sqref{0, 0, 4, 0};
  fm_cfvo_t thresholds[4]{};
  for (fm_cfvo_t& t : thresholds) {
    t.type = 1;  // Percent
    t.value = "50";
    t.gte = FM_TRISTATE_TRUE;
  }
  fm_cf_rule_t rule = FM_STRUCT_INIT(fm_cf_rule_t);
  rule.type = 4;  // IconSet
  rule.ranges = &sqref;
  rule.range_count = 1;
  rule.has_icon_set = 1;
  rule.icon_set = 0;  // Three_Arrows
  rule.icon_set_thresholds = thresholds;
  const char* rule_id = nullptr;
  for (std::uint32_t count : {0U, 1U, 3U, 4U}) {
    rule.icon_set_threshold_count = count;
    EXPECT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &rule, &rule_id),
              static_cast<fm_status_t>(formulon::FormulonErrorCode::kInvalidArgument))
        << "count=" << count;
  }
  rule.icon_set_threshold_count = 2;
  EXPECT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &rule, &rule_id), 0) << fm_get_last_error_message();
  rule.icon_set = 8;  // Four_Arrows
  EXPECT_NE(fm_sheet_add_cf_rule(wb.handle, 0, &rule, &rule_id), 0);
  rule.icon_set_threshold_count = 3;
  EXPECT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &rule, &rule_id), 0) << fm_get_last_error_message();
  rule.icon_set = 16;  // Five_Quarters
  rule.icon_set_threshold_count = 4;
  EXPECT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &rule, &rule_id), 0) << fm_get_last_error_message();
  std::size_t count = 0;
  ASSERT_EQ(fm_sheet_get_cf_rule_count(wb.handle, 0, &count), 0);
  EXPECT_EQ(count, 3U);
}

// The icon set table is in `ST_IconSetType` order: the ECMA-376 sets, the
// x14-only sets, then `NO_ICONS`, which only a custom icon level names.
TEST(FormulonCApiCfMutate, IconSetNameOrdinalsFollowTheSchemaOrder) {
  EXPECT_EQ(FM_ICON_SET_NAME_THREE_ARROWS, 0);
  EXPECT_EQ(FM_ICON_SET_NAME_THREE_ARROWS_GRAY, 1);
  EXPECT_EQ(FM_ICON_SET_NAME_THREE_FLAGS, 2);
  EXPECT_EQ(FM_ICON_SET_NAME_THREE_TRAFFIC_LIGHTS_1, 3);
  EXPECT_EQ(FM_ICON_SET_NAME_THREE_TRAFFIC_LIGHTS_2, 4);
  EXPECT_EQ(FM_ICON_SET_NAME_THREE_SIGNS, 5);
  EXPECT_EQ(FM_ICON_SET_NAME_THREE_SYMBOLS, 6);
  EXPECT_EQ(FM_ICON_SET_NAME_THREE_SYMBOLS_2, 7);
  EXPECT_EQ(FM_ICON_SET_NAME_FOUR_ARROWS, 8);
  EXPECT_EQ(FM_ICON_SET_NAME_FOUR_ARROWS_GRAY, 9);
  EXPECT_EQ(FM_ICON_SET_NAME_FOUR_RED_TO_BLACK, 10);
  EXPECT_EQ(FM_ICON_SET_NAME_FOUR_RATING, 11);
  EXPECT_EQ(FM_ICON_SET_NAME_FOUR_TRAFFIC_LIGHTS, 12);
  EXPECT_EQ(FM_ICON_SET_NAME_FIVE_ARROWS, 13);
  EXPECT_EQ(FM_ICON_SET_NAME_FIVE_ARROWS_GRAY, 14);
  EXPECT_EQ(FM_ICON_SET_NAME_FIVE_RATING, 15);
  EXPECT_EQ(FM_ICON_SET_NAME_FIVE_QUARTERS, 16);
  EXPECT_EQ(FM_ICON_SET_NAME_THREE_STARS, 17);
  EXPECT_EQ(FM_ICON_SET_NAME_THREE_TRIANGLES, 18);
  EXPECT_EQ(FM_ICON_SET_NAME_FIVE_BOXES, 19);
  EXPECT_EQ(FM_ICON_SET_NAME_NO_ICONS, 20);
}

// A rule draws any set through Five_Boxes: the x14-only sets read back as set
// and survive both writers.
TEST(FormulonCApiCfMutate, RuleDrawsAnX14OnlyIconSet) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  fm_cell_rect_t sqref{0, 0, 9, 0};
  fm_cfvo_t thresholds[4]{};
  for (fm_cfvo_t& t : thresholds) {
    t.type = 1;  // Percent
    t.value = "50";
    t.gte = FM_TRISTATE_TRUE;
  }
  const struct {
    int32_t name;
    std::uint32_t threshold_count;
  } kCases[] = {
      {FM_ICON_SET_NAME_THREE_STARS, 2U}, {FM_ICON_SET_NAME_THREE_TRIANGLES, 2U}, {FM_ICON_SET_NAME_FIVE_BOXES, 4U}};
  for (const auto& c : kCases) {
    fm_cf_rule_t rule = FM_STRUCT_INIT(fm_cf_rule_t);
    rule.type = 4;  // IconSet
    rule.ranges = &sqref;
    rule.range_count = 1;
    rule.has_icon_set = 1;
    rule.icon_set = c.name;
    rule.icon_set_thresholds = thresholds;
    rule.icon_set_threshold_count = c.threshold_count;
    const char* rule_id = nullptr;
    ASSERT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &rule, &rule_id), 0) << c.name << ": " << fm_get_last_error_message();
  }
  for (std::size_t i = 0; i < std::size(kCases); ++i) {
    fm_cf_rule_t out = FM_STRUCT_INIT(fm_cf_rule_t);
    ASSERT_EQ(fm_sheet_get_cf_rule_at(wb.handle, 0, i, &out), 0);
    EXPECT_EQ(out.icon_set, kCases[i].name) << "rule=" << i;
  }
  for (std::int32_t format :
       {static_cast<std::int32_t>(FM_WORKBOOK_FORMAT_XLSX), static_cast<std::int32_t>(FM_WORKBOOK_FORMAT_XLSB)}) {
    BufferGuard saved;
    ASSERT_EQ(fm_workbook_save(wb.handle, format, &saved.data, &saved.len), 0)
        << "format=" << format << ": " << fm_get_last_error_message();
    WorkbookGuard reloaded;
    ASSERT_EQ(fm_workbook_load(saved.data, saved.len, nullptr, &reloaded.handle), 0);
    std::size_t count = 0;
    ASSERT_EQ(fm_sheet_get_cf_rule_count(reloaded.handle, 0, &count), 0);
    ASSERT_EQ(count, std::size(kCases)) << "format=" << format;
    for (std::size_t i = 0; i < count; ++i) {
      fm_cf_rule_t out = FM_STRUCT_INIT(fm_cf_rule_t);
      ASSERT_EQ(fm_sheet_get_cf_rule_at(reloaded.handle, 0, i, &out), 0);
      EXPECT_EQ(out.icon_set, kCases[i].name) << "format=" << format << " rule=" << i;
    }
  }
}

// `NO_ICONS` is only a custom level's icon, and the table ends there: as a rule's
// set both are refused, by the add and by the patch, and nothing changes.
TEST(FormulonCApiCfMutate, RuleRefusesNoIconsAndASetPastTheTable) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  fm_cell_rect_t sqref{0, 0, 9, 0};
  fm_cfvo_t thresholds[2]{};
  for (fm_cfvo_t& t : thresholds) {
    t.type = 1;  // Percent
    t.value = "50";
    t.gte = FM_TRISTATE_TRUE;
  }
  fm_cf_rule_t rule = FM_STRUCT_INIT(fm_cf_rule_t);
  rule.type = 4;  // IconSet
  rule.ranges = &sqref;
  rule.range_count = 1;
  rule.has_icon_set = 1;
  rule.icon_set_thresholds = thresholds;
  rule.icon_set_threshold_count = 2U;
  for (int32_t name :
       {static_cast<int32_t>(FM_ICON_SET_NAME_NO_ICONS), static_cast<int32_t>(FM_ICON_SET_NAME_NO_ICONS) + 1}) {
    rule.icon_set = name;
    const char* rule_id = nullptr;
    EXPECT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &rule, &rule_id),
              static_cast<fm_status_t>(formulon::FormulonErrorCode::kInvalidArgument))
        << name;
  }
  std::size_t count = 0;
  ASSERT_EQ(fm_sheet_get_cf_rule_count(wb.handle, 0, &count), 0);
  ASSERT_EQ(count, 0U);

  rule.icon_set = FM_ICON_SET_NAME_THREE_STARS;
  const char* rule_id = nullptr;
  ASSERT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &rule, &rule_id), 0) << fm_get_last_error_message();
  const std::string id = rule_id;
  fm_cf_rule_patch_t patch = FM_STRUCT_INIT(fm_cf_rule_patch_t);
  patch.icon_set.name_op = FM_PATCH_OP_SET;
  patch.icon_set.name = FM_ICON_SET_NAME_NO_ICONS;
  EXPECT_EQ(fm_sheet_update_cf_rule(wb.handle, 0, id.c_str(), &patch),
            static_cast<fm_status_t>(formulon::FormulonErrorCode::kInvalidArgument));
  fm_cf_rule_t out = FM_STRUCT_INIT(fm_cf_rule_t);
  int32_t present = 0;
  ASSERT_EQ(fm_sheet_get_cf_rule(wb.handle, 0, id.c_str(), &present, &out), 0);
  ASSERT_EQ(present, 1);
  EXPECT_EQ(out.icon_set, FM_ICON_SET_NAME_THREE_STARS);

  patch.icon_set.name = FM_ICON_SET_NAME_THREE_TRIANGLES;
  ASSERT_EQ(fm_sheet_update_cf_rule(wb.handle, 0, id.c_str(), &patch), 0) << fm_get_last_error_message();
  ASSERT_EQ(fm_sheet_get_cf_rule(wb.handle, 0, id.c_str(), &present, &out), 0);
  EXPECT_EQ(out.icon_set, FM_ICON_SET_NAME_THREE_TRIANGLES);
}

// Text, blanks, errors and timePeriod rules authored without a formula carry
// the one Excel stores, anchored at the top-left corner of the sqref bounding box.
TEST(FormulonCApiCfMutate, AddRuleDerivesExcelsFormulaForSideFieldRules) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  // B2:B10 and D5; the anchor is B2, the bounding box's top-left.
  fm_cell_rect_t ranges[2]{{1, 1, 9, 1}, {4, 3, 4, 3}};
  struct Case {
    std::uint8_t type;
    const char* text;
    int time_period;
    const char* formula1;
    const char* expected;
  };
  const Case cases[] = {
      {7, "ab", -1, nullptr, "NOT(ISERROR(SEARCH(\"ab\",B2)))"},
      {8, "q\"r", -1, nullptr, "ISERROR(SEARCH(\"q\"\"r\",B2))"},
      {9, "x", -1, nullptr, "LEFT(B2,LEN(\"x\"))=\"x\""},
      {10, "y", -1, nullptr, "RIGHT(B2,LEN(\"y\"))=\"y\""},
      {11, nullptr, -1, nullptr, "LEN(TRIM(B2))=0"},
      {12, nullptr, -1, nullptr, "LEN(TRIM(B2))>0"},
      {13, nullptr, -1, nullptr, "ISERROR(B2)"},
      {14, nullptr, -1, nullptr, "NOT(ISERROR(B2))"},
      {15, nullptr, FM_DATE_PERIOD_YESTERDAY, nullptr, "FLOOR(B2,1)=TODAY()-1"},
      {15, nullptr, FM_DATE_PERIOD_LAST_MONTH, nullptr,
       "AND(MONTH(B2)=MONTH(EDATE(TODAY(),0-1)),YEAR(B2)=YEAR(EDATE(TODAY(),0-1)))"},
      // A caller-supplied formula is kept.
      {11, nullptr, -1, "=ISBLANK(B2)", "ISBLANK(B2)"},
  };
  for (const Case& c : cases) {
    fm_cf_rule_t rule = FM_STRUCT_INIT(fm_cf_rule_t);
    rule.type = c.type;
    rule.text = c.text;
    rule.formula1 = c.formula1;
    if (c.time_period >= 0) {
      rule.has_time_period = 1;
      rule.time_period = static_cast<std::uint8_t>(c.time_period);
    }
    rule.ranges = ranges;
    rule.range_count = 2;
    const char* rule_id = nullptr;
    ASSERT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &rule, &rule_id), 0) << fm_get_last_error_message();
    fm_cf_rule_t out = FM_STRUCT_INIT(fm_cf_rule_t);
    int32_t present = 0;
    ASSERT_EQ(fm_sheet_get_cf_rule(wb.handle, 0, rule_id, &present, &out), 0);
    ASSERT_EQ(present, 1);
    ASSERT_NE(out.formula1, nullptr) << "type=" << static_cast<int>(c.type);
    EXPECT_EQ(std::string(out.formula1), std::string("=") + c.expected);
  }

  // Both writers carry the derived formulas, and readers return them unchanged.
  for (std::int32_t format :
       {static_cast<std::int32_t>(FM_WORKBOOK_FORMAT_XLSX), static_cast<std::int32_t>(FM_WORKBOOK_FORMAT_XLSB)}) {
    BufferGuard saved;
    ASSERT_EQ(fm_workbook_save(wb.handle, format, &saved.data, &saved.len), 0)
        << "format=" << format << ": " << fm_get_last_error_message();
    WorkbookGuard reloaded;
    ASSERT_EQ(fm_workbook_load(saved.data, saved.len, nullptr, &reloaded.handle), 0);
    std::size_t count = 0;
    ASSERT_EQ(fm_sheet_get_cf_rule_count(reloaded.handle, 0, &count), 0);
    ASSERT_EQ(count, std::size(cases));
    for (std::size_t i = 0; i < count; ++i) {
      fm_cf_rule_t out = FM_STRUCT_INIT(fm_cf_rule_t);
      ASSERT_EQ(fm_sheet_get_cf_rule_at(reloaded.handle, 0, i, &out), 0);
      ASSERT_NE(out.formula1, nullptr) << "format=" << format << " rule=" << i;
      EXPECT_EQ(std::string(out.formula1), std::string("=") + cases[i].expected)
          << "format=" << format << " rule=" << i;
    }
  }
}

// The CF time period table is in `ST_TimePeriod` order.
TEST(FormulonCApiCfMutate, DatePeriodOrdinalsFollowTheSchemaOrder) {
  EXPECT_EQ(FM_DATE_PERIOD_TODAY, 0);
  EXPECT_EQ(FM_DATE_PERIOD_YESTERDAY, 1);
  EXPECT_EQ(FM_DATE_PERIOD_TOMORROW, 2);
  EXPECT_EQ(FM_DATE_PERIOD_LAST_7_DAYS, 3);
  EXPECT_EQ(FM_DATE_PERIOD_THIS_MONTH, 4);
  EXPECT_EQ(FM_DATE_PERIOD_LAST_MONTH, 5);
  EXPECT_EQ(FM_DATE_PERIOD_NEXT_MONTH, 6);
  EXPECT_EQ(FM_DATE_PERIOD_THIS_WEEK, 7);
  EXPECT_EQ(FM_DATE_PERIOD_LAST_WEEK, 8);
  EXPECT_EQ(FM_DATE_PERIOD_NEXT_WEEK, 9);
}

// The anchor is the bounding box's top-left, not the first range's.
TEST(FormulonCApiCfMutate, DerivedFormulaAnchorsAtSqrefBoundingBox) {
  const fm_cell_rect_t d5_then_b2[2]{{4, 3, 5, 3}, {1, 1, 2, 1}};
  const fm_cell_rect_t b5_then_d2[2]{{4, 1, 5, 1}, {1, 3, 2, 3}};
  for (const fm_cell_rect_t* ranges : {d5_then_b2, b5_then_d2}) {
    WorkbookGuard wb;
    ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
    fm_cf_rule_t rule = FM_STRUCT_INIT(fm_cf_rule_t);
    rule.type = 7;
    rule.text = "x";
    rule.ranges = ranges;
    rule.range_count = 2;
    const char* rule_id = nullptr;
    ASSERT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &rule, &rule_id), 0) << fm_get_last_error_message();
    fm_cf_rule_t out = FM_STRUCT_INIT(fm_cf_rule_t);
    int32_t present = 0;
    ASSERT_EQ(fm_sheet_get_cf_rule(wb.handle, 0, rule_id, &present, &out), 0);
    ASSERT_EQ(present, 1);
    ASSERT_NE(out.formula1, nullptr);
    EXPECT_STREQ(out.formula1, "=NOT(ISERROR(SEARCH(\"x\",B2)))");
  }
}

namespace {

fm_cf_rule_t ReadRule(const WorkbookGuard& wb, std::size_t index) {
  fm_cf_rule_t out = FM_STRUCT_INIT(fm_cf_rule_t);
  EXPECT_EQ(fm_sheet_get_cf_rule_at(wb.handle, 0, index, &out), 0) << fm_get_last_error_message();
  return out;
}

// Adds a rule over `range` and returns its id.
std::string AddRule(const WorkbookGuard& wb, fm_cf_rule_t rule, const fm_cell_rect_t* range) {
  rule.ranges = range;
  rule.range_count = 1;
  const char* rule_id = nullptr;
  EXPECT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &rule, &rule_id), 0) << fm_get_last_error_message();
  return rule_id;
}

fm_cf_rule_t CellIsRule(const char* formula) {
  fm_cf_rule_t rule = FM_STRUCT_INIT(fm_cf_rule_t);
  rule.type = 1;  // CellIs
  rule.has_op = 1;
  rule.op = FM_COMPARISON_OPERATOR_GREATER_THAN;
  rule.formula1 = formula;
  return rule;
}

}  // namespace

TEST(FormulonCApiCfMutate, UpdateMergesIntoTheRuleAndKeepsIdAndPosition) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  SeedDxfs(wb.handle, 2);
  const fm_cell_rect_t a1_a10{0, 0, 9, 0};
  fm_cf_rule_t first = CellIsRule("50");
  first.has_dxf_index = 1;
  first.dxf_index = 1;
  first.stop_if_true = 1;
  ASSERT_FALSE(AddRule(wb, first, &a1_a10).empty());
  ASSERT_FALSE(AddRule(wb, CellIsRule("7"), &a1_a10).empty());
  const std::string id = ReadRule(wb, 0).id;
  const std::int32_t priority = ReadRule(wb, 0).priority;

  fm_cf_rule_patch_t patch = FM_STRUCT_INIT(fm_cf_rule_patch_t);
  patch.formula1_op = FM_PATCH_OP_SET;
  patch.formula1 = "=60";
  patch.op_op = FM_PATCH_OP_SET;
  patch.op = FM_COMPARISON_OPERATOR_LESS_THAN;
  ASSERT_EQ(fm_sheet_update_cf_rule(wb.handle, 0, CfRuleIdAt(wb.handle, 0, 0).c_str(), &patch), 0)
      << fm_get_last_error_message();

  const fm_cf_rule_t out = ReadRule(wb, 0);
  EXPECT_STREQ(out.id, id.c_str());
  EXPECT_EQ(out.priority, priority);
  EXPECT_STREQ(out.formula1, "=60");
  EXPECT_EQ(out.op, FM_COMPARISON_OPERATOR_LESS_THAN);
  EXPECT_EQ(out.has_dxf_index, 1);
  EXPECT_EQ(out.dxf_index, 1U);
  EXPECT_EQ(out.stop_if_true, 1);
  EXPECT_STREQ(ReadRule(wb, 1).formula1, "=7");
  std::size_t count = 0;
  ASSERT_EQ(fm_sheet_get_cf_rule_count(wb.handle, 0, &count), 0);
  EXPECT_EQ(count, 2U);
}

TEST(FormulonCApiCfMutate, UpdateClearsDxfIndexAndAcceptsAnEmptyPatch) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  SeedDxfs(wb.handle, 1);
  const fm_cell_rect_t range{0, 0, 4, 0};
  fm_cf_rule_t rule = CellIsRule("1");
  rule.has_dxf_index = 1;
  ASSERT_FALSE(AddRule(wb, rule, &range).empty());

  fm_cf_rule_patch_t none = FM_STRUCT_INIT(fm_cf_rule_patch_t);
  ASSERT_EQ(fm_sheet_update_cf_rule(wb.handle, 0, CfRuleIdAt(wb.handle, 0, 0).c_str(), &none), 0);
  EXPECT_EQ(ReadRule(wb, 0).has_dxf_index, 1);

  fm_cf_rule_patch_t clear = FM_STRUCT_INIT(fm_cf_rule_patch_t);
  clear.dxf_index_op = FM_PATCH_OP_CLEAR;
  ASSERT_EQ(fm_sheet_update_cf_rule(wb.handle, 0, CfRuleIdAt(wb.handle, 0, 0).c_str(), &clear), 0);
  EXPECT_EQ(ReadRule(wb, 0).has_dxf_index, 0);

  fm_cf_rule_patch_t past = FM_STRUCT_INIT(fm_cf_rule_patch_t);
  past.dxf_index_op = FM_PATCH_OP_SET;
  past.dxf_index = 5;
  EXPECT_EQ(fm_sheet_update_cf_rule(wb.handle, 0, CfRuleIdAt(wb.handle, 0, 0).c_str(), &past),
            FM_STATUS_INDEX_OUT_OF_RANGE);
  EXPECT_EQ(ReadRule(wb, 0).has_dxf_index, 0);
}

TEST(FormulonCApiCfMutate, UpdateRefusesFieldsTheRuleTypeDoesNotUseAndChangesNothing) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  const fm_cell_rect_t range{0, 0, 4, 0};
  ASSERT_FALSE(AddRule(wb, CellIsRule("1"), &range).empty());

  fm_cf_rule_patch_t patch = FM_STRUCT_INIT(fm_cf_rule_patch_t);
  patch.formula1_op = FM_PATCH_OP_SET;
  patch.formula1 = "=2";
  patch.rank_op = FM_PATCH_OP_SET;  // a Top10 field
  patch.rank = 3;
  EXPECT_EQ(fm_sheet_update_cf_rule(wb.handle, 0, CfRuleIdAt(wb.handle, 0, 0).c_str(), &patch),
            FM_STATUS_INVALID_ARGUMENT);
  EXPECT_STREQ(ReadRule(wb, 0).formula1, "=1");

  fm_cf_rule_patch_t not_clearable = FM_STRUCT_INIT(fm_cf_rule_patch_t);
  not_clearable.op_op = FM_PATCH_OP_CLEAR;
  EXPECT_EQ(fm_sheet_update_cf_rule(wb.handle, 0, CfRuleIdAt(wb.handle, 0, 0).c_str(), &not_clearable),
            FM_STATUS_INVALID_ARGUMENT);
  EXPECT_STREQ(fm_get_last_error_message(), "op must not be null");
  EXPECT_STREQ(fm_get_last_error_context(), "op_op=1");

  fm_cf_rule_patch_t bad_op = FM_STRUCT_INIT(fm_cf_rule_patch_t);
  bad_op.priority_op = static_cast<fm_patch_op_t>(3);
  EXPECT_EQ(fm_sheet_update_cf_rule(wb.handle, 0, CfRuleIdAt(wb.handle, 0, 0).c_str(), &bad_op),
            FM_STATUS_INVALID_ARGUMENT);
  EXPECT_STREQ(fm_get_last_error_message(), "priority_op is not a patch op");
  EXPECT_STREQ(fm_get_last_error_context(), "priority_op=3");

  fm_cf_rule_patch_t null_text = FM_STRUCT_INIT(fm_cf_rule_patch_t);
  null_text.formula1_op = FM_PATCH_OP_SET;
  null_text.formula1 = nullptr;
  EXPECT_EQ(fm_sheet_update_cf_rule(wb.handle, 0, CfRuleIdAt(wb.handle, 0, 0).c_str(), &null_text),
            FM_STATUS_BINDING_NULL_POINTER);
}

TEST(FormulonCApiCfMutate, UpdateReportsMissingTargetsByStatus) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  const fm_cell_rect_t range{0, 0, 4, 0};
  ASSERT_FALSE(AddRule(wb, CellIsRule("1"), &range).empty());
  fm_cf_rule_patch_t patch = FM_STRUCT_INIT(fm_cf_rule_patch_t);

  EXPECT_EQ(fm_sheet_update_cf_rule(wb.handle, 0, "{00000000-0000-0000-0000-000000000000}", &patch),
            FM_STATUS_NOT_FOUND);
  EXPECT_EQ(fm_sheet_update_cf_rule(wb.handle, 0, "", &patch), FM_STATUS_NOT_FOUND);
  EXPECT_EQ(fm_sheet_update_cf_rule(wb.handle, 9, "{00000000-0000-0000-0000-000000000000}", &patch),
            FM_STATUS_SHEET_INDEX_OUT_OF_RANGE);
  EXPECT_EQ(fm_sheet_update_cf_rule(wb.handle, 0, CfRuleIdAt(wb.handle, 0, 0).c_str(), nullptr),
            FM_STATUS_BINDING_NULL_POINTER);
  EXPECT_EQ(fm_sheet_update_cf_rule(nullptr, 0, "{00000000-0000-0000-0000-000000000000}", &patch),
            FM_STATUS_BINDING_NULL_POINTER);

  fm_cf_rule_patch_t null_ranges = FM_STRUCT_INIT(fm_cf_rule_patch_t);
  null_ranges.ranges_op = FM_PATCH_OP_SET;
  null_ranges.range_count = 1;
  EXPECT_EQ(fm_sheet_update_cf_rule(wb.handle, 0, CfRuleIdAt(wb.handle, 0, 0).c_str(), &null_ranges),
            FM_STATUS_BINDING_NULL_POINTER);
}

TEST(FormulonCApiCfMutate, UpdateRederivesTheFormulaOfATextRule) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  const fm_cell_rect_t b2_b5{1, 1, 4, 1};
  fm_cf_rule_t rule = FM_STRUCT_INIT(fm_cf_rule_t);
  rule.type = 7;  // ContainsText
  rule.text = "ab";
  ASSERT_FALSE(AddRule(wb, rule, &b2_b5).empty());
  EXPECT_STREQ(ReadRule(wb, 0).formula1, "=NOT(ISERROR(SEARCH(\"ab\",B2)))");

  fm_cf_rule_patch_t patch = FM_STRUCT_INIT(fm_cf_rule_patch_t);
  patch.text_op = FM_PATCH_OP_SET;
  patch.text = "cd";
  ASSERT_EQ(fm_sheet_update_cf_rule(wb.handle, 0, CfRuleIdAt(wb.handle, 0, 0).c_str(), &patch), 0)
      << fm_get_last_error_message();
  EXPECT_STREQ(ReadRule(wb, 0).formula1, "=NOT(ISERROR(SEARCH(\"cd\",B2)))");

  const fm_cell_rect_t d4_d6{3, 3, 5, 3};
  fm_cf_rule_patch_t move = FM_STRUCT_INIT(fm_cf_rule_patch_t);
  move.ranges_op = FM_PATCH_OP_SET;
  move.ranges = &d4_d6;
  move.range_count = 1;
  ASSERT_EQ(fm_sheet_update_cf_rule(wb.handle, 0, CfRuleIdAt(wb.handle, 0, 0).c_str(), &move), 0);
  const fm_cf_rule_t out = ReadRule(wb, 0);
  EXPECT_STREQ(out.formula1, "=NOT(ISERROR(SEARCH(\"cd\",D4)))");
  ASSERT_EQ(out.range_count, 1U);
  EXPECT_EQ(out.ranges[0].first_row, 3U);
  EXPECT_EQ(out.ranges[0].last_row, 5U);

  fm_cf_rule_patch_t empty_ranges = FM_STRUCT_INIT(fm_cf_rule_patch_t);
  empty_ranges.ranges_op = FM_PATCH_OP_SET;
  EXPECT_EQ(fm_sheet_update_cf_rule(wb.handle, 0, CfRuleIdAt(wb.handle, 0, 0).c_str(), &empty_ranges),
            FM_STATUS_INVALID_ARGUMENT);
}

TEST(FormulonCApiCfMutate, UpdateOfOneRuleInASharedBlockKeepsTheFlattenedOrder) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  formulon::cf::ConditionalFormat block;
  block.sqref = {MakeRange(0, 0, 4, 0)};
  for (int i = 0; i < 3; ++i) {
    formulon::cf::CFRule rule;
    rule.type = formulon::cf::RuleType::Expression;
    rule.priority = i + 1;
    rule.formula1 = std::to_string(i + 1) + ">0";
    block.rules.push_back(rule);
  }
  wb.handle->workbook().sheet(0).mutable_conditional_formats().push_back(block);

  const fm_cell_rect_t moved{0, 2, 4, 2};
  fm_cf_rule_patch_t patch = FM_STRUCT_INIT(fm_cf_rule_patch_t);
  patch.ranges_op = FM_PATCH_OP_SET;
  patch.ranges = &moved;
  patch.range_count = 1;
  ASSERT_EQ(fm_sheet_update_cf_rule(wb.handle, 0, CfRuleIdAt(wb.handle, 0, 1).c_str(), &patch), 0)
      << fm_get_last_error_message();

  std::size_t count = 0;
  ASSERT_EQ(fm_sheet_get_cf_rule_count(wb.handle, 0, &count), 0);
  ASSERT_EQ(count, 3U);
  const fm_cf_rule_t r0 = ReadRule(wb, 0);
  EXPECT_STREQ(r0.formula1, "=1>0");
  EXPECT_EQ(r0.ranges[0].first_col, 0U);
  const fm_cf_rule_t r1 = ReadRule(wb, 1);
  EXPECT_STREQ(r1.formula1, "=2>0");
  EXPECT_EQ(r1.ranges[0].first_col, 2U);
  const fm_cf_rule_t r2 = ReadRule(wb, 2);
  EXPECT_STREQ(r2.formula1, "=3>0");
  EXPECT_EQ(r2.ranges[0].first_col, 0U);
}

TEST(FormulonCApiCfMutate, UpdateMergesDataBarSettingsAndChecksTheMergedBar) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  const fm_cell_rect_t range{0, 0, 9, 0};
  ASSERT_FALSE(AddRule(wb, MakeDataBarRule(&range), &range).empty());

  fm_cf_rule_patch_t patch = FM_STRUCT_INIT(fm_cf_rule_patch_t);
  patch.data_bar.fill_op = FM_PATCH_OP_SET;
  patch.data_bar.fill = CfRgb(1, 2, 3);
  patch.data_bar.gradient_op = FM_PATCH_OP_SET;
  patch.data_bar.gradient = 0;
  ASSERT_EQ(fm_sheet_update_cf_rule(wb.handle, 0, CfRuleIdAt(wb.handle, 0, 0).c_str(), &patch), 0)
      << fm_get_last_error_message();
  fm_cf_rule_t out = ReadRule(wb, 0);
  EXPECT_EQ(CfR(out.data_bar_fill), 1U);
  EXPECT_EQ(CfB(out.data_bar_fill), 3U);
  EXPECT_EQ(out.data_bar_gradient, FM_TRISTATE_FALSE);
  EXPECT_EQ(out.data_bar_min_length_pct, 10U);
  EXPECT_EQ(out.data_bar_max_length_pct, 90U);

  // The merged lengths must stay ordered, and none may pass 100.
  fm_cf_rule_patch_t inverted = FM_STRUCT_INIT(fm_cf_rule_patch_t);
  inverted.data_bar.min_length_pct_op = FM_PATCH_OP_SET;
  inverted.data_bar.min_length_pct = 95;
  EXPECT_EQ(fm_sheet_update_cf_rule(wb.handle, 0, CfRuleIdAt(wb.handle, 0, 0).c_str(), &inverted),
            FM_STATUS_INVALID_ARGUMENT);
  fm_cf_rule_patch_t too_long = FM_STRUCT_INIT(fm_cf_rule_patch_t);
  too_long.data_bar.max_length_pct_op = FM_PATCH_OP_SET;
  too_long.data_bar.max_length_pct = 300;
  EXPECT_EQ(fm_sheet_update_cf_rule(wb.handle, 0, CfRuleIdAt(wb.handle, 0, 0).c_str(), &too_long),
            FM_STATUS_INVALID_ARGUMENT);
  EXPECT_EQ(ReadRule(wb, 0).data_bar_min_length_pct, 10U);
}

TEST(FormulonCApiCfMutate, UpdateColorScaleNeedsMatchingThresholdAndColorCounts) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  const fm_cell_rect_t range{0, 0, 9, 0};
  fm_cf_rule_t scale = FM_STRUCT_INIT(fm_cf_rule_t);
  scale.type = 2;  // ColorScale
  fm_cfvo_t thresholds[2]{};
  thresholds[0].type = 3;  // Min
  thresholds[1].type = 4;  // Max
  fm_color_t colors[2] = {CfRgb(255, 0, 0), CfRgb(0, 255, 0)};
  scale.color_scale_thresholds = thresholds;
  scale.color_scale_colors = colors;
  scale.color_scale_count = 2;
  ASSERT_FALSE(AddRule(wb, scale, &range).empty());

  fm_color_t recolored[2] = {CfRgb(9, 9, 9), CfRgb(8, 8, 8)};
  fm_cf_rule_patch_t colors_only = FM_STRUCT_INIT(fm_cf_rule_patch_t);
  colors_only.color_scale.colors_op = FM_PATCH_OP_SET;
  colors_only.color_scale.colors = recolored;
  colors_only.color_scale.colors_count = 2;
  ASSERT_EQ(fm_sheet_update_cf_rule(wb.handle, 0, CfRuleIdAt(wb.handle, 0, 0).c_str(), &colors_only), 0)
      << fm_get_last_error_message();
  EXPECT_EQ(CfR(ReadRule(wb, 0).color_scale_colors[1]), 8U);

  fm_cf_rule_patch_t three_colors = FM_STRUCT_INIT(fm_cf_rule_patch_t);
  fm_color_t more[3] = {CfRgb(1, 1, 1), CfRgb(2, 2, 2), CfRgb(3, 3, 3)};
  three_colors.color_scale.colors_op = FM_PATCH_OP_SET;
  three_colors.color_scale.colors = more;
  three_colors.color_scale.colors_count = 3;
  EXPECT_EQ(fm_sheet_update_cf_rule(wb.handle, 0, CfRuleIdAt(wb.handle, 0, 0).c_str(), &three_colors),
            FM_STATUS_INVALID_ARGUMENT);
  EXPECT_STREQ(fm_get_last_error_message(), "color_scale must hold as many thresholds as colors");
  EXPECT_STREQ(fm_get_last_error_context(), "color_scale.thresholds=[] count=2 colors=3");
  EXPECT_EQ(ReadRule(wb, 0).color_scale_count, 2U);
}

TEST(FormulonCApiCfMutate, ColorScaleRefusesAutoThresholdsOnAddAndUpdate) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  const fm_cell_rect_t range{0, 0, 9, 0};
  fm_cf_rule_t scale = FM_STRUCT_INIT(fm_cf_rule_t);
  scale.type = 2;  // ColorScale
  scale.ranges = &range;
  scale.range_count = 1;
  fm_cfvo_t thresholds[2]{};
  thresholds[0].type = FM_CF_VALUE_OBJECT_TYPE_AUTO_MIN;
  thresholds[1].type = FM_CF_VALUE_OBJECT_TYPE_MAX;
  fm_color_t colors[2] = {CfRgb(255, 0, 0), CfRgb(0, 255, 0)};
  scale.color_scale_thresholds = thresholds;
  scale.color_scale_colors = colors;
  scale.color_scale_count = 2;
  const char* rule_id = nullptr;
  EXPECT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &scale, &rule_id), FM_STATUS_INVALID_ARGUMENT);
  size_t count = 99;
  ASSERT_EQ(fm_sheet_get_cf_rule_count(wb.handle, 0, &count), 0);
  EXPECT_EQ(count, 0U);

  thresholds[0].type = FM_CF_VALUE_OBJECT_TYPE_MIN;
  ASSERT_FALSE(AddRule(wb, scale, &range).empty());

  fm_cfvo_t auto_max[2]{};
  auto_max[0].type = FM_CF_VALUE_OBJECT_TYPE_MIN;
  auto_max[1].type = FM_CF_VALUE_OBJECT_TYPE_AUTO_MAX;
  fm_cf_rule_patch_t patch = FM_STRUCT_INIT(fm_cf_rule_patch_t);
  patch.color_scale.thresholds_op = FM_PATCH_OP_SET;
  patch.color_scale.thresholds = auto_max;
  patch.color_scale.thresholds_count = 2;
  EXPECT_EQ(fm_sheet_update_cf_rule(wb.handle, 0, CfRuleIdAt(wb.handle, 0, 0).c_str(), &patch),
            FM_STATUS_INVALID_ARGUMENT);
  const fm_cf_rule_t stored = ReadRule(wb, 0);
  ASSERT_EQ(stored.color_scale_count, 2U);
  EXPECT_EQ(stored.color_scale_thresholds[0].type, FM_CF_VALUE_OBJECT_TYPE_MIN);
  EXPECT_EQ(stored.color_scale_thresholds[1].type, FM_CF_VALUE_OBJECT_TYPE_MAX);
}

TEST(FormulonCApiCfMutate, IconSetFloorUpdateRefusesAnAutomaticBound) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  const fm_cell_rect_t range{0, 0, 9, 0};
  fm_cf_rule_t icons = FM_STRUCT_INIT(fm_cf_rule_t);
  icons.type = 4;  // IconSet
  icons.has_icon_set = 1;
  fm_cfvo_t thresholds[2]{};
  thresholds[0].type = FM_CF_VALUE_OBJECT_TYPE_PERCENT;
  thresholds[0].value = "33";
  thresholds[1].type = FM_CF_VALUE_OBJECT_TYPE_PERCENT;
  thresholds[1].value = "67";
  icons.icon_set_thresholds = thresholds;
  icons.icon_set_threshold_count = 2;
  ASSERT_FALSE(AddRule(wb, icons, &range).empty());

  fm_cf_rule_patch_t patch = FM_STRUCT_INIT(fm_cf_rule_patch_t);
  patch.icon_set.floor_op = FM_PATCH_OP_SET;
  patch.icon_set.floor.type = FM_CF_VALUE_OBJECT_TYPE_AUTO_MIN;
  EXPECT_EQ(fm_sheet_update_cf_rule(wb.handle, 0, CfRuleIdAt(wb.handle, 0, 0).c_str(), &patch),
            FM_STATUS_INVALID_ARGUMENT);
  const fm_cf_rule_t stored = ReadRule(wb, 0);
  ASSERT_EQ(stored.has_icon_set_floor, 1);
  EXPECT_EQ(stored.icon_set_floor.type, FM_CF_VALUE_OBJECT_TYPE_PERCENT);
}

TEST(FormulonCApiCfMutate, IconSetAutoThresholdIsKeptButRefusedOnSaveAndUpdate) {
  // A file may carry autoMin on an icon set although entry refuses it: the rule reads back as stored, neither save
  // writes it, and an update validates the merged rule, so even an unrelated patch is refused.
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  formulon::cf::ConditionalFormat block;
  block.sqref = {MakeRange(0, 0, 9, 0)};
  formulon::cf::CFRule rule;
  rule.type = formulon::cf::RuleType::IconSet;
  rule.priority = 1;
  formulon::cf::IconSetSpec icons;
  icons.thresholds = {{formulon::cf::CfvoType::AutoMin, "", true}, {formulon::cf::CfvoType::Percent, "67", true}};
  rule.icon_set = icons;
  block.rules.push_back(rule);
  wb.handle->workbook().sheet(0).mutable_conditional_formats().push_back(block);
  const fm_cf_rule_t loaded = ReadRule(wb, 0);
  ASSERT_EQ(loaded.icon_set_threshold_count, 2U);
  EXPECT_EQ(loaded.icon_set_thresholds[0].type, FM_CF_VALUE_OBJECT_TYPE_AUTO_MIN);

  BufferGuard xlsx;
  EXPECT_NE(fm_workbook_save(wb.handle, FM_WORKBOOK_FORMAT_XLSX, &xlsx.data, &xlsx.len), 0);
  EXPECT_NE(std::string(fm_get_last_error_message())
                .find("XLSX icon set threshold must be a number, percent, percentile, minimum, maximum or formula"),
            std::string::npos)
      << fm_get_last_error_message();

  BufferGuard xlsb;
  EXPECT_NE(fm_workbook_save(wb.handle, FM_WORKBOOK_FORMAT_XLSB, &xlsb.data, &xlsb.len), 0);
  EXPECT_NE(std::string(fm_get_last_error_message())
                .find("XLSB icon set threshold must be a number, percent, percentile, minimum, maximum or formula"),
            std::string::npos)
      << fm_get_last_error_message();

  fm_cf_rule_patch_t patch = FM_STRUCT_INIT(fm_cf_rule_patch_t);
  patch.priority_op = FM_PATCH_OP_SET;
  patch.priority = 40;
  EXPECT_EQ(fm_sheet_update_cf_rule(wb.handle, 0, CfRuleIdAt(wb.handle, 0, 0).c_str(), &patch),
            FM_STATUS_INVALID_ARGUMENT);
  EXPECT_EQ(ReadRule(wb, 0).priority, 1);
}

TEST(FormulonCApiCfMutate, RulesAreReadUpdatedAndRemovedById) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  const fm_cell_rect_t range{0, 0, 4, 0};
  const std::string first = AddRule(wb, CellIsRule("1"), &range);
  const std::string second = AddRule(wb, CellIsRule("2"), &range);
  ASSERT_FALSE(first.empty());
  ASSERT_NE(first, second);

  // The id the add returned names the rule it stored; hex digits match in either case.
  std::string lowered = second;
  for (char& c : lowered) {
    c = static_cast<char>(std::tolower(static_cast<unsigned char>(c)));
  }
  fm_cf_rule_t out = FM_STRUCT_INIT(fm_cf_rule_t);
  int32_t present = 0;
  ASSERT_EQ(fm_sheet_get_cf_rule(wb.handle, 0, lowered.c_str(), &present, &out), 0);
  ASSERT_EQ(present, 1);
  EXPECT_STREQ(out.formula1, "=2");

  fm_cf_rule_patch_t patch = FM_STRUCT_INIT(fm_cf_rule_patch_t);
  patch.priority_op = FM_PATCH_OP_SET;
  patch.priority = 40;
  ASSERT_EQ(fm_sheet_update_cf_rule(wb.handle, 0, second.c_str(), &patch), 0) << fm_get_last_error_message();
  ASSERT_EQ(fm_sheet_get_cf_rule(wb.handle, 0, second.c_str(), &present, &out), 0);
  EXPECT_EQ(out.priority, 40);

  // Removing the first rule leaves the second reachable by its id at a new position.
  ASSERT_EQ(fm_sheet_remove_cf_rule(wb.handle, 0, first.c_str()), 0);
  EXPECT_EQ(CfRuleIdAt(wb.handle, 0, 0), second);
  ASSERT_EQ(fm_sheet_get_cf_rule(wb.handle, 0, first.c_str(), &present, &out), 0);
  EXPECT_EQ(present, 0);
  EXPECT_EQ(out.id, nullptr);
}

TEST(FormulonCApiCfMutate, UnknownRuleIdIsNotFound) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  const fm_cell_rect_t range{0, 0, 4, 0};
  ASSERT_FALSE(AddRule(wb, CellIsRule("1"), &range).empty());

  const char* const unknown = "{00000000-0000-0000-0000-000000000000}";
  fm_cf_rule_t out = FM_STRUCT_INIT(fm_cf_rule_t);
  int32_t present = 1;
  ASSERT_EQ(fm_sheet_get_cf_rule(wb.handle, 0, unknown, &present, &out), 0);
  EXPECT_EQ(present, 0);
  EXPECT_EQ(fm_sheet_remove_cf_rule(wb.handle, 0, unknown), FM_STATUS_NOT_FOUND);
  EXPECT_EQ(fm_sheet_remove_cf_rule(wb.handle, 0, ""), FM_STATUS_NOT_FOUND);
  EXPECT_EQ(fm_sheet_remove_cf_rule(wb.handle, 0, nullptr), FM_STATUS_BINDING_NULL_POINTER);
  EXPECT_EQ(fm_sheet_get_cf_rule(wb.handle, 0, nullptr, &present, &out), FM_STATUS_BINDING_NULL_POINTER);
  EXPECT_EQ(fm_sheet_get_cf_rule(wb.handle, 7, unknown, &present, &out), FM_STATUS_SHEET_INDEX_OUT_OF_RANGE);
  size_t count = 0;
  ASSERT_EQ(fm_sheet_get_cf_rule_count(wb.handle, 0, &count), 0);
  EXPECT_EQ(count, 1U);
}

TEST(FormulonCApiCfvoInclusiveDefault, ZeroInitThresholdIsInclusive) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  const fm_cell_rect_t sqref{0, 0, 0, 0};
  fm_cf_rule_t rule = FM_STRUCT_INIT(fm_cf_rule_t);
  rule.type = 4;  // IconSet
  rule.ranges = &sqref;
  rule.range_count = 1;
  rule.has_icon_set = 1;
  rule.icon_set = FM_ICON_SET_NAME_THREE_ARROWS;
  fm_cfvo_t thresholds[2]{};
  thresholds[0].type = 1;  // Percent
  thresholds[0].value = "33";
  thresholds[1].type = 1;
  thresholds[1].value = "67";
  thresholds[1].gte = FM_TRISTATE_FALSE;
  rule.icon_set_thresholds = thresholds;
  rule.icon_set_threshold_count = 2;
  const char* rule_id = nullptr;
  ASSERT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &rule, &rule_id), 0) << fm_get_last_error_message();

  const auto& spec = *wb.handle->workbook().sheet(0).conditional_formats()[0].rules[0].icon_set;
  EXPECT_TRUE(spec.thresholds[0].gte);
  EXPECT_FALSE(spec.thresholds[1].gte);

  fm_cf_rule_t back = FM_STRUCT_INIT(fm_cf_rule_t);
  int32_t present = 0;
  ASSERT_EQ(fm_sheet_get_cf_rule(wb.handle, 0, rule_id, &present, &back), 0);
  ASSERT_EQ(present, 1);
  ASSERT_EQ(back.icon_set_threshold_count, 2U);
  EXPECT_EQ(back.icon_set_thresholds[0].gte, FM_TRISTATE_TRUE);
  EXPECT_EQ(back.icon_set_thresholds[1].gte, FM_TRISTATE_FALSE);
}

TEST(FormulonCApiCfIconSetField, MatchAndRuleUseIconSet) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  const fm_cell_rect_t sqref{0, 0, 0, 0};
  fm_cf_rule_t rule = FM_STRUCT_INIT(fm_cf_rule_t);
  rule.type = 4;  // IconSet
  rule.ranges = &sqref;
  rule.range_count = 1;
  rule.has_icon_set = 1;
  rule.icon_set = FM_ICON_SET_NAME_FOUR_ARROWS;
  fm_cfvo_t thresholds[3]{};
  for (fm_cfvo_t& t : thresholds) {
    t.type = 1;  // Percent
    t.value = "50";
  }
  rule.icon_set_thresholds = thresholds;
  rule.icon_set_threshold_count = 3;
  const char* rule_id = nullptr;
  ASSERT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &rule, &rule_id), 0) << fm_get_last_error_message();

  fm_cf_rule_t back = FM_STRUCT_INIT(fm_cf_rule_t);
  int32_t present = 0;
  ASSERT_EQ(fm_sheet_get_cf_rule(wb.handle, 0, rule_id, &present, &back), 0);
  EXPECT_EQ(back.icon_set, FM_ICON_SET_NAME_FOUR_ARROWS);

  fm_cf_rule_patch_t patch = FM_STRUCT_INIT(fm_cf_rule_patch_t);
  patch.icon_set.name_op = FM_PATCH_OP_SET;
  patch.icon_set.name = FM_ICON_SET_NAME_THREE_FLAGS;
  patch.icon_set.thresholds_op = FM_PATCH_OP_SET;
  patch.icon_set.thresholds = thresholds;
  patch.icon_set.thresholds_count = 2;
  ASSERT_EQ(fm_sheet_update_cf_rule(wb.handle, 0, rule_id, &patch), 0) << fm_get_last_error_message();
  ASSERT_EQ(fm_sheet_get_cf_rule(wb.handle, 0, rule_id, &present, &back), 0);
  EXPECT_EQ(back.icon_set, FM_ICON_SET_NAME_THREE_FLAGS);
}

// A text rule's `text` is only the dialog operand: a file that omits it reads
// back NULL and one that writes `text=""` reads back "", in both formats.
TEST(FormulonCApiCfMutate, LoadedTextRuleReportsAbsentAndEmptyText) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  fm_cell_rect_t range{0, 0, 3, 0};
  const char* texts[] = {nullptr, "", "x"};
  for (const char* text : texts) {
    fm_cf_rule_t rule = FM_STRUCT_INIT(fm_cf_rule_t);
    rule.type = 7;
    // A text rule without text cannot be authored; the first one drops its text in the model, as a file can carry it.
    rule.text = text == nullptr ? "z" : text;
    rule.formula1 = "=NOT(ISERROR(SEARCH(\"y\",A1)))";
    rule.ranges = &range;
    rule.range_count = 1;
    const char* rule_id = nullptr;
    ASSERT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &rule, &rule_id), 0) << fm_get_last_error_message();
  }
  wb.handle->workbook().sheet(0).mutable_conditional_formats()[0].rules[0].text.reset();
  for (std::int32_t format :
       {static_cast<std::int32_t>(FM_WORKBOOK_FORMAT_XLSX), static_cast<std::int32_t>(FM_WORKBOOK_FORMAT_XLSB)}) {
    BufferGuard saved;
    ASSERT_EQ(fm_workbook_save(wb.handle, format, &saved.data, &saved.len), 0) << fm_get_last_error_message();
    WorkbookGuard reloaded;
    ASSERT_EQ(fm_workbook_load(saved.data, saved.len, nullptr, &reloaded.handle), 0);
    std::size_t count = 0;
    ASSERT_EQ(fm_sheet_get_cf_rule_count(reloaded.handle, 0, &count), 0);
    ASSERT_EQ(count, 3U);
    for (std::size_t i = 0; i < count; ++i) {
      fm_cf_rule_t out = FM_STRUCT_INIT(fm_cf_rule_t);
      ASSERT_EQ(fm_sheet_get_cf_rule_at(reloaded.handle, 0, i, &out), 0);
      if (texts[i] == nullptr) {
        EXPECT_EQ(out.text, nullptr) << "format=" << format << " rule=" << i;
      } else {
        ASSERT_NE(out.text, nullptr) << "format=" << format << " rule=" << i;
        EXPECT_STREQ(out.text, texts[i]) << "format=" << format << " rule=" << i;
      }
    }
  }
}

// The add path stores the sqref as given: tiling pieces stay separate and the order is not sorted.
TEST(FormulonCApiCfMutate, AddKeepsTheSqrefPiecesAsGivenAndInOrder) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  const fm_cell_rect_t scattered[3]{{8, 7, 8, 7}, {1, 3, 2, 3}, {1, 1, 3, 1}};  // H9 D2:D3 B2:B4
  const fm_cell_rect_t tiling[2]{{2, 4, 2, 7}, {3, 4, 3, 7}};                   // E3:H3 E4:H4
  const char* ids[2] = {nullptr, nullptr};
  for (std::size_t i = 0; i < 2; ++i) {
    fm_cf_rule_t rule = CellIsRule("5");
    rule.ranges = i == 0 ? scattered : tiling;
    rule.range_count = i == 0 ? 3 : 2;
    ASSERT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &rule, &ids[i]), 0) << fm_get_last_error_message();
  }
  const fm_cell_rect_t* expected[2] = {scattered, tiling};
  const std::size_t counts[2] = {3, 2};
  for (std::size_t i = 0; i < 2; ++i) {
    const fm_cf_rule_t out = ReadRule(wb, i);
    ASSERT_EQ(out.range_count, counts[i]) << "rule=" << i;
    for (std::size_t r = 0; r < counts[i]; ++r) {
      EXPECT_EQ(out.ranges[r].first_row, expected[i][r].first_row) << "rule=" << i << " piece=" << r;
      EXPECT_EQ(out.ranges[r].first_col, expected[i][r].first_col) << "rule=" << i << " piece=" << r;
      EXPECT_EQ(out.ranges[r].last_row, expected[i][r].last_row) << "rule=" << i << " piece=" << r;
      EXPECT_EQ(out.ranges[r].last_col, expected[i][r].last_col) << "rule=" << i << " piece=" << r;
    }
  }
}

namespace {

std::string Text(const char* s) {
  return s != nullptr ? s : "";
}

// A data bar whose every clearable setting differs from its default.
fm_cf_rule_t MakeNonDefaultDataBarRule(const fm_cell_rect_t* range) {
  fm_cf_rule_t rule = MakeDataBarRule(range);
  rule.data_bar_show_value = FM_TRISTATE_FALSE;
  rule.data_bar_min_length_pct = 20;
  rule.data_bar_max_length_pct = 80;
  rule.data_bar_gradient = FM_TRISTATE_FALSE;
  rule.data_bar_axis_position = FM_CF_DATA_BAR_AXIS_POSITION_MIDDLE;
  rule.data_bar_negative_fill = CfRgb(9, 9, 9);
  rule.data_bar_border = CfRgb(1, 1, 1);
  rule.data_bar_negative_border = CfRgb(2, 2, 2);
  rule.data_bar_axis_color = CfRgb(3, 3, 3);
  rule.data_bar_direction = FM_CF_DATA_BAR_DIRECTION_RIGHT_TO_LEFT;
  return rule;
}

void ExpectSameDataBar(const fm_cf_rule_t& got, const fm_cf_rule_t& want) {
  EXPECT_EQ(got.data_bar_show_value, want.data_bar_show_value);
  EXPECT_EQ(got.data_bar_min_length_pct, want.data_bar_min_length_pct);
  EXPECT_EQ(got.data_bar_max_length_pct, want.data_bar_max_length_pct);
  EXPECT_EQ(got.data_bar_gradient, want.data_bar_gradient);
  EXPECT_EQ(got.data_bar_axis_position, want.data_bar_axis_position);
  EXPECT_EQ(got.data_bar_negative_fill.kind, want.data_bar_negative_fill.kind);
  EXPECT_EQ(got.data_bar_negative_fill.argb, want.data_bar_negative_fill.argb);
  EXPECT_EQ(got.data_bar_border.kind, want.data_bar_border.kind);
  EXPECT_EQ(got.data_bar_negative_border.kind, want.data_bar_negative_border.kind);
  EXPECT_EQ(got.data_bar_axis_color.kind, want.data_bar_axis_color.kind);
  EXPECT_EQ(got.data_bar_axis_color.argb, want.data_bar_axis_color.argb);
  EXPECT_EQ(got.data_bar_direction, want.data_bar_direction);
}

fm_cf_rule_t MakeIconSetRule(const fm_cell_rect_t* range, fm_cfvo_t* thresholds) {
  fm_cf_rule_t rule = FM_STRUCT_INIT(fm_cf_rule_t);
  rule.type = 4;  // IconSet
  rule.ranges = range;
  rule.range_count = 1;
  rule.has_icon_set = 1;
  rule.icon_set = FM_ICON_SET_NAME_THREE_ARROWS;
  for (std::size_t i = 0; i < 2; ++i) {
    thresholds[i].type = 1;  // Percent
    thresholds[i].value = i == 0 ? "33" : "67";
    thresholds[i].gte = FM_TRISTATE_TRUE;
  }
  rule.icon_set_thresholds = thresholds;
  rule.icon_set_threshold_count = 2;
  rule.icon_set_show_value = FM_TRISTATE_TRUE;
  rule.icon_set_percent = FM_TRISTATE_TRUE;
  return rule;
}

}  // namespace

TEST(FormulonCApiCfMutate, ClearRestoresEveryClearableDataBarSetting) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  const fm_cell_rect_t range{0, 0, 9, 0};
  ASSERT_FALSE(AddRule(wb, MakeDataBarRule(&range), &range).empty());
  ASSERT_FALSE(AddRule(wb, MakeNonDefaultDataBarRule(&range), &range).empty());
  const fm_cf_rule_t before = ReadRule(wb, 1);
  EXPECT_EQ(before.data_bar_show_value, FM_TRISTATE_FALSE);
  EXPECT_EQ(before.data_bar_min_length_pct, 20U);
  EXPECT_EQ(before.data_bar_max_length_pct, 80U);
  EXPECT_EQ(before.data_bar_gradient, FM_TRISTATE_FALSE);
  EXPECT_EQ(before.data_bar_axis_position, FM_CF_DATA_BAR_AXIS_POSITION_MIDDLE);
  EXPECT_EQ(before.data_bar_direction, FM_CF_DATA_BAR_DIRECTION_RIGHT_TO_LEFT);
  EXPECT_NE(before.data_bar_border.kind, FM_COLOR_KIND_NONE);

  fm_cf_rule_patch_t patch = FM_STRUCT_INIT(fm_cf_rule_patch_t);
  fm_cf_data_bar_patch_t& bar = patch.data_bar;
  bar.show_value_op = bar.min_length_pct_op = bar.max_length_pct_op = bar.gradient_op = FM_PATCH_OP_CLEAR;
  bar.axis_position_op = bar.negative_fill_op = bar.border_op = bar.negative_border_op = FM_PATCH_OP_CLEAR;
  bar.axis_color_op = bar.direction_op = FM_PATCH_OP_CLEAR;
  ASSERT_EQ(fm_sheet_update_cf_rule_at(wb.handle, 0, 1, &patch), 0) << fm_get_last_error_message();

  const fm_cf_rule_t after = ReadRule(wb, 1);
  const fm_cf_rule_t defaults = ReadRule(wb, 0);
  ExpectSameDataBar(after, defaults);
  EXPECT_EQ(after.data_bar_show_value, FM_TRISTATE_TRUE);
  EXPECT_EQ(after.data_bar_min_length_pct, 10U);
  EXPECT_EQ(after.data_bar_max_length_pct, 90U);
  EXPECT_EQ(after.data_bar_gradient, FM_TRISTATE_TRUE);
  EXPECT_EQ(after.data_bar_axis_position, FM_CF_DATA_BAR_AXIS_POSITION_AUTOMATIC);
  EXPECT_EQ(after.data_bar_direction, FM_CF_DATA_BAR_DIRECTION_CONTEXT);
  EXPECT_EQ(after.data_bar_border.kind, FM_COLOR_KIND_NONE);
  EXPECT_EQ(after.data_bar_negative_border.kind, FM_COLOR_KIND_NONE);
  // The required fields were not part of the patch.
  EXPECT_EQ(after.data_bar_fill.argb, before.data_bar_fill.argb);
}

// Negative bars that share the fill read NONE; a colour stated for them reads as itself, even when it is the fill. A
// save, a record fed back and a change of the fill alone each keep the two apart.
TEST(FormulonCApiCfMutate, ASharedNegativeFillStaysApartFromAStatedOneOfTheSameColour) {
  constexpr std::uint32_t kFill = 0xFF638EC6U;
  constexpr std::uint32_t kNewFill = 0xFF010203U;
  const fm_cell_rect_t range{0, 0, 1, 0};
  for (const bool stated : {false, true}) {
    SCOPED_TRACE(stated ? "stated" : "shared");
    const auto expect_state = [&](const fm_workbook_t* book) {
      fm_cf_rule_t rule = FM_STRUCT_INIT(fm_cf_rule_t);
      ASSERT_EQ(fm_sheet_get_cf_rule_at(book, 0, 0, &rule), 0) << fm_get_last_error_message();
      EXPECT_EQ(rule.data_bar_negative_fill.kind, stated ? FM_COLOR_KIND_RGB : FM_COLOR_KIND_NONE);
      EXPECT_EQ(rule.data_bar_negative_fill.argb, stated ? kFill : 0U);
    };
    WorkbookGuard wb;
    ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
    ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 0, 0, -5.0), 0);
    ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 1, 0, 5.0), 0);
    fm_cf_rule_t added = MakeDataBarRule(&range);
    if (stated) {
      added.data_bar_negative_fill = added.data_bar_fill;
    }
    const char* id = nullptr;
    ASSERT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &added, &id), 0) << fm_get_last_error_message();
    expect_state(wb.handle);

    for (const std::int32_t format : {FM_WORKBOOK_FORMAT_XLSX, FM_WORKBOOK_FORMAT_XLSB}) {
      SCOPED_TRACE(format);
      BufferGuard saved;
      ASSERT_EQ(fm_workbook_save(wb.handle, format, &saved.data, &saved.len), 0) << fm_get_last_error_message();
      WorkbookGuard loaded;
      ASSERT_EQ(fm_workbook_load(saved.data, saved.len, nullptr, &loaded.handle), 0) << fm_get_last_error_message();
      expect_state(loaded.handle);
    }

    fm_cf_rule_t back = FM_STRUCT_INIT(fm_cf_rule_t);
    ASSERT_EQ(fm_sheet_get_cf_rule_at(wb.handle, 0, 0, &back), 0);
    ASSERT_EQ(fm_sheet_remove_cf_rule(wb.handle, 0, back.id), 0);
    ASSERT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &back, &id), 0) << fm_get_last_error_message();
    expect_state(wb.handle);

    fm_cf_rule_patch_t patch = FM_STRUCT_INIT(fm_cf_rule_patch_t);
    patch.data_bar.fill_op = FM_PATCH_OP_SET;
    patch.data_bar.fill = CfRgb(1, 2, 3);
    ASSERT_EQ(fm_sheet_update_cf_rule_at(wb.handle, 0, 0, &patch), 0) << fm_get_last_error_message();
    expect_state(wb.handle);
    CfResultsGuard results;
    ASSERT_EQ(fm_sheet_evaluate_cf_range(wb.handle, 0, &range, nullptr, &results.handle), 0);
    fm_cf_match_info_t match = FM_STRUCT_INIT(fm_cf_match_info_t);
    ASSERT_EQ(fm_cf_results_get_match_at(results.handle, 0, 0, &match), 0);
    EXPECT_EQ(match.bar_is_negative, 1);
    EXPECT_EQ(match.bar_fill.argb, stated ? kFill : kNewFill);

    fm_cf_rule_patch_t clear = FM_STRUCT_INIT(fm_cf_rule_patch_t);
    clear.data_bar.negative_fill_op = FM_PATCH_OP_CLEAR;
    ASSERT_EQ(fm_sheet_update_cf_rule_at(wb.handle, 0, 0, &clear), 0) << fm_get_last_error_message();
    ASSERT_EQ(fm_sheet_get_cf_rule_at(wb.handle, 0, 0, &back), 0);
    EXPECT_EQ(back.data_bar_negative_fill.kind, FM_COLOR_KIND_NONE);
  }
}

TEST(FormulonCApiCfMutate, ClearRestoresEveryClearableIconSetSetting) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  const fm_cell_rect_t range{0, 0, 9, 0};
  fm_cfvo_t base_thresholds[2]{};
  ASSERT_FALSE(AddRule(wb, MakeIconSetRule(&range, base_thresholds), &range).empty());
  fm_cfvo_t thresholds[2]{};
  const fm_cf_icon_t icons[3] = {
      {FM_ICON_SET_NAME_THREE_TRIANGLES, 0}, {FM_ICON_SET_NAME_NO_ICONS, 0}, {FM_ICON_SET_NAME_FIVE_BOXES, 4}};
  fm_cf_rule_t custom = MakeIconSetRule(&range, thresholds);
  custom.icon_set_show_value = FM_TRISTATE_FALSE;
  custom.icon_set_percent = FM_TRISTATE_FALSE;
  custom.has_icon_set_floor = 1;
  custom.icon_set_floor.type = 1;  // Percent
  custom.icon_set_floor.gte = FM_TRISTATE_FALSE;
  custom.icon_set_floor.value = "5";
  custom.icon_set_icons = icons;
  custom.icon_set_icon_count = 3;
  ASSERT_FALSE(AddRule(wb, custom, &range).empty());
  const fm_cf_rule_t before = ReadRule(wb, 1);
  EXPECT_EQ(before.icon_set_show_value, FM_TRISTATE_FALSE);
  EXPECT_EQ(before.icon_set_percent, FM_TRISTATE_FALSE);
  EXPECT_EQ(Text(before.icon_set_floor.value), "5");
  EXPECT_EQ(before.icon_set_icon_count, 3U);

  fm_cf_rule_patch_t patch = FM_STRUCT_INIT(fm_cf_rule_patch_t);
  fm_cf_icon_set_patch_t& set = patch.icon_set;
  set.show_value_op = set.percent_op = set.floor_op = set.icons_op = FM_PATCH_OP_CLEAR;
  ASSERT_EQ(fm_sheet_update_cf_rule_at(wb.handle, 0, 1, &patch), 0) << fm_get_last_error_message();

  // A read releases the previous one's strings, so the default floor is copied first.
  const fm_cf_rule_t defaults = ReadRule(wb, 0);
  const std::string default_floor = Text(defaults.icon_set_floor.value);
  const std::int32_t default_floor_type = defaults.icon_set_floor.type;
  const fm_cf_rule_t after = ReadRule(wb, 1);
  EXPECT_EQ(after.icon_set_show_value, FM_TRISTATE_TRUE);
  EXPECT_EQ(after.icon_set_percent, FM_TRISTATE_TRUE);
  EXPECT_EQ(after.icon_set_floor.type, default_floor_type);
  EXPECT_EQ(after.icon_set_floor.gte, FM_TRISTATE_TRUE);
  EXPECT_EQ(Text(after.icon_set_floor.value), default_floor);
  EXPECT_EQ(default_floor, "0");
  EXPECT_EQ(after.icon_set_icon_count, 0U);
  EXPECT_EQ(after.icon_set_icons, nullptr);
  // Name, thresholds and reverse were not part of the patch.
  EXPECT_EQ(after.icon_set, FM_ICON_SET_NAME_THREE_ARROWS);
  EXPECT_EQ(after.icon_set_threshold_count, 2U);
}

TEST(FormulonCApiCfMutate, ClearOnARequiredPayloadFieldIsRefusedAndChangesNothing) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  const fm_cell_rect_t range{0, 0, 9, 0};
  ASSERT_FALSE(AddRule(wb, MakeNonDefaultDataBarRule(&range), &range).empty());
  fm_cfvo_t thresholds[2]{};
  ASSERT_FALSE(AddRule(wb, MakeIconSetRule(&range, thresholds), &range).empty());
  const fm_cf_rule_t bar_before = ReadRule(wb, 0);
  const fm_cf_rule_t icons_before = ReadRule(wb, 1);

  // Each patch also carries a valid CLEAR; nothing of it may land.
  fm_cf_rule_patch_t min = FM_STRUCT_INIT(fm_cf_rule_patch_t);
  min.data_bar.min_op = FM_PATCH_OP_CLEAR;
  min.data_bar.gradient_op = FM_PATCH_OP_CLEAR;
  EXPECT_EQ(fm_sheet_update_cf_rule_at(wb.handle, 0, 0, &min), FM_STATUS_INVALID_ARGUMENT);
  fm_cf_rule_patch_t icon_thresholds = FM_STRUCT_INIT(fm_cf_rule_patch_t);
  icon_thresholds.icon_set.thresholds_op = FM_PATCH_OP_CLEAR;
  icon_thresholds.icon_set.percent_op = FM_PATCH_OP_CLEAR;
  EXPECT_EQ(fm_sheet_update_cf_rule_at(wb.handle, 0, 1, &icon_thresholds), FM_STATUS_INVALID_ARGUMENT);
  fm_cf_rule_patch_t name = FM_STRUCT_INIT(fm_cf_rule_patch_t);
  name.icon_set.name_op = FM_PATCH_OP_CLEAR;
  EXPECT_EQ(fm_sheet_update_cf_rule_at(wb.handle, 0, 1, &name), FM_STATUS_INVALID_ARGUMENT);
  const struct {
    const char* field;
    std::size_t rule;
    void (*clear)(fm_cf_rule_patch_t*);
  } kRequired[] = {
      {"data_bar.max", 0, [](fm_cf_rule_patch_t* p) { p->data_bar.max_op = FM_PATCH_OP_CLEAR; }},
      {"data_bar.fill", 0, [](fm_cf_rule_patch_t* p) { p->data_bar.fill_op = FM_PATCH_OP_CLEAR; }},
      {"icon_set.reverse", 1, [](fm_cf_rule_patch_t* p) { p->icon_set.reverse_op = FM_PATCH_OP_CLEAR; }},
      {"color_scale.thresholds", 0, [](fm_cf_rule_patch_t* p) { p->color_scale.thresholds_op = FM_PATCH_OP_CLEAR; }},
      {"color_scale.colors", 0, [](fm_cf_rule_patch_t* p) { p->color_scale.colors_op = FM_PATCH_OP_CLEAR; }},
      // A clearable field of another rule type's payload.
      {"data_bar.gradient on an icon set", 1,
       [](fm_cf_rule_patch_t* p) { p->data_bar.gradient_op = FM_PATCH_OP_CLEAR; }},
      {"icon_set.percent on a data bar", 0, [](fm_cf_rule_patch_t* p) { p->icon_set.percent_op = FM_PATCH_OP_CLEAR; }},
  };
  for (const auto& c : kRequired) {
    fm_cf_rule_patch_t patch = FM_STRUCT_INIT(fm_cf_rule_patch_t);
    c.clear(&patch);
    EXPECT_EQ(fm_sheet_update_cf_rule_at(wb.handle, 0, c.rule, &patch), FM_STATUS_INVALID_ARGUMENT) << c.field;
  }

  ExpectSameDataBar(ReadRule(wb, 0), bar_before);
  EXPECT_EQ(ReadRule(wb, 0).data_bar_min.type, bar_before.data_bar_min.type);
  EXPECT_EQ(ReadRule(wb, 1).icon_set, icons_before.icon_set);
  EXPECT_EQ(ReadRule(wb, 1).icon_set_threshold_count, icons_before.icon_set_threshold_count);
  EXPECT_EQ(ReadRule(wb, 1).icon_set_percent, icons_before.icon_set_percent);
}

TEST(FormulonCApiCfMutate, ZeroPayloadSubPatchesLeaveThePayload) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  const fm_cell_rect_t range{0, 0, 9, 0};
  ASSERT_FALSE(AddRule(wb, MakeNonDefaultDataBarRule(&range), &range).empty());
  const fm_cf_rule_t before = ReadRule(wb, 0);
  fm_cf_rule_patch_t patch = FM_STRUCT_INIT(fm_cf_rule_patch_t);
  patch.stop_if_true_op = FM_PATCH_OP_SET;
  patch.stop_if_true = 1;
  ASSERT_EQ(fm_sheet_update_cf_rule_at(wb.handle, 0, 0, &patch), 0) << fm_get_last_error_message();
  const fm_cf_rule_t after = ReadRule(wb, 0);
  EXPECT_EQ(after.stop_if_true, 1);
  ExpectSameDataBar(after, before);
  EXPECT_EQ(after.data_bar_fill.argb, before.data_bar_fill.argb);
}

// Mac Excel 365 refuses to author a rule lacking a part its type requires; the control beside each shape adds.
TEST(FormulonCApiCfMutate, AddRefusesARuleMissingAPartItsTypeRequires) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  const fm_cell_rect_t range{0, 0, 4, 0};
  struct Case {
    std::uint8_t type;
    int op;
    const char* formula1;
    const char* formula2;
    const char* text;
    const char* missing;
  };
  const int none = -1;
  const Case cases[] = {
      {0, none, nullptr, nullptr, nullptr, "formula1"},
      {1, none, "=3", nullptr, nullptr, "op"},
      {1, FM_COMPARISON_OPERATOR_GREATER_THAN, nullptr, nullptr, nullptr, "formula1"},
      {1, FM_COMPARISON_OPERATOR_BETWEEN, "=2", nullptr, nullptr, "formula2"},
      {1, FM_COMPARISON_OPERATOR_NOT_BETWEEN, "=2", nullptr, nullptr, "formula2"},
      {7, none, nullptr, nullptr, nullptr, "text"},
      {8, none, nullptr, nullptr, nullptr, "text"},
      {9, none, nullptr, nullptr, nullptr, "text"},
      {10, none, nullptr, nullptr, nullptr, "text"},
      {15, none, nullptr, nullptr, nullptr, "time_period"},
  };
  for (const Case& c : cases) {
    fm_cf_rule_t rule = FM_STRUCT_INIT(fm_cf_rule_t);
    rule.type = c.type;
    if (c.op != none) {
      rule.has_op = 1;
      rule.op = c.op;
    }
    rule.formula1 = c.formula1;
    rule.formula2 = c.formula2;
    rule.text = c.text;
    rule.ranges = &range;
    rule.range_count = 1;
    const char* rule_id = nullptr;
    EXPECT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &rule, &rule_id), FM_STATUS_INVALID_ARGUMENT)
        << "type=" << static_cast<int>(c.type) << " missing=" << c.missing;
    EXPECT_EQ(std::string(fm_get_last_error_message()),
              std::string("rule.") + c.missing + " is required by the rule type");
    EXPECT_NE(std::string(fm_get_last_error_context()).find(std::string("field=rule.") + c.missing), std::string::npos)
        << fm_get_last_error_context();
  }
  std::size_t count = 0;
  ASSERT_EQ(fm_sheet_get_cf_rule_count(wb.handle, 0, &count), 0);
  EXPECT_EQ(count, 0U);

  // The controls: each missing part supplied, and an empty text, which Excel was not asked about, is kept.
  fm_cf_rule_t between = CellIsRule("=2");
  between.op = FM_COMPARISON_OPERATOR_BETWEEN;
  between.formula2 = "=4";
  EXPECT_FALSE(AddRule(wb, between, &range).empty());
  fm_cf_rule_t empty_text = FM_STRUCT_INIT(fm_cf_rule_t);
  empty_text.type = 7;
  empty_text.text = "";
  EXPECT_FALSE(AddRule(wb, empty_text, &range).empty());
  fm_cf_rule_t period = FM_STRUCT_INIT(fm_cf_rule_t);
  period.type = 15;
  period.has_time_period = 1;
  period.time_period = FM_DATE_PERIOD_TODAY;
  EXPECT_FALSE(AddRule(wb, period, &range).empty());
}

// An update is judged on the merged rule: clearing a required formula, or turning a rule into one that needs a
// formula it lacks, is refused and leaves the rule as it was.
TEST(FormulonCApiCfMutate, UpdateRefusesAMergedRuleMissingARequiredPart) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  const fm_cell_rect_t range{0, 0, 4, 0};
  fm_cf_rule_t between = CellIsRule("=2");
  between.op = FM_COMPARISON_OPERATOR_BETWEEN;
  between.formula2 = "=4";
  const std::string between_id = AddRule(wb, between, &range);
  const std::string greater_id = AddRule(wb, CellIsRule("=3"), &range);

  fm_cf_rule_t expression = FM_STRUCT_INIT(fm_cf_rule_t);
  expression.type = 0;
  expression.formula1 = "=A1>2";
  const std::string expression_id = AddRule(wb, expression, &range);

  fm_cf_rule_patch_t clear2 = FM_STRUCT_INIT(fm_cf_rule_patch_t);
  clear2.formula2_op = FM_PATCH_OP_CLEAR;
  EXPECT_EQ(fm_sheet_update_cf_rule(wb.handle, 0, between_id.c_str(), &clear2), FM_STATUS_INVALID_ARGUMENT);
  EXPECT_STREQ(fm_get_last_error_message(), "formula2 is required by the rule type");
  EXPECT_STREQ(ReadRule(wb, 0).formula2, "=4");

  fm_cf_rule_patch_t to_between = FM_STRUCT_INIT(fm_cf_rule_patch_t);
  to_between.op_op = FM_PATCH_OP_SET;
  to_between.op = FM_COMPARISON_OPERATOR_BETWEEN;
  EXPECT_EQ(fm_sheet_update_cf_rule(wb.handle, 0, greater_id.c_str(), &to_between), FM_STATUS_INVALID_ARGUMENT);
  EXPECT_EQ(ReadRule(wb, 1).op, FM_COMPARISON_OPERATOR_GREATER_THAN);

  fm_cf_rule_patch_t clear1 = FM_STRUCT_INIT(fm_cf_rule_patch_t);
  clear1.formula1_op = FM_PATCH_OP_CLEAR;
  EXPECT_EQ(fm_sheet_update_cf_rule(wb.handle, 0, expression_id.c_str(), &clear1), FM_STATUS_INVALID_ARGUMENT);
  EXPECT_STREQ(fm_get_last_error_message(), "formula1 is required by the rule type");
  EXPECT_STREQ(ReadRule(wb, 2).formula1, "=A1>2");

  to_between.formula2_op = FM_PATCH_OP_SET;
  to_between.formula2 = "=9";
  EXPECT_EQ(fm_sheet_update_cf_rule(wb.handle, 0, greater_id.c_str(), &to_between), 0) << fm_get_last_error_message();
}

TEST(FormulonCApiCfMutate, UpdateOfAKeptRuleMissingARequiredPartNeedsThePart) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  const fm_cell_rect_t range{0, 0, 4, 0};
  fm_cf_rule_t between = CellIsRule("=2");
  between.op = FM_COMPARISON_OPERATOR_BETWEEN;
  between.formula2 = "=4";
  const std::string id = AddRule(wb, between, &range);
  // Drop the second bound, the state a file without one loads into.
  wb.handle->workbook().sheet(0).mutable_conditional_formats()[0].rules[0].formula2.reset();

  fm_cf_rule_patch_t stop = FM_STRUCT_INIT(fm_cf_rule_patch_t);
  stop.stop_if_true_op = FM_PATCH_OP_SET;
  stop.stop_if_true = 1;
  EXPECT_EQ(fm_sheet_update_cf_rule(wb.handle, 0, id.c_str(), &stop), FM_STATUS_INVALID_ARGUMENT);
  EXPECT_STREQ(fm_get_last_error_message(), "formula2 is required by the rule type");
  EXPECT_EQ(ReadRule(wb, 0).stop_if_true, 0);
  EXPECT_EQ(ReadRule(wb, 0).formula2, nullptr);

  // Priority does not rebuild the rule, so it still moves.
  EXPECT_EQ(fm_sheet_set_cf_rule_priority_at(wb.handle, 0, 0, 3), 0) << fm_get_last_error_message();
  EXPECT_EQ(ReadRule(wb, 0).priority, 3);

  stop.formula2_op = FM_PATCH_OP_SET;
  stop.formula2 = "=4";
  ASSERT_EQ(fm_sheet_update_cf_rule(wb.handle, 0, id.c_str(), &stop), 0) << fm_get_last_error_message();
  EXPECT_EQ(ReadRule(wb, 0).stop_if_true, 1);
  EXPECT_STREQ(ReadRule(wb, 0).formula2, "=4");
}

namespace {

// Pushes an expression rule with no stored id, as a model-built rule or a file without x14 ids leaves it.
void PushUnkeyedRule(WorkbookGuard& wb, std::size_t sheet, std::int32_t priority, const char* formula,
                     std::uint32_t first_row) {
  formulon::cf::ConditionalFormat block;
  block.sqref = {MakeRange(first_row, 0, first_row + 3, 0)};
  formulon::cf::CFRule rule;
  rule.type = formulon::cf::RuleType::Expression;
  rule.priority = priority;
  rule.formula1 = formula;
  block.rules.push_back(rule);
  wb.handle->workbook().sheet(sheet).mutable_conditional_formats().push_back(block);
}

fm_status_t SetStopIfTrue(WorkbookGuard& wb, std::size_t sheet, const std::string& id) {
  fm_cf_rule_patch_t patch = FM_STRUCT_INIT(fm_cf_rule_patch_t);
  patch.stop_if_true_op = FM_PATCH_OP_SET;
  patch.stop_if_true = 1;
  return fm_sheet_update_cf_rule(wb.handle, sheet, id.c_str(), &patch);
}

}  // namespace

TEST(FormulonCApiCfMutate, UnkeyedRuleIdSurvivesAPriorityChange) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  PushUnkeyedRule(wb, 0, 1, "A1>1", 2);
  PushUnkeyedRule(wb, 0, 2, "A1>2", 8);
  const std::string first = CfRuleIdAt(wb.handle, 0, 0);
  const std::string second = CfRuleIdAt(wb.handle, 0, 1);
  ASSERT_FALSE(first.empty());
  ASSERT_NE(first, second);

  // Moving the first rule shifts the second's priority too; neither id changes.
  ASSERT_EQ(fm_sheet_set_cf_rule_priority_at(wb.handle, 0, 0, 2), 0) << fm_get_last_error_message();
  EXPECT_EQ(CfRuleIdAt(wb.handle, 0, 0), first);
  EXPECT_EQ(CfRuleIdAt(wb.handle, 0, 1), second);
  EXPECT_EQ(SetStopIfTrue(wb, 0, first), 0) << fm_get_last_error_message();
  EXPECT_EQ(SetStopIfTrue(wb, 0, second), 0) << fm_get_last_error_message();
  EXPECT_EQ(CfRuleIdAt(wb.handle, 0, 0), first);
}

TEST(FormulonCApiCfMutate, UnkeyedRuleIdSurvivesARangeMoveAndARowDelete) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  formulon::cf::ConditionalFormat block;
  block.sqref = {MakeRange(2, 0, 5, 0)};
  for (int i = 0; i < 3; ++i) {
    formulon::cf::CFRule rule;
    rule.type = formulon::cf::RuleType::Expression;
    rule.priority = i + 1;
    rule.formula1 = "A1>" + std::to_string(i);
    block.rules.push_back(rule);
  }
  wb.handle->workbook().sheet(0).mutable_conditional_formats().push_back(block);
  std::vector<std::string> ids;
  for (std::size_t i = 0; i < 3U; ++i) {
    ids.push_back(CfRuleIdAt(wb.handle, 0, i));
  }

  // The middle rule moves to a block of its own; the rules before and after it keep their ids.
  const fm_cell_rect_t moved{0, 2, 4, 2};
  fm_cf_rule_patch_t patch = FM_STRUCT_INIT(fm_cf_rule_patch_t);
  patch.ranges_op = FM_PATCH_OP_SET;
  patch.ranges = &moved;
  patch.range_count = 1;
  ASSERT_EQ(fm_sheet_update_cf_rule(wb.handle, 0, ids[1].c_str(), &patch), 0) << fm_get_last_error_message();
  for (std::size_t i = 0; i < 3U; ++i) {
    EXPECT_EQ(CfRuleIdAt(wb.handle, 0, i), ids[i]) << i;
  }

  // A row deleted inside the ranges and one above them keep every id.
  ASSERT_EQ(fm_sheet_delete_rows(wb.handle, 0, 3, 3), 0) << fm_get_last_error_message();
  ASSERT_EQ(fm_sheet_delete_rows(wb.handle, 0, 0, 0), 0) << fm_get_last_error_message();
  for (std::size_t i = 0; i < 3U; ++i) {
    EXPECT_EQ(CfRuleIdAt(wb.handle, 0, i), ids[i]) << i;
    EXPECT_EQ(SetStopIfTrue(wb, 0, ids[i]), 0) << i << ": " << fm_get_last_error_message();
  }
}

TEST(FormulonCApiCfMutate, UnkeyedRuleIdSurvivesASheetInsertedBefore) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  PushUnkeyedRule(wb, 0, 1, "A1>1", 2);
  const std::string id = CfRuleIdAt(wb.handle, 0, 0);
  std::size_t inserted = 0;
  ASSERT_EQ(fm_workbook_add_sheet(wb.handle, "Before", 0, &inserted), 0) << fm_get_last_error_message();
  ASSERT_EQ(inserted, 0U);
  EXPECT_EQ(CfRuleIdAt(wb.handle, 1, 0), id);
  EXPECT_EQ(SetStopIfTrue(wb, 1, id), 0) << fm_get_last_error_message();
}

TEST(FormulonCApiCfMutate, UnkeyedRuleIdIsNotWrittenToTheFile) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  PushUnkeyedRule(wb, 0, 1, "A1>1", 2);
  ASSERT_FALSE(CfRuleIdAt(wb.handle, 0, 0).empty());
  EXPECT_TRUE(wb.handle->workbook().sheet(0).conditional_formats()[0].rules[0].id.empty());
}

TEST(FormulonCApiCfMutate, UnkeyedRuleSplitByARowDeleteKeepsItsIdAndTheNewPieceGetsAnother) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  // A5 relative to B2: deleting row 4 shifts the first range's reference and not the second's, so the first range
  // is re-created as a rule of its own.
  formulon::cf::ConditionalFormat block;
  block.sqref = {MakeRange(1, 1, 2, 1), MakeRange(9, 1, 10, 1)};
  formulon::cf::CFRule rule;
  rule.type = formulon::cf::RuleType::Expression;
  rule.priority = 1;
  rule.formula1 = "A5>0";
  block.rules.push_back(rule);
  wb.handle->workbook().sheet(0).mutable_conditional_formats().push_back(block);
  const std::string id = CfRuleIdAt(wb.handle, 0, 0);

  ASSERT_EQ(fm_sheet_delete_rows(wb.handle, 0, 3, 3), 0) << fm_get_last_error_message();
  std::size_t count = 0;
  ASSERT_EQ(fm_sheet_get_cf_rule_count(wb.handle, 0, &count), 0);
  ASSERT_EQ(count, 2U);
  const std::string a = CfRuleIdAt(wb.handle, 0, 0);
  const std::string b = CfRuleIdAt(wb.handle, 0, 1);
  EXPECT_EQ((a == id ? 1 : 0) + (b == id ? 1 : 0), 1);
  EXPECT_NE(a, b);
  EXPECT_EQ(SetStopIfTrue(wb, 0, a), 0) << fm_get_last_error_message();
  EXPECT_EQ(SetStopIfTrue(wb, 0, b), 0) << fm_get_last_error_message();
}

// A piece a row delete re-creates takes a priority past a retained x14 rule's too, as an added rule does.
TEST(FormulonCApiCfMutate, RuleRecreatedByARowDeleteTakesAPriorityPastARetainedRule) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  formulon::cf::ConditionalFormat block;
  block.sqref = {MakeRange(1, 1, 2, 1), MakeRange(9, 1, 10, 1)};
  formulon::cf::CFRule rule;
  rule.type = formulon::cf::RuleType::Expression;
  rule.priority = 1;
  rule.formula1 = "A5>0";
  block.rules.push_back(rule);
  formulon::Sheet& sheet = wb.handle->workbook().sheet(0);
  sheet.mutable_conditional_formats().push_back(block);
  sheet.set_ext_lst_xml(
      "<extLst><ext uri=\"{78C0D931-6437-407d-A8EE-F0AAD7539E65}\" "
      "xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\"><x14:conditionalFormattings>"
      "<x14:conditionalFormatting xmlns:xm=\"http://schemas.microsoft.com/office/excel/2006/main\">"
      "<x14:cfRule type=\"iconSet\" priority=\"2\" id=\"{00000000-0000-0000-0000-0000000000A1}\">"
      "<x14:iconSet iconSet=\"3Moons\"><x14:cfvo type=\"percent\"><xm:f>0</xm:f></x14:cfvo></x14:iconSet>"
      "</x14:cfRule><xm:sqref>D1:D10</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext>"
      "</extLst>");

  ASSERT_EQ(fm_sheet_delete_rows(wb.handle, 0, 3, 3), 0) << fm_get_last_error_message();
  const std::vector<formulon::cf::ConditionalFormat>& formats = wb.handle->workbook().sheet(0).conditional_formats();
  ASSERT_EQ(formats.size(), 2U);
  std::vector<std::int32_t> priorities;
  for (const formulon::cf::ConditionalFormat& format : formats) {
    priorities.push_back(format.rules.at(0).priority);
  }
  std::sort(priorities.begin(), priorities.end());
  EXPECT_EQ(priorities, (std::vector<std::int32_t>{1, 3}));
}

namespace {

std::vector<std::uint8_t> ReadCfFixture(const std::string& relative) {
  std::vector<std::uint8_t> out;
  const std::string path = std::string(FORMULON_FIXTURES_DIR) + "/" + relative;
  FILE* file = std::fopen(path.c_str(), "rb");
  if (file == nullptr) {
    ADD_FAILURE() << "could not open fixture: " << path;
    return out;
  }
  std::fseek(file, 0, SEEK_END);
  const long size = std::ftell(file);
  std::fseek(file, 0, SEEK_SET);
  if (size > 0) {
    out.resize(static_cast<std::size_t>(size));
    if (std::fread(out.data(), 1, out.size(), file) != out.size()) {
      ADD_FAILURE() << "short read on fixture: " << path;
      out.clear();
    }
  }
  std::fclose(file);
  return out;
}

std::vector<std::uint8_t> SaveBytes(fm_workbook_t* handle, std::int32_t format) {
  BufferGuard saved;
  EXPECT_EQ(fm_workbook_save(handle, format, &saved.data, &saved.len), 0) << fm_get_last_error_message();
  return saved.data == nullptr ? std::vector<std::uint8_t>{}
                               : std::vector<std::uint8_t>(saved.data, saved.data + saved.len);
}

// Every rule's stored id, sheet by sheet, read from the model rather than through the API.
std::vector<std::string> StoredRuleIds(fm_workbook_t* handle) {
  std::vector<std::string> out;
  std::size_t sheets = 0;
  EXPECT_EQ(fm_workbook_get_sheet_count(handle, &sheets), 0);
  for (std::size_t s = 0; s < sheets; ++s) {
    for (const auto& block : handle->workbook().sheet(s).conditional_formats()) {
      for (const auto& rule : block.rules) {
        out.push_back(rule.id);
      }
    }
  }
  return out;
}

// Reads every rule's id through the API; returns how many rules were read.
std::size_t ReadEveryRuleId(fm_workbook_t* handle) {
  std::size_t read = 0;
  std::size_t sheets = 0;
  EXPECT_EQ(fm_workbook_get_sheet_count(handle, &sheets), 0);
  for (std::size_t s = 0; s < sheets; ++s) {
    std::size_t count = 0;
    EXPECT_EQ(fm_sheet_get_cf_rule_count(handle, s, &count), 0);
    for (std::size_t i = 0; i < count; ++i) {
      EXPECT_FALSE(CfRuleIdAt(handle, s, i).empty()) << "sheet=" << s << " rule=" << i;
      ++read;
    }
  }
  return read;
}

void ExpectReadingIdsLeavesTheSavedBytes(fm_workbook_t* handle, const std::string& label) {
  const std::vector<std::string> stored = StoredRuleIds(handle);
  const std::vector<std::uint8_t> xlsx = SaveBytes(handle, FM_WORKBOOK_FORMAT_XLSX);
  const std::vector<std::uint8_t> xlsb = SaveBytes(handle, FM_WORKBOOK_FORMAT_XLSB);
  ASSERT_FALSE(xlsx.empty()) << label;
  ASSERT_FALSE(xlsb.empty()) << label;
  EXPECT_GT(ReadEveryRuleId(handle), 0U) << label;
  EXPECT_EQ(StoredRuleIds(handle), stored) << label;
  EXPECT_TRUE(SaveBytes(handle, FM_WORKBOOK_FORMAT_XLSX) == xlsx) << label << ": xlsx bytes changed";
  EXPECT_TRUE(SaveBytes(handle, FM_WORKBOOK_FORMAT_XLSB) == xlsb) << label << ": xlsb bytes changed";
}

}  // namespace

// The ids handed out for rules without a stored id live beside the model: reading them changes no saved byte.
TEST(FormulonCApiCfMutate, ReadingRuleIdsLeavesTheSavedBytesOfACfCorpus) {
  const char* fixtures[] = {
      "cf_merge/abs_rel_mixed.xlsx",
      "cf_merge/abs_rel_mixed.xlsb",
      "cf_merge/containment.xlsb",
      "cf_merge/eq_priority.xlsx",
      "cf_merge/four_areas.xlsb",
      "cf_layout/ord_mixed_pairs.xlsx",
      "cf_layout/tie_same_sqref_two_blocks.xlsx",
      "excel/cf_custom_icon_set.xlsx",
      "excel/cf_custom_icon_set.xlsb",
      "excel/cf_databar_union_sqref.xlsx",
      "excel/cf_x14_shared_id.xlsx",
      "excel/cf_shared_id/B1_sit.xlsb",
      "excel/cf_id3/b_sit.xlsx",
      "excel/cf_mixed_part_split/expression_iconset_excel_saved.xlsx",
      "excel/cf_x14_far_edge/x14_far_edge_sit.xlsb",
      "excel/cf_sqref_join/time_period_tile_columns_excel.xlsb",
  };
  for (const char* name : fixtures) {
    const std::vector<std::uint8_t> bytes = ReadCfFixture(name);
    ASSERT_FALSE(bytes.empty()) << name;
    WorkbookGuard wb;
    ASSERT_EQ(fm_workbook_load(bytes.data(), bytes.size(), nullptr, &wb.handle), 0)
        << name << ": " << fm_get_last_error_message();
    ExpectReadingIdsLeavesTheSavedBytes(wb.handle, name);
  }
}

TEST(FormulonCApiCfMutate, ReadingUnkeyedRuleIdsLeavesTheSavedBytes) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  PushUnkeyedRule(wb, 0, 1, "A1>1", 2);
  PushUnkeyedRule(wb, 0, 2, "A1>2", 8);
  // A data bar written with x14 settings: the writer's own link id, not the session id, reaches the file.
  formulon::cf::ConditionalFormat bar_block;
  bar_block.sqref = {MakeRange(20, 0, 25, 0)};
  formulon::cf::CFRule bar;
  bar.type = formulon::cf::RuleType::DataBar;
  bar.priority = 3;
  bar.data_bar = formulon::cf::DataBarSpec{};
  bar.data_bar->min.type = formulon::cf::CfvoType::Min;
  bar.data_bar->max.type = formulon::cf::CfvoType::Max;
  bar.data_bar->gradient = false;
  bar_block.rules.push_back(bar);
  wb.handle->workbook().sheet(0).mutable_conditional_formats().push_back(bar_block);
  ExpectReadingIdsLeavesTheSavedBytes(wb.handle, "model-built");
  for (const std::string& stored : StoredRuleIds(wb.handle)) {
    EXPECT_TRUE(stored.empty());
  }
}

TEST(FormulonCApiCfMutate, UnkeyedRuleIdSurvivesAPriorityAndFormulaPatch) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  PushUnkeyedRule(wb, 0, 1, "A1>1", 2);
  PushUnkeyedRule(wb, 0, 2, "A1>2", 8);
  const std::string id = CfRuleIdAt(wb.handle, 0, 0);
  fm_cf_rule_patch_t patch = FM_STRUCT_INIT(fm_cf_rule_patch_t);
  patch.priority_op = FM_PATCH_OP_SET;
  patch.priority = 5;
  patch.formula1_op = FM_PATCH_OP_SET;
  patch.formula1 = "=A1>9";
  ASSERT_EQ(fm_sheet_update_cf_rule(wb.handle, 0, id.c_str(), &patch), 0) << fm_get_last_error_message();
  std::size_t count = 0;
  ASSERT_EQ(fm_sheet_get_cf_rule_count(wb.handle, 0, &count), 0);
  bool found = false;
  for (std::size_t i = 0; i < count; ++i) {
    found = found || CfRuleIdAt(wb.handle, 0, i) == id;
  }
  EXPECT_TRUE(found);
  EXPECT_EQ(SetStopIfTrue(wb, 0, id), 0) << fm_get_last_error_message();
}

TEST(FormulonCApiCfMutate, UnkeyedRuleIdSurvivesASheetRemovedBeforeAndAMove) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::size_t added = 0;
  ASSERT_EQ(fm_workbook_add_sheet(wb.handle, "Second", 1, &added), 0) << fm_get_last_error_message();
  ASSERT_EQ(fm_workbook_add_sheet(wb.handle, "Third", 2, &added), 0) << fm_get_last_error_message();
  PushUnkeyedRule(wb, 1, 1, "A1>1", 2);
  const std::string id = CfRuleIdAt(wb.handle, 1, 0);
  ASSERT_EQ(fm_workbook_move_sheet(wb.handle, 1, 3), 0) << fm_get_last_error_message();
  EXPECT_EQ(CfRuleIdAt(wb.handle, 2, 0), id);
  ASSERT_EQ(fm_workbook_remove_sheet(wb.handle, 0), 0) << fm_get_last_error_message();
  EXPECT_EQ(CfRuleIdAt(wb.handle, 1, 0), id);
  EXPECT_EQ(SetStopIfTrue(wb, 1, id), 0) << fm_get_last_error_message();
}

TEST(FormulonCApiCfMutate, CopiedSheetRulesReadNewSessionIds) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  PushUnkeyedRule(wb, 0, 1, "A1>1", 2);
  const std::string id = CfRuleIdAt(wb.handle, 0, 0);
  std::size_t copy = 0;
  ASSERT_EQ(fm_workbook_copy_sheet(wb.handle, 0, 1, "Copy", &copy), 0) << fm_get_last_error_message();
  ASSERT_EQ(copy, 1U);
  const std::string copied = CfRuleIdAt(wb.handle, 1, 0);
  EXPECT_FALSE(copied.empty());
  EXPECT_NE(copied, id);
  EXPECT_EQ(CfRuleIdAt(wb.handle, 0, 0), id);
  EXPECT_TRUE(wb.handle->workbook().sheet(1).conditional_formats()[0].rules[0].id.empty());
}

TEST(FormulonCApiCfMutate, AddRuleRefusesAFlagOutsideZeroOrOne) {
  const fm_cell_rect_t range{0, 0, 4, 0};
  fm_cfvo_t thresholds[2]{};
  for (fm_cfvo_t& t : thresholds) {
    t.type = 1;  // Percent
    t.value = "50";
    t.gte = FM_TRISTATE_TRUE;
  }
  fm_cf_rule_t icons = FM_STRUCT_INIT(fm_cf_rule_t);
  icons.type = 4;  // IconSet
  icons.has_icon_set = 1;
  icons.icon_set_thresholds = thresholds;
  icons.icon_set_threshold_count = 2;

  const struct {
    fm_cf_rule_t base;
    int32_t fm_cf_rule_t::*flag;
    const char* name;
  } cases[] = {
      {CellIsRule("1"), &fm_cf_rule_t::has_op, "has_op"},
      {CellIsRule("1"), &fm_cf_rule_t::has_time_period, "has_time_period"},
      {CellIsRule("1"), &fm_cf_rule_t::stop_if_true, "stop_if_true"},
      {CellIsRule("1"), &fm_cf_rule_t::has_dxf_index, "has_dxf_index"},
      {CellIsRule("1"), &fm_cf_rule_t::has_rank, "has_rank"},
      {CellIsRule("1"), &fm_cf_rule_t::percent, "percent"},
      {CellIsRule("1"), &fm_cf_rule_t::bottom, "bottom"},
      {CellIsRule("1"), &fm_cf_rule_t::equal_average, "equal_average"},
      {CellIsRule("1"), &fm_cf_rule_t::has_std_dev, "has_std_dev"},
      {CellIsRule("1"), &fm_cf_rule_t::has_data_bar, "has_data_bar"},
      {CellIsRule("1"), &fm_cf_rule_t::has_icon_set, "has_icon_set"},
      {MakeDataBarRule(nullptr), &fm_cf_rule_t::has_data_bar_min_length_pct, "has_data_bar_min_length_pct"},
      {MakeDataBarRule(nullptr), &fm_cf_rule_t::has_data_bar_max_length_pct, "has_data_bar_max_length_pct"},
      {icons, &fm_cf_rule_t::icon_set_reverse, "icon_set_reverse"},
      {icons, &fm_cf_rule_t::has_icon_set_floor, "has_icon_set_floor"},
  };
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  for (const auto& c : cases) {
    SCOPED_TRACE(c.name);
    fm_cf_rule_t rule = c.base;
    rule.ranges = &range;
    rule.range_count = 1;
    rule.*c.flag = 2;
    const char* rule_id = nullptr;
    EXPECT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &rule, &rule_id), FM_STATUS_INVALID_ARGUMENT);
    EXPECT_EQ(rule_id, nullptr);
  }
  std::size_t count = 1;
  ASSERT_EQ(fm_sheet_get_cf_rule_count(wb.handle, 0, &count), 0);
  EXPECT_EQ(count, 0U);

  fm_cf_rule_t ones = CellIsRule("1");
  ones.stop_if_true = 1;
  ones.percent = 1;
  ones.bottom = 1;
  ones.equal_average = 1;
  ASSERT_FALSE(AddRule(wb, ones, &range).empty());

  // Flags of a payload the record does not state are not read.
  fm_cf_rule_t unstated = CellIsRule("1");
  unstated.has_data_bar_min_length_pct = 7;
  unstated.has_data_bar_max_length_pct = 7;
  unstated.icon_set_reverse = 7;
  unstated.has_icon_set_floor = 7;
  EXPECT_FALSE(AddRule(wb, unstated, &range).empty());
}

TEST(FormulonCApiCfMutate, UpdateRefusesASetFlagOutsideZeroOrOne) {
  const fm_cell_rect_t range{0, 0, 4, 0};
  fm_cfvo_t thresholds[2]{};
  for (fm_cfvo_t& t : thresholds) {
    t.type = 1;  // Percent
    t.value = "50";
    t.gte = FM_TRISTATE_TRUE;
  }
  fm_cf_rule_t top10 = FM_STRUCT_INIT(fm_cf_rule_t);
  top10.type = 5;  // Top10
  top10.has_rank = 1;
  top10.rank = 3;
  fm_cf_rule_t average = FM_STRUCT_INIT(fm_cf_rule_t);
  average.type = 6;  // AboveAverage
  fm_cf_rule_t icons = FM_STRUCT_INIT(fm_cf_rule_t);
  icons.type = 4;  // IconSet
  icons.has_icon_set = 1;
  icons.icon_set_thresholds = thresholds;
  icons.icon_set_threshold_count = 2;

  using Patch = fm_cf_rule_patch_t;
  const struct {
    fm_cf_rule_t base;
    void (*set)(Patch&, fm_patch_op_t, int32_t);
    int32_t fm_cf_rule_t::*read;
    const char* name;
  } cases[] = {
      {CellIsRule("1"),
       [](Patch& p, fm_patch_op_t op, int32_t v) {
         p.stop_if_true_op = op;
         p.stop_if_true = v;
       },
       &fm_cf_rule_t::stop_if_true, "stop_if_true"},
      {top10,
       [](Patch& p, fm_patch_op_t op, int32_t v) {
         p.percent_op = op;
         p.percent = v;
       },
       &fm_cf_rule_t::percent, "percent"},
      {top10,
       [](Patch& p, fm_patch_op_t op, int32_t v) {
         p.bottom_op = op;
         p.bottom = v;
       },
       &fm_cf_rule_t::bottom, "bottom"},
      {average,
       [](Patch& p, fm_patch_op_t op, int32_t v) {
         p.above_average_op = op;
         p.above_average = v;
       },
       &fm_cf_rule_t::above_average, "above_average"},
      {average,
       [](Patch& p, fm_patch_op_t op, int32_t v) {
         p.equal_average_op = op;
         p.equal_average = v;
       },
       &fm_cf_rule_t::equal_average, "equal_average"},
      {MakeDataBarRule(nullptr),
       [](Patch& p, fm_patch_op_t op, int32_t v) {
         p.data_bar.show_value_op = op;
         p.data_bar.show_value = v;
       },
       &fm_cf_rule_t::data_bar_show_value, "data_bar.show_value"},
      {MakeDataBarRule(nullptr),
       [](Patch& p, fm_patch_op_t op, int32_t v) {
         p.data_bar.gradient_op = op;
         p.data_bar.gradient = v;
       },
       &fm_cf_rule_t::data_bar_gradient, "data_bar.gradient"},
      {icons,
       [](Patch& p, fm_patch_op_t op, int32_t v) {
         p.icon_set.reverse_op = op;
         p.icon_set.reverse = v;
       },
       &fm_cf_rule_t::icon_set_reverse, "icon_set.reverse"},
      {icons,
       [](Patch& p, fm_patch_op_t op, int32_t v) {
         p.icon_set.show_value_op = op;
         p.icon_set.show_value = v;
       },
       &fm_cf_rule_t::icon_set_show_value, "icon_set.show_value"},
      {icons,
       [](Patch& p, fm_patch_op_t op, int32_t v) {
         p.icon_set.percent_op = op;
         p.icon_set.percent = v;
       },
       &fm_cf_rule_t::icon_set_percent, "icon_set.percent"},
  };
  for (const auto& c : cases) {
    SCOPED_TRACE(c.name);
    WorkbookGuard wb;
    ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
    ASSERT_FALSE(AddRule(wb, c.base, &range).empty());
    const std::string id = CfRuleIdAt(wb.handle, 0, 0);
    const int32_t before = ReadRule(wb, 0).*c.read;

    Patch bad = FM_STRUCT_INIT(fm_cf_rule_patch_t);
    c.set(bad, FM_PATCH_OP_SET, 2);
    EXPECT_EQ(fm_sheet_update_cf_rule(wb.handle, 0, id.c_str(), &bad), FM_STATUS_INVALID_ARGUMENT);
    EXPECT_EQ(ReadRule(wb, 0).*c.read, before);

    Patch kept = FM_STRUCT_INIT(fm_cf_rule_patch_t);
    c.set(kept, FM_PATCH_OP_KEEP, 7);
    EXPECT_EQ(fm_sheet_update_cf_rule(wb.handle, 0, id.c_str(), &kept), 0) << fm_get_last_error_message();
    Patch good = FM_STRUCT_INIT(fm_cf_rule_patch_t);
    c.set(good, FM_PATCH_OP_SET, 1);
    EXPECT_EQ(fm_sheet_update_cf_rule(wb.handle, 0, id.c_str(), &good), 0) << fm_get_last_error_message();
  }
}
