// Stable C ABI conditional-format visual payload tests.

#include <cstddef>
#include <string>
#include <utility>

#include "formulon_c_cf_test_helpers.h"

namespace {

const formulon::cf::DataBarSpec& OnlyDataBarSpec(fm_workbook_t* handle) {
  const auto& blocks = handle->workbook().sheet(0).conditional_formats();
  EXPECT_EQ(blocks.size(), 1U);
  EXPECT_EQ(blocks[0].rules.size(), 1U);
  EXPECT_TRUE(blocks[0].rules[0].data_bar.has_value());
  return *blocks[0].rules[0].data_bar;
}

}  // namespace

TEST(FormulonCApiCfMutate, ZeroInitializedDataBarExtensionKeepsTheModelDefaults) {
  // The extension fields were appended to a struct callers already
  // zero-initialize. Leaving every `has_*` flag at zero must produce
  // exactly the spec the ABI produced before those fields existed.
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  fm_cell_rect_t sqref{0, 0, 9, 0};
  const fm_cf_rule_t rule = MakeDataBarRule(&sqref);
  const char* rule_id = nullptr;
  ASSERT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &rule, &rule_id), 0) << fm_get_last_error_message();

  const formulon::cf::DataBarSpec& spec = OnlyDataBarSpec(wb.handle);
  EXPECT_TRUE(spec.gradient);
  EXPECT_EQ(spec.axis_position, formulon::cf::DataBarAxisPosition::Automatic);
  // Unengaged negative fill still mirrors the positive fill.
  EXPECT_EQ(spec.negative_fill.r, spec.fill.r);
  EXPECT_EQ(spec.negative_fill.g, spec.fill.g);
  EXPECT_EQ(spec.negative_fill.b, spec.fill.b);
  EXPECT_EQ(spec.negative_fill.a, spec.fill.a);
  EXPECT_FALSE(spec.border.has_value());
  EXPECT_FALSE(spec.negative_border.has_value());
  EXPECT_EQ(spec.axis_color.r, 0U);
  EXPECT_EQ(spec.axis_color.g, 0U);
  EXPECT_EQ(spec.axis_color.b, 0U);
  EXPECT_EQ(spec.axis_color.a, 255U);
}

// A caller built against an earlier, shorter fm_cf_rule_t is refused rather
// than read past its record, and no rule is added.
TEST(FormulonCApiCfMutate, ARuleShorterThanTheCurrentRecordIsRefused) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  fm_cell_rect_t sqref{0, 0, 9, 0};
  fm_cf_rule_t rule = MakeDataBarRule(&sqref);
  rule.struct_size = static_cast<uint32_t>(sizeof(fm_cf_rule_t) - 1);
  const char* rule_id = nullptr;
  EXPECT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &rule, &rule_id), FM_STATUS_INVALID_ARGUMENT);
  EXPECT_EQ(rule_id, nullptr);
  EXPECT_TRUE(wb.handle->workbook().sheet(0).conditional_formats().empty());
}

TEST(FormulonCApiCfMutate, DataBarExtensionFieldsReachTheModelWhenEngaged) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  fm_cell_rect_t sqref{0, 0, 9, 0};
  fm_cf_rule_t rule = MakeDataBarRule(&sqref);
  rule.data_bar_gradient = FM_TRISTATE_FALSE;  // solid, not gradient
  rule.data_bar_axis_position = 1;             // middle
  rule.data_bar_negative_fill = CfRgb(255, 0, 0, 255);
  rule.data_bar_border = CfRgb(1, 2, 3, 255);
  rule.data_bar_negative_border = CfRgb(4, 5, 6, 255);
  rule.data_bar_axis_color = CfRgb(7, 8, 9, 255);

  const char* rule_id = nullptr;
  ASSERT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &rule, &rule_id), 0) << fm_get_last_error_message();

  const formulon::cf::DataBarSpec& spec = OnlyDataBarSpec(wb.handle);
  EXPECT_FALSE(spec.gradient);
  EXPECT_EQ(spec.axis_position, formulon::cf::DataBarAxisPosition::Middle);
  EXPECT_EQ(spec.negative_fill.r, 255U);
  EXPECT_EQ(spec.negative_fill.g, 0U);
  ASSERT_TRUE(spec.border.has_value());
  EXPECT_EQ(spec.border->r, 1U);
  EXPECT_EQ(spec.border->b, 3U);
  ASSERT_TRUE(spec.negative_border.has_value());
  EXPECT_EQ(spec.negative_border->r, 4U);
  EXPECT_EQ(spec.negative_border->b, 6U);
  EXPECT_EQ(spec.axis_color.r, 7U);
  EXPECT_EQ(spec.axis_color.b, 9U);
}

TEST(FormulonCApiCfMutate, DataBarRuleSurvivesGetAtFedBackIntoAddRule) {
  // The only way to edit a CF rule through this ABI is get -> remove ->
  // add, so that path has to be an identity on the rule model, and the
  // record has to stay readable across the removal without the caller
  // copying anything out of it. Before the extension fields existed the
  // sequence silently reset axis, gradient and the negative colours to
  // their defaults.
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  fm_cell_rect_t sqref{0, 0, 9, 0};
  fm_cf_rule_t seed = MakeDataBarRule(&sqref);
  seed.data_bar_gradient = FM_TRISTATE_FALSE;
  seed.data_bar_axis_position = 1;  // middle
  seed.data_bar_negative_fill = CfRgb(200, 30, 40, 255);
  seed.data_bar_border = CfRgb(11, 22, 33, 255);
  seed.data_bar_axis_color = CfRgb(44, 55, 66, 255);
  const char* seed_id = nullptr;
  ASSERT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &seed, &seed_id), 0) << fm_get_last_error_message();

  // Read it back, change one unrelated field, and write it out again.
  fm_cf_rule_t round_trip = FM_STRUCT_INIT(fm_cf_rule_t);
  ASSERT_EQ(fm_sheet_get_cf_rule_at(wb.handle, 0, 0, &round_trip), 0);
  EXPECT_EQ(round_trip.data_bar_gradient, FM_TRISTATE_FALSE);
  EXPECT_EQ(round_trip.data_bar_axis_position, 1U);
  EXPECT_NE(round_trip.data_bar_negative_fill.kind, FM_COLOR_KIND_NONE);
  EXPECT_EQ(CfR(round_trip.data_bar_negative_fill), 200U);
  EXPECT_NE(round_trip.data_bar_border.kind, FM_COLOR_KIND_NONE);
  EXPECT_EQ(CfG(round_trip.data_bar_border), 22U);
  // No negative border was set, so the getter must report it absent
  // rather than handing back an engaged black.
  EXPECT_EQ(round_trip.data_bar_negative_border.kind, FM_COLOR_KIND_NONE);
  EXPECT_NE(round_trip.data_bar_axis_color.kind, FM_COLOR_KIND_NONE);
  EXPECT_EQ(CfB(round_trip.data_bar_axis_color), 66U);

  round_trip.stop_if_true = 1;
  // Another get would release the storage `round_trip` points into, so remove by its own id.
  ASSERT_EQ(fm_sheet_remove_cf_rule(wb.handle, 0, round_trip.id), 0);
  const char* rewritten_id = nullptr;
  ASSERT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &round_trip, &rewritten_id), 0) << fm_get_last_error_message();

  const formulon::cf::DataBarSpec& spec = OnlyDataBarSpec(wb.handle);
  EXPECT_FALSE(spec.gradient);
  EXPECT_EQ(spec.axis_position, formulon::cf::DataBarAxisPosition::Middle);
  EXPECT_EQ(spec.negative_fill.r, 200U);
  EXPECT_EQ(spec.negative_fill.g, 30U);
  ASSERT_TRUE(spec.border.has_value());
  EXPECT_EQ(spec.border->b, 33U);
  EXPECT_FALSE(spec.negative_border.has_value());
  EXPECT_EQ(spec.axis_color.g, 55U);
}

TEST(FormulonCApiCfMutate, GetAtRecordStaysReadableUntilTheNextGet) {
  // The record the getter fills has to outlive the mutations of the ABI's
  // own edit procedure, and unrelated reads that recycle the handle's text
  // scratch must not disturb it either. Only the next successful CF get
  // takes the storage back.
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  ASSERT_EQ(fm_sheet_set_text(wb.handle, 0, 5, 5, "unrelated"), 0);

  fm_cell_rect_t sqref[2]{{0, 0, 9, 0}, {4, 3, 14, 3}};
  fm_cf_rule_t seed = FM_STRUCT_INIT(fm_cf_rule_t);
  seed.id = "{AB000000-0000-0000-0000-000000000001}";
  seed.type = 2;  // ColorScale
  seed.ranges = sqref;
  seed.range_count = 2;
  seed.formula1 = "SEEDFORMULA";
  fm_cfvo_t thresholds[2]{};
  thresholds[0].type = 0;  // Number
  thresholds[0].value = "11";
  thresholds[1].type = 0;
  thresholds[1].value = "33";
  fm_color_t colors[2]{CfRgb(255, 0, 0, 255), CfRgb(0, 255, 0, 255)};
  seed.color_scale_thresholds = thresholds;
  seed.color_scale_colors = colors;
  seed.color_scale_count = 2;
  const char* seed_id = nullptr;
  ASSERT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &seed, &seed_id), 0) << fm_get_last_error_message();

  // Take the id first: another get would end the held record's lifetime.
  const std::string rule_id = CfRuleIdAt(wb.handle, 0, 0);
  fm_cf_rule_t held = FM_STRUCT_INIT(fm_cf_rule_t);
  ASSERT_EQ(fm_sheet_get_cf_rule_at(wb.handle, 0, 0, &held), 0);
  ASSERT_NE(held.ranges, nullptr);
  ASSERT_EQ(held.range_count, 2U);
  ASSERT_EQ(held.color_scale_count, 2U);

  // A removal frees the block the rule lived in.
  ASSERT_EQ(fm_sheet_remove_cf_rule(wb.handle, 0, rule_id.c_str()), 0);
  std::size_t remaining = 0;
  ASSERT_EQ(fm_sheet_get_cf_rule_count(wb.handle, 0, &remaining), 0);
  ASSERT_EQ(remaining, 0U);
  EXPECT_STREQ(held.id, "{AB000000-0000-0000-0000-000000000001}");
  EXPECT_STREQ(held.formula1, "=SEEDFORMULA");
  EXPECT_EQ(held.ranges[1].first_col, 3U);
  EXPECT_EQ(held.ranges[1].last_row, 14U);
  EXPECT_STREQ(held.color_scale_thresholds[1].value, "33");

  // An unrelated text read recycles `read_scratch`.
  fm_value_t unrelated{};
  ASSERT_EQ(fm_sheet_get_value(wb.handle, 0, 5, 5, &unrelated), 0);
  EXPECT_STREQ(held.id, "{AB000000-0000-0000-0000-000000000001}");
  EXPECT_STREQ(held.color_scale_thresholds[0].value, "11");

  // Feeding the held record straight back is the documented edit path; it
  // must not need a caller-side copy of anything.
  const char* rewritten_id = nullptr;
  ASSERT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &held, &rewritten_id), 0) << fm_get_last_error_message();
  const auto& blocks = wb.handle->workbook().sheet(0).conditional_formats();
  ASSERT_EQ(blocks.size(), 1U);
  ASSERT_EQ(blocks[0].sqref.size(), 2U);
  EXPECT_EQ(blocks[0].sqref[1], MakeRange(4, 3, 14, 3));
  EXPECT_EQ(blocks[0].rules[0].id, "{AB000000-0000-0000-0000-000000000001}");
  ASSERT_TRUE(blocks[0].rules[0].color_scale.has_value());
  EXPECT_EQ(blocks[0].rules[0].color_scale->thresholds[1].value, "33");
}

TEST(FormulonCApiCfMutate, DataBarRejectsInvertedLengthsAndUnknownAxisPosition) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  fm_cell_rect_t sqref{0, 0, 9, 0};

  fm_cf_rule_t inverted = MakeDataBarRule(&sqref);
  inverted.has_data_bar_min_length_pct = 1;
  inverted.data_bar_min_length_pct = 90;
  inverted.has_data_bar_max_length_pct = 1;
  inverted.data_bar_max_length_pct = 10;
  const char* rule_id = nullptr;
  EXPECT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &inverted, &rule_id),
            static_cast<fm_status_t>(formulon::FormulonErrorCode::kInvalidArgument));

  fm_cf_rule_t bad_axis = MakeDataBarRule(&sqref);
  bad_axis.data_bar_axis_position = 3;  // one past `none`
  EXPECT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &bad_axis, &rule_id),
            static_cast<fm_status_t>(formulon::FormulonErrorCode::kInvalidArgument));
}

TEST(FormulonCApiCfMutate, ThresholdStringsStayLiveWhileLaterPayloadsArePulled) {
  // Mirrors what the JS bindings do for a rule object that carries more
  // than one payload key: every threshold string is pulled into one
  // caller-side store, and the record keeps a borrowed view of each. The
  // store must therefore not relocate bytes an earlier pull already
  // published into the record - which is what a growing vector does on
  // the second short string it holds.
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  formulon::c_api::BorrowedStringArena strings;

  fm_cell_rect_t sqref{0, 0, 9, 0};
  fm_cf_rule_t rule = FM_STRUCT_INIT(fm_cf_rule_t);
  rule.type = 2;  // ColorScale
  rule.ranges = &sqref;
  rule.range_count = 1;

  fm_cfvo_t thresholds[3]{};
  const char* const kThresholdValues[3] = {"11", "22", "33"};
  for (std::size_t i = 0; i < 3; ++i) {
    thresholds[i].type = 0;  // Number
    thresholds[i].gte = FM_TRISTATE_TRUE;
    thresholds[i].value = strings.emplace(kThresholdValues[i]);
  }
  fm_color_t colors[3]{CfRgb(255, 0, 0, 255), CfRgb(255, 255, 0, 255), CfRgb(0, 255, 0, 255)};
  rule.color_scale_thresholds = thresholds;
  rule.color_scale_colors = colors;
  rule.color_scale_count = 3;

  // The same JS object also carried `dataBar` and `iconSet` keys, so the
  // binding pulls their threshold strings into the same store after the
  // colorScale views are already in the record.
  rule.has_data_bar = 1;
  rule.data_bar_min.type = 0;
  rule.data_bar_min.value = strings.emplace("5");
  rule.data_bar_max.type = 0;
  rule.data_bar_max.value = strings.emplace("95");
  fm_cfvo_t icon_thresholds[2]{};
  icon_thresholds[0].type = 1;  // Percent
  icon_thresholds[0].value = strings.emplace("40");
  icon_thresholds[1].type = 1;
  icon_thresholds[1].value = strings.emplace("80");
  rule.has_icon_set = 1;
  rule.icon_set_thresholds = icon_thresholds;
  rule.icon_set_threshold_count = 2;

  const char* rule_id = nullptr;
  ASSERT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &rule, &rule_id), 0) << fm_get_last_error_message();

  const auto& blocks = wb.handle->workbook().sheet(0).conditional_formats();
  ASSERT_EQ(blocks.size(), 1U);
  ASSERT_TRUE(blocks[0].rules[0].color_scale.has_value());
  const auto& stored = blocks[0].rules[0].color_scale->thresholds;
  ASSERT_EQ(stored.size(), 3U);
  EXPECT_EQ(stored[0].value, "11");
  EXPECT_EQ(stored[1].value, "22");
  EXPECT_EQ(stored[2].value, "33");

  BufferGuard saved;
  ASSERT_EQ(fm_workbook_save(wb.handle, FM_WORKBOOK_FORMAT_XLSX, &saved.data, &saved.len), 0);
  ASSERT_GT(saved.len, 0U);
  WorkbookGuard reloaded;
  ASSERT_EQ(fm_workbook_load(saved.data, saved.len, nullptr, &reloaded.handle), 0);
  const auto& reloaded_blocks = reloaded.handle->workbook().sheet(0).conditional_formats();
  ASSERT_EQ(reloaded_blocks.size(), 1U);
  ASSERT_TRUE(reloaded_blocks[0].rules[0].color_scale.has_value());
  const auto& reloaded_thresholds = reloaded_blocks[0].rules[0].color_scale->thresholds;
  ASSERT_EQ(reloaded_thresholds.size(), 3U);
  EXPECT_EQ(reloaded_thresholds[0].value, "11");
  EXPECT_EQ(reloaded_thresholds[1].value, "22");
  EXPECT_EQ(reloaded_thresholds[2].value, "33");
}

TEST(FormulonCApiCfMutate, RuleEngagingSeveralVisualPayloadsSurfacesLivePointers) {
  // `cf::CFRule` declares the three visual payloads mutually exclusive,
  // but a rule can only be trusted to honour that once every producer
  // does. The getter must keep every pointer it writes into the record
  // valid until it returns, including for a rule that engages two.
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  auto& sheet = wb.handle->workbook().sheet(0);
  formulon::cf::ConditionalFormat block{};
  block.sqref.push_back(MakeRange(0, 0, 9, 0));
  formulon::cf::CFRule rule;
  rule.type = formulon::cf::RuleType::ColorScale;
  rule.priority = 1;
  formulon::cf::ColorScaleSpec color_scale;
  for (const char* value : {"11", "22", "33"}) {
    formulon::cf::CfValueObject cfvo;
    cfvo.type = formulon::cf::CfvoType::Number;
    cfvo.value = value;
    color_scale.thresholds.push_back(cfvo);
    color_scale.colors.push_back(formulon::cf::Color{255, 0, 0, 255});
  }
  rule.color_scale = std::move(color_scale);
  formulon::cf::IconSetSpec icon_set;
  for (const char* value : {"40", "80"}) {
    formulon::cf::CfValueObject cfvo;
    cfvo.type = formulon::cf::CfvoType::Percent;
    cfvo.value = value;
    icon_set.thresholds.push_back(cfvo);
  }
  rule.icon_set = std::move(icon_set);
  block.rules.push_back(std::move(rule));
  sheet.mutable_conditional_formats().push_back(std::move(block));

  fm_cf_rule_t out = FM_STRUCT_INIT(fm_cf_rule_t);
  ASSERT_EQ(fm_sheet_get_cf_rule_at(wb.handle, 0, 0, &out), 0);
  ASSERT_EQ(out.color_scale_count, 3U);
  ASSERT_NE(out.color_scale_thresholds, nullptr);
  ASSERT_NE(out.color_scale_colors, nullptr);
  // Read after the iconSet payload was filled: the colorScale array must
  // not have moved out from under the pointer already in the record.
  EXPECT_STREQ(out.color_scale_thresholds[0].value, "11");
  EXPECT_STREQ(out.color_scale_thresholds[2].value, "33");
  EXPECT_EQ(CfR(out.color_scale_colors[0]), 255U);
  ASSERT_EQ(out.icon_set_threshold_count, 2U);
  ASSERT_NE(out.icon_set_thresholds, nullptr);
  EXPECT_STREQ(out.icon_set_thresholds[1].value, "80");
}

TEST(FormulonCApiCfMutate, UnsetDataBarColoursReadBackAsNoneAndASetBorderReadsBackItsRgb) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  fm_cell_rect_t sqref{0, 0, 9, 0};
  const fm_cf_rule_t plain = MakeDataBarRule(&sqref);
  ASSERT_EQ(plain.data_bar_negative_fill.kind, FM_COLOR_KIND_NONE);
  ASSERT_EQ(plain.data_bar_border.kind, FM_COLOR_KIND_NONE);
  ASSERT_EQ(plain.data_bar_negative_border.kind, FM_COLOR_KIND_NONE);
  ASSERT_EQ(plain.data_bar_axis_color.kind, FM_COLOR_KIND_NONE);
  const char* plain_id = nullptr;
  ASSERT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &plain, &plain_id), 0) << fm_get_last_error_message();

  fm_cf_rule_t back = FM_STRUCT_INIT(fm_cf_rule_t);
  ASSERT_EQ(fm_sheet_get_cf_rule_at(wb.handle, 0, 0, &back), 0) << fm_get_last_error_message();
  EXPECT_EQ(back.data_bar_border.kind, FM_COLOR_KIND_NONE);
  EXPECT_EQ(back.data_bar_negative_border.kind, FM_COLOR_KIND_NONE);

  ASSERT_EQ(fm_sheet_remove_cf_rule(wb.handle, 0, CfRuleIdAt(wb.handle, 0, 0).c_str()), 0);
  fm_cf_rule_t bordered = MakeDataBarRule(&sqref);
  bordered.data_bar_border = CfRgb(11, 22, 33, 255);
  const char* bordered_id = nullptr;
  ASSERT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &bordered, &bordered_id), 0) << fm_get_last_error_message();
  fm_cf_rule_t bordered_back = FM_STRUCT_INIT(fm_cf_rule_t);
  ASSERT_EQ(fm_sheet_get_cf_rule_at(wb.handle, 0, 0, &bordered_back), 0);
  EXPECT_EQ(bordered_back.data_bar_border.kind, FM_COLOR_KIND_RGB);
  EXPECT_EQ(CfR(bordered_back.data_bar_border), 11U);
  EXPECT_EQ(CfG(bordered_back.data_bar_border), 22U);
  EXPECT_EQ(CfB(bordered_back.data_bar_border), 33U);
  EXPECT_EQ(bordered_back.data_bar_negative_border.kind, FM_COLOR_KIND_NONE);
}

// Builds with assertions overwrite released transient storage with a marker byte and keep it unreused until the
// next release, so a borrowed view read after the next get fails the same way every time.
TEST(FormulonCApiCfMutate, AViewReadAfterTheNextGetSeesTheReleasedMarker) {
#ifdef NDEBUG
  GTEST_SKIP() << "the marker is written only in builds with assertions";
#else
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  ASSERT_EQ(fm_sheet_set_text(wb.handle, 0, 0, 0, "hello"), 0);
  fm_value_t first{};
  ASSERT_EQ(fm_sheet_get_value(wb.handle, 0, 0, 0, &first), 0);
  ASSERT_EQ(first.kind, FM_VALUE_KIND_TEXT);
  const char* stale_text = first.u.text;
  fm_value_t second{};
  ASSERT_EQ(fm_sheet_get_value(wb.handle, 0, 0, 0, &second), 0);
  EXPECT_EQ(std::string(stale_text), std::string(5, '\xDD'));
  EXPECT_STREQ(second.u.text, "hello");

  // A CF rule held across a second get is refused when written back, every time.
  const fm_cell_rect_t sqref{0, 0, 9, 0};
  const fm_cf_rule_t seed = MakeDataBarRule(&sqref);
  const char* seed_id = nullptr;
  ASSERT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &seed, &seed_id), 0) << fm_get_last_error_message();
  fm_cf_rule_t held = FM_STRUCT_INIT(fm_cf_rule_t);
  ASSERT_EQ(fm_sheet_get_cf_rule_at(wb.handle, 0, 0, &held), 0);
  const std::string id = held.id;
  fm_cf_rule_t again = FM_STRUCT_INIT(fm_cf_rule_t);
  ASSERT_EQ(fm_sheet_get_cf_rule_at(wb.handle, 0, 0, &again), 0);
  EXPECT_EQ(std::string(held.id), std::string(id.size(), '\xDD'));
  ASSERT_EQ(fm_sheet_remove_cf_rule(wb.handle, 0, again.id), 0);
  const char* readded_id = nullptr;
  EXPECT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &held, &readded_id), FM_STATUS_INVALID_ARGUMENT);
#endif
}

namespace {

fm_cf_rule_t ReadRuleAt(const fm_workbook_t* handle, std::size_t sheet, std::size_t index) {
  fm_cf_rule_t out = FM_STRUCT_INIT(fm_cf_rule_t);
  EXPECT_EQ(fm_sheet_get_cf_rule_at(handle, sheet, index, &out), 0) << fm_get_last_error_message();
  return out;
}

// A payload that states nothing beyond what the rule type requires.
fm_cf_rule_t ZeroAboveAverage(const fm_cell_rect_t* sqref) {
  fm_cf_rule_t rule = FM_STRUCT_INIT(fm_cf_rule_t);
  rule.type = FM_CF_RULE_TYPE_ABOVE_AVERAGE;
  rule.ranges = sqref;
  rule.range_count = 1;
  return rule;
}

fm_cf_rule_t ZeroDataBar(const fm_cell_rect_t* sqref) {
  fm_cf_rule_t rule = FM_STRUCT_INIT(fm_cf_rule_t);
  rule.type = FM_CF_RULE_TYPE_DATA_BAR;
  rule.ranges = sqref;
  rule.range_count = 1;
  rule.has_data_bar = 1;
  rule.data_bar_min.type = 3;  // Min
  rule.data_bar_max.type = 4;  // Max
  rule.data_bar_fill = CfRgb(99, 142, 198, 255);
  return rule;
}

fm_cf_rule_t ZeroIconSet(const fm_cell_rect_t* sqref, fm_cfvo_t* thresholds) {
  fm_cf_rule_t rule = FM_STRUCT_INIT(fm_cf_rule_t);
  rule.type = FM_CF_RULE_TYPE_ICON_SET;
  rule.ranges = sqref;
  rule.range_count = 1;
  rule.has_icon_set = 1;
  rule.icon_set = 0;  // Three_Arrows
  thresholds[0].type = 1;
  thresholds[0].value = "33";
  thresholds[1].type = 1;
  thresholds[1].value = "67";
  rule.icon_set_thresholds = thresholds;
  rule.icon_set_threshold_count = 2;
  return rule;
}

}  // namespace

TEST(FormulonCApiCfMutate, ZeroAboveAverageRuleMatchesValuesAboveTheAverage) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  fm_cell_rect_t sqref{0, 0, 9, 0};
  const fm_cf_rule_t rule = ZeroAboveAverage(&sqref);
  const char* rule_id = nullptr;
  ASSERT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &rule, &rule_id), 0) << fm_get_last_error_message();
  EXPECT_TRUE(wb.handle->workbook().sheet(0).conditional_formats()[0].rules[0].above_average);
  EXPECT_EQ(ReadRuleAt(wb.handle, 0, 0).above_average, FM_TRISTATE_TRUE);
}

TEST(FormulonCApiCfMutate, ZeroDataBarRuleReadsExcelDefaults) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  fm_cell_rect_t sqref{0, 0, 9, 0};
  const fm_cf_rule_t rule = ZeroDataBar(&sqref);
  const char* rule_id = nullptr;
  ASSERT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &rule, &rule_id), 0) << fm_get_last_error_message();
  const fm_cf_rule_t out = ReadRuleAt(wb.handle, 0, 0);
  EXPECT_EQ(out.data_bar_show_value, FM_TRISTATE_TRUE);
  EXPECT_EQ(out.has_data_bar_min_length_pct, 1);
  EXPECT_EQ(out.data_bar_min_length_pct, 10U);
  EXPECT_EQ(out.has_data_bar_max_length_pct, 1);
  EXPECT_EQ(out.data_bar_max_length_pct, 90U);
  EXPECT_EQ(out.data_bar_gradient, FM_TRISTATE_TRUE);
  EXPECT_EQ(out.data_bar_axis_position, FM_CF_DATA_BAR_AXIS_POSITION_AUTOMATIC);
}

TEST(FormulonCApiCfMutate, ZeroIconSetRuleReadsTrueTristates) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  fm_cell_rect_t sqref{0, 0, 9, 0};
  fm_cfvo_t thresholds[2]{};
  const fm_cf_rule_t rule = ZeroIconSet(&sqref, thresholds);
  const char* rule_id = nullptr;
  ASSERT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &rule, &rule_id), 0) << fm_get_last_error_message();
  const fm_cf_rule_t out = ReadRuleAt(wb.handle, 0, 0);
  EXPECT_EQ(out.icon_set_show_value, FM_TRISTATE_TRUE);
  EXPECT_EQ(out.icon_set_percent, FM_TRISTATE_TRUE);
}

TEST(FormulonCApiCfMutate, FalseTristatesReadFalse) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  fm_cell_rect_t sqref{0, 0, 9, 0};
  const char* rule_id = nullptr;

  fm_cf_rule_t above = ZeroAboveAverage(&sqref);
  above.above_average = FM_TRISTATE_FALSE;
  ASSERT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &above, &rule_id), 0) << fm_get_last_error_message();
  EXPECT_FALSE(wb.handle->workbook().sheet(0).conditional_formats()[0].rules[0].above_average);
  EXPECT_EQ(ReadRuleAt(wb.handle, 0, 0).above_average, FM_TRISTATE_FALSE);

  fm_cf_rule_t bar = ZeroDataBar(&sqref);
  bar.data_bar_show_value = FM_TRISTATE_FALSE;
  bar.data_bar_gradient = FM_TRISTATE_FALSE;
  ASSERT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &bar, &rule_id), 0) << fm_get_last_error_message();
  const fm_cf_rule_t bar_out = ReadRuleAt(wb.handle, 0, 1);
  EXPECT_EQ(bar_out.data_bar_show_value, FM_TRISTATE_FALSE);
  EXPECT_EQ(bar_out.data_bar_gradient, FM_TRISTATE_FALSE);

  fm_cfvo_t thresholds[2]{};
  fm_cf_rule_t icons = ZeroIconSet(&sqref, thresholds);
  icons.icon_set_show_value = FM_TRISTATE_FALSE;
  icons.icon_set_percent = FM_TRISTATE_FALSE;
  ASSERT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &icons, &rule_id), 0) << fm_get_last_error_message();
  const fm_cf_rule_t icons_out = ReadRuleAt(wb.handle, 0, 2);
  EXPECT_EQ(icons_out.icon_set_show_value, FM_TRISTATE_FALSE);
  EXPECT_EQ(icons_out.icon_set_percent, FM_TRISTATE_FALSE);
}

TEST(FormulonCApiCfMutate, TristatesOutsideTheEnumerationAreRefused) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  fm_cell_rect_t sqref{0, 0, 9, 0};
  fm_cfvo_t thresholds[2]{};
  const char* rule_id = nullptr;
  for (const int32_t bad : {3, -1}) {
    fm_cf_rule_t above = ZeroAboveAverage(&sqref);
    above.above_average = bad;
    EXPECT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &above, &rule_id), FM_STATUS_INVALID_ARGUMENT);

    fm_cf_rule_t show = ZeroDataBar(&sqref);
    show.data_bar_show_value = bad;
    EXPECT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &show, &rule_id), FM_STATUS_INVALID_ARGUMENT);

    fm_cf_rule_t gradient = ZeroDataBar(&sqref);
    gradient.data_bar_gradient = bad;
    EXPECT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &gradient, &rule_id), FM_STATUS_INVALID_ARGUMENT);

    fm_cf_rule_t icon_show = ZeroIconSet(&sqref, thresholds);
    icon_show.icon_set_show_value = bad;
    EXPECT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &icon_show, &rule_id), FM_STATUS_INVALID_ARGUMENT);

    fm_cf_rule_t icon_percent = ZeroIconSet(&sqref, thresholds);
    icon_percent.icon_set_percent = bad;
    EXPECT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &icon_percent, &rule_id), FM_STATUS_INVALID_ARGUMENT);
  }
  size_t count = 99U;
  ASSERT_EQ(fm_sheet_get_cf_rule_count(wb.handle, 0, &count), 0);
  EXPECT_EQ(count, 0U);
}

TEST(FormulonCApiCfMutate, DataBarLengthsFollowTheirFlags) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  fm_cell_rect_t sqref{0, 0, 9, 0};
  const char* rule_id = nullptr;

  fm_cf_rule_t too_long = ZeroDataBar(&sqref);
  too_long.has_data_bar_min_length_pct = 1;
  too_long.data_bar_min_length_pct = 101;
  EXPECT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &too_long, &rule_id), FM_STATUS_INVALID_ARGUMENT);

  // The unstated maximum is 90, so a stated minimum of 95 inverts the bar.
  fm_cf_rule_t inverted = ZeroDataBar(&sqref);
  inverted.has_data_bar_min_length_pct = 1;
  inverted.data_bar_min_length_pct = 95;
  EXPECT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &inverted, &rule_id), FM_STATUS_INVALID_ARGUMENT);

  // A value behind a zero flag is ignored.
  fm_cf_rule_t ignored = ZeroDataBar(&sqref);
  ignored.data_bar_min_length_pct = 200;
  ASSERT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &ignored, &rule_id), 0) << fm_get_last_error_message();
  const fm_cf_rule_t out = ReadRuleAt(wb.handle, 0, 0);
  EXPECT_EQ(out.has_data_bar_min_length_pct, 1);
  EXPECT_EQ(out.data_bar_min_length_pct, 10U);
}

TEST(FormulonCApiCfMutate, ReadRecordsAddBackOnAnotherSheetFieldEqual) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  size_t second = 0;
  ASSERT_EQ(fm_workbook_add_sheet(wb.handle, "Second", 1, &second), 0) << fm_get_last_error_message();
  fm_cell_rect_t sqref{0, 0, 9, 0};
  fm_cfvo_t thresholds[2]{};
  const char* rule_id = nullptr;

  fm_cf_rule_t above = ZeroAboveAverage(&sqref);
  above.above_average = FM_TRISTATE_FALSE;
  fm_cf_rule_t bar = ZeroDataBar(&sqref);
  bar.data_bar_show_value = FM_TRISTATE_FALSE;
  bar.data_bar_gradient = FM_TRISTATE_FALSE;
  bar.has_data_bar_min_length_pct = 1;
  bar.data_bar_min_length_pct = 20;
  bar.data_bar_axis_position = FM_CF_DATA_BAR_AXIS_POSITION_MIDDLE;
  fm_cf_rule_t icons = ZeroIconSet(&sqref, thresholds);
  icons.icon_set_percent = FM_TRISTATE_FALSE;
  for (const fm_cf_rule_t* seed : {&above, &bar, &icons}) {
    ASSERT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, seed, &rule_id), 0) << fm_get_last_error_message();
  }

  for (std::size_t i = 0; i < 3U; ++i) {
    const fm_cf_rule_t first = ReadRuleAt(wb.handle, 0, i);
    ASSERT_EQ(fm_sheet_add_cf_rule(wb.handle, second, &first, &rule_id), 0) << fm_get_last_error_message();
    const fm_cf_rule_t again = ReadRuleAt(wb.handle, second, i);
    EXPECT_EQ(again.above_average, first.above_average);
    EXPECT_EQ(again.data_bar_show_value, first.data_bar_show_value);
    EXPECT_EQ(again.has_data_bar_min_length_pct, first.has_data_bar_min_length_pct);
    EXPECT_EQ(again.data_bar_min_length_pct, first.data_bar_min_length_pct);
    EXPECT_EQ(again.has_data_bar_max_length_pct, first.has_data_bar_max_length_pct);
    EXPECT_EQ(again.data_bar_max_length_pct, first.data_bar_max_length_pct);
    EXPECT_EQ(again.data_bar_gradient, first.data_bar_gradient);
    EXPECT_EQ(again.data_bar_axis_position, first.data_bar_axis_position);
    EXPECT_EQ(again.icon_set_show_value, first.icon_set_show_value);
    EXPECT_EQ(again.icon_set_percent, first.icon_set_percent);
    EXPECT_EQ(again.has_icon_set_floor, first.has_icon_set_floor);
  }
}

TEST(FormulonCApiCfMutate, UpdateSetsTristateAndLengthFields) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  fm_cell_rect_t sqref{0, 0, 9, 0};
  const fm_cf_rule_t bar = ZeroDataBar(&sqref);
  const char* rule_id = nullptr;
  ASSERT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &bar, &rule_id), 0) << fm_get_last_error_message();
  const std::string id = rule_id;

  fm_cf_rule_patch_t patch = FM_STRUCT_INIT(fm_cf_rule_patch_t);
  patch.data_bar.show_value_op = FM_PATCH_OP_SET;
  patch.data_bar.show_value = 0;
  patch.data_bar.min_length_pct_op = FM_PATCH_OP_SET;
  patch.data_bar.min_length_pct = 20;
  ASSERT_EQ(fm_sheet_update_cf_rule(wb.handle, 0, id.c_str(), &patch), 0) << fm_get_last_error_message();
  const fm_cf_rule_t out = ReadRuleAt(wb.handle, 0, 0);
  EXPECT_EQ(out.data_bar_show_value, FM_TRISTATE_FALSE);
  EXPECT_EQ(out.has_data_bar_min_length_pct, 1);
  EXPECT_EQ(out.data_bar_min_length_pct, 20U);
}

TEST(FormulonCApiCfMutate, ShapesExcelRepairsOnOpenAreRefusedAtEntry) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  fm_cell_rect_t sqref{0, 0, 9, 0};
  const char* rule_id = nullptr;
  const auto refused = static_cast<fm_status_t>(formulon::FormulonErrorCode::kInvalidArgument);

  fm_cf_rule_t max_at_min = MakeDataBarRule(&sqref);
  max_at_min.data_bar_min.type = FM_CF_VALUE_OBJECT_TYPE_AUTO_MAX;
  EXPECT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &max_at_min, &rule_id), refused);
  EXPECT_STREQ(fm_get_last_error_message(), "rule.data_bar_min.type must not be the automatic maximum");

  fm_cf_rule_t min_at_max = MakeDataBarRule(&sqref);
  min_at_max.data_bar_max.type = FM_CF_VALUE_OBJECT_TYPE_AUTO_MIN;
  EXPECT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &min_at_max, &rule_id), refused);
  EXPECT_STREQ(fm_get_last_error_message(), "rule.data_bar_max.type must not be the automatic minimum");

  fm_cf_rule_t unknown_type = MakeDataBarRule(&sqref);
  unknown_type.data_bar_min.type = FM_CF_VALUE_OBJECT_TYPE_AUTO_MAX + 1;
  EXPECT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &unknown_type, &rule_id), refused);

  fm_cfvo_t six[5]{};
  for (fm_cfvo_t& t : six) {
    t.type = FM_CF_VALUE_OBJECT_TYPE_PERCENT;
    t.value = "50";
  }
  fm_cf_rule_t extra_bounds = FM_STRUCT_INIT(fm_cf_rule_t);
  extra_bounds.type = 4;  // IconSet
  extra_bounds.ranges = &sqref;
  extra_bounds.range_count = 1;
  extra_bounds.has_icon_set = 1;
  extra_bounds.icon_set = FM_ICON_SET_NAME_FIVE_ARROWS;
  extra_bounds.icon_set_thresholds = six;
  extra_bounds.icon_set_threshold_count = 5;
  EXPECT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &extra_bounds, &rule_id), refused);

  fm_cf_icon_t icons[6]{};
  fm_cf_rule_t extra_icons = extra_bounds;
  extra_icons.icon_set = FM_ICON_SET_NAME_THREE_ARROWS;
  extra_icons.icon_set_threshold_count = 2;
  extra_icons.icon_set_icons = icons;
  extra_icons.icon_set_icon_count = 6;
  EXPECT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &extra_icons, &rule_id), refused);

  std::size_t count = 99;
  ASSERT_EQ(fm_sheet_get_cf_rule_count(wb.handle, 0, &count), 0);
  EXPECT_EQ(count, 0U);
}
