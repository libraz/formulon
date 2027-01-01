#include "cf/auto_filter_eval.h"

#include <cstddef>
#include <cstdint>
#include <cstdio>
#include <iterator>
#include <memory>
#include <optional>
#include <set>
#include <string>
#include <utility>
#include <vector>

#include "calc_settings.h"
#include "cf/cf_evaluator.h"
#include "cf/cf_types.h"
#include "eval/eval_context.h"
#include "eval/eval_state.h"
#include "eval/function_registry.h"
#include "eval/recalc_engine.h"
#include "excel_profile.h"
#include "gtest/gtest.h"
#include "io/ooxml_reader.h"
#include "io/xlsb/reader.h"
#include "sheet.h"
#include "sheet_layout_edit.h"
#include "styles.h"
#include "util/test_eval_helpers.h"
#include "utils/arena.h"
#include "utils/date_time.h"
#include "value.h"
#include "workbook.h"

#ifndef FORMULON_FIXTURES_DIR
#error "FORMULON_FIXTURES_DIR must be defined by the build"
#endif

namespace formulon {
namespace {

std::vector<std::uint8_t> ReadFile(const char* file) {
  std::vector<std::uint8_t> out;
  const std::string path = std::string(FORMULON_FIXTURES_DIR) + "/excel/" + file;
  FILE* fp = std::fopen(path.c_str(), "rb");
  if (fp == nullptr) {
    ADD_FAILURE() << "could not open fixture: " << path;
    return out;
  }
  std::fseek(fp, 0, SEEK_END);
  const long size = std::ftell(fp);
  std::fseek(fp, 0, SEEK_SET);
  out.resize(size > 0 ? static_cast<std::size_t>(size) : 0U);
  if (std::fread(out.data(), 1, out.size(), fp) != out.size()) {
    ADD_FAILURE() << "short read on fixture: " << path;
    out.clear();
  }
  std::fclose(fp);
  return out;
}

bool RowHidden(const Sheet& sheet, std::uint32_t row) {
  for (const RowLayout& r : sheet.layout().row_overrides) {
    if (r.row == row) {
      return r.hidden;
    }
  }
  return false;
}

void SetRowHidden(Sheet& sheet, std::uint32_t row, bool hidden) {
  upsert_row_override(sheet.mutable_layout(), row, sheet.format_defaults().zero_height).hidden = hidden;
}

// Every sheet of this workbook was filtered and then saved by Excel, so its
// saved row-hidden state is the visible set Mac Excel (ja-JP) computed. Relative-date
// cases were filtered on Monday 2026-10-05.
std::unique_ptr<Workbook> LoadKinds() {
  const std::vector<std::uint8_t> bytes = ReadFile("auto_filter_kinds.xlsx");
  auto read = io::read_ooxml(io::ByteSpan{bytes.data(), bytes.size()});
  if (!read) {
    ADD_FAILURE() << "fixture did not load";
    return nullptr;
  }
  auto wb = std::make_unique<Workbook>(std::move(read.value().workbook));
  wb->set_pinned_now(date_time::CivilTime{{2026, 10, 5U}, {12U, 0U, 0U}});
  wb->set_excel_profile(mac_365_ja_jp_profile());
  return wb;
}

TEST(AutoFilterEval, ProbeTable) {
  std::unique_ptr<Workbook> wb = LoadKinds();
  ASSERT_NE(wb, nullptr);
  ASSERT_EQ(wb->sheet_count(), 60U);
  std::size_t evaluated = 0;
  for (std::size_t i = 0; i < wb->sheet_count(); ++i) {
    const Sheet& sheet = wb->sheet(i);
    const AutoFilter* filter = sheet.auto_filter();
    ASSERT_NE(filter, nullptr) << sheet.name();
    auto visible = evaluate_auto_filter(*wb, sheet, *filter);
    ASSERT_TRUE(static_cast<bool>(visible)) << sheet.name();
    ASSERT_EQ(visible.value().size(), filter->range.last_row - filter->range.first_row) << sheet.name();
    std::string mismatched;
    for (std::uint32_t k = 0; k < visible.value().size(); ++k) {
      const std::uint32_t row = filter->range.first_row + 1U + k;
      if (visible.value()[k] == RowHidden(sheet, row)) {
        mismatched += " " + std::to_string(row + 1U);
      }
    }
    EXPECT_TRUE(mismatched.empty()) << sheet.name() << " differs on rows" << mismatched;
    ++evaluated;
  }
  EXPECT_EQ(evaluated, 60U);
}

// Excel's saves of one criterion per operand kind under >, <= (afilter/flag), = and <> (afilter/equal): <= keeps the
// texts a pattern matches and > the rest, `~*` and `~?` match the literal character, and an operand without `*` or
// `?` (~~B included) compares as literal text. The saved row-hidden state is the visible set Mac Excel computed.
TEST(AutoFilterEval, OrderingCriteriaAgainstPatternsMatchExcelsRows) {
  for (const char* name : {
           "flag/A_gt_B",         "flag/A_gt_Bq",         "flag/A_gt_Bescq",     "flag/A_gt_Bescstar",
           "flag/A_gt_BstarC",    "flag/A_gt_esctildeB",  "flag/A_gt_star",      "flag/A_le_B",
           "flag/A_le_Bq",        "flag/A_le_Bescq",      "flag/A_le_Bescstar",  "flag/A_le_BstarC",
           "flag/A_le_esctildeB", "flag/A_le_star",       "equal/A_eq_B",        "equal/A_eq_Bstar",
           "equal/A_eq_Bescstar", "equal/A_eq_Bescq",     "equal/A_eq_tildeB",   "equal/A_eq_esctildeB",
           "equal/A_ne_B",        "equal/A_ne_Bstar",     "equal/A_ne_Bescstar", "equal/A_ne_Bescq",
           "equal/A_ne_tildeB",   "equal/A_ne_esctildeB",
       }) {
    SCOPED_TRACE(name);
    const std::vector<std::uint8_t> bytes = ReadFile((std::string("afilter/") + name + ".xlsb").c_str());
    auto read = io::xlsb::read_xlsb(io::ByteSpan{bytes.data(), bytes.size()});
    ASSERT_TRUE(static_cast<bool>(read)) << read.error().message();
    Workbook& wb = read.value().workbook;
    wb.set_excel_profile(mac_365_ja_jp_profile());
    const Sheet& sheet = wb.sheet(0);
    const AutoFilter* filter = sheet.auto_filter();
    ASSERT_NE(filter, nullptr);
    auto visible = evaluate_auto_filter(wb, sheet, *filter);
    ASSERT_TRUE(static_cast<bool>(visible));
    ASSERT_EQ(visible.value().size(), filter->range.last_row - filter->range.first_row);
    std::string mismatched;
    for (std::uint32_t k = 0; k < visible.value().size(); ++k) {
      const std::uint32_t row = filter->range.first_row + 1U + k;
      if (visible.value()[k] == RowHidden(sheet, row)) {
        mismatched += " " + std::to_string(row + 1U);
      }
    }
    EXPECT_TRUE(mismatched.empty()) << "differs on rows" << mismatched;
  }
}

TEST(AutoFilterEval, IconFilterMatchesConditionalFormatIconsAcrossVisibleRows) {
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  sheet.set_cell_value(0, 0, Value::text("header"));
  const std::vector<double> values{10.0, 30.0, 50.0, 70.0, 90.0};
  for (std::size_t i = 0; i < values.size(); ++i) {
    sheet.set_cell_value(static_cast<std::uint32_t>(i + 1U), 0, Value::number(values[i]));
  }

  cf::CFRule icon_rule;
  icon_rule.type = cf::RuleType::IconSet;
  icon_rule.priority = 1;
  icon_rule.id = "arrows";
  cf::IconSetSpec icon_spec;
  icon_spec.name = cf::IconSetName::Three_Arrows;
  icon_spec.floor = cf::CfValueObject{cf::CfvoType::Number, "0", true};
  icon_spec.thresholds = {cf::CfValueObject{cf::CfvoType::Number, "33", true},
                          cf::CfValueObject{cf::CfvoType::Number, "67", true}};
  icon_rule.icon_set = std::move(icon_spec);
  cf::ConditionalFormat conditional_format;
  conditional_format.sqref.push_back(cf::CFCellRange{CellAddress{1, 0}, CellAddress{5, 0}});
  conditional_format.rules.push_back(std::move(icon_rule));
  sheet.mutable_conditional_formats().push_back(std::move(conditional_format));

  AutoFilter filter;
  filter.range = MergeRange{0, 0, 5, 0};
  FilterColumn column;
  column.kind = FilterKind::kIcon;
  column.icon.icon_set = cf::IconSetName::Three_Arrows;
  column.icon.icon_id = 2U;
  filter.columns.push_back(std::move(column));

  const auto visible = evaluate_auto_filter(wb, sheet, filter);
  ASSERT_TRUE(static_cast<bool>(visible));
  ASSERT_EQ(visible.value().size(), values.size());
  EXPECT_EQ(visible.value(), (std::vector<bool>{false, false, false, true, true}));
}

TEST(AutoFilterEval, ConditionalFormatResourceFailureLeavesRowVisibilityUnchanged) {
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  sheet.set_cell_value(0U, 0U, Value::text("header"));
  sheet.set_cell_value(1U, 0U, Value::number(1.0));
  sheet.set_cell_value(2U, 0U, Value::number(2.0));
  SetRowHidden(sheet, 1U, true);
  SetRowHidden(sheet, 2U, false);

  cf::CFRule expression;
  expression.type = cf::RuleType::Expression;
  expression.priority = 1;
  expression.id = "resource-limited-expression";
  expression.formula1 = "A1>0";
  cf::ConditionalFormat block;
  block.sqref.push_back(cf::CFCellRange{CellAddress{1U, 0U}, CellAddress{2U, 0U}});
  block.rules.push_back(std::move(expression));
  sheet.mutable_conditional_formats().push_back(std::move(block));

  AutoFilter filter;
  filter.range = MergeRange{0U, 0U, 2U, 0U};
  FilterColumn column;
  column.kind = FilterKind::kColor;
  filter.columns.push_back(std::move(column));

  Arena arena(512U, 0U);
  AutoFilterEvalDeps deps;
  deps.arena = &arena;
  const auto result = apply_auto_filter(wb, 0U, filter, deps);

  ASSERT_FALSE(static_cast<bool>(result));
  EXPECT_EQ(result.error().code, FormulonErrorCode::kSecurityResourceLimit);
  EXPECT_NE(result.error().context().find("cell="), std::string::npos);
  EXPECT_EQ(result.error().context().rfind("part=cf_formula_arena limit=", 0U), 0U);
  EXPECT_EQ(result.error().context().find("requested="), std::string::npos);
  EXPECT_TRUE(RowHidden(sheet, 1U));
  EXPECT_FALSE(RowHidden(sheet, 2U));
}

// Under manual calculation a colour filter sees the fill a rule draws from a stale formula cell's stored value, the
// fill the sheet shows, not one from the cell evaluated again.
TEST(AutoFilterEval, ColorFilterReadsAStaleFormulaCellAsTheDrawnRuleDoes) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(wb.set_cell_value(0U, 0U, 0U, Value::text("header")).has_value());
  ASSERT_TRUE(wb.set_cell_value(0U, 1U, 0U, Value::number(1.0)).has_value());
  ASSERT_TRUE(wb.set_cell_value(0U, 2U, 0U, Value::number(2.0)).has_value());
  ASSERT_TRUE(wb.set_cell_value(0U, 0U, 2U, Value::number(1.0)).has_value());
  ASSERT_TRUE(wb.set_cell_formula(0U, 0U, 3U, "=C1*2").has_value());
  ASSERT_TRUE(wb.recalc(eval::default_registry()).has_value());
  wb.set_calc_mode(CalcMode::kManual);
  ASSERT_TRUE(wb.set_cell_value(0U, 0U, 2U, Value::number(10.0)).has_value());
  ASSERT_TRUE(wb.has_dirty_cells());

  DifferentialFormat red;
  red.has_fill = true;
  red.fill.pattern = 1U;
  red.fill.fg.kind = ColorSpec::Kind::kRgb;
  red.fill.fg.rgb = 0xFFFF0000U;
  red.fill.fg_argb = 0xFFFF0000U;
  wb.mutable_styles().dxfs.push_back(red);
  Sheet& sheet = wb.sheet(0);
  cf::CFRule expression;
  expression.type = cf::RuleType::Expression;
  expression.priority = 1;
  expression.formula1 = "$D$1>5";
  expression.dxf_id = 0U;
  cf::ConditionalFormat block;
  block.sqref.push_back(cf::CFCellRange{CellAddress{1U, 0U}, CellAddress{2U, 0U}});
  block.rules.push_back(std::move(expression));
  sheet.mutable_conditional_formats().push_back(std::move(block));

  Arena arena;
  eval::EvalState state;
  const eval::EvalContext eval_ctx(wb, sheet, state);
  cf::CFHost host;
  host.arena = &arena;
  host.registry = &eval::default_registry();
  host.eval_ctx = &eval_ctx;
  EXPECT_TRUE(cf::evaluate_cf_at(sheet, CellAddress{1U, 0U}, host).empty());

  AutoFilter filter;
  filter.range = MergeRange{0U, 0U, 2U, 0U};
  FilterColumn column;
  column.kind = FilterKind::kColor;
  column.color.dxf_id = 0U;
  filter.columns.push_back(std::move(column));
  const auto visible = evaluate_auto_filter(wb, sheet, filter);
  ASSERT_TRUE(static_cast<bool>(visible));
  EXPECT_EQ(visible.value(), (std::vector<bool>{false, false}));
}

// A colour filter on a solid colour keeps only solid cells of that colour: a patterned cell matches neither its
// pattern colour nor its background, and is not an unfilled cell either.
TEST(AutoFilterEval, SolidColorFilterSkipsAPatternedCell) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(wb.set_cell_value(0U, 0U, 0U, Value::text("v")).has_value());
  const char* texts[] = {"a", "b", "c", "d"};
  for (std::uint32_t r = 0; r < 4U; ++r) {
    ASSERT_TRUE(wb.set_cell_value(0U, r + 1U, 0U, Value::text(texts[r])).has_value());
  }
  const auto fill_xf = [&wb](std::uint8_t pattern, std::uint32_t fg, std::uint32_t bg) {
    FillRecord fill;
    fill.pattern = pattern;
    fill.fg.kind = ColorSpec::Kind::kRgb;
    fill.fg.rgb = fg;
    fill.fg_argb = fg;
    fill.bg.kind = ColorSpec::Kind::kRgb;
    fill.bg.rgb = bg;
    fill.bg_argb = bg;
    wb.mutable_styles().fills.push_back(fill);
    CellXf xf;
    xf.fill_index = static_cast<std::uint32_t>(wb.styles().fills.size() - 1U);
    return intern_cell_xf(wb.mutable_styles(), xf);
  };
  constexpr std::uint8_t kDarkGrid = 9U;
  ASSERT_TRUE(wb.set_cell_xf_index(0U, 1U, 0U, fill_xf(1U, 0xFFFFFF00U, 0xFFFFFFFFU)).has_value());
  ASSERT_TRUE(wb.set_cell_xf_index(0U, 3U, 0U, fill_xf(1U, 0xFFFF0000U, 0xFFFFFFFFU)).has_value());
  ASSERT_TRUE(wb.set_cell_xf_index(0U, 4U, 0U, fill_xf(kDarkGrid, 0xFFFF0000U, 0xFFFFFF00U)).has_value());

  const auto visible_rows = [&wb](std::optional<std::uint32_t> solid_fg) {
    DifferentialFormat dxf;
    dxf.has_fill = true;
    if (solid_fg.has_value()) {
      dxf.fill.pattern = 1U;
      dxf.fill.fg.kind = ColorSpec::Kind::kRgb;
      dxf.fill.fg.rgb = *solid_fg;
      dxf.fill.fg_argb = *solid_fg;
    }
    wb.mutable_styles().dxfs.push_back(dxf);
    AutoFilter filter;
    filter.range = MergeRange{0U, 0U, 4U, 0U};
    FilterColumn column;
    column.kind = FilterKind::kColor;
    column.color.dxf_id = static_cast<std::uint32_t>(wb.styles().dxfs.size() - 1U);
    filter.columns.push_back(std::move(column));
    const auto visible = evaluate_auto_filter(wb, wb.sheet(0), filter);
    return visible.has_value() ? visible.value() : std::vector<bool>{};
  };
  EXPECT_EQ(visible_rows(0xFFFF0000U), (std::vector<bool>{false, false, true, false}));
  EXPECT_EQ(visible_rows(0xFFFFFF00U), (std::vector<bool>{true, false, false, false}));
  EXPECT_EQ(visible_rows(std::nullopt), (std::vector<bool>{false, true, false, false}));
}

TEST(AutoFilterEval, Top10UsesNthElementAndKeepsCutoffTies) {
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  sheet.set_cell_value(0, 0, Value::text("header"));
  std::uint32_t row = 1U;
  for (const double value : {5.0, 5.0, 4.0, 1.0}) {
    sheet.set_cell_value(row++, 0, Value::number(value));
  }

  AutoFilter filter;
  filter.range = MergeRange{0, 0, 4, 0};
  FilterColumn column;
  column.kind = FilterKind::kTop10;
  column.top10.top = true;
  column.top10.val = 2.0;
  filter.columns.push_back(column);
  auto visible = evaluate_auto_filter(wb, sheet, filter);
  ASSERT_TRUE(static_cast<bool>(visible));
  EXPECT_EQ(visible.value(), (std::vector<bool>{true, true, false, false}));

  filter.columns[0].top10.top = false;
  visible = evaluate_auto_filter(wb, sheet, filter);
  ASSERT_TRUE(static_cast<bool>(visible));
  EXPECT_EQ(visible.value(), (std::vector<bool>{false, false, true, true}));

  filter.columns[0].top10.top = true;
  filter.columns[0].top10.percent = true;
  filter.columns[0].top10.val = 50.0;
  visible = evaluate_auto_filter(wb, sheet, filter);
  ASSERT_TRUE(static_cast<bool>(visible));
  EXPECT_EQ(visible.value(), (std::vector<bool>{true, true, false, false}));
}

// Each top 10 column reports the value it compared against; any other column, and one over no numbers, reports none.
TEST(AutoFilterEval, Top10ReportsTheValueItComparedAgainst) {
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  sheet.set_cell_value(0, 0, Value::text("header"));
  std::uint32_t row = 1U;
  for (const double value : {5.0, 5.0, 4.0, 1.0}) {
    sheet.set_cell_value(row, 0, Value::number(value));
    sheet.set_cell_text(row, 1, "t");
    ++row;
  }
  AutoFilter filter;
  filter.range = MergeRange{0, 0, 4, 2};
  FilterColumn values;
  values.col_id = 0U;
  values.kind = FilterKind::kTop10;
  values.top10.val = 2.0;
  FilterColumn texts;
  texts.col_id = 1U;
  texts.kind = FilterKind::kTop10;
  texts.top10.val = 2.0;
  FilterColumn none;
  none.col_id = 2U;
  none.kind = FilterKind::kNone;
  filter.columns = {values, texts, none};
  const struct {
    bool top;
    bool percent;
    double val;
    double want;
  } cases[] = {{true, false, 2.0, 5.0}, {false, false, 2.0, 4.0}, {true, true, 50.0, 5.0}, {false, false, 3.0, 5.0}};
  for (const auto& c : cases) {
    filter.columns[0].top10.top = c.top;
    filter.columns[0].top10.percent = c.percent;
    filter.columns[0].top10.val = c.val;
    std::vector<std::optional<double>> top10_values;
    ASSERT_TRUE(static_cast<bool>(evaluate_auto_filter(wb, sheet, filter, {}, &top10_values)));
    EXPECT_EQ(top10_values, (std::vector<std::optional<double>>{c.want, std::nullopt, std::nullopt}));
  }
}

// Each relative period starts on its first day and takes its last day whole.
TEST(AutoFilterEval, RelativePeriodsKeepTheirFirstAndLastDay) {
  struct Case {
    DynamicFilterType type;
    std::vector<std::size_t> kept;
  };
  const date_time::YMD days[] = {{2024, 12U, 31U}, {2025, 1U, 1U},  {2025, 9U, 30U},  {2025, 10U, 1U}, {2025, 12U, 31U},
                                 {2026, 1U, 1U},   {2026, 1U, 31U}, {2026, 2U, 1U},   {2026, 2U, 10U}, {2026, 2U, 28U},
                                 {2026, 3U, 1U},   {2026, 3U, 31U}, {2026, 4U, 1U},   {2026, 6U, 30U}, {2026, 7U, 1U},
                                 {2026, 12U, 31U}, {2027, 1U, 1U},  {2027, 12U, 31U}, {2028, 1U, 1U}};
  const Case cases[] = {
      {DynamicFilterType::kLastMonth, {5, 6}},
      {DynamicFilterType::kThisMonth, {7, 8, 9}},
      {DynamicFilterType::kNextMonth, {10, 11}},
      {DynamicFilterType::kLastQuarter, {3, 4}},
      {DynamicFilterType::kThisQuarter, {5, 6, 7, 8, 9, 10, 11}},
      {DynamicFilterType::kNextQuarter, {12, 13}},
      {DynamicFilterType::kLastYear, {1, 2, 3, 4}},
      {DynamicFilterType::kThisYear, {5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15}},
      {DynamicFilterType::kNextYear, {16, 17}},
      {DynamicFilterType::kYearToDate, {5, 6, 7, 8}},
      {DynamicFilterType::kToday, {8}},
  };
  for (const bool date1904 : {false, true}) {
    Workbook wb = Workbook::create();
    wb.set_date1904(date1904);
    wb.set_pinned_now(date_time::CivilTime{{2026, 2U, 10U}, {12U, 0U, 0U}});
    Sheet& sheet = wb.sheet(0);
    sheet.set_cell_value(0, 0, Value::text("header"));
    std::uint32_t row = 1U;
    for (const date_time::YMD& day : days) {
      // A quarter to midnight on the day.
      sheet.set_cell_value(row++, 0, Value::number(date_time::serial_from_ymd(day.y, day.m, day.d, date1904) + 0.75));
    }
    for (const Case& c : cases) {
      AutoFilter filter;
      filter.range = MergeRange{0, 0, static_cast<std::uint32_t>(std::size(days)), 0};
      FilterColumn column;
      column.kind = FilterKind::kDynamic;
      column.dynamic.type = c.type;
      filter.columns.push_back(column);
      auto visible = evaluate_auto_filter(wb, sheet, filter);
      ASSERT_TRUE(static_cast<bool>(visible));
      std::vector<std::size_t> kept;
      for (std::size_t i = 0; i < visible.value().size(); ++i) {
        if (visible.value()[i]) {
          kept.push_back(i);
        }
      }
      EXPECT_EQ(kept, c.kept) << "type " << static_cast<int>(c.type) << " date1904 " << date1904;
    }
  }
}

TEST(AutoFilterEval, ApplyMergesRowsAndPreservesMetadata) {
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  sheet.set_cell_value(0, 0, Value::text("header"));
  std::uint32_t row = 1U;
  for (const char* value : {"keep", "drop", "keep", "drop"}) {
    sheet.set_cell_value(row++, 0, Value::text(value));
  }

  RowLayout before;
  before.row = 0U;
  before.outline_level = 2U;
  before.has_style = true;
  before.style_xf = 4U;
  sheet.mutable_layout().row_overrides.push_back(before);
  RowLayout first_body;
  first_body.row = 1U;
  first_body.hidden = true;
  first_body.height = 22.0;
  first_body.has_height = true;
  first_body.custom_height = true;
  first_body.has_style = true;
  first_body.style_xf = 7U;
  sheet.mutable_layout().row_overrides.push_back(first_body);
  RowLayout third_body;
  third_body.row = 3U;
  third_body.outline_level = 1U;
  third_body.hidden = false;
  sheet.mutable_layout().row_overrides.push_back(third_body);
  RowLayout after;
  after.row = 5U;
  after.hidden = true;
  sheet.mutable_layout().row_overrides.push_back(after);

  AutoFilter filter;
  filter.range = MergeRange{0, 0, 4, 0};
  FilterColumn column;
  column.kind = FilterKind::kValues;
  column.values.values.push_back("keep");
  filter.columns.push_back(column);
  ASSERT_TRUE(static_cast<bool>(apply_auto_filter(wb, 0, filter)));

  ASSERT_EQ(sheet.layout().row_overrides.size(), 6U);
  EXPECT_EQ(sheet.layout().row_overrides[0].row, 0U);
  EXPECT_EQ(sheet.layout().row_overrides[0].style_xf, 4U);
  const RowLayout* row1 = find_row_override(sheet.layout(), 1U);
  ASSERT_NE(row1, nullptr);
  EXPECT_FALSE(row1->hidden);
  EXPECT_EQ(row1->height, 22.0);
  EXPECT_TRUE(row1->custom_height);
  EXPECT_EQ(row1->style_xf, 7U);
  const RowLayout* row2 = find_row_override(sheet.layout(), 2U);
  ASSERT_NE(row2, nullptr);
  EXPECT_TRUE(row2->hidden);
  const RowLayout* row3 = find_row_override(sheet.layout(), 3U);
  ASSERT_NE(row3, nullptr);
  EXPECT_FALSE(row3->hidden);
  EXPECT_EQ(row3->outline_level, 1U);
  const RowLayout* row4 = find_row_override(sheet.layout(), 4U);
  ASSERT_NE(row4, nullptr);
  EXPECT_TRUE(row4->hidden);
  const RowLayout* row5 = find_row_override(sheet.layout(), 5U);
  ASSERT_NE(row5, nullptr);
  EXPECT_TRUE(row5->hidden);
}

TEST(AutoFilterEval, ApplyFilterMakesMatchingRowsExplicitlyVisibleWithZeroHeightDefault) {
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  sheet.mutable_format_defaults().zero_height = true;
  sheet.set_cell_value(0, 0, Value::text("header"));
  sheet.set_cell_value(1, 0, Value::text("keep"));
  sheet.set_cell_value(2, 0, Value::text("drop"));
  AutoFilter filter;
  filter.range = MergeRange{0, 0, 2, 0};
  FilterColumn column;
  column.kind = FilterKind::kValues;
  column.values.values.push_back("keep");
  filter.columns.push_back(column);

  ASSERT_TRUE(static_cast<bool>(apply_auto_filter(wb, 0, filter)));
  const RowLayout* matching = find_row_override(sheet.layout(), 1U);
  ASSERT_NE(matching, nullptr);
  EXPECT_FALSE(matching->hidden);
  const RowLayout* non_matching = find_row_override(sheet.layout(), 2U);
  ASSERT_NE(non_matching, nullptr);
  EXPECT_TRUE(non_matching->hidden);

  // The explicit hidden state must survive if the sheet later stops using a
  // hidden default; otherwise clearing zeroHeight would reveal filtered rows.
  sheet.mutable_format_defaults().zero_height = false;
  EXPECT_TRUE(RowHidden(sheet, 2U));
}

// Reapplying re-derives every body row: a matching row hidden by hand is shown
// again, non-matching rows are hidden, and rows outside the range keep their state.
TEST(AutoFilterEval, ApplyUnhidesMatchingRows) {
  std::unique_ptr<Workbook> wb = LoadKinds();
  ASSERT_NE(wb, nullptr);
  const std::size_t index = wb->sheet_index_by_name("val_case_apple");
  ASSERT_LT(index, wb->sheet_count());
  Sheet& sheet = wb->sheet(index);
  const AutoFilter filter = *sheet.auto_filter();

  std::set<std::uint32_t> excel_hidden;
  for (std::uint32_t row = 1; row <= filter.range.last_row; ++row) {
    if (RowHidden(sheet, row)) {
      excel_hidden.insert(row);
    }
    SetRowHidden(sheet, row, false);
  }
  SetRowHidden(sheet, 6, true);   // "apple" (row 7) hidden by hand.
  SetRowHidden(sheet, 19, true);  // Row 20, outside the range.

  ASSERT_TRUE(static_cast<bool>(apply_auto_filter(*wb, index, filter)));
  for (std::uint32_t row = 1; row <= filter.range.last_row; ++row) {
    EXPECT_EQ(RowHidden(sheet, row), excel_hidden.count(row) == 1U) << "row " << row + 1U;
  }
  EXPECT_FALSE(RowHidden(sheet, 6));
  EXPECT_TRUE(RowHidden(sheet, 19));

  // The sheet now carries a criterion, so SUBTOTAL(3) skips the filtered rows
  // and the outside row alike: rows 6..8 are the only visible values.
  const Value count = test::EvalSourceIn("=SUBTOTAL(3,A2:A20)", *wb, sheet);
  ASSERT_TRUE(count.is_number());
  EXPECT_EQ(count.as_number(), 3.0);
}

// Custom-filter conditions x cell types x and/or.
//
// Pairwise model (all-pairs by Latin-square construction, join = (cond + cell) % 3):
//   cond (7): a* | ?b | *b* | <>x | <>a* | >b | <>" " (non-blank)
//   cell (10): "a" "ab" "*b" "APPLE" "x" ="" blank '5 "ba" "~"   (fixture rows 2,4,5,8,9,10,11,12,13,14)
//   join (3): single | and *b* | or *b*
// Every cond x cell pair occurs once and each join meets every cond and every
// cell. Expected values combine single-condition results Excel produced on
// the same rows of the fixture's custom-filter sheets.
struct Cond {
  const char* name;
  FilterOperator op;
  const char* val;
  std::set<std::uint32_t> excel_visible;  // 1-based rows of the fixture's text cases.
};

const std::vector<Cond>& Conds() {
  static const std::vector<Cond> conds = {
      {"a*", FilterOperator::kEqual, "a*", {2, 4, 6, 7, 8, 15}},
      {"?b", FilterOperator::kEqual, "?b", {4, 5}},
      {"*b*", FilterOperator::kEqual, "*b*", {3, 4, 5, 13, 15, 16}},
      {"<>x", FilterOperator::kNotEqual, "x", {2, 3, 4, 5, 6, 7, 8, 10, 11, 12, 13, 14, 15, 16}},
      {"<>a*", FilterOperator::kNotEqual, "a*", {3, 5, 9, 10, 11, 12, 13, 14, 16}},
      {">b", FilterOperator::kGreaterThan, "b", {9, 13, 16}},
      {"nonblank", FilterOperator::kNotEqual, " ", {2, 3, 4, 5, 6, 7, 8, 9, 12, 13, 14, 15, 16}},
  };
  return conds;
}

TEST(AutoFilterEval, CustomConditionPairwise) {
  std::unique_ptr<Workbook> wb = LoadKinds();
  ASSERT_NE(wb, nullptr);
  const std::size_t index = wb->sheet_index_by_name("cus_ne_x");
  ASSERT_LT(index, wb->sheet_count());
  const Sheet& sheet = wb->sheet(index);
  const std::vector<std::uint32_t> cells = {2, 4, 5, 8, 9, 10, 11, 12, 13, 14};
  const Cond& second = Conds()[2];

  std::size_t cases = 0;
  for (std::size_t c = 0; c < Conds().size(); ++c) {
    for (std::size_t k = 0; k < cells.size(); ++k) {
      const Cond& cond = Conds()[c];
      const std::uint32_t row = cells[k];
      const int join = static_cast<int>((c + k) % 3U);

      AutoFilter filter;
      filter.range = MergeRange{0, 0, 15, 0};
      FilterColumn column;
      column.kind = FilterKind::kCustom;
      column.custom.filters.push_back(CustomFilter{cond.op, cond.val});
      bool expected = cond.excel_visible.count(row) == 1U;
      if (join != 0) {
        column.custom.and_join = join == 1;
        column.custom.filters.push_back(CustomFilter{second.op, second.val});
        const bool other = second.excel_visible.count(row) == 1U;
        expected = join == 1 ? (expected && other) : (expected || other);
      }
      filter.columns.push_back(column);

      auto visible = evaluate_auto_filter(*wb, sheet, filter);
      ASSERT_TRUE(static_cast<bool>(visible));
      EXPECT_EQ(visible.value()[row - 2U], expected)
          << cond.name << " row " << row << " join " << (join == 0 ? "single" : (join == 1 ? "and" : "or"));
      ++cases;
    }
  }
  EXPECT_EQ(cases, 70U);
}

TEST(AutoFilterEval, CustomConditionsKeepMixedValueAndJoinBehavior) {
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  const std::vector<Value> values = {Value::number(1),
                                     Value::number(2),
                                     Value::number(3),
                                     Value::blank(),
                                     Value::text(""),
                                     Value::boolean(true),
                                     Value::error(ErrorCode::Num),
                                     Value::text("2"),
                                     Value::text("*"),
                                     Value::text("abc")};
  for (std::size_t i = 0; i < values.size(); ++i) {
    sheet.set_cell_value(static_cast<std::uint32_t>(i + 1U), 0, values[i]);
  }
  const auto check = [&](std::vector<CustomFilter> conditions, bool and_join, const std::vector<bool>& expected) {
    AutoFilter filter;
    filter.range = MergeRange{0, 0, static_cast<std::uint32_t>(values.size()), 0};
    FilterColumn column;
    column.kind = FilterKind::kCustom;
    column.custom.filters = std::move(conditions);
    column.custom.and_join = and_join;
    filter.columns.push_back(std::move(column));
    const auto visible = evaluate_auto_filter(wb, sheet, filter);
    ASSERT_TRUE(static_cast<bool>(visible));
    EXPECT_EQ(visible.value(), expected);
  };
  const std::string long_two = std::string(48U, '0') + "2.0";
  check({{FilterOperator::kEqual, long_two}}, false,
        {false, true, false, false, false, false, false, false, false, false});
  check({{FilterOperator::kEqual, "a*"}}, false, {false, false, false, false, false, false, false, false, false, true});
  check({{FilterOperator::kEqual, "~*"}}, false, {false, false, false, false, false, false, false, false, true, false});
  check({{FilterOperator::kEqual, " "}}, false, {false, false, false, true, true, false, false, false, false, false});
  check({{FilterOperator::kGreaterThan, "1.5"}, {FilterOperator::kLessThan, "2.5"}}, true,
        {false, true, false, false, false, false, false, false, false, false});
  check({{FilterOperator::kEqual, long_two}, {FilterOperator::kEqual, "a*"}}, false,
        {false, true, false, false, false, false, false, false, false, true});
}

TEST(AutoFilterEval, CustomNumericCriteriaKeepWhitespaceParsing) {
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  sheet.set_cell_value(1, 0, Value::number(2));
  for (const std::string criterion : {"2", " 2", "2 "}) {
    SCOPED_TRACE(criterion);
    AutoFilter filter;
    filter.range = MergeRange{0, 0, 1, 0};
    FilterColumn column;
    column.kind = FilterKind::kCustom;
    column.custom.filters.push_back({FilterOperator::kEqual, criterion});
    filter.columns.push_back(std::move(column));
    const auto visible = evaluate_auto_filter(wb, sheet, filter);
    ASSERT_TRUE(static_cast<bool>(visible));
    EXPECT_EQ(visible.value(), std::vector<bool>{criterion != "2 "});
  }
}

// Measured in Excel 16.115 (Mac): an ordering criterion holding `*` or `?`
// keeps the texts it matches (`<=`), the texts it does not (`>`), every
// text (`>=`) or nothing (`<`); numbers never pass.
TEST(AutoFilterEval, OrderingAgainstAPatternTestsTheMatch) {
  Workbook wb = Workbook::create();
  wb.set_excel_profile(mac_365_ja_jp_profile());
  Sheet& sheet = wb.sheet(0);
  const std::vector<Value> values = {Value::text("a"),     Value::text("a0"), Value::text("a1"), Value::text("az"),
                                     Value::text("apple"), Value::text("b"),  Value::text("B2"), Value::text("ab*"),
                                     Value::text("aa"),    Value::text("A"),  Value::text("Ab"), Value::text("_a"),
                                     Value::text("~"),     Value::text("a*"), Value::text("za"), Value::text("ba"),
                                     Value::text("1"),     Value::text("5"),  Value::number(5),  Value::number(50),
                                     Value::number(500),   Value::number(0)};
  for (std::size_t i = 0; i < values.size(); ++i) {
    sheet.set_cell_value(static_cast<std::uint32_t>(i + 1U), 0, values[i]);
  }
  struct Case {
    FilterOperator op;
    const char* pattern;
    const char* kept;  ///< One flag per value: 1 = row stays visible.
  };
  const Case cases[] = {
      {FilterOperator::kGreaterThan, "a*", "0000011000011011110000"},
      {FilterOperator::kGreaterThan, "a?", "1000111101011011110000"},
      {FilterOperator::kGreaterThan, "*a", "0111111100101100110000"},
      {FilterOperator::kGreaterThan, "a~*", "1111111111111011110000"},
      {FilterOperator::kGreaterThan, "b*", "1111100111111110110000"},
      {FilterOperator::kGreaterThan, "a", "0111111110100111000000"},
      {FilterOperator::kGreaterThan, "?", "0111101110110111000000"},
      {FilterOperator::kGreaterThanOrEqual, "a*", "1111111111111111110000"},
      {FilterOperator::kGreaterThanOrEqual, "a?", "1111111111111111110000"},
      {FilterOperator::kGreaterThanOrEqual, "*a", "1111111111111111110000"},
      {FilterOperator::kGreaterThanOrEqual, "a~*", "1111111111111111110000"},
      {FilterOperator::kGreaterThanOrEqual, "b*", "1111111111111111110000"},
      {FilterOperator::kGreaterThanOrEqual, "a", "1111111111100111000000"},
      {FilterOperator::kGreaterThanOrEqual, "?", "1111111111111111110000"},
      {FilterOperator::kLessThan, "a*", "0000000000000000000000"},
      {FilterOperator::kLessThan, "a?", "0000000000000000000000"},
      {FilterOperator::kLessThan, "*a", "0000000000000000000000"},
      {FilterOperator::kLessThan, "a~*", "0000000000000000000000"},
      {FilterOperator::kLessThan, "b*", "0000000000000000000000"},
      {FilterOperator::kLessThan, "a", "0000000000011000110000"},
      {FilterOperator::kLessThan, "?", "0000000000000000000000"},
      {FilterOperator::kLessThanOrEqual, "a*", "1111100111100100000000"},
      {FilterOperator::kLessThanOrEqual, "a?", "0111000010100100000000"},
      {FilterOperator::kLessThanOrEqual, "*a", "1000000011010011000000"},
      {FilterOperator::kLessThanOrEqual, "a~*", "0000000000000100000000"},
      {FilterOperator::kLessThanOrEqual, "b*", "0000011000000001000000"},
      {FilterOperator::kLessThanOrEqual, "a", "1000000001011000110000"},
      {FilterOperator::kLessThanOrEqual, "?", "1000010001001000110000"},
  };
  for (const Case& c : cases) {
    SCOPED_TRACE(std::string(c.pattern));
    AutoFilter filter;
    filter.range = MergeRange{0, 0, static_cast<std::uint32_t>(values.size()), 0};
    FilterColumn column;
    column.kind = FilterKind::kCustom;
    column.custom.filters.push_back({c.op, c.pattern});
    filter.columns.push_back(std::move(column));
    const auto visible = evaluate_auto_filter(wb, sheet, filter);
    ASSERT_TRUE(static_cast<bool>(visible));
    std::string got;
    for (const bool kept : visible.value()) {
      got.push_back(kept ? '1' : '0');
    }
    EXPECT_EQ(got, c.kept) << static_cast<int>(c.op);
  }
}

// Measured in Excel 16.115 (Mac): empty text (a formula's "" included) is a
// text, so it fails a pattern and collates below any criterion; blanks,
// booleans, errors and numbers never pass; a criterion without `*` or `?`
// collates literally, `~` included.
TEST(AutoFilterEval, OrderingCriteriaOverEmptyTextAndNonTextValues) {
  Workbook wb = Workbook::create();
  wb.set_excel_profile(mac_365_ja_jp_profile());
  Sheet& sheet = wb.sheet(0);
  const std::vector<Value> values = {Value::text("a"),
                                     Value::text("b"),
                                     Value::text("~"),
                                     Value::text("a~"),
                                     Value::text("a~b"),
                                     Value::text("*"),
                                     Value::text(""),
                                     Value::blank(),
                                     Value::boolean(true),
                                     Value::boolean(false),
                                     Value::error(ErrorCode::NA),
                                     Value::error(ErrorCode::Div0),
                                     Value::number(5),
                                     Value::text(""),
                                     Value::text("z")};
  for (std::size_t i = 0; i < values.size(); ++i) {
    sheet.set_cell_value(static_cast<std::uint32_t>(i + 1U), 0, values[i]);
  }
  struct Case {
    FilterOperator op;
    const char* criterion;
    const char* kept;  ///< One flag per value: 1 = row stays visible.
  };
  const Case cases[] = {
      {FilterOperator::kGreaterThan, "a*", "011001100000011"},
      {FilterOperator::kGreaterThan, "*", "000000000000000"},
      {FilterOperator::kGreaterThan, "?", "000110100000010"},
      {FilterOperator::kGreaterThan, "~", "110110000000001"},
      {FilterOperator::kGreaterThan, "a~", "010010000000001"},
      {FilterOperator::kGreaterThan, "~a", "110110000000001"},
      {FilterOperator::kGreaterThan, "a~~", "010010000000001"},
      {FilterOperator::kGreaterThan, "~~", "110110000000001"},
      {FilterOperator::kGreaterThan, "b", "000000000000001"},
      {FilterOperator::kGreaterThanOrEqual, "a*", "111111100000011"},
      {FilterOperator::kGreaterThanOrEqual, "*", "111111100000011"},
      {FilterOperator::kGreaterThanOrEqual, "?", "111111100000011"},
      {FilterOperator::kGreaterThanOrEqual, "~", "111110000000001"},
      {FilterOperator::kGreaterThanOrEqual, "a~", "010110000000001"},
      {FilterOperator::kGreaterThanOrEqual, "~a", "110110000000001"},
      {FilterOperator::kGreaterThanOrEqual, "a~~", "010010000000001"},
      {FilterOperator::kGreaterThanOrEqual, "~~", "110110000000001"},
      {FilterOperator::kGreaterThanOrEqual, "b", "010000000000001"},
      {FilterOperator::kLessThan, "a*", "000000000000000"},
      {FilterOperator::kLessThan, "*", "000000000000000"},
      {FilterOperator::kLessThan, "?", "000000000000000"},
      {FilterOperator::kLessThan, "~", "000001100000010"},
      {FilterOperator::kLessThan, "a~", "101001100000010"},
      {FilterOperator::kLessThan, "~a", "001001100000010"},
      {FilterOperator::kLessThan, "a~~", "101101100000010"},
      {FilterOperator::kLessThan, "~~", "001001100000010"},
      {FilterOperator::kLessThan, "b", "101111100000010"},
      {FilterOperator::kLessThanOrEqual, "a*", "100110000000000"},
      {FilterOperator::kLessThanOrEqual, "*", "111111100000011"},
      {FilterOperator::kLessThanOrEqual, "?", "111001000000001"},
      {FilterOperator::kLessThanOrEqual, "~", "001001100000010"},
      {FilterOperator::kLessThanOrEqual, "a~", "101101100000010"},
      {FilterOperator::kLessThanOrEqual, "~a", "001001100000010"},
      {FilterOperator::kLessThanOrEqual, "a~~", "101101100000010"},
      {FilterOperator::kLessThanOrEqual, "~~", "001001100000010"},
      {FilterOperator::kLessThanOrEqual, "b", "111111100000010"},
  };
  for (const Case& c : cases) {
    SCOPED_TRACE(std::string(c.criterion));
    AutoFilter filter;
    filter.range = MergeRange{0, 0, static_cast<std::uint32_t>(values.size()), 0};
    FilterColumn column;
    column.kind = FilterKind::kCustom;
    column.custom.filters.push_back({c.op, c.criterion});
    filter.columns.push_back(std::move(column));
    const auto visible = evaluate_auto_filter(wb, sheet, filter);
    ASSERT_TRUE(static_cast<bool>(visible));
    std::string got;
    for (const bool kept : visible.value()) {
      got.push_back(kept ? '1' : '0');
    }
    EXPECT_EQ(got, c.kept) << static_cast<int>(c.op);
  }
}

TEST(AutoFilterEval, OpaqueFilterIsRejected) {
  Workbook wb = Workbook::create();
  AutoFilter filter;
  filter.opaque_xml = "<autoFilter ref=\"A1:$B$2\"/>";
  auto visible = evaluate_auto_filter(wb, wb.sheet(0), filter);
  ASSERT_FALSE(static_cast<bool>(visible));
  EXPECT_EQ(visible.error().code, FormulonErrorCode::kAutoFilterInvalid);
}

TEST(AutoFilterEval, TableCriterionMakesSheetFiltered) {
  Workbook wb = Workbook::create();
  EXPECT_FALSE(sheet_has_filter_criteria(&wb, wb.sheet(0)));
  TableMetadata table;
  table.id = 1;
  table.name = "T1";
  table.display_name = "T1";
  table.ref = "A1:B3";
  wb.mutable_tables().push_back(table);
  AutoFilter filter;
  filter.range = MergeRange{0, 0, 2, 1};
  ASSERT_TRUE(static_cast<bool>(wb.set_table_auto_filter(0, filter)));
  EXPECT_FALSE(sheet_has_filter_criteria(&wb, wb.sheet(0)));
  FilterColumn column;
  column.kind = FilterKind::kValues;
  column.values.values.push_back("x");
  filter.columns.push_back(column);
  ASSERT_TRUE(static_cast<bool>(wb.set_table_auto_filter(0, filter)));
  EXPECT_TRUE(sheet_has_filter_criteria(&wb, wb.sheet(0)));
}

// Locale collation: value-list and custom filters follow the workbook profile.
// Expectations are the equality and ordering fixtures
// (tools/collation/data/fixtures).
struct FilterEqualityCase {
  const char* label;
  const char* a;
  const char* b;
  bool ja;
  bool en;
  bool zh;
  bool win_ja;
};

constexpr FilterEqualityCase kFilterEqualityCases[] = {
    {"circled one vs 1", "\xE2\x91\xA0", "1", true, true, false, false},
    {"fullwidth A vs A", "\xEF\xBC\xA1", "A", true, true, false, false},
    {"katakana a vs hiragana a", "\xE3\x82\xA2", "\xE3\x81\x82", true, true, false, false},
    {"iteration marks", "\xE3\x82\x9D", "\xE3\x83\xBD", true, false, true, true},
    {"sharp s vs ss", "\xC3\x9F", "ss", true, true, true, true},
    {"a-umlaut vs a", "\xC3\xA4", "a", false, false, false, false},
    {"A vs a", "A", "a", true, true, true, true},
};

struct FilterProfile {
  const char* name;
  ExcelProfile profile;
};

const FilterProfile kFilterProfiles[] = {
    {"mac-ja_JP", {ExcelHost::kMac365, ExcelLocale::kJaJP}},
    {"mac-en_US", {ExcelHost::kMac365, ExcelLocale::kEnUS}},
    {"mac-zh_CN", {ExcelHost::kMac365, ExcelLocale::kZhCN}},
    {"win-ja_JP", {ExcelHost::kWin365, ExcelLocale::kJaJP}},
};

bool ExpectedFilterEqual(const FilterEqualityCase& c, std::size_t p) {
  switch (p) {
    case 0:
      return c.ja;
    case 1:
      return c.en;
    case 2:
      return c.zh;
    default:
      return c.win_ja;
  }
}

// One header row and one body row holding `cell`; returns the body row's flag.
bool BodyRowVisible(ExcelProfile profile, const char* cell, FilterColumn column) {
  Workbook wb = Workbook::create();
  wb.set_excel_profile(profile);
  Sheet& sheet = wb.sheet(0);
  sheet.set_cell_value(0, 0, Value::text("h"));
  sheet.set_cell_value(1, 0, Value::text(cell));
  AutoFilter filter;
  filter.range = MergeRange{0, 0, 1, 0};
  filter.columns.push_back(std::move(column));
  auto visible = evaluate_auto_filter(wb, sheet, filter);
  EXPECT_TRUE(static_cast<bool>(visible));
  return visible && visible.value().size() == 1U && visible.value()[0];
}

TEST(AutoFilterEvalCollation, ValueListEqualityFollowsProfile) {
  for (std::size_t p = 0; p < std::size(kFilterProfiles); ++p) {
    for (const FilterEqualityCase& c : kFilterEqualityCases) {
      FilterColumn column;
      column.kind = FilterKind::kValues;
      column.values.values.push_back(c.b);
      EXPECT_EQ(BodyRowVisible(kFilterProfiles[p].profile, c.a, column), ExpectedFilterEqual(c, p))
          << kFilterProfiles[p].name << " " << c.label;
    }
  }
}

TEST(AutoFilterEvalCollation, CustomEqualityFollowsProfile) {
  for (std::size_t p = 0; p < std::size(kFilterProfiles); ++p) {
    for (const FilterEqualityCase& c : kFilterEqualityCases) {
      for (FilterOperator op : {FilterOperator::kEqual, FilterOperator::kNotEqual}) {
        FilterColumn column;
        column.kind = FilterKind::kCustom;
        column.custom.filters.push_back(CustomFilter{op, c.b});
        const bool equal = ExpectedFilterEqual(c, p);
        EXPECT_EQ(BodyRowVisible(kFilterProfiles[p].profile, c.a, column),
                  op == FilterOperator::kEqual ? equal : !equal)
            << kFilterProfiles[p].name << " " << c.label;
      }
    }
  }
}

// Leading and trailing U+0020 are trimmed from the entry and the cell text before comparing.
TEST(AutoFilterEvalCollation, ValueListTrimsAsciiSpaces) {
  const ExcelProfile profile{ExcelHost::kMac365, ExcelLocale::kJaJP};
  auto visible = [&](const char* cell, const char* entry) {
    FilterColumn column;
    column.kind = FilterKind::kValues;
    column.values.values.push_back(entry);
    return BodyRowVisible(profile, cell, column);
  };
  for (const char* cell : {"abc", "abc ", "abc  ", " abc"}) {
    EXPECT_TRUE(visible(cell, "abc")) << cell;
  }
  for (const char* cell : {"a bc", "abc\xC2\xA0", "abc\xE3\x80\x80", "abc\t", "abc\xC2\xAD"}) {
    EXPECT_FALSE(visible(cell, "abc")) << cell;
  }
  EXPECT_TRUE(visible("abc", " abc"));
  EXPECT_TRUE(visible("abc", "abc "));
}

// A wildcard criterion keeps the engine's pattern matching on every profile.
TEST(AutoFilterEvalCollation, WildcardCriterionIsUnchanged) {
  for (const FilterProfile& fp : kFilterProfiles) {
    FilterColumn column;
    column.kind = FilterKind::kCustom;
    column.custom.filters.push_back(CustomFilter{FilterOperator::kEqual, "a*"});
    EXPECT_TRUE(BodyRowVisible(fp.profile, "ab", column)) << fp.name;
    EXPECT_FALSE(BodyRowVisible(fp.profile, "ba", column)) << fp.name;
  }
}

// An escaped metacharacter is a literal: "~*" matches the text "*" only.
TEST(AutoFilterEvalCollation, EscapedCriterionIsLiteral) {
  for (const FilterProfile& fp : kFilterProfiles) {
    FilterColumn column;
    column.kind = FilterKind::kCustom;
    column.custom.filters.push_back(CustomFilter{FilterOperator::kEqual, "~*"});
    EXPECT_TRUE(BodyRowVisible(fp.profile, "*", column)) << fp.name;
    EXPECT_FALSE(BodyRowVisible(fp.profile, "ab", column)) << fp.name;
  }
}

// "$" sorts after "%" on ja_JP and en_US and before it on zh_CN.
TEST(AutoFilterEvalCollation, CustomOrderingFollowsProfile) {
  const bool expected_greater[] = {true, true, false};
  for (std::size_t p = 0; p < 3U; ++p) {
    FilterColumn column;
    column.kind = FilterKind::kCustom;
    column.custom.filters.push_back(CustomFilter{FilterOperator::kGreaterThan, "%"});
    EXPECT_EQ(BodyRowVisible(kFilterProfiles[p].profile, "$", column), expected_greater[p]) << kFilterProfiles[p].name;
  }
}

}  // namespace
}  // namespace formulon
