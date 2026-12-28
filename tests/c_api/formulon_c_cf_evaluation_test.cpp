// Stable C ABI conditional-format evaluation and readback tests.

#include <array>
#include <cmath>
#include <cstdint>
#include <fstream>
#include <ios>
#include <iterator>
#include <string>
#include <tuple>
#include <utility>
#include <vector>

#include "color_resolve.h"
#include "formulon_c_cf_test_helpers.h"
#include "formulon_c_count_of.h"
#include "formulon_c_out_index.h"
#include "formulon_c_record_arg.h"
#include "formulon_c_resource_limit.h"

TEST(FormulonCApiCf, EvaluateRangeOnEmptyCfWorkbookReturnsZero) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);

  CfResultsGuard results;
  ASSERT_EQ(fm_sheet_evaluate_cf_range(wb.handle, 0, record_arg(fm_cell_rect_t{0, 0, 9, 9}), nullptr, &results.handle),
            0);
  ASSERT_NE(results.handle, nullptr);
  EXPECT_EQ(count_of(fm_cf_results_get_cell_count, results.handle), 0U);
}

TEST(FormulonCApiCf, EvaluateRangeWithCellIsRule) {
  WorkbookGuard wb = WorkbookFromMutator([](formulon::Workbook& w) {
    auto& sheet = w.sheet(0);
    sheet.set_cell_value(0, 0, formulon::Value::number(10.0));
    sheet.set_cell_value(1, 0, formulon::Value::number(60.0));
    sheet.set_cell_value(2, 0, formulon::Value::number(90.0));

    formulon::cf::ConditionalFormat block{};
    block.sqref.push_back(MakeRange(0, 0, 2, 0));
    formulon::cf::CFRule rule;
    rule.type = formulon::cf::RuleType::CellIs;
    rule.priority = 1;
    w.mutable_styles().dxfs.resize(1);
    rule.dxf_id = 0U;
    rule.op = formulon::cf::CellIsOperator::GreaterThan;
    rule.formula1 = "50";
    block.rules.push_back(std::move(rule));
    sheet.mutable_conditional_formats().push_back(std::move(block));
  });
  ASSERT_NE(wb.handle, nullptr);
  // Recalc so cached cell values are populated for the loaded handle;
  // CF evaluation reads the cached values via `EvalContext`.
  ASSERT_EQ(fm_workbook_recalc(wb.handle), 0);

  CfResultsGuard results;
  ASSERT_EQ(fm_sheet_evaluate_cf_range(wb.handle, 0, record_arg(fm_cell_rect_t{0, 0, 2, 0}), nullptr, &results.handle),
            0);
  ASSERT_NE(results.handle, nullptr);
  ASSERT_EQ(count_of(fm_cf_results_get_cell_count, results.handle), 2U);

  // First matched cell: A2 (row=1).
  std::uint32_t row = 0;
  std::uint32_t col = 0;
  std::size_t match_count = 0;
  ASSERT_EQ(fm_cf_results_get_cell_at(results.handle, 0, &row, &col, &match_count), 0);
  EXPECT_EQ(row, 1U);
  EXPECT_EQ(col, 0U);
  ASSERT_EQ(match_count, 1U);
  fm_cf_match_info_t m = FM_STRUCT_INIT(fm_cf_match_info_t);
  ASSERT_EQ(fm_cf_results_get_match_at(results.handle, 0, 0, &m), 0);
  EXPECT_EQ(m.kind, FM_CF_MATCH_KIND_DIFFERENTIAL_FORMAT);
  EXPECT_EQ(m.priority, 1);
  EXPECT_EQ(m.has_dxf_index, 1);
  EXPECT_EQ(m.dxf_index, 0U);

  // Second matched cell: A3 (row=2).
  ASSERT_EQ(fm_cf_results_get_cell_at(results.handle, 1, &row, &col, &match_count), 0);
  EXPECT_EQ(row, 2U);
  EXPECT_EQ(col, 0U);
  ASSERT_EQ(match_count, 1U);
  ASSERT_EQ(fm_cf_results_get_match_at(results.handle, 1, 0, &m), 0);
  EXPECT_EQ(m.kind, FM_CF_MATCH_KIND_DIFFERENTIAL_FORMAT);
  EXPECT_EQ(m.dxf_index, 0U);
}

namespace {

// A2 holds `=5+5` under iterative calculation, coloured red by an expression rule on A2 whose formula is `rule`.
WorkbookGuard SelfNamingRuleBook(const char* rule_formula) {
  WorkbookGuard wb = WorkbookFromMutator([rule_formula](formulon::Workbook& w) {
    formulon::DifferentialFormat& red = w.mutable_styles().dxfs[0];
    red.has_fill = true;
    red.fill.pattern = 1U;
    red.fill.fg.kind = formulon::ColorSpec::Kind::kRgb;
    red.fill.fg.rgb = 0xFFFF0000U;
    red.fill.fg_argb = 0xFFFF0000U;
    formulon::cf::ConditionalFormat block{};
    block.sqref.push_back(MakeRange(1, 0, 1, 0));
    formulon::cf::CFRule rule;
    rule.type = formulon::cf::RuleType::Expression;
    rule.priority = 1;
    rule.dxf_id = 0U;
    rule.formula1 = rule_formula;
    block.rules.push_back(std::move(rule));
    w.sheet(0).mutable_conditional_formats().push_back(std::move(block));
  });
  if (wb.handle == nullptr) {
    return wb;
  }
  fm_iterative_settings_patch_t patch = FM_STRUCT_INIT(fm_iterative_settings_patch_t);
  patch.enabled_op = FM_PATCH_OP_SET;
  patch.enabled = 1;
  EXPECT_EQ(fm_workbook_update_iterative(wb.handle, &patch), 0) << fm_get_last_error_message();
  EXPECT_EQ(fm_sheet_set_text(wb.handle, 0, 0, 0, "head"), 0);
  EXPECT_EQ(fm_sheet_set_formula(wb.handle, 0, 1, 0, "=5+5"), 0) << fm_get_last_error_message();
  EXPECT_EQ(fm_workbook_recalc(wb.handle), 0);
  return wb;
}

}  // namespace

// A rule formula is not the cell's formula: one naming its own target reads the target's calculated value once, and
// the iteration settings never make it a cycle. The volatile spelling returns a number, the form an iterative pass
// would keep re-evaluating.
TEST(FormulonCApiCf, RuleNamingItsTargetReadsTheCalculatedValueUnderIteration) {
  for (const char* rule : {"A2>5", "(A2>5)+0*RAND()"}) {
    SCOPED_TRACE(rule);
    WorkbookGuard wb = SelfNamingRuleBook(rule);
    ASSERT_NE(wb.handle, nullptr);
    CfResultsGuard results;
    ASSERT_EQ(
        fm_sheet_evaluate_cf_range(wb.handle, 0, record_arg(fm_cell_rect_t{1, 0, 1, 0}), nullptr, &results.handle), 0);
    EXPECT_EQ(count_of(fm_cf_results_get_cell_count, results.handle), 1U);
  }
}

// A colour filter on that rule's fill keeps the row the rule colours.
TEST(FormulonCApiCf, ColorFilterOnASelfNamingRuleKeepsTheColouredRowUnderIteration) {
  WorkbookGuard wb = SelfNamingRuleBook("A2>5");
  ASSERT_NE(wb.handle, nullptr);
  ASSERT_EQ(
      fm_sheet_set_auto_filter_xml(
          wb.handle, 0,
          "<autoFilter ref=\"A1:A2\"><filterColumn colId=\"0\"><colorFilter dxfId=\"0\"/></filterColumn></autoFilter>"),
      0)
      << fm_get_last_error_message();
  std::array<std::uint8_t, 4> visible{};
  std::size_t count = 0;
  std::uint32_t first_row = 0;
  ASSERT_EQ(fm_sheet_evaluate_auto_filter(wb.handle, 0, visible.data(), visible.size(), &count, &first_row), 0)
      << fm_get_last_error_message();
  ASSERT_EQ(count, 1U);
  EXPECT_EQ(first_row, 1U);
  EXPECT_EQ(visible[0], 1U);
}

TEST(FormulonCApiCf, EvaluateRangeRejectsRequestPastViewportCeiling) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);

  // Two full columns are past the viewport ceiling the engine enforces;
  // the binding must surface the refusal instead of returning a handle.
  CfResultsGuard results;
  ExpectResourceLimit(
      fm_sheet_evaluate_cf_range(wb.handle, 0, record_arg(fm_cell_rect_t{0, 0, formulon::cf::kCfMaxRows - 1U, 1}),
                                 nullptr, &results.handle),
      "cf_viewport_cells");
  EXPECT_EQ(results.handle, nullptr);
}

TEST(FormulonCApiCf, EvaluateWholeColumnRangeReturnsBlockMatches) {
  WorkbookGuard wb = WorkbookFromMutator([](formulon::Workbook& w) {
    auto& sheet = w.sheet(0);
    sheet.set_cell_value(0, 0, formulon::Value::number(10.0));
    sheet.set_cell_value(1, 0, formulon::Value::number(60.0));

    formulon::cf::ConditionalFormat block{};
    block.sqref.push_back(MakeRange(0, 0, 1, 0));
    formulon::cf::CFRule rule;
    rule.type = formulon::cf::RuleType::CellIs;
    rule.priority = 1;
    w.mutable_styles().dxfs.resize(1);
    rule.dxf_id = 0U;
    rule.op = formulon::cf::CellIsOperator::GreaterThan;
    rule.formula1 = "50";
    block.rules.push_back(std::move(rule));
    sheet.mutable_conditional_formats().push_back(std::move(block));
  });
  ASSERT_NE(wb.handle, nullptr);
  ASSERT_EQ(fm_workbook_recalc(wb.handle), 0);

  // A whole column sits exactly at the ceiling and is answered from the
  // block, not from the column's million rows.
  CfResultsGuard results;
  ASSERT_EQ(fm_sheet_evaluate_cf_range(wb.handle, 0, record_arg(fm_cell_rect_t{0, 0, formulon::cf::kCfMaxRows - 1U, 0}),
                                       nullptr, &results.handle),
            0)
      << fm_get_last_error_message();
  ASSERT_EQ(count_of(fm_cf_results_get_cell_count, results.handle), 1U);

  std::uint32_t row = 0;
  std::uint32_t col = 0;
  std::size_t match_count = 0;
  ASSERT_EQ(fm_cf_results_get_cell_at(results.handle, 0, &row, &col, &match_count), 0);
  EXPECT_EQ(row, 1U);
  EXPECT_EQ(col, 0U);
  ASSERT_EQ(match_count, 1U);
  fm_cf_match_info_t m = FM_STRUCT_INIT(fm_cf_match_info_t);
  ASSERT_EQ(fm_cf_results_get_match_at(results.handle, 0, 0, &m), 0);
  EXPECT_EQ(m.has_dxf_index, 1);
  EXPECT_EQ(m.dxf_index, 0U);
}

TEST(FormulonCApiCf, EvaluateRangeWithColorScale) {
  WorkbookGuard wb = WorkbookFromMutator([](formulon::Workbook& w) {
    auto& sheet = w.sheet(0);
    sheet.set_cell_value(0, 0, formulon::Value::number(0.0));
    sheet.set_cell_value(1, 0, formulon::Value::number(50.0));
    sheet.set_cell_value(2, 0, formulon::Value::number(100.0));

    formulon::cf::ConditionalFormat block{};
    block.sqref.push_back(MakeRange(0, 0, 2, 0));

    formulon::cf::CFRule rule;
    rule.type = formulon::cf::RuleType::ColorScale;
    rule.priority = 1;

    formulon::cf::ColorScaleSpec spec;
    spec.thresholds.push_back({formulon::cf::CfvoType::Min, "", true});
    spec.thresholds.push_back({formulon::cf::CfvoType::Percentile, "50", true});
    spec.thresholds.push_back({formulon::cf::CfvoType::Max, "", true});
    spec.colors.push_back({255, 0, 0, 255});    // red
    spec.colors.push_back({255, 255, 0, 255});  // yellow
    spec.colors.push_back({0, 255, 0, 255});    // green
    rule.color_scale = std::move(spec);

    block.rules.push_back(std::move(rule));
    sheet.mutable_conditional_formats().push_back(std::move(block));
  });
  ASSERT_NE(wb.handle, nullptr);
  ASSERT_EQ(fm_workbook_recalc(wb.handle), 0);

  CfResultsGuard results;
  ASSERT_EQ(fm_sheet_evaluate_cf_range(wb.handle, 0, record_arg(fm_cell_rect_t{0, 0, 2, 0}), nullptr, &results.handle),
            0);
  ASSERT_EQ(count_of(fm_cf_results_get_cell_count, results.handle), 3U);

  const std::vector<std::tuple<std::uint8_t, std::uint8_t, std::uint8_t>> expected = {
      {255, 0, 0},    // A1 = 0  → red endpoint
      {255, 255, 0},  // A2 = 50 → yellow midpoint
      {0, 255, 0},    // A3 = 100 → green endpoint
  };

  for (std::size_t i = 0; i < expected.size(); ++i) {
    std::uint32_t row = 0;
    std::uint32_t col = 0;
    std::size_t match_count = 0;
    ASSERT_EQ(fm_cf_results_get_cell_at(results.handle, i, &row, &col, &match_count), 0);
    ASSERT_EQ(match_count, 1U) << "i=" << i;
    fm_cf_match_info_t m = FM_STRUCT_INIT(fm_cf_match_info_t);
    ASSERT_EQ(fm_cf_results_get_match_at(results.handle, i, 0, &m), 0) << "i=" << i;
    EXPECT_EQ(m.kind, FM_CF_MATCH_KIND_COLOR_SCALE) << "i=" << i;
    const auto& [er, eg, eb] = expected[i];
    EXPECT_EQ(static_cast<int>(CfR(m.color)), static_cast<int>(er)) << "i=" << i;
    EXPECT_EQ(static_cast<int>(CfG(m.color)), static_cast<int>(eg)) << "i=" << i;
    EXPECT_EQ(static_cast<int>(CfB(m.color)), static_cast<int>(eb)) << "i=" << i;
  }
}

// Formula-valued number / percent / percentile thresholds, against the fills Mac Excel draws for the files it saved
// (tests/fixtures/excel/cfvo_formula/). Each holds a two-stop colour scale on A1:A10 = 1..10 whose first stop is the
// threshold under test and whose second is the maximum. `scale_*` stops run white -> red (B1 = 3, B2 = 30, Sheet2!A1
// = 4, Sheet2!A2 = 40; names to Sheet1 cells); `blue_*` run blue -> red over names to a cell, a constant, an
// expression, text or INDEX, so an unformatted cell (white) is told apart from the minimum colour. A number or percent
// formula supplies its value; a percentile one does as a bare cell reference or a name standing for a value, a name
// standing for a reference leaves the rule unresolved, and any other formula puts the threshold at 0.
TEST(FormulonCApiCf, FormulaThresholdsDrawExcelsFills) {
  struct Case {
    const char* stem;
    std::array<std::uint32_t, 10> fill;  // 0xRRGGBB per A1..A10; 0xFFFFFF also stands for "not formatted"
  };
  const Case cases[] = {
      {"scale_num_expr",
       {0xFFFFFF, 0xFFFFFF, 0xFFFFFF, 0xFFFFFF, 0xFFD5D5, 0xFFAAAA, 0xFF8080, 0xFF5555, 0xFF2B2B, 0xFF0000}},
      {"scale_num_name",
       {0xFFFFFF, 0xFFFFFF, 0xFFFFFF, 0xFFFFFF, 0xFFFFFF, 0xFFFFFF, 0xFFC0C0, 0xFF8080, 0xFF4040, 0xFF0000}},
      {"scale_num_other",
       {0xFFFFFF, 0xFFFFFF, 0xFFFFFF, 0xFFFFFF, 0xFFD5D5, 0xFFAAAA, 0xFF8080, 0xFF5555, 0xFF2B2B, 0xFF0000}},
      {"scale_num_same",
       {0xFFFFFF, 0xFFFFFF, 0xFFFFFF, 0xFFDBDB, 0xFFB7B7, 0xFF9292, 0xFF6E6E, 0xFF4949, 0xFF2525, 0xFF0000}},
      {"scale_percent_expr",
       {0xFFFFFF, 0xFFFFFF, 0xFFFFFF, 0xFFFFFF, 0xFFEDED, 0xFFBDBD, 0xFF8E8E, 0xFF5F5F, 0xFF3030, 0xFF0000}},
      {"scale_percent_name",
       {0xFFFFFF, 0xFFFFFF, 0xFFFFFF, 0xFFFFFF, 0xFFFFFF, 0xFFFFFF, 0xFFD5D5, 0xFF8E8E, 0xFF4747, 0xFF0000}},
      {"scale_percent_other",
       {0xFFFFFF, 0xFFFFFF, 0xFFFFFF, 0xFFFFFF, 0xFFEDED, 0xFFBDBD, 0xFF8E8E, 0xFF5F5F, 0xFF3030, 0xFF0000}},
      {"scale_percent_same",
       {0xFFFFFF, 0xFFFFFF, 0xFFFFFF, 0xFFF3F3, 0xFFCBCB, 0xFFA2A2, 0xFF7A7A, 0xFF5151, 0xFF2929, 0xFF0000}},
      {"scale_percentile_expr",
       {0xFFE6E6, 0xFFCCCC, 0xFFB3B3, 0xFF9999, 0xFF8080, 0xFF6666, 0xFF4D4D, 0xFF3333, 0xFF1A1A, 0xFF0000}},
      {"scale_percentile_name",
       {0xFFFFFF, 0xFFFFFF, 0xFFFFFF, 0xFFFFFF, 0xFFFFFF, 0xFFFFFF, 0xFFFFFF, 0xFFFFFF, 0xFFFFFF, 0xFFFFFF}},
      {"scale_percentile_other",
       {0xFFFFFF, 0xFFFFFF, 0xFFFFFF, 0xFFFFFF, 0xFFEDED, 0xFFBDBD, 0xFF8E8E, 0xFF5F5F, 0xFF3030, 0xFF0000}},
      {"scale_percentile_same",
       {0xFFFFFF, 0xFFFFFF, 0xFFFFFF, 0xFFF3F3, 0xFFCBCB, 0xFFA2A2, 0xFF7A7A, 0xFF5151, 0xFF2929, 0xFF0000}},
      {"blue_num_ThrA",
       {0x0000FF, 0x0000FF, 0x0000FF, 0x0000FF, 0x0000FF, 0x0000FF, 0x0000FF, 0x0000FF, 0x0000FF, 0x0000FF}},
      {"blue_num_ThrK",
       {0x0000FF, 0x0000FF, 0x0000FF, 0x0000FF, 0x0000FF, 0x0000FF, 0x0000FF, 0x0000FF, 0x0000FF, 0x0000FF}},
      {"blue_num_err",
       {0xFFFFFF, 0xFFFFFF, 0xFFFFFF, 0xFFFFFF, 0xFFFFFF, 0xFFFFFF, 0xFFFFFF, 0xFFFFFF, 0xFFFFFF, 0xFFFFFF}},
      {"blue_pct_ThrA",
       {0x0000FF, 0x0000FF, 0x0000FF, 0x0C00F3, 0x3400CB, 0x5D00A2, 0x85007A, 0xAE0051, 0xD60029, 0xFF0000}},
      {"blue_pct_ThrK",
       {0x0000FF, 0x0000FF, 0x0000FF, 0x0C00F3, 0x3400CB, 0x5D00A2, 0x85007A, 0xAE0051, 0xD60029, 0xFF0000}},
      {"blue_pct_err",
       {0xFFFFFF, 0xFFFFFF, 0xFFFFFF, 0xFFFFFF, 0xFFFFFF, 0xFFFFFF, 0xFFFFFF, 0xFFFFFF, 0xFFFFFF, 0xFFFFFF}},
      {"blue_pctl_ThrA",
       {0xFFFFFF, 0xFFFFFF, 0xFFFFFF, 0xFFFFFF, 0xFFFFFF, 0xFFFFFF, 0xFFFFFF, 0xFFFFFF, 0xFFFFFF, 0xFFFFFF}},
      {"blue_pctl_ThrK",
       {0x0000FF, 0x0000FF, 0x0000FF, 0x0C00F3, 0x3400CB, 0x5D00A2, 0x85007A, 0xAE0051, 0xD60029, 0xFF0000}},
      {"blue_pctl_ThrZ",
       {0xFFFFFF, 0xFFFFFF, 0xFFFFFF, 0xFFFFFF, 0xFFFFFF, 0xFFFFFF, 0xFFFFFF, 0xFFFFFF, 0xFFFFFF, 0xFFFFFF}},
      {"blue_pctl_expr",
       {0x1900E6, 0x3300CC, 0x4C00B3, 0x660099, 0x7F0080, 0x990066, 0xB2004D, 0xCC0033, 0xE5001A, 0xFF0000}},
      {"blue_pctl_ref",
       {0x0000FF, 0x0000FF, 0x0000FF, 0x0C00F3, 0x3400CB, 0x5D00A2, 0x85007A, 0xAE0051, 0xD60029, 0xFF0000}},
      {"blue_num_ThrX",
       {0x0000FF, 0x0000FF, 0x0000FF, 0x0000FF, 0x0000FF, 0x0000FF, 0x0000FF, 0x0000FF, 0x0000FF, 0x0000FF}},
      {"blue_pctl_ThrC",
       {0x0000FF, 0x0000FF, 0x0000FF, 0x0C00F3, 0x3400CB, 0x5D00A2, 0x85007A, 0xAE0051, 0xD60029, 0xFF0000}},
      {"blue_pctl_ThrE",
       {0x0000FF, 0x0000FF, 0x0000FF, 0x0C00F3, 0x3400CB, 0x5D00A2, 0x85007A, 0xAE0051, 0xD60029, 0xFF0000}},
      {"blue_pctl_ThrO",
       {0xFFFFFF, 0xFFFFFF, 0xFFFFFF, 0xFFFFFF, 0xFFFFFF, 0xFFFFFF, 0xFFFFFF, 0xFFFFFF, 0xFFFFFF, 0xFFFFFF}},
      {"blue_pctl_ThrS",
       {0x0000FF, 0x0000FF, 0x0000FF, 0x0C00F3, 0x3400CB, 0x5D00A2, 0x85007A, 0xAE0051, 0xD60029, 0xFF0000}},
      {"blue_pctl_ThrT",
       {0x0000FF, 0x0000FF, 0x0000FF, 0x0C00F3, 0x3400CB, 0x5D00A2, 0x85007A, 0xAE0051, 0xD60029, 0xFF0000}},
      {"blue_pctl_ThrX",
       {0xFFFFFF, 0xFFFFFF, 0xFFFFFF, 0xFFFFFF, 0xFFFFFF, 0xFFFFFF, 0xFFFFFF, 0xFFFFFF, 0xFFFFFF, 0xFFFFFF}},
  };
  for (const Case& c : cases) {
    for (const char* ext : {".xlsx", ".xlsb"}) {
      const std::string name = std::string(c.stem) + ext;
      SCOPED_TRACE(name);
      std::ifstream in(std::string(FORMULON_FIXTURES_DIR) + "/excel/cfvo_formula/" + name, std::ios::binary);
      ASSERT_TRUE(in.good());
      const std::vector<std::uint8_t> bytes((std::istreambuf_iterator<char>(in)), std::istreambuf_iterator<char>());
      WorkbookGuard wb;
      ASSERT_EQ(fm_workbook_load(bytes.data(), bytes.size(), nullptr, &wb.handle), 0) << fm_get_last_error_message();
      ASSERT_EQ(fm_workbook_recalc(wb.handle), 0);
      CfResultsGuard results;
      ASSERT_EQ(
          fm_sheet_evaluate_cf_range(wb.handle, 0, record_arg(fm_cell_rect_t{0, 0, 9, 0}), nullptr, &results.handle),
          0);
      std::array<std::uint32_t, 10> drawn{};
      drawn.fill(0xFFFFFFU);
      for (std::size_t i = 0; i < count_of(fm_cf_results_get_cell_count, results.handle); ++i) {
        std::uint32_t row = 0;
        std::uint32_t col = 0;
        std::size_t match_count = 0;
        ASSERT_EQ(fm_cf_results_get_cell_at(results.handle, i, &row, &col, &match_count), 0);
        ASSERT_LT(row, drawn.size());
        if (match_count == 0) {
          continue;
        }
        fm_cf_match_info_t m = FM_STRUCT_INIT(fm_cf_match_info_t);
        ASSERT_EQ(fm_cf_results_get_match_at(results.handle, i, 0, &m), 0);
        drawn[row] = (CfR(m.color) << 16U) | (CfG(m.color) << 8U) | CfB(m.color);
      }
      for (std::size_t row = 0; row < drawn.size(); ++row) {
        EXPECT_EQ(drawn[row], c.fill[row]) << std::hex << "row=" << row;
      }
    }
  }
}

TEST(FormulonCApiCf, DestroyHandlesNullSafely) {
  fm_cf_results_destroy(nullptr);
  // No assertion needed; we just exercise the null path for ASan.
  SUCCEED();
}

TEST(FormulonCApiCf, OutOfRangeIndicesReturnIndexOutOfRange) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);

  CfResultsGuard results;
  ASSERT_EQ(fm_sheet_evaluate_cf_range(wb.handle, 0, record_arg(fm_cell_rect_t{0, 0, 0, 0}), nullptr, &results.handle),
            0);
  ASSERT_EQ(count_of(fm_cf_results_get_cell_count, results.handle), 0U);

  std::uint32_t row = 0;
  std::uint32_t col = 0;
  std::size_t match_count = 0;
  fm_status_t rc = fm_cf_results_get_cell_at(results.handle, 0, &row, &col, &match_count);
  EXPECT_EQ(rc, FM_STATUS_INDEX_OUT_OF_RANGE);

  fm_cf_match_info_t m = FM_STRUCT_INIT(fm_cf_match_info_t);
  rc = fm_cf_results_get_match_at(results.handle, 0, 0, &m);
  EXPECT_EQ(rc, FM_STATUS_INDEX_OUT_OF_RANGE);
}

TEST(FormulonCApiCf, NullWorkbookSetsBindingError) {
  fm_cf_results_t* out = reinterpret_cast<fm_cf_results_t*>(static_cast<std::uintptr_t>(1));
  fm_status_t rc = fm_sheet_evaluate_cf_range(nullptr, 0, record_arg(fm_cell_rect_t{0, 0, 0, 0}), nullptr, &out);
  EXPECT_EQ(rc, static_cast<fm_status_t>(formulon::FormulonErrorCode::kBindingNullPointer));
  EXPECT_EQ(out, nullptr);
  fm_cf_results_destroy(out);
}

TEST(FormulonCApiCf, OutOfRangeSheetIndexReturnsSheetIndexOutOfRange) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  fm_cf_results_t* out = reinterpret_cast<fm_cf_results_t*>(static_cast<std::uintptr_t>(1));
  fm_status_t rc = fm_sheet_evaluate_cf_range(wb.handle, 99, record_arg(fm_cell_rect_t{0, 0, 0, 0}), nullptr, &out);
  EXPECT_EQ(rc, static_cast<fm_status_t>(formulon::FormulonErrorCode::kSheetIndexOutOfRange));
  EXPECT_EQ(out, nullptr);
  fm_cf_results_destroy(out);
}

TEST(FormulonCApiCf, OutOfGridOrReversedRectReturnsInvalidArgument) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  fm_cf_results_t* out = reinterpret_cast<fm_cf_results_t*>(static_cast<std::uintptr_t>(1));
  // A reversed rectangle (last < first) would wrap the iteration span.
  EXPECT_EQ(fm_sheet_evaluate_cf_range(wb.handle, 0, record_arg(fm_cell_rect_t{5, 5, 0, 0}), nullptr, &out),
            static_cast<fm_status_t>(formulon::FormulonErrorCode::kInvalidArgument));
  EXPECT_EQ(out, nullptr);
  // A corner past the grid ceiling would materialize billions of cells.
  out = reinterpret_cast<fm_cf_results_t*>(static_cast<std::uintptr_t>(1));
  EXPECT_EQ(fm_sheet_evaluate_cf_range(wb.handle, 0, record_arg(fm_cell_rect_t{0, 0, formulon::Sheet::kMaxRows, 0}),
                                       nullptr, &out),
            static_cast<fm_status_t>(formulon::FormulonErrorCode::kInvalidArgument));
  EXPECT_EQ(out, nullptr);
  fm_cf_results_destroy(out);
}

TEST(FormulonCApiCf, ExpressionRuleEvaluatesFunctionsAndQualifiedRefs) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  SeedDxfs(wb.handle, 4);
  ASSERT_EQ(fm_workbook_add_sheet(wb.handle, "Sheet2", append_position(wb.handle), ignored_index()), 0);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 0, 0, 11.0), 0);  // Sheet1!A1
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 1, 0, 0, 5.0), 0);   // Sheet2!A1

  fm_cell_rect_t sqref{0, 0, 0, 0};
  fm_cf_rule_t rule = FM_STRUCT_INIT(fm_cf_rule_t);
  rule.type = 0;  // Expression
  rule.formula1 = "AND(A1>10,Sheet2!A1=5)";
  rule.has_dxf_index = 1;
  rule.dxf_index = 3;
  rule.ranges = &sqref;
  rule.range_count = 1;
  const char* rule_id = nullptr;
  ASSERT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &rule, &rule_id), 0) << fm_get_last_error_message();
  EXPECT_EQ(CfRuleIdAt(wb.handle, 0, 0), rule_id);

  CfResultsGuard results;
  ASSERT_EQ(fm_sheet_evaluate_cf_range(wb.handle, 0, record_arg(fm_cell_rect_t{0, 0, 0, 0}), nullptr, &results.handle),
            0)
      << fm_get_last_error_message();
  ASSERT_EQ(count_of(fm_cf_results_get_cell_count, results.handle), 1U);

  fm_cf_match_info_t match = FM_STRUCT_INIT(fm_cf_match_info_t);
  ASSERT_EQ(fm_cf_results_get_match_at(results.handle, 0, 0, &match), 0);
  EXPECT_EQ(match.kind, FM_CF_MATCH_KIND_DIFFERENTIAL_FORMAT);
  EXPECT_EQ(match.has_dxf_index, 1);
  EXPECT_EQ(match.dxf_index, 3U);
}

TEST(FormulonCApiCf, ExpressionRuleRecursivelyEvaluatesFormulaCells) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  SeedDxfs(wb.handle, 5);
  ASSERT_EQ(fm_workbook_add_sheet(wb.handle, "Sheet2", append_position(wb.handle), ignored_index()), 0);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 1, 0, 0, 7.0), 0);                   // Sheet2!A1
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 0, 0, "=SUM(Sheet2!A1,5)"), 0);  // Sheet1!A1

  fm_cell_rect_t sqref{0, 0, 0, 0};
  fm_cf_rule_t rule = FM_STRUCT_INIT(fm_cf_rule_t);
  rule.type = 0;  // Expression
  rule.formula1 = "A1>10";
  rule.has_dxf_index = 1;
  rule.dxf_index = 4;
  rule.ranges = &sqref;
  rule.range_count = 1;
  const char* rule_id = nullptr;
  ASSERT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &rule, &rule_id), 0) << fm_get_last_error_message();
  EXPECT_EQ(CfRuleIdAt(wb.handle, 0, 0), rule_id);

  // No explicit recalc: CF evaluation should use a recursive EvalState
  // instead of reading the formula cell's stale blank cached value.
  CfResultsGuard results;
  ASSERT_EQ(fm_sheet_evaluate_cf_range(wb.handle, 0, record_arg(fm_cell_rect_t{0, 0, 0, 0}), nullptr, &results.handle),
            0)
      << fm_get_last_error_message();
  ASSERT_EQ(count_of(fm_cf_results_get_cell_count, results.handle), 1U);

  fm_cf_match_info_t match = FM_STRUCT_INIT(fm_cf_match_info_t);
  ASSERT_EQ(fm_cf_results_get_match_at(results.handle, 0, 0, &match), 0);
  EXPECT_EQ(match.kind, FM_CF_MATCH_KIND_DIFFERENTIAL_FORMAT);
  EXPECT_EQ(match.has_dxf_index, 1);
  EXPECT_EQ(match.dxf_index, 4U);
}

namespace {

formulon::cf::Color ThemeColor(std::uint32_t theme, double tint) {
  formulon::cf::Color c{};
  c.spec.kind = formulon::ColorSpec::Kind::kTheme;
  c.spec.theme = theme;
  c.spec.tint = tint;
  return c;
}

std::uint32_t ResolvedArgb(const formulon::Workbook& wb, const formulon::cf::Color& c, formulon::ColorContext context) {
  return formulon::resolve_color(wb, c.spec, context).argb;
}

std::uint32_t PackArgb(const fm_color_t& c) {
  return c.argb;
}

WorkbookGuard ThemeColorWorkbook() {
  return WorkbookFromMutator([](formulon::Workbook& w) {
    auto& sheet = w.sheet(0);
    for (std::uint32_t r = 0; r < 3; ++r) {
      sheet.set_cell_value(r, 0, formulon::Value::number(r * 50.0));
      sheet.set_cell_value(r, 1, formulon::Value::number(r * 50.0));
    }
    formulon::cf::ConditionalFormat scale_block{};
    scale_block.sqref.push_back(MakeRange(0, 0, 2, 0));
    formulon::cf::CFRule scale;
    scale.type = formulon::cf::RuleType::ColorScale;
    scale.priority = 1;
    formulon::cf::ColorScaleSpec spec;
    spec.thresholds.push_back({formulon::cf::CfvoType::Min, "", true});
    spec.thresholds.push_back({formulon::cf::CfvoType::Max, "", true});
    spec.colors.push_back(ThemeColor(4, 0.39997558519241921));
    spec.colors.push_back(ThemeColor(5, -0.249977111117893));
    scale.color_scale = std::move(spec);
    scale_block.rules.push_back(std::move(scale));
    sheet.mutable_conditional_formats().push_back(std::move(scale_block));

    formulon::cf::ConditionalFormat bar_block{};
    bar_block.sqref.push_back(MakeRange(0, 1, 2, 1));
    formulon::cf::CFRule bar;
    bar.type = formulon::cf::RuleType::DataBar;
    bar.priority = 2;
    formulon::cf::DataBarSpec bar_spec;
    bar_spec.min = {formulon::cf::CfvoType::Min, "", true};
    bar_spec.max = {formulon::cf::CfvoType::Max, "", true};
    bar_spec.fill = ThemeColor(8, 0.59999389629810485);
    bar_spec.negative_fill = bar_spec.fill;
    bar.data_bar = std::move(bar_spec);
    bar_block.rules.push_back(std::move(bar));
    sheet.mutable_conditional_formats().push_back(std::move(bar_block));
  });
}

}  // namespace

TEST(FormulonCApiCf, ThemeColorScalePayloadIsResolvedNotBlack) {
  WorkbookGuard wb = ThemeColorWorkbook();
  ASSERT_NE(wb.handle, nullptr);
  ASSERT_EQ(fm_workbook_recalc(wb.handle), 0);

  CfResultsGuard results;
  ASSERT_EQ(fm_sheet_evaluate_cf_range(wb.handle, 0, record_arg(fm_cell_rect_t{0, 0, 2, 0}), nullptr, &results.handle),
            0);
  ASSERT_EQ(count_of(fm_cf_results_get_cell_count, results.handle), 3U);
  const auto& block = wb.handle->workbook().sheet(0).conditional_formats()[0];
  const std::uint32_t low = ResolvedArgb(wb.handle->workbook(), block.rules[0].color_scale->colors[0],
                                         formulon::ColorContext::kFillForeground);
  const std::uint32_t high = ResolvedArgb(wb.handle->workbook(), block.rules[0].color_scale->colors[1],
                                          formulon::ColorContext::kFillForeground);
  ASSERT_NE(low & 0xFFFFFFU, 0U);

  std::uint32_t row = 0;
  std::uint32_t col = 0;
  std::size_t match_count = 0;
  fm_cf_match_info_t m = FM_STRUCT_INIT(fm_cf_match_info_t);
  ASSERT_EQ(fm_cf_results_get_cell_at(results.handle, 0, &row, &col, &match_count), 0);
  ASSERT_EQ(fm_cf_results_get_match_at(results.handle, 0, 0, &m), 0);
  EXPECT_EQ(PackArgb(m.color), low);
  ASSERT_EQ(fm_cf_results_get_cell_at(results.handle, 2, &row, &col, &match_count), 0);
  ASSERT_EQ(fm_cf_results_get_match_at(results.handle, 2, 0, &m), 0);
  EXPECT_EQ(PackArgb(m.color), high);
  EXPECT_NE(PackArgb(m.color) & 0xFFFFFFU, 0U);
}

TEST(FormulonCApiCf, ThemeColorDataBarEvaluatedPayloadIsResolvedNotBlack) {
  WorkbookGuard wb = ThemeColorWorkbook();
  ASSERT_NE(wb.handle, nullptr);
  ASSERT_EQ(fm_workbook_recalc(wb.handle), 0);

  CfResultsGuard results;
  ASSERT_EQ(fm_sheet_evaluate_cf_range(wb.handle, 0, record_arg(fm_cell_rect_t{0, 1, 2, 1}), nullptr, &results.handle),
            0);
  ASSERT_GT(count_of(fm_cf_results_get_cell_count, results.handle), 0U);
  const auto& bar = *wb.handle->workbook().sheet(0).conditional_formats()[1].rules[0].data_bar;
  const std::uint32_t expected = ResolvedArgb(wb.handle->workbook(), bar.fill, formulon::ColorContext::kFillForeground);
  ASSERT_NE(expected & 0xFFFFFFU, 0U);

  std::uint32_t row = 0;
  std::uint32_t col = 0;
  std::size_t match_count = 0;
  fm_cf_match_info_t m = FM_STRUCT_INIT(fm_cf_match_info_t);
  ASSERT_EQ(fm_cf_results_get_cell_at(results.handle, 0, &row, &col, &match_count), 0);
  ASSERT_EQ(fm_cf_results_get_match_at(results.handle, 0, 0, &m), 0);
  EXPECT_EQ(m.kind, FM_CF_MATCH_KIND_DATA_BAR);
  EXPECT_EQ(PackArgb(m.bar_fill), expected);
}

TEST(FormulonCApiCf, ThemeColorRuleReadbackReportsTheThemeSelector) {
  WorkbookGuard wb = ThemeColorWorkbook();
  ASSERT_NE(wb.handle, nullptr);
  const auto& blocks = wb.handle->workbook().sheet(0).conditional_formats();
  const formulon::ColorSpec& scale_low = blocks[0].rules[0].color_scale->colors[0].spec;
  const formulon::ColorSpec& bar_fill = blocks[1].rules[0].data_bar->fill.spec;
  ASSERT_EQ(scale_low.kind, formulon::ColorSpec::Kind::kTheme);
  ASSERT_EQ(bar_fill.kind, formulon::ColorSpec::Kind::kTheme);

  fm_cf_rule_t rule = FM_STRUCT_INIT(fm_cf_rule_t);
  ASSERT_EQ(fm_sheet_get_cf_rule_at(wb.handle, 0, 0, &rule), 0) << fm_get_last_error_message();
  ASSERT_GE(rule.color_scale_count, 2U);
  EXPECT_EQ(rule.color_scale_colors[0].kind, FM_COLOR_KIND_THEME);
  EXPECT_EQ(rule.color_scale_colors[0].theme, scale_low.theme);
  EXPECT_EQ(rule.color_scale_colors[0].tint, scale_low.tint);

  ASSERT_EQ(fm_sheet_get_cf_rule_at(wb.handle, 0, 1, &rule), 0) << fm_get_last_error_message();
  EXPECT_EQ(rule.data_bar_fill.kind, FM_COLOR_KIND_THEME);
  EXPECT_EQ(rule.data_bar_fill.theme, bar_fill.theme);
  EXPECT_EQ(rule.data_bar_fill.tint, bar_fill.tint);
}

TEST(FormulonCApiCf, ThemeColorSurvivesXlsbSaveAndLoad) {
  WorkbookGuard wb = ThemeColorWorkbook();
  ASSERT_NE(wb.handle, nullptr);
  BufferGuard xlsb;
  ASSERT_EQ(fm_workbook_save(wb.handle, FM_WORKBOOK_FORMAT_XLSB, &xlsb.data, &xlsb.len), 0)
      << fm_get_last_error_message();
  WorkbookGuard loaded;
  ASSERT_EQ(fm_workbook_load(xlsb.data, xlsb.len, nullptr, &loaded.handle), 0) << fm_get_last_error_message();

  const auto& blocks = loaded.handle->workbook().sheet(0).conditional_formats();
  ASSERT_EQ(blocks.size(), 2U);
  const auto& colors = blocks[0].rules[0].color_scale->colors;
  ASSERT_EQ(colors.size(), 2U);
  EXPECT_EQ(colors[0].spec.kind, formulon::ColorSpec::Kind::kTheme);
  EXPECT_EQ(colors[0].spec.theme, 4U);
  EXPECT_EQ(colors[0].spec.tint, 0.39997558519241921);
  EXPECT_EQ(colors[1].spec.theme, 5U);
  EXPECT_EQ(colors[1].spec.tint, -0.249977111117893);
  const auto& fill = blocks[1].rules[0].data_bar->fill;
  EXPECT_EQ(fill.spec.kind, formulon::ColorSpec::Kind::kTheme);
  EXPECT_EQ(fill.spec.theme, 8U);
}

namespace {

// A1 holds serial 45000 under a "today" TimePeriod rule.
WorkbookGuard TodayRuleWorkbook() {
  return WorkbookFromMutator([](formulon::Workbook& w) {
    auto& sheet = w.sheet(0);
    sheet.set_cell_value(0, 0, formulon::Value::number(45000.0));
    formulon::cf::ConditionalFormat block{};
    block.sqref.push_back(MakeRange(0, 0, 0, 0));
    formulon::cf::CFRule rule;
    rule.type = formulon::cf::RuleType::TimePeriod;
    rule.priority = 1;
    rule.time_period = formulon::cf::TimePeriod::Today;
    block.rules.push_back(std::move(rule));
    sheet.mutable_conditional_formats().push_back(std::move(block));
  });
}

std::size_t TodayMatchCount(const WorkbookGuard& wb, const fm_cf_range_evaluation_spec_t* options) {
  CfResultsGuard results;
  EXPECT_EQ(fm_sheet_evaluate_cf_range(wb.handle, 0, record_arg(fm_cell_rect_t{0, 0, 0, 0}), options, &results.handle),
            0)
      << fm_get_last_error_message();
  return results.handle != nullptr ? count_of(fm_cf_results_get_cell_count, results.handle) : 0U;
}

fm_cf_range_evaluation_spec_t SerialSpec(double serial) {
  fm_cf_range_evaluation_spec_t spec = FM_STRUCT_INIT(fm_cf_range_evaluation_spec_t);
  spec.has_today_serial = 1;
  spec.today_serial = serial;
  return spec;
}

}  // namespace

TEST(FormulonCApiCfRangeEvaluationOptions, ZeroSpecUsesPinnedClock) {
  WorkbookGuard wb = TodayRuleWorkbook();
  ASSERT_NE(wb.handle, nullptr);
  ASSERT_EQ(fm_workbook_recalc(wb.handle), 0);
  // 2023-03-15 is serial 45000.
  ASSERT_EQ(fm_workbook_set_pinned_now(wb.handle, record_arg(fm_civil_time_t{2023, 3, 15, 10, 30, 0})), 0)
      << fm_get_last_error_message();
  const fm_cf_range_evaluation_spec_t zero = FM_STRUCT_INIT(fm_cf_range_evaluation_spec_t);
  EXPECT_EQ(TodayMatchCount(wb, &zero), 1U);
  ASSERT_EQ(fm_workbook_set_pinned_now(wb.handle, record_arg(fm_civil_time_t{2023, 3, 16, 10, 30, 0})), 0);
  EXPECT_EQ(TodayMatchCount(wb, &zero), 0U);
}

TEST(FormulonCApiCfRangeEvaluationOptions, NullOptionsEqualsZeroSpec) {
  WorkbookGuard wb = TodayRuleWorkbook();
  ASSERT_NE(wb.handle, nullptr);
  ASSERT_EQ(fm_workbook_recalc(wb.handle), 0);
  ASSERT_EQ(fm_workbook_set_pinned_now(wb.handle, record_arg(fm_civil_time_t{2023, 3, 15, 10, 30, 0})), 0);
  const fm_cf_range_evaluation_spec_t zero = FM_STRUCT_INIT(fm_cf_range_evaluation_spec_t);
  EXPECT_EQ(TodayMatchCount(wb, nullptr), TodayMatchCount(wb, &zero));
  EXPECT_EQ(TodayMatchCount(wb, nullptr), 1U);
}

TEST(FormulonCApiCfRangeEvaluationOptions, TimePeriodRulesFalseDisables) {
  WorkbookGuard wb = TodayRuleWorkbook();
  ASSERT_NE(wb.handle, nullptr);
  ASSERT_EQ(fm_workbook_recalc(wb.handle), 0);
  fm_cf_range_evaluation_spec_t spec = SerialSpec(45000.0);
  EXPECT_EQ(TodayMatchCount(wb, &spec), 1U);
  spec.time_period_rules = FM_TRISTATE_FALSE;
  EXPECT_EQ(TodayMatchCount(wb, &spec), 0U);
  spec.time_period_rules = 3;
  CfResultsGuard results;
  EXPECT_EQ(fm_sheet_evaluate_cf_range(wb.handle, 0, record_arg(fm_cell_rect_t{0, 0, 0, 0}), &spec, &results.handle),
            FM_STATUS_INVALID_ARGUMENT);
}

TEST(FormulonCApiCfRangeEvaluationOptions, ExplicitTodaySerial) {
  WorkbookGuard wb = TodayRuleWorkbook();
  ASSERT_NE(wb.handle, nullptr);
  ASSERT_EQ(fm_workbook_recalc(wb.handle), 0);
  const fm_cf_range_evaluation_spec_t same_day = SerialSpec(45000.5);
  const fm_cf_range_evaluation_spec_t next_day = SerialSpec(45001.0);
  EXPECT_EQ(TodayMatchCount(wb, &same_day), 1U);
  EXPECT_EQ(TodayMatchCount(wb, &next_day), 0U);
}

TEST(FormulonCApiCf, NonFiniteTodaySerialWithItsFlagIsRejected) {
  WorkbookGuard wb = TodayRuleWorkbook();
  ASSERT_NE(wb.handle, nullptr);
  for (const double serial : {std::nan(""), HUGE_VAL, -HUGE_VAL}) {
    fm_cf_results_t* out = reinterpret_cast<fm_cf_results_t*>(static_cast<std::uintptr_t>(1));
    const fm_cf_range_evaluation_spec_t spec = SerialSpec(serial);
    EXPECT_EQ(fm_sheet_evaluate_cf_range(wb.handle, 0, record_arg(fm_cell_rect_t{0, 0, 0, 0}), &spec, &out),
              FM_STATUS_INVALID_ARGUMENT)
        << serial;
    EXPECT_EQ(out, nullptr);
  }
}

TEST(FormulonCApiCfRangeEvaluationOptions, TodaySerialFlagOutsideZeroOrOneIsRefused) {
  WorkbookGuard wb = TodayRuleWorkbook();
  ASSERT_NE(wb.handle, nullptr);
  fm_cf_range_evaluation_spec_t spec = SerialSpec(45000.0);
  spec.has_today_serial = 2;
  fm_cf_results_t* out = nullptr;
  EXPECT_EQ(fm_sheet_evaluate_cf_range(wb.handle, 0, record_arg(fm_cell_rect_t{0, 0, 0, 0}), &spec, &out),
            FM_STATUS_INVALID_ARGUMENT);
  EXPECT_EQ(out, nullptr);
  spec.has_today_serial = 1;
  EXPECT_EQ(TodayMatchCount(wb, &spec), 1U);
}
