// A conditional-format formula that reads a formula cell evaluates that cell's formula on the cell's own sheet and
// without the rule's LET names, on both evaluation routes (a rule over a range, one formula at a cell) and under
// automatic and manual calculation.

#include <cstddef>
#include <cstdint>

#include "formulon_c_cf_test_helpers.h"
#include "formulon_c_count_of.h"
#include "formulon_c_out_index.h"
#include "formulon_c_record_arg.h"

namespace {

// Sheet1!A1 carries an expression rule; returns whether the range evaluation matches it.
bool RangeRuleMatchesA1(WorkbookGuard& wb, const char* formula) {
  SeedDxfs(wb.handle, 2);
  fm_cell_rect_t sqref{0, 0, 0, 0};
  fm_cf_rule_t rule = FM_STRUCT_INIT(fm_cf_rule_t);
  rule.type = 0;  // Expression
  rule.formula1 = formula;
  rule.has_dxf_index = 1;
  rule.dxf_index = 1;
  rule.ranges = &sqref;
  rule.range_count = 1;
  const char* rule_id = nullptr;
  EXPECT_EQ(fm_sheet_add_cf_rule(wb.handle, 0, &rule, &rule_id), 0) << fm_get_last_error_message();
  CfResultsGuard results;
  EXPECT_EQ(fm_sheet_evaluate_cf_range(wb.handle, 0, record_arg(fm_cell_rect_t{0, 0, 0, 0}), nullptr, &results.handle),
            0)
      << fm_get_last_error_message();
  if (count_of(fm_cf_results_get_cell_count, results.handle) != 1U) {
    return false;
  }
  fm_cf_match_info_t match = FM_STRUCT_INIT(fm_cf_match_info_t);
  return fm_cf_results_get_match_at(results.handle, 0, 0, &match) == 0 &&
         match.kind == FM_CF_MATCH_KIND_DIFFERENTIAL_FORMAT;
}

// The single-formula route at Sheet1!A1.
bool FormulaFiresAtA1(const WorkbookGuard& wb, const char* formula) {
  fm_value_t fired{};
  EXPECT_EQ(fm_sheet_evaluate_cf_formula(wb.handle, 0, 0, 0, 0, 0, formula, &fired), 0) << fm_get_last_error_message();
  return fired.kind == FM_VALUE_KIND_BOOL && fired.u.boolean == 1;
}

enum class Calc { kAuto, kManual, kRecalculated };

void TwoSheets(WorkbookGuard& wb, Calc calc) {
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  ASSERT_EQ(fm_workbook_add_sheet(wb.handle, "Sheet2", append_position(wb.handle), ignored_index()), 0);
  if (calc == Calc::kManual) {
    ASSERT_EQ(fm_workbook_set_calc_mode(wb.handle, FM_CALC_MODE_MANUAL), 0);
  }
}

void Finish(WorkbookGuard& wb, Calc calc) {
  if (calc == Calc::kRecalculated) {
    ASSERT_EQ(fm_workbook_recalc(wb.handle), 0);
  }
}

// Sheet2!A1 =B1 reads Sheet2!B1 (5), not Sheet1!B1 (9).
void OtherSheetCell(WorkbookGuard& wb, Calc calc) {
  TwoSheets(wb, calc);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 0, 1, 9.0), 0);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 1, 0, 1, 5.0), 0);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 1, 0, 0, "=B1"), 0);
  Finish(wb, calc);
}

// Sheet2!A1 =IFERROR(x,5): no x is in scope there, so it is 5 whatever the rule binds.
void NamelessCell(WorkbookGuard& wb, Calc calc) {
  TwoSheets(wb, calc);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 1, 0, 0, "=IFERROR(x,5)"), 0);
  Finish(wb, calc);
}

constexpr Calc kCalcs[] = {Calc::kAuto, Calc::kManual, Calc::kRecalculated};

TEST(FormulonCApiCfReferencedFormulaCell, RangeRuleReadsTheCellsOwnSheet) {
  for (const Calc calc : kCalcs) {
    WorkbookGuard wb;
    OtherSheetCell(wb, calc);
    EXPECT_TRUE(RangeRuleMatchesA1(wb, "Sheet2!A1=5")) << static_cast<int>(calc);
  }
}

TEST(FormulonCApiCfReferencedFormulaCell, RangeRuleLetNamesDoNotReachTheCell) {
  for (const Calc calc : kCalcs) {
    WorkbookGuard wb;
    NamelessCell(wb, calc);
    EXPECT_TRUE(RangeRuleMatchesA1(wb, "LET(x,1,Sheet2!A1=5)")) << static_cast<int>(calc);
  }
}

TEST(FormulonCApiCfReferencedFormulaCell, FormulaReadsTheCellsOwnSheet) {
  for (const Calc calc : kCalcs) {
    WorkbookGuard wb;
    OtherSheetCell(wb, calc);
    EXPECT_TRUE(FormulaFiresAtA1(wb, "=Sheet2!A1=5")) << static_cast<int>(calc);
  }
}

TEST(FormulonCApiCfReferencedFormulaCell, FormulaLetNamesDoNotReachTheCell) {
  for (const Calc calc : kCalcs) {
    WorkbookGuard wb;
    NamelessCell(wb, calc);
    EXPECT_TRUE(FormulaFiresAtA1(wb, "=LET(x,1,Sheet2!A1=5)")) << static_cast<int>(calc);
  }
}

}  // namespace
