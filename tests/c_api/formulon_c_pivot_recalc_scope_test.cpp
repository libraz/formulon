//
// What a pivot edit leaves to calculate, as Mac Excel does: the formulas that read the report's cells (marked by the
// cell writes that draw it) and every GETPIVOTDATA caller, which reads a pivot's result rather than its cells. A
// formula that reads neither keeps its value through the edit and through a recalc, and moves at a full recalc.
// Under manual calculation the edit computes nothing; under an automatic mode it computes that set at once. An
// iterative cycle advances one pass per edit under an automatic mode and none under manual.

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <string>
#include <vector>

#include "calc_settings.h"
#include "eval/function_registry.h"
#include "eval/recalc_engine.h"
#include "formulon_c_host_function_registration.h"
#include "formulon_c_pivot_test_helpers.h"

namespace {

using formulon::test_support::host_function_case_support::AddFunction;

constexpr std::size_t kSheet = 0U;
constexpr std::size_t kRegionField = 0U;
constexpr std::size_t kAmountField = 1U;
constexpr std::uint32_t kReaderCol = 10U;  // K
// Z100 = Z100+1, iterated once per pass.
constexpr std::uint32_t kCycleRow = 99U;
constexpr std::uint32_t kCycleCol = 25U;

enum class Site { kRefresh, kMove, kGrouping, kCacheEdit, kFieldEdit, kAdd, kRemove, kRecover };

const char* SiteName(Site site) {
  switch (site) {
    case Site::kRefresh:
      return "refresh";
    case Site::kMove:
      return "move";
    case Site::kGrouping:
      return "grouping";
    case Site::kCacheEdit:
      return "cache_edit";
    case Site::kFieldEdit:
      return "field_edit";
    case Site::kAdd:
      return "add";
    case Site::kRemove:
      return "remove";
    case Site::kRecover:
      return "recover";
  }
  return "";
}

struct ScopeCase {
  Site site;
  bool manual;
};

std::string CaseName(const testing::TestParamInfo<ScopeCase>& info) {
  return std::string(SiteName(info.param.site)) + (info.param.manual ? "_manual" : "_automatic");
}

// TICK() counts its calls: a formula calling it shows how often it was computed.
extern "C" fm_status_t Tick(fm_host_call_t* call, void* user_data) {
  auto* count = static_cast<double*>(user_data);
  *count += 1.0;
  const fm_value_t result = formulon::test_support::host_function_case_support::Number(*count);
  return fm_host_call_set_result_value(call, &result);
}

fm_value_t ValueAt(const fm_workbook_t* wb, std::size_t sheet, std::uint32_t row, std::uint32_t col) {
  fm_value_t value{};
  EXPECT_EQ(fm_sheet_get_value(wb, sheet, row, col, &value), FM_STATUS_OK) << fm_get_last_error_message();
  return value;
}

double NumberAt(const fm_workbook_t* wb, std::size_t sheet, std::uint32_t row, std::uint32_t col) {
  const fm_value_t value = ValueAt(wb, sheet, row, col);
  EXPECT_EQ(value.kind, FM_VALUE_KIND_NUMBER);
  return value.kind == FM_VALUE_KIND_NUMBER ? value.u.number : -1.0;
}

bool Stale(const fm_workbook_t* wb, std::size_t sheet, std::uint32_t row, std::uint32_t col) {
  int32_t stale = -1;
  EXPECT_EQ(fm_sheet_is_cell_stale(wb, sheet, row, col, &stale), FM_STATUS_OK) << fm_get_last_error_message();
  return stale == 1;
}

// The value of a reader as text, so values of any kind compare across a recalc.
std::string Shown(const fm_workbook_t* wb, std::size_t sheet, std::uint32_t row, std::uint32_t col) {
  const fm_value_t value = ValueAt(wb, sheet, row, col);
  switch (value.kind) {
    case FM_VALUE_KIND_NUMBER:
      return "n" + std::to_string(value.u.number);
    case FM_VALUE_KIND_ERROR:
      return "e" + std::to_string(static_cast<int>(value.u.error_code));
    case FM_VALUE_KIND_BLANK:
      return "blank";
    default:
      return "kind" + std::to_string(static_cast<int>(value.kind));
  }
}

struct Reader {
  std::size_t sheet;
  std::uint32_t row;
  std::uint32_t col;
  bool calls_getpivotdata;
};

class PivotRecalcScope : public testing::TestWithParam<ScopeCase> {
 protected:
  // Sheet1: the scratch source A1:B5 and the pivot PT at D1 (Region rows, Sum of Amount). K1:K6 read it in every
  // way a formula can, K7 calls TICK() and reads nothing, Z100 is an iterative cycle. Other!A1 reads PT from another
  // sheet. Recover starts from PT blocked by a value at D5, the cell its refreshed report needs.
  void SetUp() override {
    ASSERT_EQ(fm_workbook_create_default(&wb_.handle), FM_STATUS_OK);
    fm_workbook_t* wb = wb_.handle;
    ASSERT_NO_FATAL_FAILURE(FillScratchSource(wb));
    ASSERT_EQ(BuildScratchPivot(wb, &cache_id_, &pivot_), FM_STATUS_OK) << fm_get_last_error_message();
    ASSERT_EQ(fm_sheet_project_pivot(wb, kSheet, pivot_), FM_STATUS_OK) << fm_get_last_error_message();
    ASSERT_EQ(AddFunction(wb, "TICK", &Tick, &ticks_), FM_STATUS_OK) << fm_get_last_error_message();
    fm_defined_name_t name = FM_STRUCT_INIT(fm_defined_name_t);
    name.name = "PD";
    name.formula = "=LAMBDA(GETPIVOTDATA(\"Sum of Amount\",Sheet1!$D$1))";
    name.local_sheet_id = FM_DEFINED_NAME_SCOPE_WORKBOOK;
    ASSERT_EQ(fm_workbook_set_defined_name(wb, &name), FM_STATUS_OK) << fm_get_last_error_message();
    std::size_t other = 0U;
    ASSERT_EQ(fm_workbook_add_sheet(wb, "Other", 1U, &other), FM_STATUS_OK) << fm_get_last_error_message();
    const char* const formulas[] = {
        "=E2*1",                                  // K1: a report cell
        "=GETPIVOTDATA(\"Sum of Amount\",$D$1)",  // K2: GETPIVOTDATA on the anchor
        "=GETPIVOTDATA(\"Sum of Amount\",$E$3)",  // K3: GETPIVOTDATA on a body cell
        "=SUM(E:E)",                              // K4: a whole column through the report
        "=K2+1",                                  // K5: a GETPIVOTDATA reader's dependent
        "=PD()",                                  // K6: GETPIVOTDATA reached only through a named LAMBDA
        "=TICK()",                                // K7: reads nothing the pivot changes
    };
    for (std::uint32_t r = 0; r < 7U; ++r) {
      ASSERT_EQ(fm_sheet_set_formula(wb, kSheet, r, kReaderCol, formulas[r]), FM_STATUS_OK)
          << formulas[r] << ": " << fm_get_last_error_message();
    }
    ASSERT_EQ(fm_sheet_set_formula(wb, other, 0U, 0U, "=GETPIVOTDATA(\"Sum of Amount\",Sheet1!$D$1)"), FM_STATUS_OK)
        << fm_get_last_error_message();
    readers_ = {{kSheet, 0U, kReaderCol, false},
                {kSheet, 1U, kReaderCol, true},
                {kSheet, 2U, kReaderCol, true},
                {kSheet, 3U, kReaderCol, false},
                {kSheet, 4U, kReaderCol, false},
                {kSheet, 5U, kReaderCol, true},
                {other, 0U, 0U, true}};
    ASSERT_EQ(SetIterative(wb, 1, 1, 0.0), FM_STATUS_OK);
    ASSERT_EQ(fm_sheet_set_formula(wb, kSheet, kCycleRow, kCycleCol, "=Z100+1"), FM_STATUS_OK);
    if (GetParam().site == Site::kRecover) {
      // South's last record becomes East, so the refreshed report needs one more row, D5, which a value holds.
      ASSERT_EQ(fm_sheet_set_text(wb, kSheet, 4U, 0U, "East"), FM_STATUS_OK);
      ASSERT_EQ(fm_sheet_set_number(wb, kSheet, 4U, 3U, 7.0), FM_STATUS_OK);
      ASSERT_EQ(fm_workbook_refresh_pivot_cache(wb, cache_id_), FM_STATUS_OK) << fm_get_last_error_message();
      ASSERT_EQ(ValueAt(wb, kSheet, 1U, kReaderCol).kind, FM_VALUE_KIND_ERROR);
    }
    ASSERT_EQ(fm_workbook_set_calc_mode(wb, GetParam().manual ? FM_CALC_MODE_MANUAL : FM_CALC_MODE_AUTO), FM_STATUS_OK);
    ASSERT_EQ(fm_workbook_recalc(wb), FM_STATUS_OK) << fm_get_last_error_message();
    if (GetParam().site != Site::kRecover) {
      ASSERT_EQ(NumberAt(wb, kSheet, 1U, kReaderCol), 1000.0);
      ASSERT_EQ(NumberAt(wb, kSheet, 5U, kReaderCol), 1000.0);
      ASSERT_EQ(NumberAt(wb, other, 0U, 0U), 1000.0);
    }
    if (GetParam().site == Site::kRefresh) {
      // The source moves first, as its own edit, so the refresh is the only edit under test.
      ASSERT_EQ(fm_sheet_set_number(wb, kSheet, 1U, 1U, 1100.0), FM_STATUS_OK);
    }
    ticks_before_ = ticks_;
    tick_shown_ = NumberAt(wb, kSheet, 6U, kReaderCol);
  }

  fm_status_t Edit() {
    fm_workbook_t* wb = wb_.handle;
    switch (GetParam().site) {
      case Site::kRefresh:
        return fm_workbook_refresh_pivot_cache(wb, cache_id_);
      case Site::kMove:
        return fm_sheet_set_pivot_anchor(wb, kSheet, pivot_, 0U, 6U);
      case Site::kGrouping: {
        fm_pivot_numeric_group_t group = FM_STRUCT_INIT(fm_pivot_numeric_group_t);
        group.interval = 100.0;
        return fm_sheet_set_pivot_field_numeric_group(wb, kSheet, pivot_, kAmountField, &group);
      }
      case Site::kCacheEdit:
        return fm_workbook_set_pivot_cache_record_number(wb, cache_id_, 0U, kAmountField, 1100.0);
      case Site::kFieldEdit:
        return fm_sheet_set_pivot_field_axis(wb, kSheet, pivot_, kRegionField, FM_PIVOT_AXIS_ABSENT);
      case Site::kAdd: {
        std::size_t added = 0U;
        return AddPivot(wb, kSheet, "PT2", cache_id_, 20U, 3U, &added);
      }
      case Site::kRemove:
        return fm_sheet_remove_pivot(wb, kSheet, pivot_);
      case Site::kRecover:
        // Freeing D5 lets the next calculation draw the blocked report.
        return fm_sheet_set_blank(wb, kSheet, 4U, 3U);
    }
    return FM_STATUS_INTERNAL_ERROR;
  }

  WorkbookGuard wb_;
  std::uint32_t cache_id_ = 0U;
  std::size_t pivot_ = 0U;
  double ticks_ = 0.0;
  double ticks_before_ = 0.0;
  double tick_shown_ = 0.0;
  std::vector<Reader> readers_;
};

TEST_P(PivotRecalcScope, EditCalculatesTheReadersAndLeavesOtherFormulas) {
  fm_workbook_t* wb = wb_.handle;
  const double cycle_before = NumberAt(wb, kSheet, kCycleRow, kCycleCol);
  const formulon::EditCalcCounters before = wb->workbook().edit_calc_counters();
  ASSERT_EQ(Edit(), FM_STATUS_OK) << fm_get_last_error_message();
  const formulon::EditCalcCounters after = wb->workbook().edit_calc_counters();
  const bool counted = GetParam().site != Site::kRecover;

  if (GetParam().manual) {
    // The edit computes nothing: no cycle pass, the TICK() formula not even marked.
    EXPECT_EQ(after.passes, before.passes);
    EXPECT_EQ(NumberAt(wb, kSheet, kCycleRow, kCycleCol), cycle_before);
    EXPECT_FALSE(Stale(wb, kSheet, 6U, kReaderCol));
    if (counted) {
      for (const Reader& reader : readers_) {
        if (reader.calls_getpivotdata) {
          EXPECT_TRUE(Stale(wb, reader.sheet, reader.row, reader.col)) << reader.sheet << "!" << reader.row;
        }
      }
    }
    ASSERT_EQ(fm_workbook_recalc(wb), FM_STATUS_OK) << fm_get_last_error_message();
    EXPECT_EQ(NumberAt(wb, kSheet, kCycleRow, kCycleCol), cycle_before + 1.0);
  } else if (counted) {
    // One cycle pass per edit, as before the marked set narrowed.
    EXPECT_EQ(after.passes - before.passes, 1U);
    EXPECT_EQ(NumberAt(wb, kSheet, kCycleRow, kCycleCol), cycle_before + 1.0);
  }

  // The formula that reads nothing was not computed, by the edit or by the recalc.
  EXPECT_EQ(ticks_, ticks_before_);
  EXPECT_EQ(NumberAt(wb, kSheet, 6U, kReaderCol), tick_shown_);
  std::vector<std::string> shown;
  for (const Reader& reader : readers_) {
    shown.push_back(Shown(wb, reader.sheet, reader.row, reader.col));
  }

  // A full recalc computes every formula and finds every reader already current.
  ASSERT_EQ(fm_workbook_recalc_full(wb), FM_STATUS_OK) << fm_get_last_error_message();
  EXPECT_EQ(ticks_, ticks_before_ + 1.0);
  EXPECT_EQ(NumberAt(wb, kSheet, 6U, kReaderCol), tick_shown_ + 1.0);
  for (std::size_t i = 0; i < readers_.size(); ++i) {
    EXPECT_EQ(Shown(wb, readers_[i].sheet, readers_[i].row, readers_[i].col), shown[i])
        << readers_[i].sheet << "!" << readers_[i].row;
  }
}

INSTANTIATE_TEST_SUITE_P(EverySiteAndMode, PivotRecalcScope,
                         testing::Values(ScopeCase{Site::kRefresh, true}, ScopeCase{Site::kRefresh, false},
                                         ScopeCase{Site::kMove, true}, ScopeCase{Site::kMove, false},
                                         ScopeCase{Site::kGrouping, true}, ScopeCase{Site::kGrouping, false},
                                         ScopeCase{Site::kCacheEdit, true}, ScopeCase{Site::kCacheEdit, false},
                                         ScopeCase{Site::kFieldEdit, true}, ScopeCase{Site::kFieldEdit, false},
                                         ScopeCase{Site::kAdd, true}, ScopeCase{Site::kAdd, false},
                                         ScopeCase{Site::kRemove, true}, ScopeCase{Site::kRemove, false},
                                         ScopeCase{Site::kRecover, true}, ScopeCase{Site::kRecover, false}),
                         CaseName);

// The engine's GETPIVOTDATA reader set as "sheet:row:col", read from its structural digest.
std::vector<std::string> PivotDataReaders(fm_workbook_t* handle) {
  const std::string digest = handle->workbook().recalc_engine().structural_digest_for_testing();
  const std::string tag = "pivotdata ";
  std::vector<std::string> readers;
  std::size_t at = 0;
  while (at < digest.size()) {
    const std::size_t end = std::min(digest.find('\n', at), digest.size());
    if (digest.compare(at, tag.size(), tag) == 0) {
      readers.push_back(digest.substr(at + tag.size(), end - at - tag.size()));
    }
    at = end + 1;
  }
  std::sort(readers.begin(), readers.end());
  return readers;
}

// Edit passes run only in a book with cycle state, so a refresh of a formula-free book runs none.
TEST(PivotRecalcScopePasses, RefreshOfAFormulaFreeBookRunsNoPass) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  ASSERT_NO_FATAL_FAILURE(FillScratchSource(wb.handle));
  std::uint32_t cache_id = 0U;
  std::size_t pivot = 0U;
  ASSERT_EQ(BuildScratchPivot(wb.handle, &cache_id, &pivot), FM_STATUS_OK) << fm_get_last_error_message();
  ASSERT_EQ(fm_sheet_project_pivot(wb.handle, 0U, pivot), FM_STATUS_OK) << fm_get_last_error_message();
  const formulon::EditCalcCounters before = wb.handle->workbook().edit_calc_counters();
  ASSERT_EQ(fm_workbook_refresh_pivot_cache(wb.handle, cache_id), FM_STATUS_OK) << fm_get_last_error_message();
  EXPECT_EQ(wb.handle->workbook().edit_calc_counters().passes - before.passes, 0U);
}

// The refresh a refreshOnLoad cache runs at open marks every formula, so the next recalc recomputes a formula that
// reads nothing of the pivot. After a refresh command the same formula keeps its value until a full recalc.
TEST(PivotRecalcScopePasses, OpenTimeRefreshRecomputesEveryFormula) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  ASSERT_NO_FATAL_FAILURE(FillScratchSource(wb.handle));
  std::uint32_t cache_id = 0U;
  std::size_t pivot = 0U;
  ASSERT_EQ(BuildScratchPivot(wb.handle, &cache_id, &pivot), FM_STATUS_OK) << fm_get_last_error_message();
  ASSERT_EQ(fm_sheet_project_pivot(wb.handle, 0U, pivot), FM_STATUS_OK) << fm_get_last_error_message();
  double ticks = 0.0;
  ASSERT_EQ(AddFunction(wb.handle, "TICK", &Tick, &ticks), FM_STATUS_OK) << fm_get_last_error_message();
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0U, 0U, 10U, "=TICK()"), FM_STATUS_OK);
  fm_pivot_cache_options_patch_t patch = FM_STRUCT_INIT(fm_pivot_cache_options_patch_t);
  patch.refresh_on_load_op = FM_PATCH_OP_SET;
  patch.refresh_on_load = 1;
  ASSERT_EQ(fm_workbook_update_pivot_cache_options(wb.handle, cache_id, &patch), FM_STATUS_OK)
      << fm_get_last_error_message();
  ASSERT_EQ(fm_workbook_set_calc_mode(wb.handle, FM_CALC_MODE_MANUAL), FM_STATUS_OK);
  ASSERT_EQ(fm_workbook_recalc(wb.handle), FM_STATUS_OK) << fm_get_last_error_message();
  const double shown = NumberAt(wb.handle, 0U, 0U, 10U);

  formulon::Workbook& book = wb.handle->workbook();
  book.request_pivot_refresh_on_load();
  book.settle_pivot_refresh_on_load(formulon::eval::default_registry());
  ASSERT_EQ(fm_workbook_recalc(wb.handle), FM_STATUS_OK) << fm_get_last_error_message();
  EXPECT_EQ(NumberAt(wb.handle, 0U, 0U, 10U), shown + 1.0);

  ASSERT_EQ(fm_workbook_refresh_pivot_cache(wb.handle, cache_id), FM_STATUS_OK) << fm_get_last_error_message();
  ASSERT_EQ(fm_workbook_recalc(wb.handle), FM_STATUS_OK) << fm_get_last_error_message();
  EXPECT_EQ(NumberAt(wb.handle, 0U, 0U, 10U), shown + 1.0);
  ASSERT_EQ(fm_workbook_recalc_full(wb.handle), FM_STATUS_OK) << fm_get_last_error_message();
  EXPECT_EQ(NumberAt(wb.handle, 0U, 0U, 10U), shown + 2.0);
}

// Redefining a name re-reads its callers: one joins the reader set when the name starts calling GETPIVOTDATA and
// leaves it when the name stops.
TEST(PivotRecalcScopeRegistry, RedefiningANameMovesItsCallersInAndOut) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  fm_defined_name_t name = FM_STRUCT_INIT(fm_defined_name_t);
  name.name = "Total";
  name.formula = "=1";
  name.local_sheet_id = FM_DEFINED_NAME_SCOPE_WORKBOOK;
  ASSERT_EQ(fm_workbook_set_defined_name(wb.handle, &name), FM_STATUS_OK) << fm_get_last_error_message();
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0U, 0U, 1U, "=Total+0"), FM_STATUS_OK);
  EXPECT_TRUE(PivotDataReaders(wb.handle).empty());

  name.formula = "=GETPIVOTDATA(\"Sum\",Sheet1!$A$1)";
  ASSERT_EQ(fm_workbook_set_defined_name(wb.handle, &name), FM_STATUS_OK) << fm_get_last_error_message();
  const std::vector<std::string> expected = {"0:0:1"};
  EXPECT_EQ(PivotDataReaders(wb.handle), expected);

  name.formula = "=2";
  ASSERT_EQ(fm_workbook_set_defined_name(wb.handle, &name), FM_STATUS_OK) << fm_get_last_error_message();
  EXPECT_TRUE(PivotDataReaders(wb.handle).empty());
}

// Only formulas that call GETPIVOTDATA join the reader set: through a name, a named LAMBDA or another sheet too.
TEST(PivotRecalcScopeRegistry, GetPivotDataCallersFormTheReaderSet) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  fm_defined_name_t lambda = FM_STRUCT_INIT(fm_defined_name_t);
  lambda.name = "PD";
  lambda.formula = "=LAMBDA(p,GETPIVOTDATA(\"Sum\",p))";
  lambda.local_sheet_id = FM_DEFINED_NAME_SCOPE_WORKBOOK;
  ASSERT_EQ(fm_workbook_set_defined_name(wb.handle, &lambda), FM_STATUS_OK) << fm_get_last_error_message();
  fm_defined_name_t total = FM_STRUCT_INIT(fm_defined_name_t);
  total.name = "Total";
  total.formula = "=getpivotdata(\"Sum\",Sheet1!$A$1)";
  total.local_sheet_id = FM_DEFINED_NAME_SCOPE_WORKBOOK;
  ASSERT_EQ(fm_workbook_set_defined_name(wb.handle, &total), FM_STATUS_OK) << fm_get_last_error_message();
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0U, 0U, 1U, "=GETPIVOTDATA(\"Sum\",A1)"), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0U, 1U, 1U, "=PD(A1)"), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0U, 2U, 1U, "=Total+1"), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0U, 3U, 1U, "=MAP(A1:A2,LAMBDA(c,GETPIVOTDATA(\"Sum\",c)))"), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0U, 4U, 1U, "=SUM(A1:A3)"), FM_STATUS_OK);

  const std::vector<std::string> expected = {"0:0:1", "0:1:1", "0:2:1", "0:3:1"};
  EXPECT_EQ(PivotDataReaders(wb.handle), expected);
}

// A reader leaves the set when its formula stops calling GETPIVOTDATA, and moves with a row insert.
TEST(PivotRecalcScopeRegistry, ReaderSetFollowsRewritesAndRowMoves) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0U, 2U, 1U, "=GETPIVOTDATA(\"Sum\",A1)"), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0U, 3U, 1U, "=GETPIVOTDATA(\"Sum\",A1)"), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0U, 3U, 1U, "=A1"), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_insert_rows(wb.handle, 0U, 0U, 2U), FM_STATUS_OK) << fm_get_last_error_message();

  const std::vector<std::string> expected = {"0:5:1"};
  EXPECT_EQ(PivotDataReaders(wb.handle), expected);
}

}  // namespace
