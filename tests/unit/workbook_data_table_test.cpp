// What-If data table calculation and creation preconditions on `Workbook`.

#include <cstdint>
#include <vector>

#include "data_table.h"
#include "eval/function_registry.h"
#include "eval/recalc_engine.h"
#include "eval/scheduler.h"
#include "gtest/gtest.h"
#include "sheet.h"
#include "utils/error.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace {

DataTableInput InputAt(std::uint32_t row, std::uint32_t col) {
  DataTableInput input;
  input.present = true;
  input.row = row;
  input.col = col;
  return input;
}

Workbook OneSheet() {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  return wb;
}

TEST(WorkbookDataTable, SecondTableHeadersReadTheFirstTablesInputAfterItIsRestored) {
  Workbook wb = OneSheet();
  ASSERT_TRUE(wb.set_cell_value(0, 0, 0, Value::number(1.0)));
  ASSERT_TRUE(wb.set_cell_value(0, 1, 0, Value::number(5.0)));
  // Table A: D2:D4 over input A1.
  ASSERT_TRUE(wb.set_cell_formula(0, 0, 3, "=A1*2"));
  for (std::uint32_t k = 0; k < 3; ++k) {
    ASSERT_TRUE(wb.set_cell_value(0, 1 + k, 2, Value::number(10.0 * (k + 1))));
  }
  ASSERT_TRUE(wb.add_data_table(0, MergeRange{1, 3, 3, 3}, DataTableInput{}, InputAt(0, 0)));
  // Table B: H2:H4 over input A2, with left headers that read A1.
  ASSERT_TRUE(wb.set_cell_formula(0, 0, 7, "=A2*2"));
  for (std::uint32_t k = 0; k < 3; ++k) {
    ASSERT_TRUE(wb.set_cell_formula(0, 1 + k, 6, "=A1"));
  }
  ASSERT_TRUE(wb.add_data_table(0, MergeRange{1, 7, 3, 7}, DataTableInput{}, InputAt(1, 0)));
  ASSERT_TRUE(wb.recalc(eval::default_registry()));
  for (std::uint32_t k = 0; k < 3; ++k) {
    const Cell* cell = wb.sheet(0).cell_at(1 + k, 7);
    ASSERT_NE(cell, nullptr);
    ASSERT_TRUE(cell->cached_value.is_number());
    EXPECT_EQ(cell->cached_value.as_number(), 2.0) << "row " << k;
  }
}

TEST(WorkbookDataTable, RefusesARefLargerThanTheCellCeiling) {
  Workbook wb = OneSheet();
  auto added = wb.add_data_table(0, MergeRange{1, 1, Sheet::kMaxRows - 1U, Sheet::kMaxCols - 1U}, DataTableInput{},
                                 InputAt(0, 0));
  ASSERT_FALSE(static_cast<bool>(added));
  EXPECT_EQ(added.error().code, FormulonErrorCode::kSecurityResourceLimit);
  EXPECT_EQ(wb.sheet(0).cell_at(1, 1), nullptr);
  EXPECT_TRUE(wb.sheet(0).data_tables().empty());
}

TEST(WorkbookDataTable, ATableOverTheRecalcPassCeilingKeepsItsCachedResults) {
  Workbook wb = OneSheet();
  // A 300 x 300 two-variable table needs 90,001 passes, over the ceiling.
  ASSERT_TRUE(wb.set_cell_formula(0, 1, 1, "=A1+A2+1"));
  ASSERT_TRUE(wb.add_data_table(0, MergeRange{2, 2, 301, 301}, InputAt(0, 0), InputAt(1, 0)));
  // A small table after it still computes from the remaining budget.
  ASSERT_TRUE(wb.set_cell_formula(0, 1, 400, "=A1+A2+1"));
  ASSERT_TRUE(wb.add_data_table(0, MergeRange{2, 401, 3, 402}, InputAt(0, 0), InputAt(1, 0)));
  ASSERT_TRUE(wb.recalc(eval::default_registry()));
  const Cell* skipped = wb.sheet(0).cell_at(2, 2);
  ASSERT_NE(skipped, nullptr);
  ASSERT_TRUE(skipped->cached_value.is_number());
  EXPECT_EQ(skipped->cached_value.as_number(), 0.0);
  const Cell* computed = wb.sheet(0).cell_at(2, 401);
  ASSERT_NE(computed, nullptr);
  ASSERT_TRUE(computed->cached_value.is_number());
  EXPECT_EQ(computed->cached_value.as_number(), 1.0);
}

TEST(WorkbookDataTable, RefusesARefOverALegacyArrayBlock) {
  Workbook wb = OneSheet();
  ASSERT_TRUE(wb.set_cell_formula(0, 5, 3, "=1"));
  wb.sheet(0).set_cell_array_block(5, 3, 2, 1);
  auto added = wb.add_data_table(0, MergeRange{4, 3, 6, 3}, DataTableInput{}, InputAt(0, 0));
  ASSERT_FALSE(static_cast<bool>(added));
  EXPECT_EQ(added.error().code, FormulonErrorCode::kPreconditionFailed);
  EXPECT_EQ(wb.sheet(0).cell_at(4, 3), nullptr);
  EXPECT_TRUE(wb.sheet(0).data_tables().empty());
}

TEST(WorkbookDataTable, RefusesARefOverASpill) {
  Workbook wb = OneSheet();
  ASSERT_TRUE(wb.set_cell_formula(0, 5, 3, "=SEQUENCE(3)"));
  ASSERT_TRUE(wb.recalc(eval::default_registry()));
  ASSERT_NE(wb.sheet(0).spill_region_covering(6, 3), nullptr);
  auto added = wb.add_data_table(0, MergeRange{6, 3, 7, 3}, DataTableInput{}, InputAt(0, 0));
  ASSERT_FALSE(static_cast<bool>(added));
  EXPECT_EQ(added.error().code, FormulonErrorCode::kPreconditionFailed);
  EXPECT_TRUE(wb.sheet(0).data_tables().empty());
}

TEST(WorkbookDataTable, AnInputInsideASpillYieldsRefErrors) {
  Workbook wb = OneSheet();
  ASSERT_TRUE(wb.set_cell_formula(0, 0, 3, "=SEQUENCE(3)"));
  ASSERT_TRUE(wb.set_cell_formula(0, 0, 5, "=D2*2"));
  ASSERT_TRUE(wb.set_cell_value(0, 1, 4, Value::number(7.0)));
  ASSERT_TRUE(wb.set_cell_value(0, 2, 4, Value::number(8.0)));
  ASSERT_TRUE(wb.recalc(eval::default_registry()));
  ASSERT_NE(wb.sheet(0).spill_region_covering(1, 3), nullptr);
  ASSERT_TRUE(wb.add_data_table(0, MergeRange{1, 5, 2, 5}, DataTableInput{}, InputAt(1, 3)));
  ASSERT_TRUE(wb.recalc(eval::default_registry()));
  for (std::uint32_t row = 1; row <= 2; ++row) {
    const Cell* cell = wb.sheet(0).cell_at(row, 5);
    ASSERT_NE(cell, nullptr);
    ASSERT_TRUE(cell->cached_value.is_error()) << "row " << row;
    EXPECT_EQ(cell->cached_value.as_error(), ErrorCode::Ref);
  }
}

TEST(WorkbookDataTable, AnInputThatWasAbsentIsAbsentAgainAfterTheTableRuns) {
  Workbook wb = OneSheet();
  ASSERT_TRUE(wb.set_cell_formula(0, 0, 5, "=J10*2"));
  ASSERT_TRUE(wb.set_cell_value(0, 1, 4, Value::number(7.0)));
  ASSERT_TRUE(wb.add_data_table(0, MergeRange{1, 5, 1, 5}, DataTableInput{}, InputAt(9, 9)));
  ASSERT_TRUE(wb.recalc(eval::default_registry()));
  const Cell* result = wb.sheet(0).cell_at(1, 5);
  ASSERT_NE(result, nullptr);
  EXPECT_EQ(result->cached_value.as_number(), 14.0);
  EXPECT_EQ(wb.sheet(0).cell_at(9, 9), nullptr);
}

TEST(CycleRecalcPass, DataTableComputationDoesNotAdvance) {
  Workbook wb = OneSheet();
  wb.set_calc_mode(CalcMode::kManual);
  IterativeOptions options;
  options.enabled = true;
  options.max_iterations = 2U;
  wb.set_iterative_options(options);
  ASSERT_TRUE(wb.set_cell_formula(0, 0, 0, "=B1+1"));
  ASSERT_TRUE(wb.set_cell_formula(0, 0, 1, "=A1/2"));
  ASSERT_TRUE(wb.set_cell_value(0, 0, 2, Value::number(1.0)));
  ASSERT_TRUE(wb.set_cell_formula(0, 0, 3, "=C1*2"));
  ASSERT_TRUE(wb.set_cell_value(0, 1, 2, Value::number(2.0)));
  ASSERT_TRUE(wb.set_cell_value(0, 2, 2, Value::number(3.0)));
  ASSERT_TRUE(wb.set_cell_value(0, 3, 2, Value::number(4.0)));
  ASSERT_TRUE(wb.recalc(eval::default_registry()));

  const Cell* cycle_a = wb.sheet(0).cell_at(0, 0);
  const Cell* cycle_b = wb.sheet(0).cell_at(0, 1);
  ASSERT_NE(cycle_a, nullptr);
  ASSERT_NE(cycle_b, nullptr);
  ASSERT_TRUE(cycle_a->cached_value.is_number());
  ASSERT_TRUE(cycle_b->cached_value.is_number());
  const double cycle_a_before = cycle_a->cached_value.as_number();
  const double cycle_b_before = cycle_b->cached_value.as_number();

  ASSERT_TRUE(wb.add_data_table(0, MergeRange{1, 3, 3, 3}, DataTableInput{}, InputAt(0, 2)));
  ASSERT_TRUE(wb.recalc_data_tables(eval::default_registry()));
  const Cell* first_result = wb.sheet(0).cell_at(1, 3);
  const Cell* second_result = wb.sheet(0).cell_at(2, 3);
  const Cell* third_result = wb.sheet(0).cell_at(3, 3);
  ASSERT_NE(first_result, nullptr);
  ASSERT_NE(second_result, nullptr);
  ASSERT_NE(third_result, nullptr);
  ASSERT_TRUE(first_result->cached_value.is_number());
  ASSERT_TRUE(second_result->cached_value.is_number());
  ASSERT_TRUE(third_result->cached_value.is_number());
  EXPECT_EQ(first_result->cached_value.as_number(), 4.0);
  EXPECT_EQ(second_result->cached_value.as_number(), 6.0);
  EXPECT_EQ(third_result->cached_value.as_number(), 8.0);
  const Cell* cycle_a_after = wb.sheet(0).cell_at(0, 0);
  const Cell* cycle_b_after = wb.sheet(0).cell_at(0, 1);
  ASSERT_NE(cycle_a_after, nullptr);
  ASSERT_NE(cycle_b_after, nullptr);
  ASSERT_TRUE(cycle_a_after->cached_value.is_number());
  ASSERT_TRUE(cycle_b_after->cached_value.is_number());
  EXPECT_EQ(cycle_a_after->cached_value.as_number(), cycle_a_before);
  EXPECT_EQ(cycle_b_after->cached_value.as_number(), cycle_b_before);
}

// Restoring the member input re-derives the sets, so this pins the values; the scope itself is pinned below.
TEST(CycleReaders, DataTableSubstitutionLeavesCycleStateUnchanged) {
  Workbook wb = OneSheet();
  ASSERT_TRUE(wb.set_cell_formula(0U, 0U, 0U, "=B1+1"));
  ASSERT_TRUE(wb.set_cell_formula(0U, 0U, 1U, "=A1/2"));
  ASSERT_TRUE(wb.set_cell_formula(0U, 0U, 3U, "=B1*2"));
  for (std::uint32_t row = 1U; row <= 3U; ++row) {
    ASSERT_TRUE(wb.set_cell_value(0U, row, 2U, Value::number(static_cast<double>(row))));
  }
  ASSERT_TRUE(wb.recalc(eval::default_registry()));

  std::vector<eval::CellNodeId> before;
  wb.recalc_engine().cycle_mark_cells(0U, &before);
  ASSERT_EQ(before, (std::vector<eval::CellNodeId>{eval::CellNodeId{0U, 0U, 0U}, eval::CellNodeId{0U, 0U, 1U},
                                                   eval::CellNodeId{0U, 0U, 3U}}));

  ASSERT_TRUE(wb.add_data_table(0U, MergeRange{1U, 3U, 3U, 3U}, DataTableInput{}, InputAt(0U, 0U)));
  ASSERT_TRUE(wb.recalc_data_tables(eval::default_registry()));
  for (std::uint32_t row = 1U; row <= 3U; ++row) {
    const Cell* result = wb.sheet(0U).cell_at(row, 3U);
    ASSERT_NE(result, nullptr);
    ASSERT_TRUE(result->cached_value.is_number());
    EXPECT_EQ(result->cached_value.as_number(), static_cast<double>(row));
  }

  std::vector<eval::CellNodeId> after;
  wb.recalc_engine().cycle_mark_cells(0U, &after);
  EXPECT_EQ(after, before);
  const Value a1 = wb.sheet(0U).resolve_cell_value(0U, 0U);
  const Value b1 = wb.sheet(0U).resolve_cell_value(0U, 1U);
  const Value d1 = wb.sheet(0U).resolve_cell_value(0U, 3U);
  ASSERT_TRUE(a1.is_number());
  ASSERT_TRUE(b1.is_number());
  ASSERT_TRUE(d1.is_number());
  EXPECT_EQ(a1.as_number(), 0.0);
  EXPECT_EQ(b1.as_number(), 0.0);
  EXPECT_EQ(d1.as_number(), 0.0);
}

TEST(CycleReaders, FreezeCycleStateRestoresTheSetsOnExit) {
  Workbook wb = OneSheet();
  ASSERT_TRUE(wb.set_cell_formula(0U, 0U, 0U, "=B1+1"));
  ASSERT_TRUE(wb.set_cell_formula(0U, 0U, 1U, "=A1+1"));
  ASSERT_TRUE(wb.set_cell_formula(0U, 0U, 3U, "=A1*2"));
  ASSERT_TRUE(wb.recalc(eval::default_registry()));
  const std::vector<eval::CellNodeId> members_before = wb.recalc_engine().unresolved_cycle_cells(0U);
  std::vector<eval::CellNodeId> marks_before;
  wb.recalc_engine().cycle_mark_cells(0U, &marks_before);
  ASSERT_EQ(members_before,
            (std::vector<eval::CellNodeId>{eval::CellNodeId{0U, 0U, 0U}, eval::CellNodeId{0U, 0U, 1U}}));
  ASSERT_EQ(marks_before, (std::vector<eval::CellNodeId>{eval::CellNodeId{0U, 0U, 0U}, eval::CellNodeId{0U, 0U, 1U},
                                                         eval::CellNodeId{0U, 0U, 3U}}));

  {
    const eval::RecalcEngine::FreezeCycleState frozen(wb.recalc_engine());
    // Break the cycle and close another one: both sets change inside the scope.
    ASSERT_TRUE(wb.set_cell_value(0U, 0U, 1U, Value::number(5.0)));
    ASSERT_TRUE(wb.set_cell_formula(0U, 0U, 5U, "=G1+1"));
    ASSERT_TRUE(wb.set_cell_formula(0U, 0U, 6U, "=F1+1"));
    ASSERT_TRUE(wb.recalc(eval::default_registry()));
    const std::vector<eval::CellNodeId> inside = wb.recalc_engine().unresolved_cycle_cells(0U);
    EXPECT_EQ(inside, (std::vector<eval::CellNodeId>{eval::CellNodeId{0U, 0U, 5U}, eval::CellNodeId{0U, 0U, 6U}}));
  }

  std::vector<eval::CellNodeId> marks_after;
  wb.recalc_engine().cycle_mark_cells(0U, &marks_after);
  EXPECT_EQ(wb.recalc_engine().unresolved_cycle_cells(0U), members_before);
  EXPECT_EQ(marks_after, marks_before);
}

double NumberAt(const Workbook& wb, std::uint32_t row, std::uint32_t col) {
  const Value v = wb.sheet(0U).resolve_cell_value(row, col);
  EXPECT_TRUE(v.is_number()) << v.debug_to_string();
  return v.is_number() ? v.as_number() : -1.0;
}

// G1 reads H1 only once the table's results are non-zero, so the cycle closes in the settle after the inputs return.
TEST(CycleReaders, CycleClosedThroughTheResultsKeepsThePreComputationValues) {
  Workbook wb = OneSheet();
  ASSERT_TRUE(wb.set_cell_value(0U, 0U, 0U, Value::number(1.0)));
  ASSERT_TRUE(wb.set_cell_formula(0U, 0U, 3U, "=A1*2"));
  for (std::uint32_t row = 1U; row <= 3U; ++row) {
    ASSERT_TRUE(wb.set_cell_value(0U, row, 2U, Value::number(4.0 + static_cast<double>(row))));
  }
  ASSERT_TRUE(wb.set_cell_formula(0U, 0U, 6U, "=IF(SUM(D2:D4)>0,H1,A1)"));
  ASSERT_TRUE(wb.set_cell_formula(0U, 0U, 7U, "=G1+1"));
  ASSERT_TRUE(wb.recalc(eval::default_registry()));
  ASSERT_EQ(NumberAt(wb, 0U, 6U), 1.0);
  ASSERT_EQ(NumberAt(wb, 0U, 7U), 2.0);
  ASSERT_TRUE(wb.recalc_engine().unresolved_cycle_cells(0U).empty());

  ASSERT_TRUE(wb.add_data_table(0U, MergeRange{1U, 3U, 3U, 3U}, DataTableInput{}, InputAt(0U, 0U)));
  ASSERT_TRUE(wb.recalc_data_tables(eval::default_registry()));
  for (std::uint32_t row = 1U; row <= 3U; ++row) {
    EXPECT_EQ(NumberAt(wb, row, 3U), 2.0 * (4.0 + static_cast<double>(row)));
  }
  // The restored inputs leave the cycle closed, so its members keep the values they had before the table.
  EXPECT_EQ(NumberAt(wb, 0U, 6U), 1.0);
  EXPECT_EQ(NumberAt(wb, 0U, 7U), 2.0);
  EXPECT_EQ(wb.recalc_engine().unresolved_cycle_cells(0U),
            (std::vector<eval::CellNodeId>{eval::CellNodeId{0U, 0U, 6U}, eval::CellNodeId{0U, 0U, 7U}}));
}

// G1 reads H1 only under the substitution 7, which freezes the cycle at its pre-computation values.
TEST(CycleReaders, CellJoiningACycleDuringASubstitutionKeepsThePreComputationValue) {
  Workbook wb = OneSheet();
  ASSERT_TRUE(wb.set_cell_value(0U, 0U, 0U, Value::number(1.0)));
  ASSERT_TRUE(wb.set_cell_formula(0U, 0U, 6U, "=IF(A1>5,H1,A1)"));
  ASSERT_TRUE(wb.set_cell_formula(0U, 0U, 7U, "=G1+1"));
  ASSERT_TRUE(wb.set_cell_formula(0U, 0U, 3U, "=H1"));
  const double headers[] = {2.0, 7.0, 3.0};
  for (std::uint32_t row = 1U; row <= 3U; ++row) {
    ASSERT_TRUE(wb.set_cell_value(0U, row, 2U, Value::number(headers[row - 1U])));
  }
  ASSERT_TRUE(wb.recalc(eval::default_registry()));
  ASSERT_TRUE(wb.recalc_engine().unresolved_cycle_cells(0U).empty());

  ASSERT_TRUE(wb.add_data_table(0U, MergeRange{1U, 3U, 3U, 3U}, DataTableInput{}, InputAt(0U, 0U)));
  ASSERT_TRUE(wb.recalc_data_tables(eval::default_registry()));
  EXPECT_EQ(NumberAt(wb, 1U, 3U), 3.0);
  EXPECT_EQ(NumberAt(wb, 2U, 3U), 2.0);
  EXPECT_EQ(NumberAt(wb, 3U, 3U), 4.0);
  EXPECT_EQ(NumberAt(wb, 0U, 6U), 1.0);
  EXPECT_EQ(NumberAt(wb, 0U, 7U), 2.0);
  EXPECT_EQ(NumberAt(wb, 0U, 3U), 2.0);
  std::vector<eval::CellNodeId> marks;
  wb.recalc_engine().cycle_mark_cells(0U, &marks);
  EXPECT_TRUE(marks.empty());
}

// A partial recalculation leaves the tables alone, and the next full pass computes them although no cell is dirty.
TEST(WorkbookDataTable, AFullPassAfterAPartialOneComputesTheTable) {
  for (const bool by_read : {false, true}) {
    Workbook wb = OneSheet();
    ASSERT_TRUE(wb.set_cell_value(0U, 0U, 0U, Value::number(2.0)));
    ASSERT_TRUE(wb.set_cell_formula(0U, 2U, 1U, "=A1*10"));
    ASSERT_TRUE(wb.set_cell_value(0U, 3U, 0U, Value::number(1.0)));
    ASSERT_TRUE(wb.set_cell_value(0U, 4U, 0U, Value::number(2.0)));
    ASSERT_TRUE(wb.add_data_table(0U, MergeRange{3U, 1U, 4U, 1U}, DataTableInput{}, InputAt(0U, 0U)));
    ASSERT_TRUE(wb.recalc(eval::default_registry()));
    ASSERT_EQ(NumberAt(wb, 3U, 1U), 10.0);

    ASSERT_TRUE(wb.set_cell_value(0U, 3U, 0U, Value::number(7.0)));
    eval::SheetCellRange viewport;
    viewport.sheet_id = 0U;
    viewport.last_row = 4U;
    viewport.last_col = 1U;
    ASSERT_TRUE(wb.partial_recalc(eval::default_registry(), viewport));
    EXPECT_EQ(NumberAt(wb, 3U, 1U), 10.0);
    if (by_read) {
      ASSERT_TRUE(wb.ensure_calculated(eval::default_registry()));
    } else {
      ASSERT_TRUE(wb.recalc(eval::default_registry()));
    }
    EXPECT_EQ(NumberAt(wb, 3U, 1U), 70.0) << by_read;
    EXPECT_EQ(NumberAt(wb, 4U, 1U), 20.0) << by_read;
  }
}

// A cycle that stops at the iteration count still moves, so the table reading it is computed again.
TEST(WorkbookDataTable, ATableFollowsACycleThatDoesNotConverge) {
  for (const bool parallel : {false, true}) {
    SCOPED_TRACE(parallel);
    Workbook wb = OneSheet();
    wb.set_calc_mode(CalcMode::kManual);
    IterativeOptions options;
    options.enabled = true;
    options.max_iterations = 1U;
    wb.set_iterative_options(options);
    ASSERT_TRUE(wb.set_cell_formula(0U, 0U, 0U, "=A1+1"));
    ASSERT_TRUE(wb.set_cell_value(0U, 0U, 1U, Value::number(1.0)));
    ASSERT_TRUE(wb.set_cell_value(0U, 1U, 3U, Value::number(10.0)));
    ASSERT_TRUE(wb.set_cell_formula(0U, 0U, 4U, "=A1*B1"));
    ASSERT_TRUE(wb.add_data_table(0U, MergeRange{1U, 4U, 1U, 4U}, DataTableInput{}, InputAt(0U, 1U)));
    for (const double want : {10.0, 20.0, 30.0}) {
      if (parallel) {
        ASSERT_TRUE(wb.recalc_parallel(eval::default_registry(), eval::SchedulerConfig{}, nullptr));
      } else {
        ASSERT_TRUE(wb.recalc(eval::default_registry()));
      }
      EXPECT_EQ(NumberAt(wb, 1U, 4U), want);
    }
  }
}

// A pass the progress callback stops leaves the tables owed to the next calculation.
TEST(WorkbookDataTable, TheCalculationAfterAnAbortedOneComputesTheTable) {
  Workbook wb = OneSheet();
  IterativeOptions options;
  options.enabled = true;
  wb.set_iterative_options(options);
  ASSERT_TRUE(wb.set_cell_formula(0U, 0U, 0U, "=A1/2+G1"));
  ASSERT_TRUE(wb.set_cell_value(0U, 0U, 6U, Value::number(1.0)));
  ASSERT_TRUE(wb.set_cell_value(0U, 0U, 1U, Value::number(1.0)));
  ASSERT_TRUE(wb.set_cell_value(0U, 1U, 3U, Value::number(10.0)));
  ASSERT_TRUE(wb.set_cell_formula(0U, 0U, 4U, "=B1*3"));
  ASSERT_TRUE(wb.add_data_table(0U, MergeRange{1U, 4U, 1U, 4U}, DataTableInput{}, InputAt(0U, 1U)));
  ASSERT_TRUE(wb.recalc(eval::default_registry()));
  ASSERT_EQ(NumberAt(wb, 1U, 4U), 30.0);

  ASSERT_TRUE(wb.set_cell_value(0U, 1U, 3U, Value::number(20.0)));
  ASSERT_TRUE(wb.set_cell_value(0U, 0U, 6U, Value::number(2.0)));
  wb.set_iterative_progress([](std::uint32_t, double, std::uint32_t, void*) { return false; }, nullptr);
  ASSERT_TRUE(wb.recalc(eval::default_registry()));
  wb.set_iterative_progress(nullptr, nullptr);
  ASSERT_TRUE(wb.ensure_calculated(eval::default_registry()));
  EXPECT_EQ(NumberAt(wb, 1U, 4U), 60.0);
}

// A table whose formula reads the results of a table added after it is computed again once they are known.
TEST(WorkbookDataTable, ATableReadsTheResultsOfALaterTable) {
  Workbook wb = OneSheet();
  ASSERT_TRUE(wb.set_cell_value(0U, 0U, 1U, Value::number(1.0)));
  ASSERT_TRUE(wb.set_cell_value(0U, 0U, 2U, Value::number(1.0)));
  ASSERT_TRUE(wb.set_cell_value(0U, 1U, 3U, Value::number(10.0)));
  ASSERT_TRUE(wb.set_cell_value(0U, 1U, 6U, Value::number(5.0)));
  ASSERT_TRUE(wb.set_cell_formula(0U, 0U, 4U, "=B1+H2"));
  ASSERT_TRUE(wb.set_cell_formula(0U, 0U, 7U, "=C1*100"));
  ASSERT_TRUE(wb.add_data_table(0U, MergeRange{1U, 4U, 1U, 4U}, DataTableInput{}, InputAt(0U, 1U)));
  ASSERT_TRUE(wb.add_data_table(0U, MergeRange{1U, 7U, 1U, 7U}, DataTableInput{}, InputAt(0U, 2U)));
  ASSERT_TRUE(wb.recalc(eval::default_registry()));
  EXPECT_EQ(NumberAt(wb, 1U, 7U), 500.0);
  EXPECT_EQ(NumberAt(wb, 0U, 4U), 501.0);
  EXPECT_EQ(NumberAt(wb, 1U, 4U), 510.0);

  ASSERT_TRUE(wb.set_cell_value(0U, 1U, 6U, Value::number(6.0)));
  ASSERT_TRUE(wb.recalc(eval::default_registry()));
  EXPECT_EQ(NumberAt(wb, 1U, 4U), 610.0);
}

// Two tables that read each other are computed a bounded number of times.
TEST(WorkbookDataTable, TablesThatReadEachOtherEndTheCalculation) {
  Workbook wb = OneSheet();
  ASSERT_TRUE(wb.set_cell_value(0U, 1U, 3U, Value::number(1.0)));
  ASSERT_TRUE(wb.set_cell_value(0U, 1U, 6U, Value::number(1.0)));
  ASSERT_TRUE(wb.set_cell_formula(0U, 0U, 4U, "=B1+H2"));
  ASSERT_TRUE(wb.set_cell_formula(0U, 0U, 7U, "=C1+E2"));
  ASSERT_TRUE(wb.add_data_table(0U, MergeRange{1U, 4U, 1U, 4U}, DataTableInput{}, InputAt(0U, 1U)));
  ASSERT_TRUE(wb.add_data_table(0U, MergeRange{1U, 7U, 1U, 7U}, DataTableInput{}, InputAt(0U, 2U)));
  ASSERT_TRUE(wb.recalc(eval::default_registry()));
  EXPECT_EQ(NumberAt(wb, 1U, 7U), NumberAt(wb, 1U, 4U) + 1.0);
}

}  // namespace
}  // namespace formulon
