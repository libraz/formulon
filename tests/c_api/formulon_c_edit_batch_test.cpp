// An edit batch makes its cell writes one edit, as Excel treats one Range write: an automatic mode calculates once
// at the end, manual calculation lands every write, then evaluates each entered formula in write order. The expected
// values are Mac Excel 365 measurements of a Range write of D5:F5 = {=E5+1, =F5+1, =D5+1} and of A1:C1 = {=B1+1, =C1+1,
// 5}.

#include <cstddef>
#include <cstdint>
#include <functional>
#include <string>
#include <vector>

#include "c_api/formulon_c.h"
#include "c_api/parts/common.h"
#include "gtest/gtest.h"

namespace {

struct WorkbookGuard {
  fm_workbook_t* handle = nullptr;
  WorkbookGuard() { EXPECT_EQ(fm_workbook_create_default(&handle), 0); }
  ~WorkbookGuard() { fm_workbook_destroy(handle); }
  WorkbookGuard(const WorkbookGuard&) = delete;
  WorkbookGuard& operator=(const WorkbookGuard&) = delete;
};

double NumberAt(const fm_workbook_t* wb, uint32_t row, uint32_t col) {
  fm_value_t v{};
  EXPECT_EQ(fm_sheet_get_value(wb, 0, row, col, &v), 0);
  EXPECT_EQ(v.kind, FM_VALUE_KIND_NUMBER);
  return v.u.number;
}

size_t CircularCount(const fm_workbook_t* wb) {
  size_t count = 0;
  EXPECT_EQ(fm_sheet_get_circular_reference_count(wb, 0, &count), 0);
  return count;
}

// D5:F5 = {=E5+1, =F5+1, =D5+1}, written in order.
void WriteCycleRow(fm_workbook_t* wb) {
  ASSERT_EQ(fm_sheet_set_formula(wb, 0, 4, 3, "=E5+1"), 0);
  ASSERT_EQ(fm_sheet_set_formula(wb, 0, 4, 4, "=F5+1"), 0);
  ASSERT_EQ(fm_sheet_set_formula(wb, 0, 4, 5, "=D5+1"), 0);
}

// A1:C1 = {=B1+1, =C1+1, 5}, written in order.
void WriteChainRow(fm_workbook_t* wb) {
  ASSERT_EQ(fm_sheet_set_formula(wb, 0, 0, 0, "=B1+1"), 0);
  ASSERT_EQ(fm_sheet_set_formula(wb, 0, 0, 1, "=C1+1"), 0);
  ASSERT_EQ(fm_sheet_set_number(wb, 0, 0, 2, 5.0), 0);
}

TEST(EditBatch, AutomaticCycleRowReadsZeroesWithTheCircularReference) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_begin_edit_batch(wb.handle), 0);
  WriteCycleRow(wb.handle);
  ASSERT_EQ(fm_workbook_end_edit_batch(wb.handle), 0);
  EXPECT_EQ(NumberAt(wb.handle, 4, 3), 0.0);
  EXPECT_EQ(NumberAt(wb.handle, 4, 4), 0.0);
  EXPECT_EQ(NumberAt(wb.handle, 4, 5), 0.0);
  EXPECT_GT(CircularCount(wb.handle), 0U);
}

TEST(EditBatch, AutomaticCycleRowWrittenCellByCellIsThreeEdits) {
  WorkbookGuard wb;
  WriteCycleRow(wb.handle);
  EXPECT_EQ(NumberAt(wb.handle, 4, 3), 2.0);
  EXPECT_EQ(NumberAt(wb.handle, 4, 4), 1.0);
  EXPECT_EQ(NumberAt(wb.handle, 4, 5), 0.0);
}

TEST(EditBatch, AutomaticChainRowCalculatesAtTheEnd) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_begin_edit_batch(wb.handle), 0);
  WriteChainRow(wb.handle);
  ASSERT_EQ(fm_workbook_end_edit_batch(wb.handle), 0);
  EXPECT_EQ(NumberAt(wb.handle, 0, 0), 7.0);
  EXPECT_EQ(NumberAt(wb.handle, 0, 1), 6.0);
  EXPECT_EQ(NumberAt(wb.handle, 0, 2), 5.0);
}

TEST(EditBatch, ManualCycleRowReadsOneOneTwo) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_set_calc_mode(wb.handle, FM_CALC_MODE_MANUAL), 0);
  ASSERT_EQ(fm_workbook_begin_edit_batch(wb.handle), 0);
  WriteCycleRow(wb.handle);
  ASSERT_EQ(fm_workbook_end_edit_batch(wb.handle), 0);
  EXPECT_EQ(NumberAt(wb.handle, 4, 3), 1.0);
  EXPECT_EQ(NumberAt(wb.handle, 4, 4), 1.0);
  EXPECT_EQ(NumberAt(wb.handle, 4, 5), 2.0);
}

TEST(EditBatch, ManualChainRowReadsOneSixFiveThenSevenSixFiveAfterRecalc) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_set_calc_mode(wb.handle, FM_CALC_MODE_MANUAL), 0);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 0, 7, "=RAND()"), 0);
  const double volatile_before = NumberAt(wb.handle, 0, 7);
  ASSERT_EQ(fm_workbook_begin_edit_batch(wb.handle), 0);
  WriteChainRow(wb.handle);
  ASSERT_EQ(fm_workbook_end_edit_batch(wb.handle), 0);
  EXPECT_EQ(NumberAt(wb.handle, 0, 0), 1.0);
  EXPECT_EQ(NumberAt(wb.handle, 0, 1), 6.0);
  EXPECT_EQ(NumberAt(wb.handle, 0, 2), 5.0);
  EXPECT_EQ(NumberAt(wb.handle, 0, 7), volatile_before);
  ASSERT_EQ(fm_workbook_recalc(wb.handle), 0);
  EXPECT_EQ(NumberAt(wb.handle, 0, 0), 7.0);
  EXPECT_EQ(NumberAt(wb.handle, 0, 1), 6.0);
}

TEST(EditBatch, EveryBatchableSetterRunsInsideABatch) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_begin_edit_batch(wb.handle), 0);
  EXPECT_EQ(fm_sheet_set_number(wb.handle, 0, 0, 0, 1.0), 0);
  EXPECT_EQ(fm_sheet_set_bool(wb.handle, 0, 0, 1, 1), 0);
  EXPECT_EQ(fm_sheet_set_error(wb.handle, 0, 0, 2, static_cast<fm_error_code_t>(2)), 0);
  EXPECT_EQ(fm_sheet_set_text(wb.handle, 0, 0, 3, "x"), 0);
  EXPECT_EQ(fm_sheet_set_blank(wb.handle, 0, 0, 4), 0);
  fm_value_t number{};
  number.kind = FM_VALUE_KIND_NUMBER;
  number.u.number = 2.0;
  EXPECT_EQ(fm_sheet_set_value(wb.handle, 0, 0, 5, &number), 0);
  EXPECT_EQ(fm_sheet_set_formula(wb.handle, 0, 0, 6, "=A1+F1"), 0);
  ASSERT_EQ(fm_workbook_end_edit_batch(wb.handle), 0);
  EXPECT_EQ(NumberAt(wb.handle, 0, 6), 3.0);
}

// One call an open batch refuses.
struct Refused {
  const char* name;
  std::function<fm_status_t(fm_workbook_t*)> call;
};

std::vector<Refused> RefusedCalls() {
  return {
      {"begin_edit_batch", [](fm_workbook_t* wb) { return fm_workbook_begin_edit_batch(wb); }},
      {"set_calc_mode", [](fm_workbook_t* wb) { return fm_workbook_set_calc_mode(wb, FM_CALC_MODE_MANUAL); }},
      {"set_array_formula",
       [](fm_workbook_t* wb) {
         const fm_cell_rect_t rect{2, 0, 3, 0};
         return fm_sheet_set_array_formula(wb, 0, &rect, "={1;2}");
       }},
      {"recalc", [](fm_workbook_t* wb) { return fm_workbook_recalc(wb); }},
      {"get_value",
       [](fm_workbook_t* wb) {
         fm_value_t v{};
         return fm_sheet_get_value(wb, 0, 0, 1, &v);
       }},
      {"save",
       [](fm_workbook_t* wb) {
         uint8_t* bytes = nullptr;
         size_t len = 0;
         return fm_workbook_save(wb, FM_WORKBOOK_FORMAT_XLSX, &bytes, &len);
       }},
  };
}

TEST(EditBatch, CallsThatSettleOrCalculateAreRefusedInside) {
  for (const Refused& refused : RefusedCalls()) {
    SCOPED_TRACE(refused.name);
    WorkbookGuard wb;
    ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 0, 0, 1.0), 0);
    ASSERT_EQ(fm_workbook_begin_edit_batch(wb.handle), 0);
    ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 0, 1, "=A1+1"), 0);
    EXPECT_EQ(refused.call(wb.handle), FM_STATUS_PRECONDITION_FAILED);
    ASSERT_EQ(fm_workbook_end_edit_batch(wb.handle), 0);
    EXPECT_EQ(NumberAt(wb.handle, 0, 1), 2.0);
    int32_t mode = -1;
    ASSERT_EQ(fm_workbook_get_calc_mode(wb.handle, &mode), 0);
    EXPECT_EQ(mode, FM_CALC_MODE_AUTO);
  }
}

TEST(EditBatch, EndWithoutBeginIsRefused) {
  WorkbookGuard wb;
  EXPECT_EQ(fm_workbook_end_edit_batch(wb.handle), FM_STATUS_PRECONDITION_FAILED);
  ASSERT_EQ(fm_workbook_begin_edit_batch(wb.handle), 0);
  ASSERT_EQ(fm_workbook_end_edit_batch(wb.handle), 0);
  EXPECT_EQ(fm_workbook_end_edit_batch(wb.handle), FM_STATUS_PRECONDITION_FAILED);
}

TEST(EditBatch, CalculationFailureAtTheEndKeepsTheWritesAndClosesTheBatch) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 0, 0, "=A1+1"), 0);
  ASSERT_EQ(fm_workbook_begin_edit_batch(wb.handle), 0);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 0, 4, 12.0), 0);
  wb.handle->workbook().inject_calc_failures_for_testing(1U);
  EXPECT_EQ(fm_workbook_end_edit_batch(wb.handle), FM_STATUS_GRAPH_SCHEDULE_FAILED);
  const std::string context = fm_get_last_error_context();
  EXPECT_NE(context.find("edit=applied"), std::string::npos) << context;
  EXPECT_EQ(NumberAt(wb.handle, 0, 4), 12.0);
  EXPECT_EQ(fm_workbook_end_edit_batch(wb.handle), FM_STATUS_PRECONDITION_FAILED);
  const std::string refusal = fm_get_last_error_context();
  EXPECT_EQ(refusal.find("edit=applied"), std::string::npos) << refusal;
}

TEST(EditBatch, NullWorkbookIsRefused) {
  EXPECT_EQ(fm_workbook_begin_edit_batch(nullptr), FM_STATUS_BINDING_NULL_POINTER);
  EXPECT_EQ(fm_workbook_end_edit_batch(nullptr), FM_STATUS_BINDING_NULL_POINTER);
}

TEST(EditBatch, DestroyDiscardsAnOpenBatch) {
  fm_workbook_t* wb = nullptr;
  ASSERT_EQ(fm_workbook_create_default(&wb), 0);
  ASSERT_EQ(fm_workbook_begin_edit_batch(wb), 0);
  ASSERT_EQ(fm_sheet_set_formula(wb, 0, 0, 0, "=1+1"), 0);
  fm_workbook_destroy(wb);
}

}  // namespace
