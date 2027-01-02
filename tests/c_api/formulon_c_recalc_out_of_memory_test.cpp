//
// An edit whose calculation the heap has no room for stays applied, and the
// status says so; a value read is refused the same way.

#include <cstdint>
#include <string>

#include "c_api/formulon_c.h"
#include "gtest/gtest.h"
#include "utils/heap_budget.h"

namespace {

class RecalcOutOfMemoryCApi : public ::testing::Test {
 protected:
  void SetUp() override { ASSERT_EQ(fm_workbook_create_default(&wb_), FM_STATUS_OK); }
  void TearDown() override {
    formulon::reset_heap_for_testing();
    fm_workbook_destroy(wb_);
  }

  double Number(std::uint32_t row, std::uint32_t col) {
    fm_value_t value{};
    EXPECT_EQ(fm_sheet_get_value(wb_, 0, row, col, &value), FM_STATUS_OK);
    return value.u.number;
  }

  fm_workbook_t* wb_ = nullptr;
};

TEST_F(RecalcOutOfMemoryCApi, AnAppliedEditKeepsItsCell) {
  ASSERT_EQ(fm_sheet_set_formula(wb_, 0, 0, 0, "=B1+1"), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_formula(wb_, 0, 0, 1, "=A1+1"), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_formula(wb_, 0, 2, 1, "=A3*2"), FM_STATUS_OK);
  ASSERT_EQ(fm_workbook_recalc(wb_), FM_STATUS_OK);

  formulon::set_heap_for_testing(0U);
  EXPECT_EQ(fm_sheet_set_number(wb_, 0, 2, 0, 21.0), FM_STATUS_OUT_OF_MEMORY);
  const std::string context = fm_get_last_error_context();
  formulon::reset_heap_for_testing();
  EXPECT_NE(context.find("part=heap"), std::string::npos) << context;
  EXPECT_NE(context.find("edit=applied"), std::string::npos) << context;
  ASSERT_EQ(fm_workbook_recalc(wb_), FM_STATUS_OK);
  EXPECT_EQ(Number(2, 0), 21.0);
  EXPECT_EQ(Number(2, 1), 42.0);
}

TEST_F(RecalcOutOfMemoryCApi, AFormulaEnteredInManualModeKeepsItsCell) {
  ASSERT_EQ(fm_workbook_set_calc_mode(wb_, FM_CALC_MODE_MANUAL), FM_STATUS_OK);
  formulon::set_heap_for_testing(0U);
  EXPECT_EQ(fm_sheet_set_formula(wb_, 0, 0, 0, "=1+2"), FM_STATUS_OUT_OF_MEMORY);
  const std::string context = fm_get_last_error_context();
  formulon::reset_heap_for_testing();
  EXPECT_NE(context.find("edit=applied"), std::string::npos) << context;
  ASSERT_EQ(fm_workbook_recalc(wb_), FM_STATUS_OK);
  EXPECT_EQ(Number(0, 0), 3.0);
}

TEST_F(RecalcOutOfMemoryCApi, AValueReadIsRefused) {
  ASSERT_EQ(fm_sheet_set_number(wb_, 0, 0, 0, 4.0), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_formula(wb_, 0, 0, 1, "=A1*2"), FM_STATUS_OK);
  formulon::set_heap_for_testing(0U);
  fm_value_t value{};
  EXPECT_EQ(fm_sheet_get_value(wb_, 0, 0, 1, &value), FM_STATUS_OUT_OF_MEMORY);
  formulon::reset_heap_for_testing();
  EXPECT_EQ(Number(0, 1), 8.0);
}

}  // namespace
