//
// An entry that hands over a buffer reports a full heap, leaves both out
// parameters zero, and succeeds once there is room.

#include <cstddef>
#include <cstdint>

#include "c_api/formulon_c.h"
#include "gtest/gtest.h"
#include "utils/heap_budget.h"

namespace {

class SaveOutOfMemoryCApi : public ::testing::Test {
 protected:
  void SetUp() override {
    ASSERT_EQ(fm_workbook_create_default(&wb_), FM_STATUS_OK);
    ASSERT_EQ(fm_sheet_set_number(wb_, 0, 0, 0, 4.0), FM_STATUS_OK);
  }
  void TearDown() override {
    formulon::reset_heap_for_testing();
    fm_workbook_destroy(wb_);
  }

  // Refuses each question of `call` in turn, then lets it through.
  template <typename Call>
  void ExpectEveryRefusalReported(const Call& call) {
    std::uint8_t* bytes = nullptr;
    std::size_t len = 0;
    // The first call settles the pending calculation, which asks as well.
    ASSERT_EQ(call(&bytes, &len), FM_STATUS_OK);
    fm_buffer_destroy(bytes);
    formulon::set_heap_for_testing(UINT64_MAX);
    ASSERT_EQ(call(&bytes, &len), FM_STATUS_OK);
    const std::int64_t questions = formulon::reset_heap_for_testing();
    fm_buffer_destroy(bytes);
    ASSERT_GT(questions, 0);
    for (std::int64_t at = 0; at < questions; ++at) {
      formulon::set_heap_for_testing(0U, at);
      EXPECT_EQ(call(&bytes, &len), FM_STATUS_OUT_OF_MEMORY) << "question " << at;
      EXPECT_EQ(bytes, nullptr) << "question " << at;
      EXPECT_EQ(len, 0U) << "question " << at;
    }
    formulon::reset_heap_for_testing();
    ASSERT_EQ(call(&bytes, &len), FM_STATUS_OK);
    EXPECT_GT(len, 0U);
    fm_buffer_destroy(bytes);
  }

  fm_workbook_t* wb_ = nullptr;
};

TEST_F(SaveOutOfMemoryCApi, ASaveIsRefusedInBothFormats) {
  for (const std::int32_t format : {FM_WORKBOOK_FORMAT_XLSX, FM_WORKBOOK_FORMAT_XLSB}) {
    SCOPED_TRACE(format);
    ExpectEveryRefusalReported(
        [this, format](std::uint8_t** bytes, std::size_t* len) { return fm_workbook_save(wb_, format, bytes, len); });
  }
}

TEST_F(SaveOutOfMemoryCApi, ARangeSnapshotIsRefused) {
  const fm_cell_rect_t range = {0, 0, 1, 1};
  ExpectEveryRefusalReported([this, &range](std::uint8_t** bytes, std::size_t* len) {
    return fm_sheet_snapshot_range_xfs(wb_, 0, &range, bytes, len);
  });
}

}  // namespace
