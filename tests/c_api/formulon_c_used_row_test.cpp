// The last used row of an open sheet, seen as the length of a whole-column database: Excel keeps a row used once it
// was, whatever takes the content, format or note away again.

#include <cstddef>
#include <cstdint>

#include "c_api/formulon_c.h"
#include "c_api/parts/common.h"
#include "formulon_c_setters.h"
#include "formulon_c_test_helpers.h"
#include "gtest/gtest.h"
#include "merge_range.h"
#include "sheet.h"
#include "threaded_comment.h"
#include "value.h"
#include "workbook.h"

namespace {

constexpr std::uint32_t kRow40 = 39U;
constexpr std::uint32_t kLastRow = formulon::Sheet::kMaxRows - 1U;

/// A1:B3 with a header row and two records, and a criterion header in D1.
class FormulonCApiUsedRow : public ::testing::Test {
 protected:
  void SetUp() override {
    ASSERT_EQ(fm_workbook_create_default(&wb_.handle), 0);
    wb_.handle->workbook().mutable_styles().cell_xfs.resize(2U);
    wb_.handle->workbook().mutable_styles().cell_xfs[1].num_fmt_id = 2U;
    ASSERT_EQ(fm_sheet_set_text(wb(), 0, 0, 0, "n"), 0);
    ASSERT_EQ(fm_sheet_set_text(wb(), 0, 0, 1, "v"), 0);
    ASSERT_EQ(fm_sheet_set_text(wb(), 0, 0, 3, "n"), 0);
    for (std::uint32_t row = 1; row <= 2U; ++row) {
      ASSERT_EQ(fm_sheet_set_number(wb(), 0, row, 0, row), 0);
      ASSERT_EQ(fm_sheet_set_number(wb(), 0, row, 1, row * 10.0), 0);
    }
    ASSERT_EQ(Count(), 2.0);
  }

  fm_workbook_t* wb() { return wb_.handle; }
  formulon::Sheet& sheet() { return wb_.handle->workbook().sheet(0); }

  /// The records DCOUNT finds in A:B, one fewer than the last used row.
  double Count(std::size_t index = 0U) { return CountIn(wb(), index); }

  static double CountIn(const fm_workbook_t* wb, std::size_t index = 0U) {
    fm_value_array_t* array = nullptr;
    EXPECT_EQ(fm_sheet_evaluate_formula_array(wb, index, 0U, 8U, "=DCOUNT(A:B,,D1:D2)", &array), 0)
        << fm_get_last_error_message();
    fm_value_t v{};
    EXPECT_EQ(fm_value_array_get_value_at(array, 0, &v), 0);
    const double count = v.kind == FM_VALUE_KIND_NUMBER ? v.u.number : -1.0;
    fm_value_array_destroy(array);
    return count;
  }

  /// The count after a save in `format` and a load.
  double Reopened(fm_workbook_format_t format) {
    BufferGuard saved;
    EXPECT_EQ(fm_workbook_save(wb(), format, &saved.data, &saved.len), 0) << fm_get_last_error_message();
    WorkbookGuard loaded;
    EXPECT_EQ(fm_workbook_load(saved.data, saved.len, nullptr, &loaded.handle), 0) << fm_get_last_error_message();
    return loaded.handle != nullptr ? CountIn(loaded.handle) : -1.0;
  }

  /// Row 40 was used and holds nothing now: it counts here and is not saved.
  void ExpectRow40StaysUsed() {
    EXPECT_EQ(Count(), 39.0);
    EXPECT_EQ(Reopened(FM_WORKBOOK_FORMAT_XLSX), 2.0);
    EXPECT_EQ(Reopened(FM_WORKBOOK_FORMAT_XLSB), 2.0);
  }

  WorkbookGuard wb_;
};

TEST_F(FormulonCApiUsedRow, AClearedCellStaysUsed) {
  ASSERT_EQ(fm_sheet_set_number(wb(), 0, kRow40, 0, 5.0), 0);
  ASSERT_EQ(fm_sheet_set_blank(wb(), 0, kRow40, 0), 0);
  ExpectRow40StaysUsed();
}

TEST_F(FormulonCApiUsedRow, AClearedTextOrFormulaOutsideTheDatabaseStaysUsed) {
  ASSERT_EQ(fm_sheet_set_text(wb(), 0, 29, 9, "x"), 0);
  ASSERT_EQ(fm_sheet_set_blank(wb(), 0, 29, 9), 0);
  EXPECT_EQ(Count(), 29.0);
  ASSERT_EQ(fm_sheet_set_formula(wb(), 0, kRow40, 9, "=1+1"), 0);
  ASSERT_EQ(fm_sheet_set_blank(wb(), 0, kRow40, 9), 0);
  ExpectRow40StaysUsed();
}

TEST_F(FormulonCApiUsedRow, AClearOfAnEmptyCellUsesNoRow) {
  ASSERT_EQ(fm_sheet_set_blank(wb(), 0, kRow40, 0), 0);
  ASSERT_EQ(fm_sheet_reset_cell_xf_index(wb(), 0, kRow40, 0), 0);
  ASSERT_EQ(fm_sheet_set_comment(wb(), 0, kRow40, 0, nullptr), 0);
  ASSERT_EQ(fm_sheet_reset_row_height(wb(), 0, kRow40, kRow40), 0);
  ASSERT_EQ(fm_sheet_reset_row_xf_index(wb(), 0, kRow40, kRow40), 0);
  EXPECT_EQ(Count(), 2.0);
}

TEST_F(FormulonCApiUsedRow, ALoadedRowHoldingOnlyACellFormatIsUsed) {
  ASSERT_EQ(fm_sheet_set_cell_xf_index(wb(), 0, kRow40, 25, 1U), 0);
  EXPECT_EQ(Count(), 39.0);
  EXPECT_EQ(Reopened(FM_WORKBOOK_FORMAT_XLSX), 39.0);
  EXPECT_EQ(Reopened(FM_WORKBOOK_FORMAT_XLSB), 39.0);
}

TEST_F(FormulonCApiUsedRow, ACellFormatTakenAwayStaysUsed) {
  ASSERT_EQ(fm_sheet_set_cell_xf_index(wb(), 0, kRow40, 0, 1U), 0);
  ASSERT_EQ(fm_sheet_reset_cell_xf_index(wb(), 0, kRow40, 0), 0);
  ExpectRow40StaysUsed();
}

TEST_F(FormulonCApiUsedRow, ARowFormatTakenAwayStaysUsed) {
  ASSERT_EQ(fm_sheet_set_row_xf_index(wb(), 0, kRow40, kRow40, 1U), 0);
  ASSERT_EQ(fm_sheet_reset_row_xf_index(wb(), 0, kRow40, kRow40), 0);
  ExpectRow40StaysUsed();
}

TEST_F(FormulonCApiUsedRow, ARowHeightTakenAwayStaysUsed) {
  ASSERT_EQ(fm_sheet_set_row_height(wb(), 0, kRow40, kRow40, 30.0), 0);
  ASSERT_EQ(fm_sheet_reset_row_height(wb(), 0, kRow40, kRow40), 0);
  ExpectRow40StaysUsed();
}

TEST_F(FormulonCApiUsedRow, ARowMadeAutomaticAgainStaysUsed) {
  ASSERT_EQ(fm_sheet_set_row_height(wb(), 0, kRow40, kRow40, 30.0), 0);
  ASSERT_EQ(fm_sheet_set_row_auto_height(wb(), 0, kRow40, kRow40, 15.0), 0);
  EXPECT_EQ(Count(), 39.0);
}

TEST_F(FormulonCApiUsedRow, ARowShownAgainStaysUsed) {
  ASSERT_EQ(fm_sheet_set_row_hidden(wb(), 0, kRow40, kRow40, 1), 0);
  ASSERT_EQ(fm_sheet_set_row_hidden(wb(), 0, kRow40, kRow40, 0), 0);
  ExpectRow40StaysUsed();
}

TEST_F(FormulonCApiUsedRow, AnUngroupedRowKeepsTheRowAfterItUsed) {
  ASSERT_EQ(fm_sheet_set_row_outline(wb(), 0, kRow40, kRow40, 1), 0);
  ASSERT_EQ(fm_sheet_set_row_outline(wb(), 0, kRow40, kRow40, 0), 0);
  EXPECT_EQ(Count(), 40.0);
  EXPECT_EQ(Reopened(FM_WORKBOOK_FORMAT_XLSX), 2.0);
}

TEST_F(FormulonCApiUsedRow, ARestoredRangeFormatStaysUsed) {
  const fm_cell_rect_t rows{kRow40, 0U, kRow40, formulon::Sheet::kMaxCols - 1U};
  BufferGuard capture;
  ASSERT_EQ(fm_sheet_snapshot_range_xfs(wb(), 0, &rows, &capture.data, &capture.len), 0);
  ASSERT_EQ(fm_sheet_set_range_xf_index(wb(), 0, &rows, 1U), 0);
  ASSERT_EQ(fm_sheet_restore_range_xfs(wb(), 0, capture.data, capture.len), 0);
  ExpectRow40StaysUsed();
}

TEST_F(FormulonCApiUsedRow, ARowAFilterShowsAgainStaysUsed) {
  ASSERT_EQ(fm_sheet_set_auto_filter_xml(wb(), 0,
                                         "<autoFilter ref=\"G1:G40\"><filterColumn colId=\"0\"><filters blank=\"1\"/>"
                                         "</filterColumn></autoFilter>"),
            0)
      << fm_get_last_error_message();
  ASSERT_EQ(fm_sheet_set_row_hidden(wb(), 0, kRow40, kRow40, 1), 0);
  ASSERT_EQ(fm_sheet_apply_auto_filter(wb(), 0), 0) << fm_get_last_error_message();
  EXPECT_EQ(Count(), 39.0);
}

TEST_F(FormulonCApiUsedRow, ARemovedMergeStaysUsed) {
  const fm_cell_rect_t merge{38U, 5U, kRow40, 6U};
  for (int way = 0; way < 3; ++way) {
    SCOPED_TRACE(way);
    WorkbookGuard fresh;
    ASSERT_EQ(fm_workbook_create_default(&fresh.handle), 0);
    ASSERT_EQ(fm_sheet_set_text(fresh.handle, 0, 0, 0, "n"), 0);
    ASSERT_EQ(fm_sheet_set_text(fresh.handle, 0, 0, 1, "v"), 0);
    ASSERT_EQ(fm_sheet_set_text(fresh.handle, 0, 0, 3, "n"), 0);
    ASSERT_EQ(fm_sheet_add_merge(fresh.handle, 0, &merge, nullptr), 0) << fm_get_last_error_message();
    ASSERT_EQ(way == 0   ? fm_sheet_remove_merge(fresh.handle, 0, &merge)
              : way == 1 ? fm_sheet_remove_merge_at(fresh.handle, 0, 0)
                         : fm_sheet_clear_merges(fresh.handle, 0),
              0);
    ASSERT_TRUE(fresh.handle->workbook().sheet(0).merges().empty());
    EXPECT_EQ(CountIn(fresh.handle), 39.0);
  }
}

TEST_F(FormulonCApiUsedRow, ARemovedNoteStaysUsed) {
  ASSERT_EQ(SetComment(wb(), 0, kRow40, 9, "a", "t"), 0);
  ASSERT_EQ(fm_sheet_set_comment(wb(), 0, kRow40, 9, nullptr), 0);
  ExpectRow40StaysUsed();
}

TEST_F(FormulonCApiUsedRow, ARemovedThreadStaysUsed) {
  formulon::ThreadedComment thread;
  thread.id = "{6F1E0D2C-1111-4111-8111-000000000001}";
  thread.row = kRow40;
  thread.col = 9U;
  sheet().mutable_threaded_comments().push_back(thread);
  ASSERT_EQ(fm_sheet_remove_threaded_comment(wb(), 0, thread.id.c_str()), 0) << fm_get_last_error_message();
  ASSERT_TRUE(sheet().threaded_comments().empty());
  EXPECT_EQ(Count(), 39.0);
}

TEST_F(FormulonCApiUsedRow, ADeleteLeavesTheLastUsedRowWhereItWas) {
  ASSERT_EQ(fm_sheet_set_number(wb(), 0, kRow40, 0, 5.0), 0);
  ASSERT_EQ(fm_sheet_delete_rows(wb(), 0, 4, 8), 0);
  EXPECT_EQ(Count(), 39.0);
  // The value itself moved up to row 35, where the file ends.
  EXPECT_EQ(Reopened(FM_WORKBOOK_FORMAT_XLSX), 34.0);
  EXPECT_EQ(Reopened(FM_WORKBOOK_FORMAT_XLSB), 34.0);
}

TEST_F(FormulonCApiUsedRow, ADeleteOfARowUsedWithoutContentLeavesIt) {
  ASSERT_EQ(fm_sheet_set_row_height(wb(), 0, kRow40, kRow40, 30.0), 0);
  ASSERT_EQ(fm_sheet_delete_rows(wb(), 0, kRow40, kRow40), 0);
  ExpectRow40StaysUsed();
}

TEST_F(FormulonCApiUsedRow, AColumnOrCellDeleteLeavesIt) {
  ASSERT_EQ(fm_sheet_set_number(wb(), 0, 29, 9, 5.0), 0);
  ASSERT_EQ(fm_sheet_delete_columns(wb(), 0, 9, 9), 0);
  EXPECT_EQ(Count(), 29.0);
  ASSERT_EQ(SetComment(wb(), 0, kRow40, 9, "a", "t"), 0);
  const fm_cell_rect_t cell{kRow40, 9U, kRow40, 9U};
  ASSERT_EQ(fm_sheet_delete_cells(wb(), 0, &cell, FM_CELL_SHIFT_UP), 0) << fm_get_last_error_message();
  ExpectRow40StaysUsed();
}

TEST_F(FormulonCApiUsedRow, ACellMovedDownByAnInsertUsesItsNewRow) {
  ASSERT_EQ(fm_sheet_set_number(wb(), 0, 38, 9, 5.0), 0);
  const fm_cell_rect_t cell{20U, 9U, 20U, 9U};
  ASSERT_EQ(fm_sheet_insert_cells(wb(), 0, &cell, FM_CELL_SHIFT_DOWN), 0) << fm_get_last_error_message();
  ASSERT_EQ(fm_sheet_set_blank(wb(), 0, kRow40, 9), 0);
  ExpectRow40StaysUsed();
}

TEST_F(FormulonCApiUsedRow, AnInsertMovesTheLastUsedRowDown) {
  // Rows 1 to 3 are used: an insert at row 2, 3 or 4 moves the end down by its count, one at row 5 does not.
  ASSERT_EQ(fm_sheet_insert_rows(wb(), 0, 4, 4), 0);
  EXPECT_EQ(Count(), 2.0);
  ASSERT_EQ(fm_sheet_insert_rows(wb(), 0, 3, 3), 0);
  EXPECT_EQ(Count(), 3.0);
  ASSERT_EQ(fm_sheet_insert_rows(wb(), 0, 2, 3), 0);
  EXPECT_EQ(Count(), 5.0);
  // The two blank rows amid the records are not saved, the last record is at row 5.
  EXPECT_EQ(Reopened(FM_WORKBOOK_FORMAT_XLSX), 4.0);
}

TEST_F(FormulonCApiUsedRow, AnInsertAfterARowUsedWithoutContentMovesIt) {
  ASSERT_EQ(fm_sheet_set_row_hidden(wb(), 0, kRow40, kRow40, 1), 0);
  ASSERT_EQ(fm_sheet_insert_rows(wb(), 0, kRow40 + 1U, kRow40 + 2U), 0);
  EXPECT_EQ(Count(), 41.0);
}

TEST_F(FormulonCApiUsedRow, AnInsertStopsAtTheLastRowOfTheSheet) {
  ASSERT_EQ(fm_sheet_set_number(wb(), 0, kLastRow, 0, 5.0), 0);
  ASSERT_EQ(fm_sheet_set_blank(wb(), 0, kLastRow, 0), 0);
  ASSERT_EQ(fm_sheet_insert_rows(wb(), 0, 3, 10), 0) << fm_get_last_error_message();
  EXPECT_EQ(Count(), static_cast<double>(kLastRow));
}

TEST_F(FormulonCApiUsedRow, ASheetCopyTakesItAlong) {
  ASSERT_EQ(fm_sheet_set_number(wb(), 0, kRow40, 0, 5.0), 0);
  ASSERT_EQ(fm_sheet_set_blank(wb(), 0, kRow40, 0), 0);
  std::size_t copy = 0;
  ASSERT_EQ(fm_workbook_copy_sheet(wb(), 0, 1, nullptr, &copy), 0) << fm_get_last_error_message();
  EXPECT_EQ(Count(copy), 39.0);
}

// A table resize moves the totals row and the notes beside it.
TEST_F(FormulonCApiUsedRow, ARowRotationLeavesIt) {
  ASSERT_EQ(SetComment(wb(), 0, kRow40, 9, "a", "t"), 0);
  sheet().rotate_rows_in_band(20U, kRow40, formulon::Band{9U, 9U}, formulon::RowRotation::kLastToFirst);
  ASSERT_EQ(sheet().comments()[0].row, 20U);
  EXPECT_EQ(Count(), 39.0);
}

TEST_F(FormulonCApiUsedRow, ManyWritesAndClearsKeepTheLastRow) {
  constexpr std::uint32_t kRows = 100000U;
  for (std::uint32_t row = 3; row < kRows; ++row) {
    sheet().set_cell_value(row, 0, formulon::Value::number(1.0));
  }
  for (std::uint32_t row = 3; row < kRows; ++row) {
    sheet().set_cell_value(row, 0, formulon::Value::blank());
  }
  EXPECT_EQ(Count(), static_cast<double>(kRows - 1U));
}

}  // namespace
