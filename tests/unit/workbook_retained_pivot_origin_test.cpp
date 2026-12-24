#include <cstdint>
#include <memory>
#include <string>
#include <vector>

#include "gtest/gtest.h"
#include "passthrough_part.h"
#include "pivot/pivot_table.h"
#include "workbook.h"

namespace formulon {
namespace {

// A cacheless PivotTable at row `row`, column A: enough for removal and the part bookkeeping.
void AddBarePivot(Workbook& wb, std::uint32_t row) {
  auto table = std::make_unique<pivot::PivotTable>();
  table->set_name("PivotTable" + std::to_string(row));
  table->set_anchor(row, 0U, 2U, 2U);
  wb.sheet(0U).add_pivot_table(std::move(table));
}

PassthroughPart TablePart(std::size_t pivot) {
  PassthroughPart part{
      "xl/pivotTables/pivotTable" + std::to_string(pivot + 1U) + ".bin", "application/octet-stream", {}};
  part.retained_origin = PassthroughPart::RetainedOrigin::kPivotTable;
  part.origin_sheet_index = 0U;
  part.origin_pivot_index = pivot;
  return part;
}

TEST(WorkbookRetainedPivotOrigin, ARemovedSheetsTablePartIsNotTakenOverByASheetAddedLater) {
  Workbook wb = Workbook::create();
  wb.add_sheet("B");
  wb.add_sheet("C");
  std::vector<PassthroughPart> parts;
  parts.push_back(PassthroughPart{"xl/pivotTables/pivotTable1.bin", "application/octet-stream", {}});
  parts.back().retained_origin = PassthroughPart::RetainedOrigin::kPivotTable;
  parts.back().origin_sheet_index = 0U;
  wb.set_passthrough_parts(std::move(parts));
  ASSERT_TRUE(wb.remove_sheet(0U).has_value());
  wb.add_sheet("D");
  wb.add_sheet("E");
  ASSERT_EQ(wb.passthrough_parts().size(), 1U);
  EXPECT_GE(wb.passthrough_parts()[0].origin_sheet_index, wb.sheet_count());
}

TEST(WorkbookRetainedPivotOrigin, ARemovedSheetsTablePartStaysUnownedAcrossLaterRemovalsAndMoves) {
  Workbook wb = Workbook::create();
  wb.add_sheet("B");
  wb.add_sheet("C");
  std::vector<PassthroughPart> parts;
  parts.push_back(PassthroughPart{"xl/pivotTables/pivotTable1.bin", "application/octet-stream", {}});
  parts.back().retained_origin = PassthroughPart::RetainedOrigin::kPivotTable;
  parts.back().origin_sheet_index = 2U;
  wb.set_passthrough_parts(std::move(parts));
  ASSERT_TRUE(wb.remove_sheet(2U).has_value());
  ASSERT_TRUE(wb.remove_sheet(0U).has_value());
  wb.add_sheet("D");
  wb.add_sheet("E");
  ASSERT_TRUE(wb.move_sheet(2U, 0U).has_value());
  ASSERT_EQ(wb.passthrough_parts().size(), 1U);
  EXPECT_GE(wb.passthrough_parts()[0].origin_sheet_index, wb.sheet_count());
}

TEST(WorkbookRetainedPivotOrigin, ARemovedPivotsTablePartIsNotTakenOverByAPivotAddedLater) {
  Workbook wb = Workbook::create();
  AddBarePivot(wb, 0U);
  wb.set_passthrough_parts({TablePart(0U)});
  ASSERT_TRUE(wb.remove_pivot(0U, 0U).has_value());
  AddBarePivot(wb, 10U);
  AddBarePivot(wb, 20U);
  ASSERT_EQ(wb.passthrough_parts().size(), 1U);
  EXPECT_GE(wb.passthrough_parts()[0].origin_pivot_index, wb.sheet(0U).pivot_tables().size());
}

TEST(WorkbookRetainedPivotOrigin, ARemovedPivotsTablePartStaysUnownedAcrossLaterRemovals) {
  Workbook wb = Workbook::create();
  AddBarePivot(wb, 0U);
  AddBarePivot(wb, 10U);
  wb.set_passthrough_parts({TablePart(0U), TablePart(1U)});
  ASSERT_TRUE(wb.remove_pivot(0U, 0U).has_value());
  EXPECT_EQ(wb.passthrough_parts()[1].origin_pivot_index, 0U);
  AddBarePivot(wb, 20U);
  AddBarePivot(wb, 30U);
  ASSERT_TRUE(wb.remove_pivot(0U, 0U).has_value());
  ASSERT_EQ(wb.passthrough_parts().size(), 2U);
  EXPECT_GE(wb.passthrough_parts()[0].origin_pivot_index, wb.sheet(0U).pivot_tables().size());
  EXPECT_GE(wb.passthrough_parts()[1].origin_pivot_index, wb.sheet(0U).pivot_tables().size());
}

}  // namespace
}  // namespace formulon
