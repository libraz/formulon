#include <vector>

#include "gtest/gtest.h"
#include "passthrough_part.h"
#include "workbook.h"

namespace formulon {
namespace {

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

}  // namespace
}  // namespace formulon
