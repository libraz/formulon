// Committed spill-anchor queries over many small regions plus one tall one.

#include <cstdint>
#include <utility>
#include <vector>

#include "cell.h"
#include "gtest/gtest.h"
#include "sheet.h"
#include "value.h"

namespace formulon {
namespace {

constexpr std::uint32_t kRegions = 300U;
constexpr std::uint32_t kRegionCol = 4U;
constexpr std::uint32_t kTallCol = 9U;
constexpr std::uint32_t kTallRows = 5000U;

void CommitRegions(Sheet& sheet) {
  for (std::uint32_t i = 0U; i < kRegions; ++i) {
    std::vector<Value> cells = {Value::number(static_cast<double>(i))};
    ASSERT_TRUE(sheet.commit_spill(i * 10U, kRegionCol, 1U, 1U, std::move(cells)));
  }
  std::vector<Value> tall(kTallRows, Value::number(1.0));
  ASSERT_TRUE(sheet.commit_spill(0U, kTallCol, kTallRows, 1U, std::move(tall)));
}

// The anchors a whole-sheet query lists, kept in its order, whose regions overlap the rectangle.
std::vector<CellAddress> Expected(const Sheet& sheet, std::uint32_t first_row, std::uint32_t first_col,
                                  std::uint32_t rows, std::uint32_t cols) {
  std::vector<CellAddress> out;
  for (const CellAddress anchor : sheet.committed_spill_anchors_intersecting(0U, 0U, kTallRows, 16U)) {
    const SpillRegion* region = sheet.spill_region_at_anchor(anchor.row, anchor.col);
    if (region != nullptr && region->anchor_row < first_row + rows && first_row < region->anchor_row + region->rows &&
        region->anchor_col < first_col + cols && first_col < region->anchor_col + region->cols) {
      out.push_back(anchor);
    }
  }
  return out;
}

TEST(SheetSpillAnchorQuery, WholeSheetQueryListsEveryRegion) {
  Sheet sheet("S");
  CommitRegions(sheet);
  EXPECT_EQ(sheet.committed_spill_anchors_intersecting(0U, 0U, kTallRows, 16U).size(), kRegions + 1U);
}

TEST(SheetSpillAnchorQuery, IntersectingQueryKeepsTheWholeSheetOrder) {
  Sheet sheet("S");
  CommitRegions(sheet);
  const std::vector<CellAddress> hits = sheet.committed_spill_anchors_intersecting(95U, 0U, 200U, 16U);
  EXPECT_EQ(hits, Expected(sheet, 95U, 0U, 200U, 16U));
  EXPECT_EQ(hits.size(), 21U);  // rows 100..290 in column E, plus the tall region
  EXPECT_EQ(sheet.committed_spill_anchors_intersecting(100U, kRegionCol, 1U, 1U),
            (std::vector<CellAddress>{CellAddress{100U, kRegionCol}}));
}

TEST(SheetSpillAnchorQuery, MissingQueryListsNothing) {
  Sheet sheet("S");
  CommitRegions(sheet);
  EXPECT_TRUE(sheet.committed_spill_anchors_intersecting(0U, 0U, kTallRows, kRegionCol).empty());
  EXPECT_TRUE(sheet.committed_spill_anchors_intersecting(101U, kRegionCol, 9U, 1U).empty());
  EXPECT_TRUE(sheet.committed_spill_anchors_intersecting(kTallRows, kTallCol, 10U, 1U).empty());
  EXPECT_TRUE(sheet.committed_spill_anchors_intersecting(0U, 0U, 0U, 16U).empty());
}

TEST(SheetSpillAnchorQuery, EmptySheetListsNothing) {
  const Sheet sheet("S");
  EXPECT_TRUE(sheet.committed_spill_anchors_intersecting(0U, 0U, 100U, 100U).empty());
}

}  // namespace
}  // namespace formulon
