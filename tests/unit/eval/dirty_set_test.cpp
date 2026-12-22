//
// Unit tests for the recalc-pass-scoped dirty-cell set.

#include "eval/dirty_set.h"

#include <cstdint>
#include <unordered_set>
#include <vector>

#include "eval/dep_graph.h"
#include "gtest/gtest.h"

namespace formulon::eval {
namespace {

CellNodeId Make(std::uint16_t sheet, std::uint32_t row, std::uint32_t col) {
  return CellNodeId{sheet, row, col};
}

TEST(DirtySet, EmptyByDefault) {
  DirtySet d;
  EXPECT_TRUE(d.empty());
  EXPECT_EQ(d.size(), 0u);
  EXPECT_FALSE(d.contains(Make(0, 0, 0)));
}

TEST(DirtySet, MarkAndContains) {
  DirtySet d;
  CellNodeId a = Make(0, 0, 0);
  CellNodeId b = Make(0, 0, 1);
  d.mark(a);
  EXPECT_TRUE(d.contains(a));
  EXPECT_FALSE(d.contains(b));
  EXPECT_EQ(d.size(), 1u);
  EXPECT_FALSE(d.empty());
}

TEST(DirtySet, MarkIsIdempotent) {
  DirtySet d;
  CellNodeId a = Make(2, 3, 4);
  d.mark(a);
  d.mark(a);
  d.mark(a);
  EXPECT_EQ(d.size(), 1u);
  EXPECT_TRUE(d.contains(a));
}

TEST(DirtySet, MultipleMarksThenClear) {
  DirtySet d;
  d.mark(Make(0, 0, 0));
  d.mark(Make(0, 0, 1));
  d.mark(Make(1, 5, 5));
  EXPECT_EQ(d.size(), 3u);

  d.clear();
  EXPECT_TRUE(d.empty());
  EXPECT_EQ(d.size(), 0u);
  EXPECT_FALSE(d.contains(Make(0, 0, 0)));
}

TEST(DirtySet, Unmark) {
  DirtySet d;
  CellNodeId a = Make(0, 0, 0);
  CellNodeId b = Make(0, 0, 1);
  d.mark(a);
  d.mark(b);
  d.unmark(a);
  EXPECT_FALSE(d.contains(a));
  EXPECT_TRUE(d.contains(b));
  EXPECT_EQ(d.size(), 1u);
  // Unmarking an absent id is a no-op.
  d.unmark(Make(7, 7, 7));
  EXPECT_EQ(d.size(), 1u);
}

TEST(DirtySet, ForEachVisitsEveryMarkedCellExactlyOnce) {
  DirtySet d;
  std::vector<CellNodeId> ids = {
      Make(0, 0, 0),
      Make(0, 1, 2),
      Make(1, 5, 5),
      Make(2, 9, 0),
  };
  for (CellNodeId id : ids) {
    d.mark(id);
  }

  std::unordered_set<CellNodeId, CellNodeIdHash> visited;
  d.for_each([&](CellNodeId id) { visited.insert(id); });

  EXPECT_EQ(visited.size(), ids.size());
  for (CellNodeId id : ids) {
    EXPECT_TRUE(visited.find(id) != visited.end());
  }
}

TEST(DirtySet, CrossSheetCellsAreDistinct) {
  DirtySet d;
  CellNodeId a = Make(0, 1, 1);
  CellNodeId b = Make(1, 1, 1);  // same row/col, different sheet
  d.mark(a);
  EXPECT_TRUE(d.contains(a));
  EXPECT_FALSE(d.contains(b));
  d.mark(b);
  EXPECT_EQ(d.size(), 2u);
}

// Moves rows at or below `from` down by one and removes row `removed`.
struct RowEdit {
  std::uint32_t removed;
  std::uint32_t from;
};

bool ApplyRowEdit(const void* context, std::uint32_t& row, std::uint32_t& /*col*/) noexcept {
  const RowEdit& edit = *static_cast<const RowEdit*>(context);
  if (row == edit.removed) {
    return false;
  }
  if (row >= edit.from) {
    ++row;
  }
  return true;
}

std::vector<CellNodeId> Visited(const DirtySet& d) {
  std::vector<CellNodeId> cells;
  d.for_each([&](CellNodeId c) { cells.push_back(c); });
  return cells;
}

TEST(DirtySet, SeedMarkBecomesAChangeOnlyOnce) {
  DirtySet d;
  const CellNodeId a = Make(0, 4, 2);
  d.mark_seed(a);
  EXPECT_TRUE(d.seed_only(a));
  EXPECT_EQ(d.size(), 1u);
  EXPECT_TRUE(d.mark(a));
  EXPECT_FALSE(d.seed_only(a));
  EXPECT_FALSE(d.mark(a));
  d.mark_seed(a);
  EXPECT_FALSE(d.seed_only(a));
  EXPECT_EQ(d.size(), 1u);
}

TEST(DirtySet, LeavingAdvancesTheGenerationAndRemarkingCountsAgain) {
  DirtySet d;
  const CellNodeId a = Make(0, 1, 1);
  const std::uint64_t start = d.generation();
  d.mark(a);
  EXPECT_EQ(d.generation(), start);
  d.unmark(Make(0, 9, 9));
  EXPECT_EQ(d.generation(), start);
  d.unmark(a);
  EXPECT_GT(d.generation(), start);
  EXPECT_FALSE(d.contains(a));
  EXPECT_TRUE(d.empty());
  EXPECT_TRUE(d.mark(a));
  EXPECT_EQ(d.size(), 1u);
  EXPECT_EQ(Visited(d), (std::vector<CellNodeId>{a}));
}

TEST(DirtySet, ForEachFollowsFirstMarkOrder) {
  DirtySet d;
  const std::vector<CellNodeId> cells{Make(1, 7, 0), Make(0, 0, 3), Make(0, 9, 1), Make(2, 0, 0)};
  for (const CellNodeId c : cells) {
    d.mark(c);
  }
  d.mark(cells[1]);
  EXPECT_EQ(Visited(d), cells);
}

TEST(DirtySet, RekeyMovesAndDropsMarks) {
  DirtySet d;
  const CellNodeId kept = Make(0, 2, 0);
  const CellNodeId moved = Make(0, 8, 1);
  const CellNodeId removed = Make(0, 5, 0);
  const CellNodeId other_sheet = Make(1, 8, 1);
  d.mark(kept);
  d.mark_seed(moved);
  d.mark(removed);
  d.mark(other_sheet);
  const std::uint64_t before = d.generation();
  const RowEdit edit{5U, 6U};
  d.rekey(CellRelocation{0, &ApplyRowEdit, &edit});
  EXPECT_GT(d.generation(), before);
  EXPECT_EQ(d.size(), 3u);
  EXPECT_TRUE(d.contains(kept));
  EXPECT_FALSE(d.contains(removed));
  EXPECT_FALSE(d.contains(moved));
  EXPECT_TRUE(d.seed_only(Make(0, 9, 1)));
  EXPECT_TRUE(d.contains(other_sheet));
}

TEST(DirtySet, RekeyThatMovesNothingKeepsTheGeneration) {
  DirtySet d;
  d.mark(Make(0, 1, 0));
  const std::uint64_t before = d.generation();
  const RowEdit edit{100U, 200U};
  d.rekey(CellRelocation{0, &ApplyRowEdit, &edit});
  EXPECT_EQ(d.generation(), before);
  EXPECT_TRUE(d.contains(Make(0, 1, 0)));
}

TEST(DirtySet, ClearAfterALargePassLeavesNoMarkBehind) {
  DirtySet d;
  for (std::uint32_t row = 0; row < 5000U; ++row) {
    d.mark(Make(0, row, row % 7U));
  }
  d.clear();
  d.mark(Make(0, 1, 1));
  d.clear();
  for (std::uint32_t row = 0; row < 5000U; ++row) {
    ASSERT_FALSE(d.contains(Make(0, row, row % 7U))) << row;
  }
  EXPECT_TRUE(d.empty());
  EXPECT_TRUE(d.mark(Make(0, 3, 3)));
  EXPECT_EQ(Visited(d), (std::vector<CellNodeId>{Make(0, 3, 3)}));
}

}  // namespace
}  // namespace formulon::eval
