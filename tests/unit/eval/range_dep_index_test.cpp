// Unit tests for the compact rectangle dependency index.

#include "eval/range_dep_index.h"

#include <algorithm>
#include <cstdint>
#include <vector>

#include "gtest/gtest.h"

namespace formulon::eval {
namespace {

CellNodeId Make(std::uint16_t sheet, std::uint32_t row, std::uint32_t col) {
  return CellNodeId{sheet, row, col};
}

std::vector<std::uint32_t> RangesAt(const RangeDepIndex& index, CellNodeId cell) {
  std::vector<std::uint32_t> ranges;
  index.for_each_range_covering(cell, [&](std::uint32_t range_id) { ranges.push_back(range_id); });
  std::sort(ranges.begin(), ranges.end());
  return ranges;
}

std::vector<CellNodeId> OwnersAt(const RangeDepIndex& index, CellNodeId cell) {
  std::vector<CellNodeId> owners;
  index.for_each_owner_covering(cell, [&](CellNodeId owner) { owners.push_back(owner); });
  std::sort(owners.begin(), owners.end(), CellNodeIdOrder{});
  return owners;
}

std::vector<CellNodeId> NewOwnersAt(RangeDepIndex& index, CellNodeId cell, std::uint64_t generation) {
  std::vector<CellNodeId> owners;
  index.for_each_new_owner_covering(cell, generation, [&](CellNodeId owner) { owners.push_back(owner); });
  return owners;
}

// Row shift on one sheet: rows at or past `index` move by `delta`; with a negative delta the rows
// `[index + delta, index)` are removed.
struct RowShift {
  std::uint32_t index;
  std::int32_t delta;
};

bool ApplyRowShift(const void* context, std::uint32_t& row, std::uint32_t& /*col*/) noexcept {
  const RowShift& shift = *static_cast<const RowShift*>(context);
  if (shift.delta < 0 && row < shift.index && row >= shift.index - static_cast<std::uint32_t>(-shift.delta)) {
    return false;
  }
  if (row >= shift.index) {
    row = static_cast<std::uint32_t>(static_cast<std::int64_t>(row) + shift.delta);
  }
  return true;
}

TEST(RangeDepIndex, ReleasingMiddleMultibandRangeKeepsMovedPositionsValid) {
  RangeDepIndex index;
  const CellNodeId owner_a = Make(0, 1, 0);
  const CellNodeId owner_b = Make(0, 2, 0);
  const CellNodeId owner_c = Make(0, 3, 0);
  const CellRangeDependency range_a{1U, 0U, 8191U, 0U, 4U};
  const CellRangeDependency range_b{1U, 4096U, 12287U, 0U, 4U};
  const CellRangeDependency range_c{1U, 0U, 16383U, 0U, 4U};

  const auto a = index.add(owner_a, range_a);
  const auto b = index.add(owner_b, range_b);
  const auto c = index.add(owner_c, range_c);
  ASSERT_TRUE(a.is_new);
  ASSERT_TRUE(b.is_new);
  ASSERT_TRUE(c.is_new);
  ASSERT_EQ(index.distinct_range_count(), 3U);

  EXPECT_EQ(index.erase_owner(owner_b), std::vector<std::uint32_t>{b.range_id});
  EXPECT_EQ(index.distinct_range_count(), 2U);
  EXPECT_EQ(RangesAt(index, Make(1, 7000, 2)), (std::vector<std::uint32_t>{a.range_id, c.range_id}));
  EXPECT_EQ(RangesAt(index, Make(1, 9000, 2)), std::vector<std::uint32_t>{c.range_id});
  EXPECT_EQ(RangesAt(index, Make(1, 15000, 2)), std::vector<std::uint32_t>{c.range_id});
  EXPECT_TRUE(RangesAt(index, Make(1, 20000, 2)).empty());
  EXPECT_EQ(OwnersAt(index, Make(1, 9000, 2)), std::vector<CellNodeId>{owner_c});

  // Releasing the range swapped into the removed middle slots exercises the
  // updated per-band positions in both shared buckets.
  EXPECT_EQ(index.erase_owner(owner_c), std::vector<std::uint32_t>{c.range_id});
  EXPECT_EQ(index.distinct_range_count(), 1U);
  EXPECT_EQ(RangesAt(index, Make(1, 7000, 2)), std::vector<std::uint32_t>{a.range_id});
  EXPECT_TRUE(RangesAt(index, Make(1, 9000, 2)).empty());
}

TEST(RangeDepIndex, ReusedRangeIdResetsCoverageAndOwnerGeneration) {
  RangeDepIndex index;
  const CellNodeId old_owner = Make(0, 10, 0);
  const CellNodeId new_owner = Make(0, 20, 0);
  const CellNodeId second_owner = Make(0, 21, 0);
  const CellNodeId third_owner = Make(0, 22, 0);
  const CellRangeDependency old_range{3U, 0U, 8191U, 1U, 1U};
  const CellRangeDependency new_range{3U, 16384U, 20479U, 1U, 1U};
  constexpr std::uint64_t kGeneration = 17U;

  const auto old = index.add(old_owner, old_range);
  ASSERT_TRUE(old.is_new);
  EXPECT_EQ(NewOwnersAt(index, Make(3, 5, 1), kGeneration), std::vector<CellNodeId>{old_owner});
  EXPECT_TRUE(NewOwnersAt(index, Make(3, 5, 1), kGeneration).empty());
  EXPECT_EQ(index.erase_owner(old_owner), std::vector<std::uint32_t>{old.range_id});
  EXPECT_TRUE(index.empty());

  const auto reused = index.add(new_owner, new_range);
  EXPECT_TRUE(reused.is_new);
  EXPECT_EQ(reused.range_id, old.range_id);
  EXPECT_TRUE(RangesAt(index, Make(3, 5, 1)).empty());
  EXPECT_EQ(RangesAt(index, Make(3, 17000, 1)), std::vector<std::uint32_t>{reused.range_id});
  EXPECT_EQ(NewOwnersAt(index, Make(3, 17000, 1), kGeneration), std::vector<CellNodeId>{new_owner});

  const auto shared = index.add(second_owner, new_range);
  EXPECT_FALSE(shared.is_new);
  EXPECT_EQ(shared.range_id, reused.range_id);
  EXPECT_EQ(NewOwnersAt(index, Make(3, 17000, 1), kGeneration), std::vector<CellNodeId>{second_owner});
  EXPECT_TRUE(NewOwnersAt(index, Make(3, 17000, 1), kGeneration).empty());

  // Swap-removing an already visited owner leaves the remaining prefix
  // visited, while an owner added afterward is still surfaced this generation.
  EXPECT_TRUE(index.erase_owner(new_owner).empty());
  EXPECT_TRUE(NewOwnersAt(index, Make(3, 17000, 1), kGeneration).empty());
  EXPECT_FALSE(index.add(third_owner, new_range).is_new);
  EXPECT_EQ(NewOwnersAt(index, Make(3, 17000, 1), kGeneration), std::vector<CellNodeId>{third_owner});
  EXPECT_EQ(OwnersAt(index, Make(3, 17000, 1)), (std::vector<CellNodeId>{second_owner, third_owner}));
}

TEST(RangeDepIndex, MoveRangesSwapsExtentsAndRebands) {
  RangeDepIndex index;
  const CellNodeId owner_a = Make(0, 0, 9);
  const CellNodeId owner_b = Make(0, 1, 9);
  const CellRangeDependency range_a{1U, 0U, 9U, 0U, 0U};
  const CellRangeDependency range_b{1U, 5000U, 9000U, 0U, 0U};
  const CellRangeDependency range_c{1U, 20000U, 20010U, 0U, 0U};
  const auto a = index.add(owner_a, range_a);
  const auto b = index.add(owner_b, range_b);

  index.move_ranges({{a.range_id, range_b}, {b.range_id, range_c}});

  EXPECT_EQ(index.range_of(a.range_id), range_b);
  EXPECT_EQ(index.range_of(b.range_id), range_c);
  EXPECT_TRUE(RangesAt(index, Make(1, 5, 0)).empty());
  EXPECT_EQ(RangesAt(index, Make(1, 8500, 0)), std::vector<std::uint32_t>{a.range_id});
  EXPECT_EQ(RangesAt(index, Make(1, 20005, 0)), std::vector<std::uint32_t>{b.range_id});
  EXPECT_EQ(index.distinct_range_count(), 2U);

  // The moved extents are interned: a new reader of range_c shares b's id, and range_a is free again.
  const auto shared = index.add(Make(0, 2, 9), range_c);
  EXPECT_FALSE(shared.is_new);
  EXPECT_EQ(shared.range_id, b.range_id);
  EXPECT_TRUE(index.add(Make(0, 3, 9), range_a).is_new);

  // Releasing after the move still patches the moved band positions.
  EXPECT_EQ(index.erase_owner(owner_a), std::vector<std::uint32_t>{a.range_id});
  EXPECT_TRUE(RangesAt(index, Make(1, 8500, 0)).empty());
}

TEST(RangeDepIndex, RekeyOwnersMovesOwnersOntoVacatedKeys) {
  RangeDepIndex index;
  const CellNodeId b2 = Make(0, 1, 1);
  const CellNodeId b3 = Make(0, 2, 1);
  const CellNodeId elsewhere = Make(2, 2, 1);
  const CellRangeDependency shared{1U, 0U, 3U, 0U, 0U};
  const CellRangeDependency own{1U, 100U, 103U, 0U, 0U};
  index.add(b2, shared);
  index.add(b3, shared);
  index.add(b3, own);
  index.add(elsewhere, own);

  const RowShift shift{1, 1};
  index.rekey_owners(CellRelocation{0, &ApplyRowShift, &shift});

  const CellNodeId b4 = Make(0, 3, 1);
  EXPECT_EQ(OwnersAt(index, Make(1, 2, 0)), (std::vector<CellNodeId>{b3, b4}));
  EXPECT_EQ(OwnersAt(index, Make(1, 101, 0)), (std::vector<CellNodeId>{b4, elsewhere}));
  EXPECT_TRUE(index.erase_owner(b4).empty());
  EXPECT_EQ(OwnersAt(index, Make(1, 2, 0)), std::vector<CellNodeId>{b3});
  EXPECT_EQ(OwnersAt(index, Make(1, 101, 0)), std::vector<CellNodeId>{elsewhere});
  EXPECT_EQ(index.erase_owner(b3).size(), 1U);
  EXPECT_TRUE(index.erase_owner(b2).empty());
  EXPECT_EQ(index.distinct_range_count(), 1U);
}

TEST(RangeDepIndex, EraseRangeFreesItsKeyBeforeAMoveLandsThere) {
  RangeDepIndex index;
  const CellNodeId reader_p = Make(0, 0, 5);
  const CellNodeId reader_q = Make(0, 1, 5);
  // A delete of rows 9..11 clamps P to 10..29999 while Q translates onto the same extent.
  const CellRangeDependency p_old{1U, 10U, 29999U, 0U, 0U};
  const CellRangeDependency q_old{1U, 13U, 30002U, 0U, 0U};
  const CellRangeDependency other{1U, 40000U, 40001U, 0U, 0U};
  const auto p = index.add(reader_p, p_old);
  const auto q = index.add(reader_q, q_old);
  index.add(reader_p, other);

  index.erase_range(p.range_id);
  index.move_ranges({{q.range_id, p_old}});

  EXPECT_EQ(index.distinct_range_count(), 2U);
  EXPECT_EQ(RangesAt(index, Make(1, 20000, 0)), std::vector<std::uint32_t>{q.range_id});
  EXPECT_EQ(OwnersAt(index, Make(1, 20000, 0)), std::vector<CellNodeId>{reader_q});
  EXPECT_EQ(OwnersAt(index, Make(1, 40000, 0)), std::vector<CellNodeId>{reader_p});
  EXPECT_EQ(index.erase_owner(reader_p).size(), 1U);
  EXPECT_EQ(index.erase_owner(reader_q).size(), 1U);
  EXPECT_TRUE(index.empty());
}

}  // namespace
}  // namespace formulon::eval
