// Sheet range reads over literals, formulas, and spill phantoms.

#include <algorithm>
#include <chrono>
#include <cstddef>
#include <cstdint>
#include <string>
#include <utility>
#include <vector>

#include "cell.h"
#include "gtest/gtest.h"
#include "sheet.h"
#include "sheet_spill_table.h"
#include "utils/arena.h"
#include "value.h"

namespace formulon {
namespace {
TEST(SheetReadRange, MatchesResolveCellValueOverLiteralsAndGaps) {
  Sheet s("Sheet1");
  s.set_cell_value(1U, 1U, Value::number(1.0));
  s.set_cell_value(1U, 3U, Value::number(2.0));
  s.set_cell_value(3U, 2U, Value::text("x"));

  Arena arena;
  std::vector<Value> bulk;
  std::vector<std::size_t> formula_indices;
  s.read_range(0U, 4U, 0U, 4U, arena, bulk, formula_indices);

  ASSERT_EQ(bulk.size(), 25U);
  EXPECT_TRUE(formula_indices.empty());
  std::size_t index = 0;
  for (std::uint32_t row = 0; row <= 4U; ++row) {
    for (std::uint32_t col = 0; col <= 4U; ++col, ++index) {
      EXPECT_EQ(bulk[index], s.resolve_cell_value(row, col)) << "at (" << row << "," << col << ")";
    }
  }
}
TEST(SheetReadRange, SurfacesSpillPhantomValues) {
  Sheet s("Sheet1");
  std::vector<Value> cells = {Value::number(1.0), Value::number(2.0), Value::number(3.0)};
  ASSERT_TRUE(s.commit_spill(0U, 0U, 3U, 1U, std::move(cells)));

  Arena arena;
  std::vector<Value> bulk;
  std::vector<std::size_t> formula_indices;
  s.read_range(0U, 2U, 0U, 0U, arena, bulk, formula_indices);

  ASSERT_EQ(bulk.size(), 3U);
  EXPECT_TRUE(formula_indices.empty());
  EXPECT_EQ(bulk[0], Value::number(1.0));
  EXPECT_EQ(bulk[1], Value::number(2.0));
  EXPECT_EQ(bulk[2], Value::number(3.0));
}
// Regions that start and end on different rows, side by side and one below another, read as cell by cell.
TEST(SheetReadRange, MatchesResolveCellValueOverStaggeredSpills) {
  Sheet s("Sheet1");
  double next = 1.0;
  const auto spill = [&](std::uint32_t row, std::uint32_t col, std::uint32_t rows, std::uint32_t cols) {
    std::vector<Value> cells;
    for (std::uint32_t i = 0; i < rows * cols; ++i) {
      cells.push_back(Value::number(next++));
    }
    ASSERT_TRUE(s.commit_spill(row, col, rows, cols, std::move(cells)));
  };
  spill(0U, 4U, 5U, 2U);
  spill(1U, 0U, 1U, 3U);
  spill(2U, 0U, 2U, 2U);
  spill(3U, 2U, 3U, 2U);
  spill(6U, 0U, 1U, 7U);
  s.set_cell_value(5U, 1U, Value::number(-1.0));
  for (std::uint32_t first_row = 0; first_row < 4U; ++first_row) {
    for (std::uint32_t first_col = 0; first_col < 5U; ++first_col) {
      Arena arena;
      std::vector<Value> bulk;
      std::vector<std::size_t> formula_indices;
      s.read_range(first_row, 7U, first_col, 7U, arena, bulk, formula_indices);
      std::size_t index = 0;
      for (std::uint32_t row = first_row; row <= 7U; ++row) {
        for (std::uint32_t col = first_col; col <= 7U; ++col, ++index) {
          EXPECT_EQ(bulk[index], s.resolve_cell_value(row, col))
              << first_row << "," << first_col << ": " << row << "," << col;
        }
      }
      EXPECT_EQ(bulk.size(), index);
    }
  }
}
TEST(SheetReadRange, ReportsFormulaCoordinatesInsteadOfEvaluatingThem) {
  Sheet s("Sheet1");
  s.set_cell_value(0U, 0U, Value::number(5.0));
  s.set_cell_formula(0U, 1U, "=A1*2");

  Arena arena;
  std::vector<Value> bulk;
  std::vector<std::size_t> formula_indices;
  s.read_range(0U, 0U, 0U, 1U, arena, bulk, formula_indices);

  ASSERT_EQ(bulk.size(), 2U);
  ASSERT_EQ(formula_indices.size(), 1U);
  EXPECT_EQ(formula_indices[0], 1U);
  // The formula slot carries only its cached value; evaluation is the
  // caller's job because it re-enters the sheet.
  EXPECT_TRUE(bulk[1].is_blank());
}
TEST(SheetReadRange, AppendsToTheCallersBufferAndIndexesAbsolutely) {
  Sheet s("Sheet1");
  s.set_cell_formula(0U, 0U, "=1");

  Arena arena;
  std::vector<Value> bulk = {Value::number(99.0)};
  std::vector<std::size_t> formula_indices;
  s.read_range(0U, 0U, 0U, 0U, arena, bulk, formula_indices);

  ASSERT_EQ(bulk.size(), 2U);
  EXPECT_EQ(bulk[0], Value::number(99.0));
  ASSERT_EQ(formula_indices.size(), 1U);
  EXPECT_EQ(formula_indices[0], 1U);
}
TEST(SheetReadRange, ReversedOrOutOfRangeRectangleAppendsNothing) {
  Sheet s("Sheet1");
  s.set_cell_value(0U, 0U, Value::number(1.0));

  Arena arena;
  std::vector<Value> bulk;
  std::vector<std::size_t> formula_indices;
  s.read_range(2U, 1U, 0U, 0U, arena, bulk, formula_indices);
  s.read_range(0U, 0U, 2U, 1U, arena, bulk, formula_indices);
  s.read_range(0U, Sheet::kMaxRows, 0U, 0U, arena, bulk, formula_indices);
  s.read_range(0U, 0U, 0U, Sheet::kMaxCols, arena, bulk, formula_indices);

  EXPECT_TRUE(bulk.empty());
  EXPECT_TRUE(formula_indices.empty());
}

/// A committed region of `rows` x `cols` anchored at `(row, col)`.
SpillRegion Region(std::uint32_t row, std::uint32_t col, std::uint32_t rows, std::uint32_t cols) {
  SpillRegion region;
  region.anchor_row = row;
  region.anchor_col = col;
  region.rows = rows;
  region.cols = cols;
  region.cells.assign(static_cast<std::size_t>(rows) * cols, Value::number(1.0));
  return region;
}

TEST(SpillTableRegionsIn, VisitsEachMeetingRegionExactlyOnce) {
  SpillTable table;
  // Within one band, across a band edge, across many bands, taller than the indexed bands, and off to the side.
  const std::vector<SpillRegion> shapes = {Region(2, 0, 3, 2),     Region(60, 1, 10, 1), Region(100, 4, 400, 2),
                                           Region(10, 8, 5000, 1), Region(63, 20, 2, 3), Region(4095, 2, 2, 2)};
  for (const SpillRegion& shape : shapes) {
    ASSERT_TRUE(table.add_region(CellAddress{shape.anchor_row, shape.anchor_col}, shape));
  }
  ASSERT_EQ(table.tall_regions.size(), 1U);

  struct Query {
    std::uint64_t row_begin, row_end, col_begin, col_end;
  };
  // Band edges at 64 / 128 on both sides of the query, single rows, the whole sheet (the populated-band walk),
  // a column strip missing every region, and an empty rectangle.
  const Query queries[] = {{0, 200, 0, 30},
                           {64, 65, 0, 30},
                           {63, 64, 0, 30},
                           {60, 128, 1, 2},
                           {128, 129, 0, 30},
                           {4096, 4097, 0, 30},
                           {0, Sheet::kMaxRows, 0, Sheet::kMaxCols},
                           {0, 6000, 30, 40},
                           {500, 600, 4, 5},
                           {70, 70, 0, 30}};
  for (const Query& q : queries) {
    std::vector<std::pair<std::uint32_t, std::uint32_t>> seen;
    table.for_each_region_in(q.row_begin, q.row_end, q.col_begin, q.col_end, [&seen](const SpillRegion& region) {
      seen.emplace_back(region.anchor_row, region.anchor_col);
    });
    std::vector<std::pair<std::uint32_t, std::uint32_t>> expected;
    for (const SpillRegion& shape : shapes) {
      if (q.row_end > q.row_begin && RectIntersectsSpan(shape, q.row_begin, q.row_end, q.col_begin, q.col_end)) {
        expected.emplace_back(shape.anchor_row, shape.anchor_col);
      }
    }
    std::sort(seen.begin(), seen.end());
    std::sort(expected.begin(), expected.end());
    EXPECT_EQ(seen, expected) << "rows [" << q.row_begin << ", " << q.row_end << ") cols [" << q.col_begin << ", "
                              << q.col_end << ")";
  }
}

TEST(SheetReadRange, PhantomsOfTallAndBandSpanningRegionsReadAtBandEdges) {
  Sheet s("Sheet1");
  std::vector<Value> tall(5000U, Value::number(7.0));
  ASSERT_TRUE(s.commit_spill(10U, 0U, 5000U, 1U, std::move(tall)));
  std::vector<Value> spanning;
  for (std::uint32_t i = 0; i < 10U; ++i) {
    spanning.push_back(Value::number(i));
  }
  ASSERT_TRUE(s.commit_spill(60U, 2U, 10U, 1U, std::move(spanning)));

  Arena arena;
  std::vector<Value> out;
  std::vector<std::size_t> formula_indices;
  // Rows 63..64 straddle the first band edge; the tall region's phantoms sit in column A.
  s.read_range(63U, 64U, 0U, 2U, arena, out, formula_indices);
  ASSERT_EQ(out.size(), 6U);
  EXPECT_EQ(out[0], Value::number(7.0));
  EXPECT_EQ(out[2], Value::number(3.0));
  EXPECT_EQ(out[3], Value::number(7.0));
  EXPECT_EQ(out[5], Value::number(4.0));
  // Deep inside the tall region, far from its anchor's band.
  out.clear();
  s.read_range(4096U, 4096U, 0U, 0U, arena, out, formula_indices);
  ASSERT_EQ(out.size(), 1U);
  EXPECT_EQ(out[0], Value::number(7.0));

  const auto extent = s.populated_extent(64U, 0U, 100U, 5U);
  ASSERT_TRUE(extent.has_value());
  EXPECT_EQ(extent->first_row, 64U);
  EXPECT_EQ(extent->last_row, 100U);
  EXPECT_EQ(extent->first_col, 0U);
  EXPECT_EQ(extent->last_col, 2U);
}

}  // namespace
}  // namespace formulon
