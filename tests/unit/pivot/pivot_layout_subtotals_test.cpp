// Row/column subtotal projection and subtotal metadata validation.

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <string>
#include <utility>
#include <vector>

#include "excel_profile.h"
#include "gtest/gtest.h"
#include "pivot/pivot_cache.h"
#include "pivot/pivot_evaluator.h"
#include "pivot/pivot_layout.h"
#include "pivot/pivot_locale.h"
#include "pivot/pivot_result.h"
#include "pivot/pivot_table.h"
#include "pivot/pivot_types.h"
#include "pivot_layout_test_helpers.h"
#include "utils/error.h"
#include "utils/text_ops.h"
#include "value.h"

namespace formulon::pivot {
namespace {

using layout_test::build_basic_cache;
using layout_test::build_region_year_quarter_cache;
using layout_test::build_region_year_quarter_table;
using layout_test::build_table;
using layout_test::find_cell;
using layout_test::owned_text;

PivotTable build_region_quarter_by_year_table() {
  PivotTable table = build_region_year_quarter_table();
  table.mutable_row_field_order() = {0, 2};
  table.mutable_col_field_order() = {1};
  table.mutable_fields()[0].subtotal_top = true;
  table.mutable_fields()[1].subtotal_top = false;
  return table;
}

PivotCache build_region_year_quarter_channel_cache() {
  PivotCache cache;
  cache.set_cache_id(3);
  cache.mutable_fields().push_back(PivotCacheField{"Region", {}});
  cache.mutable_fields().push_back(PivotCacheField{"Year", {}});
  cache.mutable_fields().push_back(PivotCacheField{"Quarter", {}});
  cache.mutable_fields().push_back(PivotCacheField{"Channel", {}});
  cache.mutable_fields().push_back(PivotCacheField{"Amount", {}});

  auto add = [&](const char* region, const char* year, const char* quarter, const char* channel, double amount) {
    PivotCacheRecord rec;
    rec.cells.push_back(owned_text(cache, region));
    rec.cells.push_back(owned_text(cache, year));
    rec.cells.push_back(owned_text(cache, quarter));
    rec.cells.push_back(owned_text(cache, channel));
    rec.cells.push_back(Value::number(amount));
    cache.mutable_records().push_back(std::move(rec));
  };

  add("North", "2025", "Q1", "Retail", 10.0);
  add("North", "2025", "Q2", "Retail", 20.0);
  add("North", "2026", "Q1", "Retail", 30.0);
  add("North", "2025", "Q1", "Online", 5.0);
  add("South", "2025", "Q1", "Retail", 40.0);
  add("South", "2025", "Q2", "Retail", 50.0);
  add("South", "2026", "Q1", "Retail", 60.0);
  add("South", "2025", "Q1", "Online", 7.0);
  return cache;
}

PivotTable build_region_channel_by_year_quarter_table() {
  PivotTable table;
  table.set_name("PivotBothSubtotals");
  table.set_pivot_cache_id(3);
  table.set_anchor(2, 3, 1, 1);

  PivotField region;
  region.source_name = "Region";
  region.axis = PivotAxis::Row;
  region.subtotal_top = true;
  PivotField year;
  year.source_name = "Year";
  year.axis = PivotAxis::Col;
  year.subtotal_top = true;
  PivotField quarter;
  quarter.source_name = "Quarter";
  quarter.axis = PivotAxis::Col;
  PivotField channel;
  channel.source_name = "Channel";
  channel.axis = PivotAxis::Row;
  PivotField amount;
  amount.source_name = "Amount";
  amount.axis = PivotAxis::Value;

  table.mutable_fields().push_back(std::move(region));
  table.mutable_fields().push_back(std::move(year));
  table.mutable_fields().push_back(std::move(quarter));
  table.mutable_fields().push_back(std::move(channel));
  table.mutable_fields().push_back(std::move(amount));
  table.mutable_row_field_order() = {0, 3};
  table.mutable_col_field_order() = {1, 2};
  table.set_grand_totals(/*rows=*/false, /*cols=*/false);

  PivotDataField sum_amount;
  sum_amount.name = "Sum of Amount";
  sum_amount.field_index = 4;
  sum_amount.aggregation = Aggregation::Sum;
  table.mutable_data_fields().push_back(std::move(sum_amount));
  return table;
}
PivotTable build_deep_layout_table() {
  PivotTable table;
  table.set_name("PivotDeepLayout");
  table.set_pivot_cache_id(99);
  table.set_anchor(0, 0, 1, 1);
  table.set_grand_totals(/*rows=*/false, /*cols=*/false);

  for (const char* name : {"Level 1", "Level 2", "Level 3", "Level 4"}) {
    PivotField field;
    field.source_name = name;
    field.axis = PivotAxis::Row;
    table.mutable_fields().push_back(std::move(field));
  }
  PivotField amount;
  amount.source_name = "Amount";
  amount.axis = PivotAxis::Value;
  table.mutable_fields().push_back(std::move(amount));
  table.mutable_row_field_order() = {0, 1, 2, 3};

  PivotDataField sum_amount;
  sum_amount.name = "Sum of Amount";
  sum_amount.field_index = 4;
  sum_amount.aggregation = Aggregation::Sum;
  table.mutable_data_fields().push_back(std::move(sum_amount));
  return table;
}

PivotResult build_deep_layout_result(bool multiple_subtotals) {
  auto leaf = [](const char* label) { return AxisHierarchyNode{label, {}}; };
  AxisHierarchyNode a1x{"A1x", {leaf("A1x-1"), leaf("A1x-2")}};
  AxisHierarchyNode a1y{"A1y", {leaf("A1y-1")}};
  AxisHierarchyNode a1{"A1", {std::move(a1x), std::move(a1y)}};
  AxisHierarchyNode a2x{"A2x", {leaf("A2x-1")}};
  AxisHierarchyNode a2{"A2", {std::move(a2x)}};
  AxisHierarchyNode b1x{"B1x", {leaf("B1x-1")}};
  AxisHierarchyNode b1{"B1", {std::move(b1x)}};

  PivotResult result;
  result.rows = {AxisHierarchyNode{"A", {std::move(a1), std::move(a2)}}, AxisHierarchyNode{"B", {std::move(b1)}}};
  for (double value : {1.0, 2.0, 3.0, 4.0, 5.0}) {
    result.values.push_back({{Value::number(value)}});
  }

  auto add_subtotal = [&](std::vector<std::string> labels, std::uint32_t depth, double value) {
    RowSubtotal subtotal;
    subtotal.labels = std::move(labels);
    subtotal.depth = depth;
    subtotal.values.push_back(Value::number(value));
    result.row_subtotals.push_back(std::move(subtotal));
  };

  // The evaluator's contract is post-order: descendants are emitted before
  // the current node, and custom functions stay contiguous for one node.
  if (multiple_subtotals) {
    add_subtotal({"A", "A1", "A1x"}, 2, 201.0);
    add_subtotal({"A", "A1", "A1x"}, 2, 202.0);
    add_subtotal({"A", "A1", "A1y"}, 2, 203.0);
    add_subtotal({"A", "A1", "A1y"}, 2, 211.0);
    add_subtotal({"A", "A1"}, 1, 204.0);
    add_subtotal({"A", "A2", "A2x"}, 2, 205.0);
    add_subtotal({"A", "A2", "A2x"}, 2, 212.0);
    add_subtotal({"A", "A2"}, 1, 206.0);
    add_subtotal({"A"}, 0, 207.0);
    add_subtotal({"B", "B1", "B1x"}, 2, 208.0);
    add_subtotal({"B", "B1", "B1x"}, 2, 213.0);
    add_subtotal({"B", "B1"}, 1, 209.0);
    add_subtotal({"B"}, 0, 210.0);
  } else {
    add_subtotal({"A", "A1", "A1x"}, 2, 101.0);
    add_subtotal({"A", "A1", "A1y"}, 2, 102.0);
    add_subtotal({"A", "A1"}, 1, 103.0);
    add_subtotal({"A", "A2", "A2x"}, 2, 104.0);
    add_subtotal({"A", "A2"}, 1, 105.0);
    add_subtotal({"A"}, 0, 106.0);
    add_subtotal({"B", "B1", "B1x"}, 2, 107.0);
    add_subtotal({"B", "B1"}, 1, 108.0);
    add_subtotal({"B"}, 0, 109.0);
  }
  return result;
}

std::vector<double> projected_data_values(const PivotCells& cells, std::uint32_t data_col) {
  std::vector<double> values;
  for (std::uint32_t row = cells.top + 1; row < cells.top + cells.rows; ++row) {
    const PivotCell* cell = find_cell(cells, row, data_col);
    // Group heading rows span the data area as blanks.
    if (cell == nullptr || cell->kind == PivotCellKind::Blank) {
      continue;
    }
    EXPECT_TRUE(cell->value.is_number());
    if (cell->value.is_number()) {
      values.push_back(cell->value.as_number());
    }
  }
  return values;
}

std::vector<PivotCellKind> projected_data_kinds(const PivotCells& cells, std::uint32_t data_col) {
  std::vector<PivotCellKind> kinds;
  for (std::uint32_t row = cells.top + 1; row < cells.top + cells.rows; ++row) {
    const PivotCell* cell = find_cell(cells, row, data_col);
    if (cell != nullptr && cell->kind != PivotCellKind::Blank) {
      kinds.push_back(cell->kind);
    }
  }
  return kinds;
}

/// Rows the row/subtotal projection emits, in grid order — leaf rows and
/// subtotal rows alike. Each one carries a label cell of the matching kind
/// in the leftmost row-header column, which the bottom grand-total row
/// (kind `GrandTotal`) and the header block do not.
std::vector<std::uint32_t> projected_row_entry_rows(const PivotCells& cells) {
  std::vector<std::uint32_t> rows;
  for (const PivotCell& cell : cells.cells) {
    if (cell.col == cells.left && (cell.kind == PivotCellKind::RowLabel || cell.kind == PivotCellKind::RowSubtotal)) {
      rows.push_back(cell.row);
    }
  }
  std::sort(rows.begin(), rows.end());
  rows.erase(std::unique(rows.begin(), rows.end()), rows.end());
  return rows;
}

TEST(PivotLayout, InsertsRowSubtotalRowsWhenEvaluatorProvidesMetadata) {
  PivotCache cache = build_basic_cache();
  PivotTable table = build_table(/*row=*/{0, 1}, /*col=*/{});
  table.set_grand_totals(/*rows=*/false, /*cols=*/true);
  table.mutable_fields()[0].subtotal_top = true;

  auto result_or = evaluate(table, cache);
  ASSERT_TRUE(static_cast<bool>(result_or)) << result_or.error().message();
  ASSERT_EQ(result_or.value().row_subtotals.size(), 2U);

  auto cells_or = layout(table, result_or.value());
  ASSERT_TRUE(static_cast<bool>(cells_or)) << cells_or.error().message();
  const PivotCells& cells = cells_or.value();

  EXPECT_EQ(cells.rows, 9U);  // value label + row headers + 4 leaves + 2 subtotals + grand total.
  EXPECT_EQ(cells.cols, 3U);  // two row fields + one value field.

  const PivotCell* north_subtotal_label = find_cell(cells, 6, 3);
  ASSERT_NE(north_subtotal_label, nullptr);
  EXPECT_EQ(north_subtotal_label->kind, PivotCellKind::RowSubtotal);
  ASSERT_TRUE(north_subtotal_label->value.is_text());
  EXPECT_EQ(north_subtotal_label->value.as_text(), "North Grand Total");

  const PivotCell* north_subtotal_value = find_cell(cells, 6, 5);
  ASSERT_NE(north_subtotal_value, nullptr);
  EXPECT_EQ(north_subtotal_value->kind, PivotCellKind::RowSubtotal);
  ASSERT_TRUE(north_subtotal_value->value.is_number());
  EXPECT_EQ(north_subtotal_value->value.as_number(), 175.0);

  const PivotCell* south_subtotal_value = find_cell(cells, 9, 5);
  ASSERT_NE(south_subtotal_value, nullptr);
  EXPECT_EQ(south_subtotal_value->kind, PivotCellKind::RowSubtotal);
  ASSERT_TRUE(south_subtotal_value->value.is_number());
  EXPECT_EQ(south_subtotal_value->value.as_number(), 500.0);
}

TEST(PivotLayout, TotalColumnCoversSubtotalRowsAndKeepsLeafTotals) {
  PivotCache cache = build_region_year_quarter_cache();
  PivotTable table = build_region_quarter_by_year_table();
  table.set_grand_totals(/*rows=*/true, /*cols=*/true);

  auto result_or = evaluate(table, cache);
  ASSERT_TRUE(static_cast<bool>(result_or)) << result_or.error().message();
  const PivotResult& result = result_or.value();
  ASSERT_EQ(result.row_subtotals.size(), 2U);

  auto cells_or = layout(table, result);
  ASSERT_TRUE(static_cast<bool>(cells_or)) << cells_or.error().message();
  const PivotCells& cells = cells_or.value();

  // One data field, so the total strip is the last column.
  const std::uint32_t total_col = cells.left + static_cast<std::uint32_t>(cells.cols) - 1U;
  auto cells_at = [&cells](std::uint32_t row, std::uint32_t col) {
    std::size_t found = 0;
    for (const PivotCell& cell : cells.cells) {
      if (cell.row == row && cell.col == col) {
        ++found;
      }
    }
    return found;
  };

  // Subtotal rows are the ones carrying a subtotal label, in grid order. A
  // row may hold more than one label cell (one per row-header column), so
  // the rows are deduplicated.
  std::vector<std::uint32_t> subtotal_rows;
  for (const PivotCell& cell : cells.cells) {
    if (cell.kind == PivotCellKind::RowSubtotal && cell.value.is_text()) {
      subtotal_rows.push_back(cell.row);
    }
  }
  std::sort(subtotal_rows.begin(), subtotal_rows.end());
  subtotal_rows.erase(std::unique(subtotal_rows.begin(), subtotal_rows.end()), subtotal_rows.end());
  ASSERT_EQ(subtotal_rows.size(), 2U);

  // North = 10 + 20 + 30, South = 40 + 50 + 60: each group across both years.
  const double kExpectedSubtotals[] = {60.0, 150.0};
  for (std::size_t i = 0; i < subtotal_rows.size(); ++i) {
    EXPECT_EQ(cells_at(subtotal_rows[i], total_col), 1U) << "subtotal row " << subtotal_rows[i];
    const PivotCell* total = find_cell(cells, subtotal_rows[i], total_col);
    ASSERT_NE(total, nullptr) << "subtotal row " << subtotal_rows[i] << " has no total-column cell";
    EXPECT_EQ(total->kind, PivotCellKind::RowSubtotal);
    ASSERT_TRUE(total->value.is_number());
    EXPECT_EQ(total->value.as_number(), kExpectedSubtotals[i]);
    EXPECT_EQ(total->value.as_number(), result.row_subtotals[i].values[0].as_number());
  }

  // Leaf rows keep their own totals: the subtotal rows must not shift the
  // leaf cursor the strip walks. North/Q1 = 10 + 30, North/Q2 = 20,
  // South/Q1 = 40 + 60, South/Q2 = 50.
  std::vector<double> leaf_totals;
  for (const PivotCell& cell : cells.cells) {
    if (cell.col == total_col && cell.kind == PivotCellKind::GrandTotal && cell.value.is_number()) {
      leaf_totals.push_back(cell.value.as_number());
    }
  }
  std::sort(leaf_totals.begin(), leaf_totals.end());
  // The bottom grand-total row contributes the report total as well.
  EXPECT_EQ(leaf_totals, (std::vector<double>{20.0, 40.0, 50.0, 100.0, 210.0}));

  // Whatever the row's kind, the strip states a total for it: every row the
  // row/subtotal projection emits holds exactly one cell in the total
  // column, so the column has no holes.
  for (std::uint32_t row : projected_row_entry_rows(cells)) {
    EXPECT_EQ(cells_at(row, total_col), 1U) << "row " << row;
  }
}

TEST(PivotLayout, TotalStripCoversEveryRowForEveryDataField) {
  PivotCache cache = build_region_year_quarter_cache();
  PivotTable table = build_region_quarter_by_year_table();
  table.mutable_row_field_order() = {0, 2};
  table.mutable_col_field_order() = {};
  table.set_grand_totals(/*rows=*/true, /*cols=*/true);
  PivotDataField count_amount;
  count_amount.name = "Count of Amount";
  count_amount.field_index = 3;
  count_amount.aggregation = Aggregation::CountNumbers;
  table.mutable_data_fields().push_back(std::move(count_amount));

  auto result_or = evaluate(table, cache);
  ASSERT_TRUE(static_cast<bool>(result_or)) << result_or.error().message();
  const PivotResult& result = result_or.value();
  ASSERT_EQ(result.row_subtotals.size(), 2U);

  auto cells_or = layout(table, result);
  ASSERT_TRUE(static_cast<bool>(cells_or)) << cells_or.error().message();
  const PivotCells& cells = cells_or.value();

  // Two data fields, so the strip is the last two columns.
  const std::uint32_t total_left = cells.left + static_cast<std::uint32_t>(cells.cols) - 2U;
  const std::vector<std::uint32_t> rows = projected_row_entry_rows(cells);
  ASSERT_EQ(rows.size(), 6U);  // 4 leaf rows + 2 region subtotals.

  for (std::uint32_t row : rows) {
    for (std::uint32_t df = 0; df < 2U; ++df) {
      std::size_t found = 0;
      for (const PivotCell& cell : cells.cells) {
        if (cell.row == row && cell.col == total_left + df) {
          ++found;
        }
      }
      EXPECT_EQ(found, 1U) << "row " << row << " data field " << df;
      const PivotCell* total = find_cell(cells, row, total_left + df);
      ASSERT_NE(total, nullptr) << "row " << row << " data field " << df;
      EXPECT_TRUE(total->value.is_number()) << "row " << row << " data field " << df;
    }
  }

  // Sum then CountNumbers, read down the strip: the four leaf rows carry
  // their own totals and the two region subtotals carry the group's.
  std::vector<double> sums;
  std::vector<double> counts;
  for (std::uint32_t row : rows) {
    sums.push_back(find_cell(cells, row, total_left)->value.as_number());
    counts.push_back(find_cell(cells, row, total_left + 1U)->value.as_number());
  }
  std::sort(sums.begin(), sums.end());
  std::sort(counts.begin(), counts.end());
  EXPECT_EQ(sums, (std::vector<double>{20.0, 40.0, 50.0, 60.0, 100.0, 150.0}));
  EXPECT_EQ(counts, (std::vector<double>{1.0, 1.0, 2.0, 2.0, 3.0, 3.0}));
}

/// The projected grid below the anchor, one `|`-joined string per row; a
/// missing or blank cell is empty and numbers print as integers.
std::vector<std::string> grid_rows(const PivotCells& cells) {
  std::vector<std::string> rows;
  for (std::uint32_t row = cells.top; row < cells.top + cells.rows; ++row) {
    std::string line;
    for (std::uint32_t col = cells.left; col < cells.left + cells.cols; ++col) {
      if (col != cells.left) {
        line += '|';
      }
      const PivotCell* cell = find_cell(cells, row, col);
      if (cell == nullptr) {
        continue;
      }
      if (cell->value.is_text()) {
        line += std::string(cell->value.as_text());
      } else if (cell->value.is_number()) {
        line += std::to_string(static_cast<long long>(cell->value.as_number()));
      }
    }
    rows.push_back(std::move(line));
  }
  return rows;
}

/// Region > Product over the basic cache, in an Excel-style locale.
PivotCells layout_region_product(PivotLayout mode, bool subtotal_top, bool default_subtotal) {
  PivotCache cache = build_basic_cache();
  PivotTable table = build_table(/*row=*/{0, 1}, /*col=*/{});
  table.set_grand_totals(/*rows=*/false, /*cols=*/false);
  table.set_layout(mode);
  table.mutable_fields()[0].subtotal_top = subtotal_top;
  table.mutable_fields()[0].default_subtotal = default_subtotal;

  auto result_or = evaluate(table, cache);
  if (!result_or) {
    ADD_FAILURE() << result_or.error().message();
    return {};
  }
  PivotLayoutOptions options;
  options.row_labels_label = "Row Labels";
  options.subtotal_suffix = " Total";
  auto cells_or = layout(table, result_or.value(), options);
  if (!cells_or) {
    ADD_FAILURE() << cells_or.error().message();
    return {};
  }
  return cells_or.take();
}

TEST(PivotLayout, CompactSubtotalTopSitsOnTheGroupRow) {
  const PivotCells cells = layout_region_product(PivotLayout::Compact, /*subtotal_top=*/true, true);
  EXPECT_EQ(grid_rows(cells), (std::vector<std::string>{"Row Labels|Sum of Amount", "North|175", "Gadget|50",
                                                        "Widget|125", "South|500", "Gadget|300", "Widget|200"}));
  const PivotCell* north = find_cell(cells, cells.top + 1, cells.left);
  ASSERT_NE(north, nullptr);
  EXPECT_EQ(north->kind, PivotCellKind::RowSubtotal);
  EXPECT_EQ(north->depth, 0U);
  EXPECT_EQ(north->field_name, "Region");
  // Compact reports the inner level's depth and field, not column 0's.
  const PivotCell* gadget = find_cell(cells, cells.top + 2, cells.left);
  ASSERT_NE(gadget, nullptr);
  EXPECT_EQ(gadget->kind, PivotCellKind::RowLabel);
  EXPECT_EQ(gadget->depth, 1U);
  EXPECT_EQ(gadget->field_name, "Product");
}

TEST(PivotLayout, CompactSubtotalBottomOpensWithAHeaderRow) {
  const PivotCells cells = layout_region_product(PivotLayout::Compact, /*subtotal_top=*/false, true);
  EXPECT_EQ(grid_rows(cells),
            (std::vector<std::string>{"Row Labels|Sum of Amount", "North|", "Gadget|50", "Widget|125",
                                      "North Total|175", "South|", "Gadget|300", "Widget|200", "South Total|500"}));
  const PivotCell* header = find_cell(cells, cells.top + 1, cells.left);
  ASSERT_NE(header, nullptr);
  EXPECT_EQ(header->kind, PivotCellKind::RowLabel);
  EXPECT_EQ(header->depth, 0U);
  EXPECT_EQ(header->field_name, "Region");
  const PivotCell* header_value = find_cell(cells, cells.top + 1, cells.left + 1);
  ASSERT_NE(header_value, nullptr);
  EXPECT_EQ(header_value->kind, PivotCellKind::Blank);
  EXPECT_TRUE(header_value->value.is_blank());
  const PivotCell* widget = find_cell(cells, cells.top + 3, cells.left);
  ASSERT_NE(widget, nullptr);
  EXPECT_EQ(widget->depth, 1U);
  EXPECT_EQ(widget->field_name, "Product");
  const PivotCell* total = find_cell(cells, cells.top + 4, cells.left);
  ASSERT_NE(total, nullptr);
  EXPECT_EQ(total->kind, PivotCellKind::RowSubtotal);
  EXPECT_EQ(total->depth, 0U);
  EXPECT_EQ(total->field_name, "Region");
}

TEST(PivotLayout, CompactWithoutSubtotalKeepsTheGroupRow) {
  const PivotCells cells = layout_region_product(PivotLayout::Compact, /*subtotal_top=*/true, false);
  EXPECT_EQ(grid_rows(cells), (std::vector<std::string>{"Row Labels|Sum of Amount", "North|", "Gadget|50", "Widget|125",
                                                        "South|", "Gadget|300", "Widget|200"}));
}

TEST(PivotLayout, OutlineSubtotalPlacementFollowsTheField) {
  EXPECT_EQ(grid_rows(layout_region_product(PivotLayout::Outline, /*subtotal_top=*/true, true)),
            (std::vector<std::string>{"Region|Product|Sum of Amount", "North||175", "|Gadget|50", "|Widget|125",
                                      "South||500", "|Gadget|300", "|Widget|200"}));
  const PivotCells bottom = layout_region_product(PivotLayout::Outline, /*subtotal_top=*/false, true);
  EXPECT_EQ(grid_rows(bottom), (std::vector<std::string>{"Region|Product|Sum of Amount", "North||", "|Gadget|50",
                                                         "|Widget|125", "North Total||175", "South||", "|Gadget|300",
                                                         "|Widget|200", "South Total||500"}));
  const PivotCell* gadget = find_cell(bottom, bottom.top + 2, bottom.left + 1);
  ASSERT_NE(gadget, nullptr);
  EXPECT_EQ(gadget->depth, 1U);
  EXPECT_EQ(gadget->field_name, "Product");
  EXPECT_EQ(grid_rows(layout_region_product(PivotLayout::Outline, /*subtotal_top=*/true, false)),
            (std::vector<std::string>{"Region|Product|Sum of Amount", "North||", "|Gadget|50", "|Widget|125", "South||",
                                      "|Gadget|300", "|Widget|200"}));
}

TEST(PivotLayout, InsertsColSubtotalColumnsWhenEvaluatorProvidesMetadata) {
  PivotCache cache = build_basic_cache();
  PivotTable table = build_table(/*row=*/{}, /*col=*/{0, 1});
  table.set_grand_totals(/*rows=*/false, /*cols=*/false);
  table.mutable_fields()[0].subtotal_top = true;

  auto result_or = evaluate(table, cache);
  ASSERT_TRUE(static_cast<bool>(result_or)) << result_or.error().message();
  ASSERT_EQ(result_or.value().col_subtotals.size(), 2U);

  auto cells_or = layout(table, result_or.value());
  ASSERT_TRUE(static_cast<bool>(cells_or)) << cells_or.error().message();
  const PivotCells& cells = cells_or.value();

  EXPECT_EQ(cells.rows, 4U);  // two col-header rows + row header + one implicit row leaf.
  EXPECT_EQ(cells.cols, 7U);  // implicit row header + 4 leaves + 2 subtotal columns.

  const PivotCell* north_subtotal_header = find_cell(cells, 2, 6);
  ASSERT_NE(north_subtotal_header, nullptr);
  EXPECT_EQ(north_subtotal_header->kind, PivotCellKind::ColSubtotal);
  ASSERT_TRUE(north_subtotal_header->value.is_text());
  EXPECT_EQ(north_subtotal_header->value.as_text(), "North Grand Total");

  const PivotCell* north_subtotal_value = find_cell(cells, 5, 6);
  ASSERT_NE(north_subtotal_value, nullptr);
  EXPECT_EQ(north_subtotal_value->kind, PivotCellKind::ColSubtotal);
  ASSERT_TRUE(north_subtotal_value->value.is_number());
  EXPECT_EQ(north_subtotal_value->value.as_number(), 175.0);

  const PivotCell* south_subtotal_value = find_cell(cells, 5, 9);
  ASSERT_NE(south_subtotal_value, nullptr);
  EXPECT_EQ(south_subtotal_value->kind, PivotCellKind::ColSubtotal);
  ASSERT_TRUE(south_subtotal_value->value.is_number());
  EXPECT_EQ(south_subtotal_value->value.as_number(), 500.0);
}

TEST(PivotLayout, ProjectsEveryCustomColumnSubtotal) {
  PivotCache cache = build_basic_cache();
  PivotTable table = build_table(/*row=*/{}, /*col=*/{0, 1});
  table.set_grand_totals(/*rows=*/false, /*cols=*/false);
  table.mutable_fields()[0].subtotal_fns = {SubtotalFn::Average, SubtotalFn::Max};

  auto result_or = evaluate(table, cache);
  ASSERT_TRUE(static_cast<bool>(result_or)) << result_or.error().message();
  ASSERT_EQ(result_or.value().col_subtotals.size(), 4U);

  auto cells_or = layout(table, result_or.value());
  ASSERT_TRUE(static_cast<bool>(cells_or)) << cells_or.error().message();
  const PivotCells& cells = cells_or.value();
  EXPECT_EQ(cells.cols, 9U);  // implicit row header + 4 leaves + 4 subtotal columns.

  std::size_t subtotal_headers = 0;
  for (const PivotCell& cell : cells.cells) {
    if (cell.kind == PivotCellKind::ColSubtotal && cell.row == cells.top) {
      ++subtotal_headers;
    }
  }
  EXPECT_EQ(subtotal_headers, 4U);
}

TEST(PivotLayout, InsertsColSubtotalColumnsWithRowAxis) {
  PivotCache cache = build_region_year_quarter_cache();
  PivotTable table = build_region_year_quarter_table();

  auto result_or = evaluate(table, cache);
  ASSERT_TRUE(static_cast<bool>(result_or)) << result_or.error().message();
  ASSERT_EQ(result_or.value().col_subtotals.size(), 2U);

  auto cells_or = layout(table, result_or.value());
  ASSERT_TRUE(static_cast<bool>(cells_or)) << cells_or.error().message();
  const PivotCells& cells = cells_or.value();

  EXPECT_EQ(cells.rows, 5U);  // two col-header rows + row header + two row leaves.
  EXPECT_EQ(cells.cols, 6U);  // row label + 3 leaves + 2 subtotal columns.

  const PivotCell* north_label = find_cell(cells, 5, 3);
  ASSERT_NE(north_label, nullptr);
  EXPECT_EQ(north_label->kind, PivotCellKind::RowLabel);
  ASSERT_TRUE(north_label->value.is_text());
  EXPECT_EQ(north_label->value.as_text(), "North");

  const PivotCell* y2025_header = find_cell(cells, 2, 6);
  ASSERT_NE(y2025_header, nullptr);
  EXPECT_EQ(y2025_header->kind, PivotCellKind::ColSubtotal);
  ASSERT_TRUE(y2025_header->value.is_text());
  EXPECT_EQ(y2025_header->value.as_text(), "2025 Grand Total");

  const PivotCell* north_2025_subtotal = find_cell(cells, 5, 6);
  ASSERT_NE(north_2025_subtotal, nullptr);
  EXPECT_EQ(north_2025_subtotal->kind, PivotCellKind::ColSubtotal);
  ASSERT_TRUE(north_2025_subtotal->value.is_number());
  EXPECT_EQ(north_2025_subtotal->value.as_number(), 30.0);

  const PivotCell* south_2025_subtotal = find_cell(cells, 6, 6);
  ASSERT_NE(south_2025_subtotal, nullptr);
  EXPECT_EQ(south_2025_subtotal->kind, PivotCellKind::ColSubtotal);
  ASSERT_TRUE(south_2025_subtotal->value.is_number());
  EXPECT_EQ(south_2025_subtotal->value.as_number(), 90.0);

  const PivotCell* north_2026_subtotal = find_cell(cells, 5, 8);
  ASSERT_NE(north_2026_subtotal, nullptr);
  EXPECT_EQ(north_2026_subtotal->kind, PivotCellKind::ColSubtotal);
  ASSERT_TRUE(north_2026_subtotal->value.is_number());
  EXPECT_EQ(north_2026_subtotal->value.as_number(), 30.0);
}

TEST(PivotLayout, InsertsRowSubtotalRowsWithColumnAxis) {
  PivotCache cache = build_region_year_quarter_cache();
  PivotTable table = build_region_quarter_by_year_table();

  auto result_or = evaluate(table, cache);
  ASSERT_TRUE(static_cast<bool>(result_or)) << result_or.error().message();
  ASSERT_EQ(result_or.value().row_subtotals.size(), 2U);

  auto cells_or = layout(table, result_or.value());
  ASSERT_TRUE(static_cast<bool>(cells_or)) << cells_or.error().message();
  const PivotCells& cells = cells_or.value();

  EXPECT_EQ(cells.rows, 8U);  // one col-header row + row header + 4 leaves + 2 subtotals.
  EXPECT_EQ(cells.cols, 4U);  // two row fields + two year columns.

  const PivotCell* north_subtotal_label = find_cell(cells, 6, 3);
  ASSERT_NE(north_subtotal_label, nullptr);
  EXPECT_EQ(north_subtotal_label->kind, PivotCellKind::RowSubtotal);
  ASSERT_TRUE(north_subtotal_label->value.is_text());
  EXPECT_EQ(north_subtotal_label->value.as_text(), "North Grand Total");

  const PivotCell* north_2025_subtotal = find_cell(cells, 6, 5);
  ASSERT_NE(north_2025_subtotal, nullptr);
  EXPECT_EQ(north_2025_subtotal->kind, PivotCellKind::RowSubtotal);
  ASSERT_TRUE(north_2025_subtotal->value.is_number());
  EXPECT_EQ(north_2025_subtotal->value.as_number(), 30.0);

  const PivotCell* north_2026_subtotal = find_cell(cells, 6, 6);
  ASSERT_NE(north_2026_subtotal, nullptr);
  EXPECT_EQ(north_2026_subtotal->kind, PivotCellKind::RowSubtotal);
  ASSERT_TRUE(north_2026_subtotal->value.is_number());
  EXPECT_EQ(north_2026_subtotal->value.as_number(), 30.0);

  const PivotCell* south_2025_subtotal = find_cell(cells, 9, 5);
  ASSERT_NE(south_2025_subtotal, nullptr);
  EXPECT_EQ(south_2025_subtotal->kind, PivotCellKind::RowSubtotal);
  ASSERT_TRUE(south_2025_subtotal->value.is_number());
  EXPECT_EQ(south_2025_subtotal->value.as_number(), 90.0);
}

TEST(PivotLayout, InsertsSubtotalIntersectionValues) {
  PivotCache cache = build_region_year_quarter_channel_cache();
  PivotTable table = build_region_channel_by_year_quarter_table();

  auto result_or = evaluate(table, cache);
  ASSERT_TRUE(static_cast<bool>(result_or)) << result_or.error().message();
  ASSERT_EQ(result_or.value().row_subtotals.size(), 2U);
  ASSERT_EQ(result_or.value().col_subtotals.size(), 2U);
  ASSERT_EQ(result_or.value().row_subtotals[0].col_subtotal_values.size(), 2U);

  auto cells_or = layout(table, result_or.value());
  ASSERT_TRUE(static_cast<bool>(cells_or)) << cells_or.error().message();
  const PivotCells& cells = cells_or.value();

  EXPECT_EQ(cells.rows, 9U);
  EXPECT_EQ(cells.cols, 7U);

  const PivotCell* north_2025_subtotal = find_cell(cells, 7, 7);
  ASSERT_NE(north_2025_subtotal, nullptr);
  EXPECT_EQ(north_2025_subtotal->kind, PivotCellKind::RowSubtotal);
  ASSERT_TRUE(north_2025_subtotal->value.is_number());
  EXPECT_EQ(north_2025_subtotal->value.as_number(), 35.0);

  const PivotCell* north_2026_subtotal = find_cell(cells, 7, 9);
  ASSERT_NE(north_2026_subtotal, nullptr);
  EXPECT_EQ(north_2026_subtotal->kind, PivotCellKind::RowSubtotal);
  ASSERT_TRUE(north_2026_subtotal->value.is_number());
  EXPECT_EQ(north_2026_subtotal->value.as_number(), 30.0);

  const PivotCell* south_2025_subtotal = find_cell(cells, 10, 7);
  ASSERT_NE(south_2025_subtotal, nullptr);
  EXPECT_EQ(south_2025_subtotal->kind, PivotCellKind::RowSubtotal);
  ASSERT_TRUE(south_2025_subtotal->value.is_number());
  EXPECT_EQ(south_2025_subtotal->value.as_number(), 97.0);
}

TEST(PivotLayout, ProjectsDeepPostOrderSubtotalsAccordingToSubtotalTop) {
  PivotTable table = build_deep_layout_table();
  PivotResult result = build_deep_layout_result(/*multiple_subtotals=*/false);
  PivotLayoutOptions options;
  options.row_labels_label = "Row Labels";

  const std::vector<double> post_order = {1.0,   2.0,   101.0, 3.0, 102.0, 103.0, 4.0,
                                          104.0, 105.0, 106.0, 5.0, 107.0, 108.0, 109.0};
  // The index is (level-one-top << 2) | (level-two-top << 1) |
  // level-three-top. Compact and Outline both apply each field's flag to
  // its own node block, so every combination has a distinct exact order.
  const std::vector<std::vector<double>> expected_by_flags = {
      post_order,
      {101.0, 1.0, 2.0, 102.0, 3.0, 103.0, 104.0, 4.0, 105.0, 106.0, 107.0, 5.0, 108.0, 109.0},
      {103.0, 1.0, 2.0, 101.0, 3.0, 102.0, 105.0, 4.0, 104.0, 106.0, 108.0, 5.0, 107.0, 109.0},
      {103.0, 101.0, 1.0, 2.0, 102.0, 3.0, 105.0, 104.0, 4.0, 106.0, 108.0, 107.0, 5.0, 109.0},
      {106.0, 1.0, 2.0, 101.0, 3.0, 102.0, 103.0, 4.0, 104.0, 105.0, 109.0, 5.0, 107.0, 108.0},
      {106.0, 101.0, 1.0, 2.0, 102.0, 3.0, 103.0, 104.0, 4.0, 105.0, 109.0, 107.0, 5.0, 108.0},
      {106.0, 103.0, 1.0, 2.0, 101.0, 3.0, 102.0, 105.0, 4.0, 104.0, 109.0, 108.0, 5.0, 107.0},
      {106.0, 103.0, 101.0, 1.0, 2.0, 102.0, 3.0, 105.0, 104.0, 4.0, 109.0, 108.0, 107.0, 5.0},
  };

  auto assert_projection = [&](PivotLayout layout_mode, bool level_one_top, bool level_two_top, bool level_three_top,
                               const std::vector<double>& expected) {
    table.set_layout(layout_mode);
    table.mutable_fields()[0].subtotal_top = level_one_top;
    table.mutable_fields()[1].subtotal_top = level_two_top;
    table.mutable_fields()[2].subtotal_top = level_three_top;
    table.mutable_fields()[3].subtotal_top = false;

    auto cells_or = layout(table, result, options);
    ASSERT_TRUE(static_cast<bool>(cells_or)) << cells_or.error().message() << " " << cells_or.error().context();
    const PivotCells& cells = cells_or.value();
    const std::uint32_t data_col = cells.left + (layout_mode == PivotLayout::Compact ? 1U : 4U);
    EXPECT_EQ(projected_data_values(cells, data_col), expected);
    const std::vector<PivotCellKind> kinds = projected_data_kinds(cells, data_col);
    ASSERT_EQ(kinds.size(), expected.size());
    std::size_t projected_subtotals = 0;
    for (PivotCellKind kind : kinds) {
      if (kind == PivotCellKind::RowSubtotal) {
        ++projected_subtotals;
      }
    }
    EXPECT_EQ(projected_subtotals, result.row_subtotals.size());
    // Compact and Outline open each group whose subtotal sits below it with
    // a label-only row: 2, 3 and 4 groups at the three non-leaf levels.
    std::size_t header_rows = 0;
    if (layout_mode != PivotLayout::Tabular) {
      header_rows = (level_one_top ? 0U : 2U) + (level_two_top ? 0U : 3U) + (level_three_top ? 0U : 4U);
    }
    EXPECT_EQ(cells.rows, expected.size() + header_rows + 1U);
  };

  // Compact and Outline apply the flag at each of the three non-leaf
  // hierarchy levels. Exercise all eight combinations rather than only the
  // all-false/all-true endpoints and one mixed case.
  for (std::size_t mask = 0; mask < expected_by_flags.size(); ++mask) {
    const bool level_one_top = (mask & 4U) != 0;
    const bool level_two_top = (mask & 2U) != 0;
    const bool level_three_top = (mask & 1U) != 0;
    assert_projection(PivotLayout::Compact, level_one_top, level_two_top, level_three_top, expected_by_flags[mask]);
    assert_projection(PivotLayout::Outline, level_one_top, level_two_top, level_three_top, expected_by_flags[mask]);
  }

  // Tabular form deliberately keeps its historical below-group placement for
  // every flag combination; the metadata is still consumed exactly once.
  for (std::size_t mask = 0; mask < expected_by_flags.size(); ++mask) {
    assert_projection(PivotLayout::Tabular, (mask & 4U) != 0, (mask & 2U) != 0, (mask & 1U) != 0, post_order);
  }
}

TEST(PivotLayout, ProjectsMultipleCustomSubtotalsAsOneContiguousNodeBlock) {
  PivotTable table = build_deep_layout_table();
  PivotResult result = build_deep_layout_result(/*multiple_subtotals=*/true);
  PivotLayoutOptions options;
  options.row_labels_label = "Row Labels";
  table.mutable_fields()[0].subtotal_top = true;
  table.mutable_fields()[1].subtotal_top = true;
  table.mutable_fields()[2].subtotal_top = true;
  table.mutable_fields()[2].subtotal_fns = {SubtotalFn::Average, SubtotalFn::Max};

  auto cells_or = layout(table, result, options);
  ASSERT_TRUE(static_cast<bool>(cells_or)) << cells_or.error().message() << " " << cells_or.error().context();
  const PivotCells& cells = cells_or.value();
  // Several functions on one field ignore `subtotal_top`: the group opens
  // with a label-only row and every function follows its children.
  const std::vector<double> expected = {207.0, 204.0, 1.0,   2.0,   201.0, 202.0, 3.0, 203.0, 211.0,
                                        206.0, 4.0,   205.0, 212.0, 210.0, 209.0, 5.0, 208.0, 213.0};
  EXPECT_EQ(projected_data_values(cells, cells.left + 1U), expected);
  constexpr std::size_t kLabelOnlyGroupRows = 4U;  // A1x, A1y, A2x, B1x.
  EXPECT_EQ(cells.rows, expected.size() + kLabelOnlyGroupRows + 1U);
  std::size_t subtotal_rows = 0;
  for (PivotCellKind kind : projected_data_kinds(cells, cells.left + 1U)) {
    if (kind == PivotCellKind::RowSubtotal) {
      ++subtotal_rows;
    }
  }
  EXPECT_EQ(subtotal_rows, result.row_subtotals.size());
}

TEST(PivotLayout, RejectsRowSubtotalMetadataInconsistentWithHierarchy) {
  PivotTable table = build_deep_layout_table();
  PivotLayoutOptions options;
  options.row_labels_label = "Row Labels";

  PivotResult wrong_depth = build_deep_layout_result(/*multiple_subtotals=*/false);
  wrong_depth.row_subtotals[0].depth = 1;
  auto depth_or = layout(table, wrong_depth, options);
  ASSERT_FALSE(static_cast<bool>(depth_or));
  EXPECT_EQ(depth_or.error().code, FormulonErrorCode::kEvalPivotInvalid);

  PivotResult wrong_order = build_deep_layout_result(/*multiple_subtotals=*/false);
  wrong_order.row_subtotals[0].labels[2] = "not-A1x";
  auto order_or = layout(table, wrong_order, options);
  ASSERT_FALSE(static_cast<bool>(order_or));
  EXPECT_EQ(order_or.error().code, FormulonErrorCode::kEvalPivotInvalid);
}

TEST(PivotLayout, RejectsStrayAndMalformedSubtotalMetadata) {
  PivotLayoutOptions options;
  options.row_labels_label = "Row Labels";

  auto expect_invalid = [&](const PivotTable& table, const PivotResult& result) {
    auto cells_or = layout(table, result, options);
    ASSERT_FALSE(static_cast<bool>(cells_or));
    EXPECT_EQ(cells_or.error().code, FormulonErrorCode::kEvalPivotInvalid);
  };

  // A subtotal entry cannot exist when its axis has no hierarchy.
  {
    PivotTable table = build_table(/*row=*/{}, /*col=*/{});
    PivotResult result;
    result.values = {{{Value::number(1.0)}}};
    RowSubtotal stray;
    stray.labels = {"Orphan"};
    stray.depth = 0;
    stray.values = {Value::number(1.0)};
    result.row_subtotals.push_back(std::move(stray));
    expect_invalid(table, result);
  }
  {
    PivotTable table = build_table(/*row=*/{0}, /*col=*/{});
    PivotResult result;
    result.rows = {AxisHierarchyNode{"North", {}}};
    result.values = {{{Value::number(1.0)}}};
    ColSubtotal stray;
    stray.labels = {"Orphan"};
    stray.depth = 0;
    stray.values = {{Value::number(1.0)}};
    result.col_subtotals.push_back(std::move(stray));
    expect_invalid(table, result);
  }

  PivotCache cache = build_region_year_quarter_cache();
  PivotTable table = build_region_year_quarter_table();
  auto result_or = evaluate(table, cache);
  ASSERT_TRUE(static_cast<bool>(result_or)) << result_or.error().message();
  ASSERT_EQ(result_or.value().col_subtotals.size(), 2U);
  const PivotResult valid_result = result_or.value();

  // Missing one expected owner block, a bad depth, and a bad path must all
  // fail before any partially projected column layout can escape.
  {
    PivotResult insufficient = valid_result;
    insufficient.col_subtotals.pop_back();
    expect_invalid(table, insufficient);
  }
  {
    PivotResult wrong_depth = valid_result;
    wrong_depth.col_subtotals[0].depth = 1;
    expect_invalid(table, wrong_depth);
  }
  {
    PivotResult wrong_path = valid_result;
    wrong_path.col_subtotals[0].labels[0] = "Missing";
    expect_invalid(table, wrong_path);
  }
  {
    PivotResult unconsumed = valid_result;
    ColSubtotal orphan;
    orphan.labels = {"Orphan"};
    orphan.depth = 0;
    orphan.values = {{Value::number(0.0)}, {Value::number(0.0)}};
    unconsumed.col_subtotals.push_back(std::move(orphan));
    expect_invalid(table, unconsumed);
  }

  // A field-order index outside the table definition cannot silently turn a
  // valid subtotal stream into a partially consumed projection.
  {
    PivotTable bad_field = build_deep_layout_table();
    bad_field.mutable_row_field_order()[0] = 999U;
    PivotResult result = build_deep_layout_result(/*multiple_subtotals=*/false);
    expect_invalid(bad_field, result);
  }
}

TEST(PivotLayout, SortIndependentSubtotalProjectionKeepsBothAxesAndGrandTotals) {
  auto assert_sorted_layout = [](bool sort_by_value) {
    PivotCache cache = build_region_year_quarter_channel_cache();
    PivotTable table = build_region_channel_by_year_quarter_table();
    table.set_grand_totals(/*rows=*/true, /*cols=*/true);
    for (const std::uint32_t field_index : {0U, 1U, 2U, 3U}) {
      table.mutable_fields()[field_index].sort.ascending = false;
      if (sort_by_value) {
        table.mutable_fields()[field_index].sort.by_field = "Amount";
      }
    }

    auto result_or = evaluate(table, cache);
    ASSERT_TRUE(static_cast<bool>(result_or)) << result_or.error().message();
    const PivotResult& result = result_or.value();
    ASSERT_EQ(result.row_subtotals.size(), 2U);
    ASSERT_EQ(result.col_subtotals.size(), 2U);

    PivotLayoutOptions options;
    options.row_labels_label = "Row Labels";
    auto cells_or = layout(table, result, options);
    ASSERT_TRUE(static_cast<bool>(cells_or)) << cells_or.error().message() << " " << cells_or.error().context();
    const PivotCells& cells = cells_or.value();

    // Three header rows (two column levels plus the compact row-label row),
    // four leaves + two row subtotals, and a bottom grand-total row.
    EXPECT_EQ(cells.rows, 10U);
    // One row-label column, three column leaves + two column subtotals, and
    // one right-hand grand-total column.
    EXPECT_EQ(cells.cols, 7U);

    std::size_t row_subtotal_labels = 0;
    for (const PivotCell& cell : cells.cells) {
      if (cell.col == cells.left && cell.kind == PivotCellKind::RowSubtotal) {
        ++row_subtotal_labels;
      }
    }
    EXPECT_EQ(row_subtotal_labels, result.row_subtotals.size());

    const std::uint32_t first_data_row = cells.top + 3U;
    std::vector<std::uint32_t> header_col_subtotal_columns;
    for (const PivotCell& cell : cells.cells) {
      if (cell.row < first_data_row && cell.kind == PivotCellKind::ColSubtotal) {
        bool already_seen = false;
        for (const std::uint32_t column : header_col_subtotal_columns) {
          if (column == cell.col) {
            already_seen = true;
            break;
          }
        }
        if (!already_seen) {
          header_col_subtotal_columns.push_back(cell.col);
        }
      }
    }
    EXPECT_EQ(header_col_subtotal_columns.size(), result.col_subtotals.size());

    bool saw_bottom_grand_total = false;
    for (const PivotCell& cell : cells.cells) {
      if (cell.kind == PivotCellKind::GrandTotal && cell.row == cells.top + cells.rows - 1U) {
        saw_bottom_grand_total = true;
        break;
      }
    }
    EXPECT_TRUE(saw_bottom_grand_total);
  };

  // Exercise ordinary descending hierarchy sorting and value-field sorting;
  // both differ from the evaluator's raw map traversal in at least one axis.
  assert_sorted_layout(/*sort_by_value=*/false);
  assert_sorted_layout(/*sort_by_value=*/true);
}

// ---------------------------------------------------------------------------
// Custom subtotal functions on a row field, on Mac Excel 365 ja-JP:
// Region > Product with Sum of Amt / Sum of Qty over East A, North A+B and
// South A+B.
// ---------------------------------------------------------------------------

PivotCells layout_custom_subtotals(PivotLayout mode, bool subtotal_top, std::vector<SubtotalFn> fns,
                                   ExcelLocale locale = ExcelLocale::kJaJP) {
  PivotCache cache;
  cache.set_cache_id(7);
  for (const char* name : {"Region", "Product", "Amt", "Qty"}) {
    cache.mutable_fields().push_back(PivotCacheField{name, {}});
  }
  auto add = [&](const char* region, const char* product, double amt, double qty) {
    PivotCacheRecord rec;
    rec.cells.push_back(owned_text(cache, region));
    rec.cells.push_back(owned_text(cache, product));
    rec.cells.push_back(Value::number(amt));
    rec.cells.push_back(Value::number(qty));
    cache.mutable_records().push_back(std::move(rec));
  };
  add("North", "A", 100, 1);
  add("North", "B", 200, 2);
  add("South", "A", 300, 3);
  add("South", "B", 400, 4);
  add("East", "A", 500, 5);

  PivotTable table;
  table.set_name("Pivot1");
  table.set_pivot_cache_id(7);
  table.set_anchor(2, 3, 1, 1);
  const char* names[] = {"Region", "Product", "Amt", "Qty"};
  for (std::size_t i = 0; i < 4; ++i) {
    PivotField field;
    field.source_name = names[i];
    field.axis = i < 2 ? PivotAxis::Row : PivotAxis::Value;
    table.mutable_fields().push_back(std::move(field));
  }
  table.mutable_row_field_order() = {0, 1};
  for (std::uint32_t i = 2; i < 4; ++i) {
    PivotDataField data;
    data.name = std::string("Sum of ") + names[i];
    data.field_index = i;
    data.aggregation = Aggregation::Sum;
    table.mutable_data_fields().push_back(std::move(data));
  }
  table.set_layout(mode);
  table.mutable_fields()[0].subtotal_top = subtotal_top;
  table.mutable_fields()[0].subtotal_fns = std::move(fns);

  auto result_or = evaluate(table, cache);
  if (!result_or) {
    ADD_FAILURE() << result_or.error().message();
    return {};
  }
  auto cells_or =
      layout(table, result_or.value(),
             pivot_layout_options_for(ExcelProfile{ExcelHost::kMac365, locale}, TextIndexUnit::kCodePoints));
  if (!cells_or) {
    ADD_FAILURE() << cells_or.error().message();
    return {};
  }
  return cells_or.take();
}

/// The grid from the first data row (the "East" group) down, skipping the
/// header block whose height depends on the layout.
std::vector<std::string> body_rows(const PivotCells& cells) {
  std::vector<std::string> rows = grid_rows(cells);
  const auto first =
      std::find_if(rows.begin(), rows.end(), [](const std::string& row) { return row.rfind("East", 0) == 0; });
  return std::vector<std::string>(first, rows.end());
}

TEST(PivotLayout, TwoCustomFunctionsAtTopIgnoreSubtotalTopInCompact) {
  const PivotCells cells =
      layout_custom_subtotals(PivotLayout::Compact, /*subtotal_top=*/true, {SubtotalFn::Max, SubtotalFn::Sum});
  EXPECT_EQ(body_rows(cells),
            (std::vector<std::string>{"East||", "A|500|5", "East 合計|500|5", "East 最大|500|5", "North||", "A|100|1",
                                      "B|200|2", "North 合計|300|3", "North 最大|200|2", "South||", "A|300|3",
                                      "B|400|4", "South 合計|700|7", "South 最大|400|4", "総計|1500|15"}));
}

TEST(PivotLayout, SingleCustomFunctionAtBottomIsLabelledWithTheFunction) {
  const PivotCells cells = layout_custom_subtotals(PivotLayout::Compact, /*subtotal_top=*/false, {SubtotalFn::Max});
  EXPECT_EQ(body_rows(cells), (std::vector<std::string>{"East||", "A|500|5", "East 最大|500|5", "North||", "A|100|1",
                                                        "B|200|2", "North 最大|200|2", "South||", "A|300|3", "B|400|4",
                                                        "South 最大|400|4", "総計|1500|15"}));
}

TEST(PivotLayout, CustomFunctionWordFollowsTheLocaleSubtotalOrder) {
  // Mac Excel 365: prefix locales put the word before the item; zh-CN drops
  // the data-field caption's trailing 项.
  const std::vector<std::string> fr = body_rows(
      layout_custom_subtotals(PivotLayout::Compact, /*subtotal_top=*/false, {SubtotalFn::Max}, ExcelLocale::kFrFR));
  EXPECT_NE(std::find(fr.begin(), fr.end(), "Max. East|500|5"), fr.end());
  const std::vector<std::string> nl = body_rows(
      layout_custom_subtotals(PivotLayout::Compact, /*subtotal_top=*/false, {SubtotalFn::Sum}, ExcelLocale::kNlNL));
  EXPECT_NE(std::find(nl.begin(), nl.end(), "Som East|500|5"), nl.end());
  const std::vector<std::string> zh = body_rows(
      layout_custom_subtotals(PivotLayout::Compact, /*subtotal_top=*/false, {SubtotalFn::Sum}, ExcelLocale::kZhCN));
  EXPECT_NE(std::find(zh.begin(), zh.end(), "East 求和|500|5"), zh.end());
  const std::vector<std::string> en = body_rows(
      layout_custom_subtotals(PivotLayout::Compact, /*subtotal_top=*/false, {SubtotalFn::StdDevP}, ExcelLocale::kEnUS));
  EXPECT_NE(std::find(en.begin(), en.end(), "East StdDevp|0|0"), en.end());
}

TEST(PivotLayout, SingleCustomFunctionAtTopHeadsTheGroupRow) {
  const PivotCells cells = layout_custom_subtotals(PivotLayout::Compact, /*subtotal_top=*/true, {SubtotalFn::Max});
  EXPECT_EQ(body_rows(cells), (std::vector<std::string>{"East|500|5", "A|500|5", "North|200|2", "A|100|1", "B|200|2",
                                                        "South|400|4", "A|300|3", "B|400|4", "総計|1500|15"}));
}

TEST(PivotLayout, TabularSingleCustomFunctionAtTopStillGetsABottomRow) {
  const PivotCells cells = layout_custom_subtotals(PivotLayout::Tabular, /*subtotal_top=*/true, {SubtotalFn::Max});
  EXPECT_EQ(body_rows(cells), (std::vector<std::string>{"East|A|500|5", "East 最大||500|5", "North|A|100|1", "|B|200|2",
                                                        "North 最大||200|2", "South|A|300|3", "|B|400|4",
                                                        "South 最大||400|4", "総計||1500|15"}));
}

TEST(PivotLayout, CustomFunctionRowsFollowTheFixedFunctionOrder) {
  const PivotCells cells = layout_custom_subtotals(PivotLayout::Compact, /*subtotal_top=*/true,
                                                   {SubtotalFn::Max, SubtotalFn::Min, SubtotalFn::Average});
  std::vector<std::string> labels;
  for (const std::string& row : body_rows(cells)) {
    labels.push_back(row.substr(0, row.find('|')));
  }
  EXPECT_EQ(labels, (std::vector<std::string>{"East", "A", "East 平均", "East 最大", "East 最小", "North", "A", "B",
                                              "North 平均", "North 最大", "North 最小", "South", "A", "B", "South 平均",
                                              "South 最大", "South 最小", "総計"}));
}

}  // namespace
}  // namespace formulon::pivot
