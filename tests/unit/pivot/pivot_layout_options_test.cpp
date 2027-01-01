// Report options in the layout projection: the grand-total caption, blank
// rows after item blocks, repeated (filled-down) labels, collapsed items,
// number-formatted item labels, the display options (headers, drop zones,
// error and missing captions, indent, merged labels), cell roles, and the
// item path behind a value cell.

#include <cstddef>
#include <cstdint>
#include <map>
#include <memory>
#include <optional>
#include <sstream>
#include <string>
#include <utility>
#include <vector>

#include "excel_profile.h"
#include "gtest/gtest.h"
#include "pivot/pivot_cache.h"
#include "pivot/pivot_evaluator.h"
#include "pivot/pivot_index.h"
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
using layout_test::build_missing_outer_item_report;
using layout_test::build_table;
using layout_test::ja_jp_layout_options;
using layout_test::owned_text;

constexpr std::uint32_t kCacheId = 7;

PivotCache build_region_product_cache() {
  PivotCache cache;
  cache.set_cache_id(kCacheId);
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
  add("North", "A", 100.0, 1.0);
  add("North", "B", 200.0, 2.0);
  add("South", "A", 300.0, 3.0);
  add("South", "B", 400.0, 4.0);
  add("East", "A", 500.0, 5.0);
  return cache;
}

/// Region (and Product, unless `single_row_field`) on the rows, Sum of Amt and
/// Sum of Qty on the columns, anchored at A3.
PivotTable build_region_product_table(PivotLayout layout, bool single_row_field = false) {
  PivotTable table;
  table.set_name("PivotTable1");
  table.set_pivot_cache_id(kCacheId);
  table.set_anchor(2, 0, 1, 1);
  for (const char* name : {"Region", "Product", "Amt", "Qty"}) {
    PivotField field;
    field.source_name = name;
    field.axis = PivotAxis::None;
    table.mutable_fields().push_back(std::move(field));
  }
  table.mutable_fields()[0].axis = PivotAxis::Row;
  table.mutable_fields()[2].axis = PivotAxis::Value;
  table.mutable_fields()[3].axis = PivotAxis::Value;
  for (const char* name : {"East", "North", "South"}) {
    PivotItem item;
    item.name = name;
    table.mutable_fields()[0].items.push_back(std::move(item));
  }
  if (single_row_field) {
    table.mutable_row_field_order() = {0};
  } else {
    table.mutable_fields()[1].axis = PivotAxis::Row;
    table.mutable_row_field_order() = {0, 1};
  }
  for (const auto& [name, field_index] :
       {std::pair<const char*, std::uint32_t>{"Sum of Amt", 2U}, {"Sum of Qty", 3U}}) {
    PivotDataField data;
    data.name = name;
    data.field_index = field_index;
    data.aggregation = Aggregation::Sum;
    table.mutable_data_fields().push_back(std::move(data));
  }
  table.set_layout(layout);
  return table;
}

std::string CellText(const Value& v) {
  if (v.is_text()) {
    return std::string(v.as_text());
  }
  if (v.is_number()) {
    std::ostringstream os;
    os << v.as_number();
    return os.str();
  }
  return v.is_blank() ? std::string() : std::string("?");
}

/// The projected grid, one `|`-joined line per row.
std::vector<std::string> Grid(const PivotCells& cells) {
  std::vector<std::vector<std::string>> grid(cells.rows, std::vector<std::string>(cells.cols));
  for (const PivotCell& cell : cells.cells) {
    const std::uint32_t r = cell.row - cells.top;
    const std::uint32_t c = cell.col - cells.left;
    if (r < cells.rows && c < cells.cols) {
      grid[r][c] = CellText(cell.value);
    }
  }
  std::vector<std::string> lines;
  for (const std::vector<std::string>& row : grid) {
    std::string line;
    for (std::size_t c = 0; c < row.size(); ++c) {
      line += (c == 0 ? "" : "|") + row[c];
    }
    lines.push_back(std::move(line));
  }
  return lines;
}

std::vector<std::string> RenderGrid(const PivotTable& table, const PivotCache& cache) {
  const PivotLayoutOptions options = ja_jp_layout_options();
  auto result_or = evaluate(table, cache, options);
  EXPECT_TRUE(static_cast<bool>(result_or)) << result_or.error().message();
  if (!result_or) {
    return {};
  }
  auto cells_or = layout(table, result_or.value(), options);
  EXPECT_TRUE(static_cast<bool>(cells_or)) << cells_or.error().message() << " " << cells_or.error().context();
  return cells_or ? Grid(cells_or.value()) : std::vector<std::string>{};
}

// "集計" / "総計".
#define SUBTOTAL " \xE9\x9B\x86\xE8\xA8\x88"
#define TOTAL "\xE7\xB7\x8F\xE8\xA8\x88"
#define ROW_LABELS "\xE8\xA1\x8C\xE3\x83\xA9\xE3\x83\x99\xE3\x83\xAB"
#define COL_LABELS "\xE5\x88\x97\xE3\x83\xA9\xE3\x83\x99\xE3\x83\xAB"

const std::vector<std::string> kTabular = {
    "Region|Product|Sum of Amt|Sum of Qty",
    "East|A|500|5",
    "East" SUBTOTAL "||500|5",
    "North|A|100|1",
    "|B|200|2",
    "North" SUBTOTAL "||300|3",
    "South|A|300|3",
    "|B|400|4",
    "South" SUBTOTAL "||700|7",
    TOTAL "||1500|15",
};

const std::vector<std::string> kOutline = {
    "Region|Product|Sum of Amt|Sum of Qty",
    "East||500|5",
    "|A|500|5",
    "North||300|3",
    "|A|100|1",
    "|B|200|2",
    "South||700|7",
    "|A|300|3",
    "|B|400|4",
    TOTAL "||1500|15",
};

const std::vector<std::string> kCompactSingle = {
    ROW_LABELS "|Sum of Amt|Sum of Qty", "East|500|5", "North|300|3", "South|700|7", TOTAL "|1500|15",
};

TEST(PivotLayoutOptions, BaselineGridsMatchExcelDefaults) {
  const PivotCache cache = build_region_product_cache();
  EXPECT_EQ(RenderGrid(build_region_product_table(PivotLayout::Tabular), cache), kTabular);
  EXPECT_EQ(RenderGrid(build_region_product_table(PivotLayout::Outline), cache), kOutline);
  EXPECT_EQ(RenderGrid(build_region_product_table(PivotLayout::Compact, true), cache), kCompactSingle);
}

// ---------------------------------------------------------------------------
// Grand-total caption
// ---------------------------------------------------------------------------

TEST(PivotLayoutOptions, GrandTotalCaptionRenamesOnlyTheGrandTotalRow) {
  const PivotCache cache = build_region_product_cache();
  PivotTable table = build_region_product_table(PivotLayout::Tabular);
  table.set_grand_total_caption(std::string("TOTAL"));
  std::vector<std::string> expected = kTabular;
  expected.back() = "TOTAL||1500|15";
  EXPECT_EQ(RenderGrid(table, cache), expected);
}

TEST(PivotLayoutOptions, EmptyGrandTotalCaptionKeepsTheLocaleWord) {
  const PivotCache cache = build_region_product_cache();
  PivotTable table = build_region_product_table(PivotLayout::Tabular);
  table.set_grand_total_caption(std::string());
  EXPECT_EQ(RenderGrid(table, cache), kTabular);
}

TEST(PivotLayoutOptions, GrandTotalCaptionKeepsDataTotalLabels) {
  const PivotCache cache = build_region_product_cache();
  PivotTable table = build_region_product_table(PivotLayout::Compact, true);
  table.set_row_values_position(1);
  table.set_grand_total_caption(std::string("TOTAL"));
  const std::vector<std::string> expected = {
      ROW_LABELS "|", "East|", "Sum of Amt|500", "Sum of Qty|5", "North|", "Sum of Amt|300", "Sum of Qty|3", "South|",
      "Sum of Amt|700", "Sum of Qty|7",
      // "全体の Sum of Amt" / "全体の Sum of Qty".
      "\xE5\x85\xA8\xE4\xBD\x93\xE3\x81\xAE Sum of Amt|1500", "\xE5\x85\xA8\xE4\xBD\x93\xE3\x81\xAE Sum of Qty|15"};
  PivotLayoutOptions options = ja_jp_layout_options();
  options.data_total_prefix = "\xE5\x85\xA8\xE4\xBD\x93\xE3\x81\xAE ";
  auto result_or = evaluate(table, cache, options);
  ASSERT_TRUE(static_cast<bool>(result_or)) << result_or.error().message();
  auto cells_or = layout(table, result_or.value(), options);
  ASSERT_TRUE(static_cast<bool>(cells_or)) << cells_or.error().message();
  EXPECT_EQ(Grid(cells_or.value()), expected);
}

// An empty or blank data-field caption is drawn as given: its header carries no
// text and its grand-total label is the locale's data-total affixes around it.
TEST(PivotLayoutOptions, EmptyDataFieldCaptionKeepsTheDataTotalAffixes) {
  const PivotCache cache = build_region_product_cache();
  PivotTable table = build_region_product_table(PivotLayout::Compact, true);
  table.set_row_values_position(1);
  table.mutable_data_fields()[0].name.clear();
  table.mutable_data_fields()[1].name = " ";
  for (std::uint8_t l = 0; l <= static_cast<std::uint8_t>(ExcelLocale::kNlNL); ++l) {
    const PivotLayoutOptions options =
        pivot_layout_options_for(ExcelProfile{ExcelHost::kMac365, ExcelLocale(l)}, TextIndexUnit::kCodePoints);
    auto result_or = evaluate(table, cache, options);
    ASSERT_TRUE(static_cast<bool>(result_or)) << result_or.error().message();
    auto cells_or = layout(table, result_or.value(), options);
    ASSERT_TRUE(static_cast<bool>(cells_or)) << cells_or.error().message();
    const std::vector<std::string> grid = Grid(cells_or.value());
    ASSERT_EQ(grid.size(), 12U) << int(l);
    EXPECT_EQ(grid[2], "|500") << int(l);
    EXPECT_EQ(grid[3], " |5") << int(l);
    EXPECT_EQ(grid[10], options.data_total_prefix + options.data_total_suffix + "|1500") << int(l);
    EXPECT_EQ(grid[11], options.data_total_prefix + " " + options.data_total_suffix + "|15") << int(l);
  }
  // "全体の " / "全体の  ".
  const PivotLayoutOptions ja =
      pivot_layout_options_for(ExcelProfile{ExcelHost::kMac365, ExcelLocale::kJaJP}, TextIndexUnit::kCodePoints);
  EXPECT_EQ(ja.data_total_prefix + ja.data_total_suffix, "\xE5\x85\xA8\xE4\xBD\x93\xE3\x81\xAE ");
}

TEST(PivotLayoutOptions, GrandTotalCaptionRenamesTheGrandTotalColumn) {
  PivotCache cache = build_basic_cache();
  PivotTable table = build_table({0}, {1});
  table.set_grand_total_caption(std::string("ALL"));
  const PivotLayoutOptions options = ja_jp_layout_options();
  auto result_or = evaluate(table, cache, options);
  ASSERT_TRUE(static_cast<bool>(result_or)) << result_or.error().message();
  auto cells_or = layout(table, result_or.value(), options);
  ASSERT_TRUE(static_cast<bool>(cells_or)) << cells_or.error().message();
  const std::vector<std::string> grid = Grid(cells_or.value());
  ASSERT_GE(grid.size(), 2U);
  EXPECT_EQ(grid[1], ROW_LABELS "|Gadget|Widget|ALL");
  EXPECT_EQ(grid.back().substr(0, 4), "ALL|");
}

// ---------------------------------------------------------------------------
// Blank rows
// ---------------------------------------------------------------------------

TEST(PivotLayoutOptions, BlankRowFollowsEachOuterBlockInTabular) {
  const PivotCache cache = build_region_product_cache();
  PivotTable table = build_region_product_table(PivotLayout::Tabular);
  table.mutable_fields()[0].insert_blank_row = true;
  const std::vector<std::string> expected = {
      "Region|Product|Sum of Amt|Sum of Qty",
      "East|A|500|5",
      "East" SUBTOTAL "||500|5",
      "|||",
      "North|A|100|1",
      "|B|200|2",
      "North" SUBTOTAL "||300|3",
      "|||",
      "South|A|300|3",
      "|B|400|4",
      "South" SUBTOTAL "||700|7",
      "|||",
      TOTAL "||1500|15",
  };
  EXPECT_EQ(RenderGrid(table, cache), expected);
}

TEST(PivotLayoutOptions, BlankRowFollowsEachOuterBlockInOutline) {
  const PivotCache cache = build_region_product_cache();
  PivotTable table = build_region_product_table(PivotLayout::Outline);
  table.mutable_fields()[0].insert_blank_row = true;
  const std::vector<std::string> expected = {
      "Region|Product|Sum of Amt|Sum of Qty",
      "East||500|5",
      "|A|500|5",
      "|||",
      "North||300|3",
      "|A|100|1",
      "|B|200|2",
      "|||",
      "South||700|7",
      "|A|300|3",
      "|B|400|4",
      "|||",
      TOTAL "||1500|15",
  };
  EXPECT_EQ(RenderGrid(table, cache), expected);
}

TEST(PivotLayoutOptions, BlankRowIsIgnoredOnTheInnermostField) {
  const PivotCache cache = build_region_product_cache();
  PivotTable single = build_region_product_table(PivotLayout::Compact, true);
  single.mutable_fields()[0].insert_blank_row = true;
  EXPECT_EQ(RenderGrid(single, cache), kCompactSingle);

  PivotTable inner = build_region_product_table(PivotLayout::Tabular);
  inner.mutable_fields()[1].insert_blank_row = true;
  EXPECT_EQ(RenderGrid(inner, cache), kTabular);
}

TEST(PivotLayoutOptions, BlankRowCellsAreBlankKind) {
  const PivotCache cache = build_region_product_cache();
  PivotTable table = build_region_product_table(PivotLayout::Tabular);
  table.mutable_fields()[0].insert_blank_row = true;
  const PivotLayoutOptions options = ja_jp_layout_options();
  auto result_or = evaluate(table, cache, options);
  ASSERT_TRUE(static_cast<bool>(result_or)) << result_or.error().message();
  auto cells_or = layout(table, result_or.value(), options);
  ASSERT_TRUE(static_cast<bool>(cells_or)) << cells_or.error().message();
  // A3 header, then East A and East 集計: the blank row is row 6 (0-based 5).
  for (std::uint32_t col = 0; col < 4; ++col) {
    const PivotCell* cell = layout_test::find_cell(cells_or.value(), 5, col);
    ASSERT_NE(cell, nullptr) << col;
    EXPECT_EQ(cell->kind, PivotCellKind::Blank) << col;
  }
}

TEST(PivotLayoutOptions, TabularShowsAnInnerLabelUnderANewOuterItem) {
  const PivotCache cache = build_region_product_cache();
  PivotTable table = build_region_product_table(PivotLayout::Tabular);
  table.mutable_fields()[3].axis = PivotAxis::Row;
  table.mutable_row_field_order() = {0, 1, 3};
  table.mutable_data_fields().pop_back();
  const std::vector<std::string> expected = {
      "Region|Product|Qty|Sum of Amt",
      "East|A|5|500",
      "|A" SUBTOTAL "||500",
      "East" SUBTOTAL "|||500",
      "North|A|1|100",
      "|A" SUBTOTAL "||100",
      "|B|2|200",
      "|B" SUBTOTAL "||200",
      "North" SUBTOTAL "|||300",
      "South|A|3|300",
      "|A" SUBTOTAL "||300",
      "|B|4|400",
      "|B" SUBTOTAL "||400",
      "South" SUBTOTAL "|||700",
      TOTAL "|||1500",
  };
  EXPECT_EQ(RenderGrid(table, cache), expected);
}

// ---------------------------------------------------------------------------
// Repeated labels
// ---------------------------------------------------------------------------

TEST(PivotLayoutOptions, FillDownRepeatsTheOuterLabelInTabular) {
  const PivotCache cache = build_region_product_cache();
  PivotTable table = build_region_product_table(PivotLayout::Tabular);
  table.mutable_fields()[0].fill_down_labels = true;
  std::vector<std::string> expected = kTabular;
  expected[4] = "North|B|200|2";
  expected[7] = "South|B|400|4";
  EXPECT_EQ(RenderGrid(table, cache), expected);
}

TEST(PivotLayoutOptions, FillDownRepeatsTheOuterLabelInOutline) {
  const PivotCache cache = build_region_product_cache();
  PivotTable table = build_region_product_table(PivotLayout::Outline);
  table.mutable_fields()[0].fill_down_labels = true;
  const std::vector<std::string> expected = {
      "Region|Product|Sum of Amt|Sum of Qty",
      "East||500|5",
      "East|A|500|5",
      "North||300|3",
      "North|A|100|1",
      "North|B|200|2",
      "South||700|7",
      "South|A|300|3",
      "South|B|400|4",
      TOTAL "||1500|15",
  };
  EXPECT_EQ(RenderGrid(table, cache), expected);
}

TEST(PivotLayoutOptions, FillDownIsIgnoredInCompact) {
  const PivotCache cache = build_region_product_cache();
  PivotTable table = build_region_product_table(PivotLayout::Compact, true);
  table.mutable_fields()[0].fill_down_labels = true;
  EXPECT_EQ(RenderGrid(table, cache), kCompactSingle);
}

// ---------------------------------------------------------------------------
// Collapsed items
// ---------------------------------------------------------------------------

void CollapseItem(PivotTable& table, std::size_t item) {
  table.mutable_fields()[0].items[item].show_detail = false;
}

TEST(PivotLayoutOptions, CollapsedItemInTabularIsOneTotalRow) {
  const PivotCache cache = build_region_product_cache();
  PivotTable table = build_region_product_table(PivotLayout::Tabular);
  CollapseItem(table, 0);
  const std::vector<std::string> expected = {
      "Region|Product|Sum of Amt|Sum of Qty",
      "East||500|5",
      "North|A|100|1",
      "|B|200|2",
      "North" SUBTOTAL "||300|3",
      "South|A|300|3",
      "|B|400|4",
      "South" SUBTOTAL "||700|7",
      TOTAL "||1500|15",
  };
  EXPECT_EQ(RenderGrid(table, cache), expected);
}

TEST(PivotLayoutOptions, CollapsedItemInOutlineKeepsOnlyItsHeaderRow) {
  const PivotCache cache = build_region_product_cache();
  PivotTable table = build_region_product_table(PivotLayout::Outline);
  CollapseItem(table, 0);
  std::vector<std::string> expected = kOutline;
  expected.erase(expected.begin() + 2);
  EXPECT_EQ(RenderGrid(table, cache), expected);
}

// Items bound by cache index alone, as a pivot built or refreshed through the API lists them, collapse too.
TEST(PivotLayoutOptions, CollapsedItemBoundOnlyByItsCacheIndex) {
  PivotCache cache = build_region_product_cache();
  for (const char* region : {"East", "North", "South"}) {
    cache.mutable_fields()[0].shared_items.push_back(owned_text(cache, region));
  }
  PivotTable table = build_region_product_table(PivotLayout::Compact);
  for (std::uint32_t i = 0; i < 3U; ++i) {
    PivotItem& item = table.mutable_fields()[0].items[i];
    item.name.clear();
    item.has_cache_index = true;
    item.cache_index = i;
  }
  std::vector<std::string> expected = RenderGrid(table, cache);
  ASSERT_EQ(expected[1].rfind("East|", 0), 0U);
  expected.erase(expected.begin() + 2);
  CollapseItem(table, 0);
  EXPECT_EQ(RenderGrid(table, cache), expected);
}

TEST(PivotLayoutOptions, CollapsedItemOnTheInnermostFieldIsIgnored) {
  const PivotCache cache = build_region_product_cache();
  PivotTable table = build_region_product_table(PivotLayout::Compact, true);
  CollapseItem(table, 0);
  EXPECT_EQ(RenderGrid(table, cache), kCompactSingle);
}

TEST(PivotLayoutOptions, CollapsedFieldShowsOnlyItsItems) {
  const PivotCache cache = build_region_product_cache();
  PivotTable table = build_region_product_table(PivotLayout::Outline);
  for (std::size_t i = 0; i < 3; ++i) {
    CollapseItem(table, i);
  }
  table.mutable_fields()[0].marker_items.push_back(
      PivotMarkerItem{"<item t=\"default\" sd=\"0\"/>", "default", 3, false});
  const std::vector<std::string> expected = {
      "Region|Product|Sum of Amt|Sum of Qty", "East||500|5", "North||300|3", "South||700|7", TOTAL "||1500|15",
  };
  EXPECT_EQ(RenderGrid(table, cache), expected);
}

// ---------------------------------------------------------------------------
// Number-formatted item labels
// ---------------------------------------------------------------------------

TEST(PivotLayoutOptions, LabelCellCarriesTheItemNumberFormat) {
  PivotCache cache;
  cache.set_cache_id(kCacheId);
  cache.mutable_fields().push_back(PivotCacheField{"Date", {}});
  cache.mutable_fields().push_back(PivotCacheField{"Amt", {}});
  cache.mutable_fields()[0].num_fmt_id = 14;
  for (const double serial : {45306.0, 45316.0}) {
    PivotCacheRecord rec;
    rec.cells.push_back(Value::number(serial));
    rec.cells.push_back(Value::number(10.0));
    cache.mutable_records().push_back(std::move(rec));
  }
  PivotTable table;
  table.set_pivot_cache_id(kCacheId);
  table.set_anchor(2, 0, 1, 1);
  PivotField date;
  date.source_name = "Date";
  date.axis = PivotAxis::Row;
  PivotField amt;
  amt.source_name = "Amt";
  amt.axis = PivotAxis::Value;
  table.mutable_fields().push_back(std::move(date));
  table.mutable_fields().push_back(std::move(amt));
  table.mutable_row_field_order() = {0};
  PivotDataField sum;
  sum.name = "Sum of Amt";
  sum.field_index = 1;
  sum.aggregation = Aggregation::Sum;
  table.mutable_data_fields().push_back(std::move(sum));

  const PivotLayoutOptions options = ja_jp_layout_options();
  auto result_or = evaluate(table, cache, options);
  ASSERT_TRUE(static_cast<bool>(result_or)) << result_or.error().message();
  const PivotResult& result = result_or.value();
  ASSERT_EQ(result.rows.size(), 2U);
  ASSERT_FALSE(result.rows[0].number_format.empty());
  auto cells_or = layout(table, result, options);
  ASSERT_TRUE(static_cast<bool>(cells_or)) << cells_or.error().message();
  for (std::uint32_t i = 0; i < 2; ++i) {
    const PivotCell* label = layout_test::find_cell(cells_or.value(), 3 + i, 0);
    ASSERT_NE(label, nullptr) << i;
    ASSERT_TRUE(label->value.is_text()) << i;
    EXPECT_EQ(label->value.as_text(), result.rows[i].label) << i;
    EXPECT_EQ(label->number_format, result.rows[i].number_format) << i;
  }
  // The grand total label is not an item.
  const PivotCell* total = layout_test::find_cell(cells_or.value(), 5, 0);
  ASSERT_NE(total, nullptr);
  EXPECT_TRUE(total->number_format.empty());
}

// ---------------------------------------------------------------------------
// Display options
// ---------------------------------------------------------------------------

PivotCells ProjectCells(const PivotTable& table, const PivotCache& cache) {
  const PivotLayoutOptions options = ja_jp_layout_options();
  auto result_or = evaluate(table, cache, options);
  EXPECT_TRUE(static_cast<bool>(result_or)) << result_or.error().message();
  if (!result_or) {
    return {};
  }
  auto cells_or = layout(table, result_or.value(), options);
  EXPECT_TRUE(static_cast<bool>(cells_or)) << cells_or.error().message();
  return cells_or ? std::move(cells_or.value()) : PivotCells{};
}

// An item label with inner-field items reports whether it is collapsed; an innermost label, a data caption, a
// subtotal or a total reports nothing.
void ExpectExpansionStates(const PivotCells& cells) {
  const std::map<std::string, std::optional<bool>> expected = {{"East", true}, {"North", false}, {"South", false}};
  std::size_t labelled = 0;
  for (const PivotCell& cell : cells.cells) {
    if (!cell.value.is_text()) {
      EXPECT_FALSE(cell.collapsed.has_value()) << cell.row << "," << cell.col;
      continue;
    }
    const std::string text(cell.value.as_text());
    const auto it = expected.find(text);
    SCOPED_TRACE(text);
    if (it != expected.end()) {
      EXPECT_EQ(cell.collapsed, it->second);
      ++labelled;
    } else {
      EXPECT_FALSE(cell.collapsed.has_value());
    }
  }
  EXPECT_GE(labelled, 3U);
}

TEST(PivotLayoutOptions, ItemLabelsReportTheirExpandCollapseState) {
  const PivotCache cache = build_region_product_cache();
  for (const PivotLayout form : {PivotLayout::Compact, PivotLayout::Outline, PivotLayout::Tabular}) {
    SCOPED_TRACE(static_cast<int>(form));
    PivotTable table = build_region_product_table(form);
    CollapseItem(table, 0);
    ExpectExpansionStates(ProjectCells(table, cache));
  }
  // On the columns, with the Values level below the collapsed item.
  PivotTable columns = build_region_product_table(PivotLayout::Compact);
  columns.mutable_fields()[0].axis = PivotAxis::Col;
  columns.mutable_fields()[1].axis = PivotAxis::Col;
  columns.mutable_col_field_order() = columns.row_field_order();
  columns.mutable_row_field_order().clear();
  CollapseItem(columns, 0);
  ExpectExpansionStates(ProjectCells(columns, cache));
}

// A collapsed bound item collapses the node of the value it binds to: of the number 1 and the text "1", only the text.
TEST(PivotLayoutOptions, ACollapsedBoundItemCollapsesOnlyTheNodeOfItsValue) {
  PivotCache cache;
  cache.set_cache_id(kCacheId);
  PivotCacheField key;
  key.name = "Key";
  key.shared_items = {Value::number(1.0), owned_text(cache, "1")};
  cache.mutable_fields().push_back(std::move(key));
  cache.mutable_fields().push_back(PivotCacheField{"Sub", {}});
  cache.mutable_fields().push_back(PivotCacheField{"Amt", {}});
  for (std::uint32_t k = 0; k < 2U; ++k) {
    PivotCacheRecord rec;
    rec.cells = {Value::number(k), owned_text(cache, "x"), Value::number(1.0)};
    rec.cell_is_index = {true, false, false};
    cache.mutable_records().push_back(std::move(rec));
  }
  PivotTable table;
  table.set_pivot_cache_id(kCacheId);
  table.set_anchor(2, 0, 1, 1);
  for (const char* name : {"Key", "Sub", "Amt"}) {
    PivotField field;
    field.source_name = name;
    table.mutable_fields().push_back(std::move(field));
  }
  table.mutable_fields()[0].axis = PivotAxis::Row;
  table.mutable_fields()[1].axis = PivotAxis::Row;
  table.mutable_fields()[2].axis = PivotAxis::Value;
  for (std::uint32_t k = 0; k < 2U; ++k) {
    PivotItem item;
    item.has_cache_index = true;
    item.cache_index = k;
    item.show_detail = k == 0U;
    table.mutable_fields()[0].items.push_back(std::move(item));
  }
  resolve_pivot_names(table, cache);
  table.mutable_row_field_order() = {0, 1};
  PivotDataField sum;
  sum.name = "Sum of Amt";
  sum.field_index = 2;
  sum.aggregation = Aggregation::Sum;
  table.mutable_data_fields().push_back(std::move(sum));
  table.set_layout(PivotLayout::Outline);

  std::optional<bool> number_collapsed;
  std::optional<bool> text_collapsed;
  // Both items draw the label "1"; only the number item's cell carries an item value.
  for (const PivotCell& cell : ProjectCells(table, cache).cells) {
    if (!cell.collapsed.has_value() || !cell.value.is_text() || cell.value.as_text() != "1") {
      continue;
    }
    if (cell.item_value.has_value() && cell.item_value->is_number() && cell.item_value->as_number() == 1.0) {
      number_collapsed = cell.collapsed;
    } else if (!cell.item_value.has_value()) {
      text_collapsed = cell.collapsed;
    }
  }
  EXPECT_EQ(number_collapsed, std::optional<bool>(false));
  EXPECT_EQ(text_collapsed, std::optional<bool>(true));
}

// Rows Region, Values, Product, Size with the last Product item collapsed: no data field's group row reports
// the expanded Region as collapsed.
TEST(PivotLayoutOptions, CollapsedInnerItemDoesNotCollapseTheNextDataFieldGroup) {
  PivotCache cache;
  cache.set_cache_id(kCacheId);
  for (const char* name : {"Region", "Product", "Size", "Amt", "Qty"}) {
    cache.mutable_fields().push_back(PivotCacheField{name, {}});
  }
  for (const char* region : {"North", "South"}) {
    for (const char* product : {"A", "B"}) {
      PivotCacheRecord rec;
      rec.cells.push_back(owned_text(cache, region));
      rec.cells.push_back(owned_text(cache, product));
      rec.cells.push_back(owned_text(cache, "S"));
      rec.cells.push_back(Value::number(1.0));
      rec.cells.push_back(Value::number(2.0));
      cache.mutable_records().push_back(std::move(rec));
    }
  }
  PivotTable table;
  table.set_name("PivotTable1");
  table.set_pivot_cache_id(kCacheId);
  table.set_anchor(2, 0, 1, 1);
  for (const char* name : {"Region", "Product", "Size", "Amt", "Qty"}) {
    PivotField field;
    field.source_name = name;
    field.axis = PivotAxis::None;
    table.mutable_fields().push_back(std::move(field));
  }
  for (std::size_t i = 0; i < 3U; ++i) {
    table.mutable_fields()[i].axis = PivotAxis::Row;
  }
  table.mutable_fields()[3].axis = PivotAxis::Value;
  table.mutable_fields()[4].axis = PivotAxis::Value;
  table.mutable_fields()[0].fill_down_labels = true;
  for (const char* name : {"North", "South"}) {
    PivotItem item;
    item.name = name;
    table.mutable_fields()[0].items.push_back(std::move(item));
  }
  for (const char* name : {"A", "B"}) {
    PivotItem item;
    item.name = name;
    table.mutable_fields()[1].items.push_back(std::move(item));
  }
  table.mutable_fields()[1].items[1].show_detail = false;
  table.mutable_row_field_order() = {0, 1, 2};
  table.set_row_values_position(1);
  for (const auto& [name, field_index] :
       {std::pair<const char*, std::uint32_t>{"Sum of Amt", 3U}, {"Sum of Qty", 4U}}) {
    PivotDataField data;
    data.name = name;
    data.field_index = field_index;
    data.aggregation = Aggregation::Sum;
    table.mutable_data_fields().push_back(std::move(data));
  }
  table.set_layout(PivotLayout::Outline);

  std::size_t regions = 0;
  for (const PivotCell& cell : ProjectCells(table, cache).cells) {
    if (cell.value.is_text() && (cell.value.as_text() == "North" || cell.value.as_text() == "South")) {
      EXPECT_EQ(cell.collapsed, std::optional<bool>(false)) << cell.row << "," << cell.col;
      ++regions;
    }
  }
  EXPECT_GE(regions, 4U);
}

TEST(PivotLayoutOptions, NumberAndDateItemsCarryTheirValue) {
  PivotCache cache;
  cache.set_cache_id(kCacheId);
  for (const char* name : {"Code", "Date", "Amt"}) {
    cache.mutable_fields().push_back(PivotCacheField{name, {}});
  }
  cache.mutable_fields()[1].num_fmt_id = 14;
  for (const auto& [code, serial] : {std::pair<double, double>{1.0, 45306.0}, {2.0, 45316.0}}) {
    PivotCacheRecord rec;
    rec.cells.push_back(Value::number(code));
    rec.cells.push_back(Value::number(serial));
    rec.cells.push_back(Value::number(10.0));
    cache.mutable_records().push_back(std::move(rec));
  }
  PivotTable table;
  table.set_pivot_cache_id(kCacheId);
  table.set_anchor(2, 0, 1, 1);
  for (const char* name : {"Code", "Date", "Amt"}) {
    PivotField field;
    field.source_name = name;
    field.axis = PivotAxis::Row;
    table.mutable_fields().push_back(std::move(field));
  }
  table.mutable_fields()[2].axis = PivotAxis::Value;
  table.mutable_row_field_order() = {0, 1};
  PivotDataField sum;
  sum.name = "Sum of Amt";
  sum.field_index = 2;
  sum.aggregation = Aggregation::Sum;
  table.mutable_data_fields().push_back(std::move(sum));

  const PivotCells cells = ProjectCells(table, cache);
  std::vector<double> items;
  for (const PivotCell& cell : cells.cells) {
    if (cell.role == PivotCellRole::RowItem) {
      ASSERT_TRUE(cell.item_value.has_value()) << cell.row;
      ASSERT_TRUE(cell.item_value->is_number()) << cell.row;
      items.push_back(cell.item_value->as_number());
    } else {
      EXPECT_FALSE(cell.item_value.has_value()) << cell.row << "," << cell.col;
    }
  }
  EXPECT_EQ(items, (std::vector<double>{1.0, 45306.0, 2.0, 45316.0}));

  // A text item keeps only its label.
  const PivotCells text =
      ProjectCells(build_region_product_table(PivotLayout::Compact, true), build_region_product_cache());
  for (const PivotCell& cell : text.cells) {
    EXPECT_FALSE(cell.item_value.has_value()) << cell.row << "," << cell.col;
  }
}

/// Region on the rows with the data fields below each item, Product on the columns.
PivotTable build_cross_table_values_on_rows() {
  PivotTable table = build_region_product_table(PivotLayout::Compact, true);
  table.mutable_fields()[1].axis = PivotAxis::Col;
  table.mutable_col_field_order() = {1};
  table.set_row_values_position(1);
  return table;
}

TEST(PivotLayoutOptions, HiddenHeadersDropTheColumnLabelsRow) {
  const PivotCache cache = build_region_product_cache();
  PivotTable table = build_cross_table_values_on_rows();
  const std::vector<std::string> shown = RenderGrid(table, cache);
  ASSERT_GE(shown.size(), 3U);
  EXPECT_EQ(shown[0], "|" COL_LABELS "||");
  EXPECT_EQ(shown[1], ROW_LABELS "|A|B|" TOTAL);
  table.set_show_headers(false);
  std::vector<std::string> expected(shown.begin() + 1, shown.end());
  expected[0] = "|A|B|" TOTAL;
  EXPECT_EQ(RenderGrid(table, cache), expected);
}

TEST(PivotLayoutOptions, HiddenHeadersKeepALoneDataFieldCaption) {
  const PivotCache cache = build_region_product_cache();
  PivotTable table = build_cross_table_values_on_rows();
  table.mutable_data_fields().pop_back();
  table.set_show_headers(false);
  const std::vector<std::string> grid = RenderGrid(table, cache);
  ASSERT_GE(grid.size(), 2U);
  EXPECT_EQ(grid[0], "Sum of Amt|||");
  EXPECT_EQ(grid[1], "|A|B|" TOTAL);
}

TEST(PivotLayoutOptions, HiddenHeadersBlankTabularFieldNames) {
  const PivotCache cache = build_region_product_cache();
  PivotTable table = build_region_product_table(PivotLayout::Tabular);
  table.set_show_headers(false);
  std::vector<std::string> expected = kTabular;
  expected[0] = "||Sum of Amt|Sum of Qty";
  EXPECT_EQ(RenderGrid(table, cache), expected);
}

TEST(PivotLayoutOptions, GridDropZonesAddARowWithoutColumnFields) {
  const PivotCache cache = build_region_product_cache();
  PivotTable table = build_region_product_table(PivotLayout::Compact, true);
  table.set_grid_drop_zones(true);
  std::vector<std::string> expected = kCompactSingle;
  expected.insert(expected.begin(), "|Values|");
  EXPECT_EQ(RenderGrid(table, cache), expected);
}

TEST(PivotLayoutOptions, GridDropZonesLeaveAColumnFieldReportAlone) {
  const PivotCache cache = build_region_product_cache();
  PivotTable table = build_cross_table_values_on_rows();
  const std::vector<std::string> base = RenderGrid(table, cache);
  table.set_grid_drop_zones(true);
  EXPECT_EQ(RenderGrid(table, cache), base);
}

TEST(PivotLayoutOptions, MissingCaptionDashIsWrittenAsZero) {
  const PivotCache cache = build_region_product_cache();
  PivotTable table = build_cross_table_values_on_rows();
  table.set_missing_caption(std::string("-"));
  const PivotCells cells = ProjectCells(table, cache);
  // Rows: 2 caption, 3 column items, 4 East, 5 East Sum of Amt; East has no B.
  const PivotCell* hole = layout_test::find_cell(cells, 5, 2);
  ASSERT_NE(hole, nullptr);
  ASSERT_TRUE(hole->value.is_number());
  EXPECT_EQ(hole->value.as_number(), 0.0);
  EXPECT_EQ(hole->role, PivotCellRole::DataValue);
  // The heading row of an item stays empty.
  for (std::uint32_t col = 1; col < 4; ++col) {
    const PivotCell* heading = layout_test::find_cell(cells, 4, col);
    ASSERT_NE(heading, nullptr) << col;
    EXPECT_TRUE(heading->value.is_blank()) << col;
    EXPECT_EQ(heading->role, PivotCellRole::DataValue) << col;
  }
}

TEST(PivotLayoutOptions, MissingCaptionTextFillsEmptyCellsWhateverShowMissingSays) {
  const PivotCache cache = build_region_product_cache();
  PivotTable table = build_cross_table_values_on_rows();
  table.set_missing_caption(std::string("N/A"));
  table.set_show_missing(false);
  const PivotCells cells = ProjectCells(table, cache);
  for (const std::uint32_t row : {5U, 6U}) {
    const PivotCell* hole = layout_test::find_cell(cells, row, 2);
    ASSERT_NE(hole, nullptr) << row;
    ASSERT_TRUE(hole->value.is_text()) << row;
    EXPECT_EQ(hole->value.as_text(), "N/A") << row;
  }
  const PivotCell* filled = layout_test::find_cell(cells, 5, 1);
  ASSERT_NE(filled, nullptr);
  ASSERT_TRUE(filled->value.is_number());
  EXPECT_EQ(filled->value.as_number(), 500.0);
}

/// Region rows, Product columns, sample variance of Amt: East's single record
/// gives #DIV/0!.
PivotTable build_variance_table() {
  PivotTable table = build_cross_table_values_on_rows();
  table.mutable_data_fields().pop_back();
  table.mutable_data_fields()[0].aggregation = Aggregation::Var;
  table.mutable_data_fields()[0].name = "Var of Amt";
  return table;
}

TEST(PivotLayoutOptions, ErrorCaptionReplacesErrorCellsOnlyWhileShown) {
  const PivotCache cache = build_region_product_cache();
  PivotTable table = build_variance_table();
  // Rows: 2 caption, 3 column items, 4 East; column 1 is item A.
  const PivotCells plain = ProjectCells(table, cache);
  const PivotCell* error = layout_test::find_cell(plain, 4, 1);
  ASSERT_NE(error, nullptr);
  ASSERT_TRUE(error->value.is_error());

  table.set_error_caption(std::string("ERR"));
  const PivotCells hidden = ProjectCells(table, cache);
  ASSERT_NE(layout_test::find_cell(hidden, 4, 1), nullptr);
  EXPECT_TRUE(layout_test::find_cell(hidden, 4, 1)->value.is_error());

  table.set_show_error(true);
  const PivotCells shown = ProjectCells(table, cache);
  const PivotCell* caption = layout_test::find_cell(shown, 4, 1);
  ASSERT_NE(caption, nullptr);
  ASSERT_TRUE(caption->value.is_text());
  EXPECT_EQ(caption->value.as_text(), "ERR");
  for (const PivotCell& cell : shown.cells) {
    EXPECT_FALSE(cell.value.is_error()) << cell.row << "," << cell.col;
  }

  table.set_error_caption(std::nullopt);
  const PivotCells blank = ProjectCells(table, cache);
  ASSERT_NE(layout_test::find_cell(blank, 4, 1), nullptr);
  EXPECT_TRUE(layout_test::find_cell(blank, 4, 1)->value.is_blank());
}

TEST(PivotLayoutOptions, CompactLabelIndentGrowsWithTheIndentOption) {
  const PivotCache cache = build_region_product_cache();
  PivotTable table = build_region_product_table(PivotLayout::Compact);
  // Rows: 2 header, 3 East, 4 A, ..., 11 grand total.
  for (const std::uint32_t indent : {0U, 1U, 2U}) {
    table.set_indent(indent);
    const PivotCells cells = ProjectCells(table, cache);
    const PivotCell* outer = layout_test::find_cell(cells, 3, 0);
    const PivotCell* inner = layout_test::find_cell(cells, 4, 0);
    const PivotCell* total = layout_test::find_cell(cells, 11, 0);
    ASSERT_NE(outer, nullptr);
    ASSERT_NE(inner, nullptr);
    ASSERT_NE(total, nullptr);
    EXPECT_EQ(outer->label_indent, std::optional<std::uint32_t>(0U)) << indent;
    EXPECT_EQ(inner->label_indent, std::optional<std::uint32_t>(indent + 1U)) << indent;
    EXPECT_EQ(total->label_indent, std::optional<std::uint32_t>(0U)) << indent;
  }
  const PivotCells tabular = ProjectCells(build_region_product_table(PivotLayout::Tabular), cache);
  for (const PivotCell& cell : tabular.cells) {
    EXPECT_FALSE(cell.label_indent.has_value()) << cell.row << "," << cell.col;
  }
}

std::vector<PivotRect> Merges(const PivotTable& table, const PivotCache& cache) {
  return ProjectCells(table, cache).merges;
}

TEST(PivotLayoutOptions, MergeItemInTabularMergesBlocksAndTotalLabels) {
  const PivotCache cache = build_region_product_cache();
  PivotTable table = build_region_product_table(PivotLayout::Tabular);
  EXPECT_TRUE(Merges(table, cache).empty());
  table.set_merge_item(true);
  // Rows: 3 East|A, 4 East 集計, 5-6 North, 7 North 集計, 8-9 South,
  // 10 South 集計, 11 総計.
  const std::vector<PivotRect> expected = {{4, 0, 4, 1}, {5, 0, 6, 0},   {7, 0, 7, 1},
                                           {8, 0, 9, 0}, {10, 0, 10, 1}, {11, 0, 11, 1}};
  EXPECT_EQ(Merges(table, cache), expected);
}

TEST(PivotLayoutOptions, MergeItemOutsideTabularMergesNothing) {
  const PivotCache cache = build_region_product_cache();
  for (const PivotLayout form : {PivotLayout::Outline, PivotLayout::Compact}) {
    PivotTable table = build_region_product_table(form);
    table.set_merge_item(true);
    EXPECT_TRUE(Merges(table, cache).empty());
  }
}

// ---------------------------------------------------------------------------
// Cell roles
// ---------------------------------------------------------------------------

PivotCellRole RoleAt(const PivotCells& cells, std::uint32_t row, std::uint32_t col) {
  const PivotCell* cell = layout_test::find_cell(cells, row, col);
  EXPECT_NE(cell, nullptr) << row << "," << col;
  return cell != nullptr ? cell->role : PivotCellRole::None;
}

TEST(PivotLayoutOptions, RolesOfACompactCrossTabWithAPageField) {
  const PivotCache cache = build_region_product_cache();
  PivotTable table = build_cross_table_values_on_rows();
  table.set_row_values_position(std::nullopt);
  table.mutable_data_fields().pop_back();
  table.mutable_fields()[3].axis = PivotAxis::Page;
  table.mutable_page_fields().push_back(PivotPageField{3, std::nullopt});
  const PivotCells cells = ProjectCells(table, cache);
  ASSERT_EQ(cells.top, 0U);
  // Row 0 page field, row 1 gap, row 2 caption row, row 3 column items,
  // rows 4-6 East / North / South, row 7 grand total.
  EXPECT_EQ(RoleAt(cells, 0, 0), PivotCellRole::PageCaption);
  EXPECT_EQ(RoleAt(cells, 0, 1), PivotCellRole::PageValue);
  EXPECT_EQ(RoleAt(cells, 1, 0), PivotCellRole::None);
  EXPECT_EQ(RoleAt(cells, 2, 0), PivotCellRole::FieldHeader);  // Sum of Amt
  EXPECT_EQ(RoleAt(cells, 2, 1), PivotCellRole::FieldHeader);  // 列ラベル
  EXPECT_EQ(RoleAt(cells, 2, 2), PivotCellRole::None);
  EXPECT_EQ(RoleAt(cells, 3, 0), PivotCellRole::FieldHeader);  // 行ラベル
  EXPECT_EQ(RoleAt(cells, 3, 1), PivotCellRole::ColItem);
  EXPECT_EQ(RoleAt(cells, 3, 3), PivotCellRole::GrandTotalLabel);
  EXPECT_EQ(RoleAt(cells, 4, 0), PivotCellRole::RowItem);
  EXPECT_EQ(RoleAt(cells, 4, 1), PivotCellRole::DataValue);
  EXPECT_EQ(RoleAt(cells, 4, 2), PivotCellRole::DataValue);  // East has no B
  EXPECT_EQ(RoleAt(cells, 4, 3), PivotCellRole::GrandTotalValue);
  EXPECT_EQ(RoleAt(cells, 7, 0), PivotCellRole::GrandTotalLabel);
  EXPECT_EQ(RoleAt(cells, 7, 1), PivotCellRole::GrandTotalValue);
}

TEST(PivotLayoutOptions, RolesOfATabularReportWithBlankRows) {
  const PivotCache cache = build_region_product_cache();
  PivotTable table = build_region_product_table(PivotLayout::Tabular);
  table.mutable_fields()[0].insert_blank_row = true;
  const PivotCells cells = ProjectCells(table, cache);
  // Rows: 2 header, 3 East|A, 4 East 集計, 5 blank, 6 North|A, 7 |B, ..., 14 総計.
  EXPECT_EQ(RoleAt(cells, 2, 0), PivotCellRole::FieldHeader);
  EXPECT_EQ(RoleAt(cells, 2, 1), PivotCellRole::FieldHeader);
  EXPECT_EQ(RoleAt(cells, 2, 2), PivotCellRole::DataHeader);
  EXPECT_EQ(RoleAt(cells, 3, 0), PivotCellRole::RowItem);
  EXPECT_EQ(RoleAt(cells, 3, 1), PivotCellRole::RowItem);
  EXPECT_EQ(RoleAt(cells, 3, 2), PivotCellRole::DataValue);
  EXPECT_EQ(RoleAt(cells, 4, 0), PivotCellRole::SubtotalLabel);
  EXPECT_EQ(RoleAt(cells, 4, 1), PivotCellRole::None);
  EXPECT_EQ(RoleAt(cells, 4, 2), PivotCellRole::SubtotalValue);
  EXPECT_EQ(RoleAt(cells, 5, 0), PivotCellRole::None);
  EXPECT_EQ(RoleAt(cells, 5, 2), PivotCellRole::DataValue);
  EXPECT_EQ(RoleAt(cells, 7, 0), PivotCellRole::None);  // North is not repeated
  EXPECT_EQ(RoleAt(cells, 7, 1), PivotCellRole::RowItem);
  EXPECT_EQ(RoleAt(cells, 14, 0), PivotCellRole::GrandTotalLabel);
  EXPECT_EQ(RoleAt(cells, 14, 1), PivotCellRole::None);
  EXPECT_EQ(RoleAt(cells, 14, 2), PivotCellRole::GrandTotalValue);
}

TEST(PivotLayoutOptions, RolesOfCompactRowsWithValuesAndBlankRows) {
  const PivotCache cache = build_region_product_cache();
  PivotTable values_on_rows = build_region_product_table(PivotLayout::Compact, true);
  values_on_rows.set_row_values_position(1);
  values_on_rows.set_indent(0);
  const PivotCells cells = ProjectCells(values_on_rows, cache);
  // Rows: 2 header, 3 East, 4 Sum of Amt, 5 Sum of Qty, ...
  EXPECT_EQ(RoleAt(cells, 2, 1), PivotCellRole::None);
  EXPECT_EQ(RoleAt(cells, 3, 0), PivotCellRole::RowItem);
  EXPECT_EQ(RoleAt(cells, 3, 1), PivotCellRole::DataValue);
  const PivotCell* data_label = layout_test::find_cell(cells, 4, 0);
  ASSERT_NE(data_label, nullptr);
  EXPECT_EQ(data_label->role, PivotCellRole::DataRowLabel);
  EXPECT_EQ(data_label->label_indent, std::optional<std::uint32_t>(1U));

  PivotTable blank_rows = build_region_product_table(PivotLayout::Compact);
  blank_rows.mutable_fields()[0].insert_blank_row = true;
  const PivotCells blanks = ProjectCells(blank_rows, cache);
  // Rows: 2 header, 3 East, 4 A, 5 blank.
  const PivotCell* blank_label = layout_test::find_cell(blanks, 5, 0);
  ASSERT_NE(blank_label, nullptr);
  EXPECT_EQ(blank_label->role, PivotCellRole::BlankRow);
  EXPECT_EQ(blank_label->label_indent, std::optional<std::uint32_t>(0U));
  EXPECT_EQ(RoleAt(blanks, 5, 1), PivotCellRole::DataValue);
}

// ---------------------------------------------------------------------------
// Item path of a value cell
// ---------------------------------------------------------------------------

/// `field:identity` per item, outermost first.
std::string Items(const std::vector<PivotItemRef>& items) {
  std::string out;
  for (const PivotItemRef& item : items) {
    out += (out.empty() ? "" : ",") + std::to_string(item.field_index) + ":" + CellText(item.identity) +
           (item.is_group_item ? "#" : "");
  }
  return out;
}

class PivotLayoutCellItemPathTest : public ::testing::Test {
 protected:
  void SetUp() override {
    cache_ = build_region_product_cache();
    table_ = build_region_product_table(PivotLayout::Tabular);
    table_.mutable_fields()[0].insert_blank_row = true;
    auto result_or = evaluate(table_, cache_, options_);
    ASSERT_TRUE(static_cast<bool>(result_or)) << result_or.error().message();
    result_ = std::move(result_or.value());
  }

  Expected<CellItemPath, Error> At(std::uint32_t row, std::uint32_t col) {
    return cell_item_path(table_, result_, options_, row, col);
  }

  // Grid rows (0-based sheet rows): 2 header, 3 East|A, 4 East 集計, 5 blank,
  // 6 North|A, 7 |B, 8 North 集計, 9 blank, 10 South|A, 11 |B, 12 South 集計,
  // 13 blank, 14 総計. Columns: 0 Region, 1 Product, 2 Sum of Amt, 3 Sum of Qty.
  PivotLayoutOptions options_ = ja_jp_layout_options();
  PivotCache cache_;
  PivotTable table_;
  PivotResult result_;
};

TEST_F(PivotLayoutCellItemPathTest, LeafCellListsEveryRowItem) {
  auto path_or = At(7, 2);
  ASSERT_TRUE(static_cast<bool>(path_or)) << path_or.error().message();
  EXPECT_EQ(path_or.value().kind, PivotCellKind::Data);
  EXPECT_EQ(Items(path_or.value().row_items), "0:North,1:B");
  EXPECT_TRUE(path_or.value().col_items.empty());

  auto qty_or = At(7, 3);
  ASSERT_TRUE(static_cast<bool>(qty_or)) << qty_or.error().message();
  EXPECT_EQ(Items(qty_or.value().row_items), "0:North,1:B");
}

TEST_F(PivotLayoutCellItemPathTest, SubtotalCellStopsAtItsField) {
  auto path_or = At(8, 3);
  ASSERT_TRUE(static_cast<bool>(path_or)) << path_or.error().message();
  EXPECT_EQ(path_or.value().kind, PivotCellKind::RowSubtotal);
  EXPECT_EQ(Items(path_or.value().row_items), "0:North");
}

TEST_F(PivotLayoutCellItemPathTest, GrandTotalCellListsNoItems) {
  auto path_or = At(14, 2);
  ASSERT_TRUE(static_cast<bool>(path_or)) << path_or.error().message();
  EXPECT_EQ(path_or.value().kind, PivotCellKind::GrandTotal);
  EXPECT_TRUE(path_or.value().row_items.empty());
  EXPECT_TRUE(path_or.value().col_items.empty());
}

TEST_F(PivotLayoutCellItemPathTest, CollapsedItemCellIsItsSubtotal) {
  table_.mutable_fields()[0].items[0].show_detail = false;
  // 3 East (collapsed), 4 blank, 5 North|A.
  auto path_or = At(3, 2);
  ASSERT_TRUE(static_cast<bool>(path_or)) << path_or.error().message();
  EXPECT_EQ(path_or.value().kind, PivotCellKind::RowSubtotal);
  EXPECT_EQ(Items(path_or.value().row_items), "0:East");
  auto next_or = At(5, 2);
  ASSERT_TRUE(static_cast<bool>(next_or)) << next_or.error().message();
  EXPECT_EQ(Items(next_or.value().row_items), "0:North,1:A");
}

TEST_F(PivotLayoutCellItemPathTest, NonValueCellsAreRejected) {
  for (const auto& [row, col] : std::vector<std::pair<std::uint32_t, std::uint32_t>>{
           {2, 2},   // header
           {7, 1},   // row label
           {5, 2},   // blank row
           {1, 2},   // above the report
           {15, 2},  // below the report
           {7, 4},   // right of the report
       }) {
    auto path_or = At(row, col);
    ASSERT_FALSE(static_cast<bool>(path_or)) << row << "," << col;
    EXPECT_EQ(path_or.error().code, FormulonErrorCode::kInvalidArgument) << row << "," << col;
  }
}

TEST(PivotLayoutCellItemPath, ColumnItemsAndTheTotalsStrip) {
  PivotCache cache = build_basic_cache();
  PivotTable table = build_table({0}, {1});
  const PivotLayoutOptions options = ja_jp_layout_options();
  auto result_or = evaluate(table, cache, options);
  ASSERT_TRUE(static_cast<bool>(result_or)) << result_or.error().message();
  auto cells_or = layout(table, result_or.value(), options);
  ASSERT_TRUE(static_cast<bool>(cells_or)) << cells_or.error().message();
  // Find the North row and the Widget / grand-total columns from the grid itself.
  std::uint32_t north_row = 0;
  std::uint32_t widget_col = 0;
  std::uint32_t total_col = 0;
  std::uint32_t total_row = 0;
  for (const PivotCell& cell : cells_or.value().cells) {
    if (!cell.value.is_text()) {
      continue;
    }
    const std::string text(cell.value.as_text());
    if (text == "North") {
      north_row = cell.row;
    } else if (text == "Widget") {
      widget_col = cell.col;
    } else if (text == TOTAL && cell.kind == PivotCellKind::Header) {
      total_col = cell.col;
    } else if (text == TOTAL) {
      total_row = cell.row;
    }
  }
  ASSERT_NE(north_row, 0U);
  ASSERT_NE(widget_col, 0U);
  ASSERT_NE(total_col, 0U);
  ASSERT_NE(total_row, 0U);

  auto leaf_or = cell_item_path(table, result_or.value(), options, north_row, widget_col);
  ASSERT_TRUE(static_cast<bool>(leaf_or)) << leaf_or.error().message();
  EXPECT_EQ(leaf_or.value().kind, PivotCellKind::Data);
  EXPECT_EQ(Items(leaf_or.value().row_items), "0:North");
  EXPECT_EQ(Items(leaf_or.value().col_items), "1:Widget");

  auto row_total_or = cell_item_path(table, result_or.value(), options, north_row, total_col);
  ASSERT_TRUE(static_cast<bool>(row_total_or)) << row_total_or.error().message();
  EXPECT_EQ(row_total_or.value().kind, PivotCellKind::GrandTotal);
  EXPECT_EQ(Items(row_total_or.value().row_items), "0:North");
  EXPECT_TRUE(row_total_or.value().col_items.empty());

  auto col_total_or = cell_item_path(table, result_or.value(), options, total_row, widget_col);
  ASSERT_TRUE(static_cast<bool>(col_total_or)) << col_total_or.error().message();
  EXPECT_EQ(col_total_or.value().kind, PivotCellKind::GrandTotal);
  EXPECT_TRUE(col_total_or.value().row_items.empty());
  EXPECT_EQ(Items(col_total_or.value().col_items), "1:Widget");

  auto corner_or = cell_item_path(table, result_or.value(), options, total_row, total_col);
  ASSERT_TRUE(static_cast<bool>(corner_or)) << corner_or.error().message();
  EXPECT_EQ(corner_or.value().kind, PivotCellKind::GrandTotal);
  EXPECT_TRUE(corner_or.value().row_items.empty());
  EXPECT_TRUE(corner_or.value().col_items.empty());
}

TEST(PivotLayoutCellItemPath, PathOutlivesTheResult) {
  PivotCache cache = build_basic_cache();
  PivotTable table = build_table({0}, {1});
  const PivotLayoutOptions options = ja_jp_layout_options();
  std::optional<CellItemPath> path;
  {
    auto result_or = evaluate(table, cache, options);
    ASSERT_TRUE(static_cast<bool>(result_or)) << result_or.error().message();
    // ja-JP compact with a column field: corner row, column-label row, then North.
    auto path_or = cell_item_path(table, result_or.value(), options, 4, 4);
    ASSERT_TRUE(static_cast<bool>(path_or)) << path_or.error().message();
    path = std::move(path_or.value());
  }
  EXPECT_EQ(Items(path->row_items), "0:North");
  EXPECT_EQ(Items(path->col_items), "1:Gadget");
}

// ---------------------------------------------------------------------------
// Lone data field under gridDropZones, and the page block against the body
// bounds. Expectations are Excel's own: the data field name sits one row above
// the row-label header, the value column reads the locale's bare total word,
// and a page field caption survives hidden headers.
// ---------------------------------------------------------------------------

// "集計" without the subtotal separator.
#define TOTAL_WORD "\xE9\x9B\x86\xE8\xA8\x88"

PivotTable build_lone_amt_table(PivotLayout layout, bool single_row_field) {
  PivotTable table = build_region_product_table(layout, single_row_field);
  table.mutable_data_fields().pop_back();
  table.mutable_fields()[3].axis = PivotAxis::None;
  table.set_grid_drop_zones(true);
  return table;
}

TEST(PivotLayoutOptions, GridDropZonesMoveALoneDataFieldNameAboveTheRowLabels) {
  const PivotCache cache = build_region_product_cache();
  const PivotTable table = build_lone_amt_table(PivotLayout::Compact, true);
  const std::vector<std::string> expected = {
      "Sum of Amt|", ROW_LABELS "|" TOTAL_WORD, "East|500", "North|300", "South|700", TOTAL "|1500",
  };
  EXPECT_EQ(RenderGrid(table, cache), expected);
}

TEST(PivotLayoutOptions, GridDropZonesKeepALoneDataFieldCaptionWithHiddenHeaders) {
  const PivotCache cache = build_region_product_cache();
  PivotTable table = build_lone_amt_table(PivotLayout::Tabular, false);
  table.set_show_headers(false);
  const std::vector<std::string> expected = {
      "Sum of Amt||",           "||" TOTAL_WORD, "East|A|500", "East" SUBTOTAL "||500",  "North|A|100",  "|B|200",
      "North" SUBTOTAL "||300", "South|A|300",   "|B|400",     "South" SUBTOTAL "||700", TOTAL "||1500",
  };
  EXPECT_EQ(RenderGrid(table, cache), expected);
}

// gridDropZones without row fields: Excel keeps the row-label column, labels
// the data row with the bare total word, and puts a lone data field's name in
// the top-left corner. Grids are Excel's, from the same source data.

PivotCache build_amt_net_cache() {
  PivotCache cache;
  cache.set_cache_id(kCacheId);
  for (const char* name : {"Region", "Product", "Amt Net", "Qty"}) {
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
  add("North", "A", 100.0, 1.0);
  add("North", "B", 200.0, 2.0);
  add("South", "A", 300.0, 3.0);
  add("South", "B", 50.0, 4.0);
  add("North East", "A", 70.0, 5.0);
  add("North East", "B", 80.0, 1.0);
  add("East", "A", 10.0, 2.0);
  add("East", "B", 20.0, 3.0);
  add("North", "A", 5.0, 4.0);
  add("South", "B", 15.0, 5.0);
  return cache;
}

/// No row fields, `gridDropZones` on, anchored at I3: Sum of Amt Net (and of
/// Qty when `with_qty`), Product on the columns when `product_on_cols`.
PivotTable build_grid_drop_zones_without_rows(bool product_on_cols, bool with_qty) {
  PivotTable table;
  table.set_name("PT");
  table.set_pivot_cache_id(kCacheId);
  table.set_anchor(2, 8, 1, 1);
  for (const char* name : {"Region", "Product", "Amt Net", "Qty"}) {
    PivotField field;
    field.source_name = name;
    field.axis = PivotAxis::None;
    table.mutable_fields().push_back(std::move(field));
  }
  if (product_on_cols) {
    table.mutable_fields()[1].axis = PivotAxis::Col;
    table.mutable_col_field_order() = {1};
  }
  table.mutable_fields()[2].axis = PivotAxis::Value;
  PivotDataField amt;
  amt.name = "合計 / Amt Net";
  amt.field_index = 2;
  amt.aggregation = Aggregation::Sum;
  table.mutable_data_fields().push_back(std::move(amt));
  if (with_qty) {
    table.mutable_fields()[3].axis = PivotAxis::Value;
    PivotDataField qty;
    qty.name = "合計 / Qty";
    qty.field_index = 3;
    qty.aggregation = Aggregation::Sum;
    table.mutable_data_fields().push_back(std::move(qty));
  }
  table.set_data_caption("値");
  table.set_grid_drop_zones(true);
  return table;
}

void ExpectRole(const PivotCells& cells, std::uint32_t row, std::uint32_t col, PivotCellRole role) {
  const PivotCell* cell = layout_test::find_cell(cells, row, col);
  ASSERT_NE(cell, nullptr) << row << "," << col;
  EXPECT_EQ(cell->role, role) << row << "," << col;
}

TEST(PivotLayoutOptions, GridDropZonesKeepTheRowLabelColumnOfAColumnFieldReportWithoutRowFields) {
  const PivotCache cache = build_amt_net_cache();
  const PivotTable table = build_grid_drop_zones_without_rows(true, false);
  const PivotCells cells = ProjectCells(table, cache);
  EXPECT_EQ(cells.top, 2U);
  EXPECT_EQ(cells.left, 8U);
  EXPECT_EQ(cells.rows, 3U);
  EXPECT_EQ(cells.cols, 4U);
  const std::vector<std::string> expected = {
      "合計 / Amt Net|" COL_LABELS "||",
      "|A|B|" TOTAL,
      TOTAL_WORD "|485|365|850",
  };
  EXPECT_EQ(Grid(cells), expected);
  ExpectRole(cells, 2, 8, PivotCellRole::FieldHeader);
  ExpectRole(cells, 2, 9, PivotCellRole::FieldHeader);
  ExpectRole(cells, 4, 8, PivotCellRole::FieldHeader);
}

TEST(PivotLayoutOptions, GridDropZonesLoneDataFieldWithoutRowOrColumnFieldsHasNoDropZoneRow) {
  const PivotCache cache = build_amt_net_cache();
  const PivotTable table = build_grid_drop_zones_without_rows(false, false);
  const PivotCells cells = ProjectCells(table, cache);
  EXPECT_EQ(cells.top, 2U);
  EXPECT_EQ(cells.left, 8U);
  EXPECT_EQ(cells.rows, 2U);
  EXPECT_EQ(cells.cols, 2U);
  const std::vector<std::string> expected = {
      "合計 / Amt Net|" TOTAL_WORD,
      TOTAL_WORD "|850",
  };
  EXPECT_EQ(Grid(cells), expected);
  ExpectRole(cells, 2, 8, PivotCellRole::FieldHeader);
  ExpectRole(cells, 2, 9, PivotCellRole::DataHeader);
  ExpectRole(cells, 3, 8, PivotCellRole::FieldHeader);
}

TEST(PivotLayoutOptions, GridDropZonesTwoDataFieldsWithoutRowFieldsKeepTheRowLabelColumn) {
  const PivotCache cache = build_amt_net_cache();
  const PivotTable table = build_grid_drop_zones_without_rows(false, true);
  const PivotCells cells = ProjectCells(table, cache);
  EXPECT_EQ(cells.top, 2U);
  EXPECT_EQ(cells.left, 8U);
  EXPECT_EQ(cells.rows, 3U);
  EXPECT_EQ(cells.cols, 3U);
  const std::vector<std::string> expected = {
      "|値|",
      "|合計 / Amt Net|合計 / Qty",
      TOTAL_WORD "|850|30",
  };
  EXPECT_EQ(Grid(cells), expected);
  ExpectRole(cells, 2, 9, PivotCellRole::FieldHeader);
  ExpectRole(cells, 3, 9, PivotCellRole::DataHeader);
  ExpectRole(cells, 3, 10, PivotCellRole::DataHeader);
  ExpectRole(cells, 4, 8, PivotCellRole::FieldHeader);
}

/// Region on the rows, Amt summed, and `page_count` page fields (P1..P3).
PivotCache build_paged_cache() {
  PivotCache cache;
  cache.set_cache_id(kCacheId);
  for (const char* name : {"Region", "Amt", "P1", "P2", "P3"}) {
    cache.mutable_fields().push_back(PivotCacheField{name, {}});
  }
  for (const char* region : {"North", "South", "East"}) {
    PivotCacheRecord rec;
    rec.cells.push_back(owned_text(cache, region));
    rec.cells.push_back(Value::number(10.0));
    for (const char* page : {"a", "b", "c"}) {
      rec.cells.push_back(owned_text(cache, page));
    }
    cache.mutable_records().push_back(std::move(rec));
  }
  return cache;
}

PivotTable build_paged_table(std::size_t page_count, std::uint32_t page_wrap, bool over_then_down) {
  PivotTable table;
  table.set_name("PivotTable1");
  table.set_pivot_cache_id(kCacheId);
  table.set_anchor(2, 0, 1, 1);
  for (const char* name : {"Region", "Amt", "P1", "P2", "P3"}) {
    PivotField field;
    field.source_name = name;
    field.axis = PivotAxis::None;
    table.mutable_fields().push_back(std::move(field));
  }
  table.mutable_fields()[0].axis = PivotAxis::Row;
  table.mutable_fields()[1].axis = PivotAxis::Value;
  table.mutable_row_field_order() = {0};
  for (std::size_t i = 0; i < page_count; ++i) {
    table.mutable_fields()[2 + i].axis = PivotAxis::Page;
    table.mutable_page_fields().push_back(PivotPageField{static_cast<std::uint32_t>(2 + i), std::nullopt});
  }
  PivotDataField sum;
  sum.name = "Sum of Amt";
  sum.field_index = 1;
  sum.aggregation = Aggregation::Sum;
  table.mutable_data_fields().push_back(std::move(sum));
  table.set_page_wrap(page_wrap);
  table.set_page_over_then_down(over_then_down);
  return table;
}

// The body is the label header, three regions and the grand total: 5 x 2.
TEST(PivotLayoutOptions, OnePageFieldLeavesTheBodyBoundsAtTheAnchor) {
  const PivotCache cache = build_paged_cache();
  const PivotCells cells = ProjectCells(build_paged_table(1, 0, false), cache);
  EXPECT_EQ(cells.top, 0U);
  EXPECT_EQ(cells.rows, 7U);  // page row + gap + body
  EXPECT_EQ(cells.body_top, 2U);
  EXPECT_EQ(cells.body_rows, 5U);
  EXPECT_EQ(cells.body_cols, 2U);
}

TEST(PivotLayoutOptions, TwoPageFieldsOverThenDownKeepTheBodyBelowOneLine) {
  const PivotCache cache = build_paged_cache();
  const PivotCells cells = ProjectCells(build_paged_table(2, 2, true), cache);
  EXPECT_EQ(cells.cols, 5U);  // two page columns, wider than the body
  EXPECT_EQ(cells.body_top, 2U);
  EXPECT_EQ(cells.body_rows, 5U);
  EXPECT_EQ(cells.body_cols, 2U);
}

TEST(PivotLayoutOptions, TwoPageFieldsDownThenOverPushTheBodyBelowTheBlock) {
  const PivotCache cache = build_paged_cache();
  const PivotCells cells = ProjectCells(build_paged_table(2, 2, false), cache);
  EXPECT_EQ(cells.body_top, 3U);  // two page rows and the gap
  EXPECT_EQ(cells.body_rows, 5U);
  EXPECT_EQ(cells.body_cols, 2U);
}

TEST(PivotLayoutOptions, ThreePageFieldsWrappedByTwoPushTheBodyToTheThirdRow) {
  const PivotCache cache = build_paged_cache();
  const PivotCells cells = ProjectCells(build_paged_table(3, 2, false), cache);
  EXPECT_EQ(cells.cols, 5U);
  EXPECT_EQ(cells.body_top, 3U);  // two page rows and the gap
  EXPECT_EQ(cells.body_rows, 5U);
  EXPECT_EQ(cells.body_cols, 2U);
  EXPECT_EQ(cells.top, 0U);
  EXPECT_EQ(cells.rows, 8U);
}

TEST(PivotLayoutOptions, HiddenHeadersKeepThePageFieldCaption) {
  const PivotCache cache = build_paged_cache();
  PivotTable table = build_paged_table(1, 0, false);
  table.set_show_headers(false);
  const PivotCells cells = ProjectCells(table, cache);
  const PivotCell* caption = layout_test::find_cell(cells, 0, 0);
  ASSERT_NE(caption, nullptr);
  EXPECT_EQ(caption->role, PivotCellRole::PageCaption);
  EXPECT_EQ(CellText(caption->value), "P1");
  const PivotCell* item = layout_test::find_cell(cells, 0, 1);
  ASSERT_NE(item, nullptr);
  EXPECT_EQ(item->role, PivotCellRole::PageValue);
}

}  // namespace
}  // namespace formulon::pivot

namespace formulon::pivot {
namespace {

// Region on rows, Product on columns, Sum of Amt and Sum of Qty with the Values level on `values_on_rows`'s axis.
// Every Amt total is at least 100 and every Qty total below it, so a value cell's number names its data field.
void ExpectEveryValueCellNamesItsDataField(bool values_on_rows) {
  PivotCache cache = build_region_product_cache();
  PivotTable table = build_region_product_table(PivotLayout::Tabular, /*single_row_field=*/true);
  table.mutable_fields()[1].axis = PivotAxis::Col;
  for (const char* name : {"A", "B"}) {
    PivotItem item;
    item.name = name;
    table.mutable_fields()[1].items.push_back(std::move(item));
  }
  table.mutable_col_field_order() = {1};
  if (values_on_rows) {
    table.set_row_values_position(1U);
  }
  const PivotLayoutOptions options = ja_jp_layout_options();
  auto result_or = evaluate(table, cache, options);
  ASSERT_TRUE(static_cast<bool>(result_or)) << result_or.error().message();
  auto cells_or = layout(table, result_or.value(), options);
  ASSERT_TRUE(static_cast<bool>(cells_or)) << cells_or.error().message();
  std::size_t strip_cells = 0;
  for (const PivotCell& cell : cells_or.value().cells) {
    if (!cell.value.is_number() || (cell.kind != PivotCellKind::Data && cell.kind != PivotCellKind::GrandTotal)) {
      continue;
    }
    auto path_or = cell_item_path(table, result_or.value(), options, cell.row, cell.col);
    ASSERT_TRUE(static_cast<bool>(path_or)) << path_or.error().message();
    const std::size_t want = cell.value.as_number() >= 100.0 ? 0U : 1U;
    EXPECT_EQ(path_or.value().data_field, want) << "row " << cell.row << " col " << cell.col;
    strip_cells += cell.kind == PivotCellKind::GrandTotal ? 1U : 0U;
  }
  EXPECT_GT(strip_cells, 0U);
}

TEST(PivotLayoutCellItemPath, GrandTotalStripCellsNameTheirDataFieldWithValuesOnColumns) {
  ExpectEveryValueCellNamesItsDataField(/*values_on_rows=*/false);
}

TEST(PivotLayoutCellItemPath, GrandTotalStripCellsNameTheirDataFieldWithValuesOnRows) {
  ExpectEveryValueCellNamesItsDataField(/*values_on_rows=*/true);
}

// ---------------------------------------------------------------------------
// Items drawing the same text
// ---------------------------------------------------------------------------

// Outer items that draw the same text: the number 1 and the text "1", or two
// times of one day half a minute apart, both shown to the minute under a
// short-date field. Each has inner items A and B.
PivotCache build_same_text_cache(bool dates) {
  PivotCache cache;
  cache.set_cache_id(kCacheId);
  for (const char* name : {"Outer", "Inner", "Amt"}) {
    cache.mutable_fields().push_back(PivotCacheField{name, {}});
  }
  std::vector<Value> outer;
  if (dates) {
    cache.mutable_fields()[0].num_fmt_id = 14;
    outer = {Value::number(45306.375), Value::number(45306.375 + 30.0 / 86400.0)};
  } else {
    outer = {Value::number(1.0), owned_text(cache, "1")};
  }
  for (const Value& item : outer) {
    for (const auto& [inner, amt] : {std::pair<const char*, double>{"A", 10.0}, {"B", 20.0}}) {
      PivotCacheRecord rec;
      rec.cells.push_back(item);
      rec.cells.push_back(owned_text(cache, inner));
      rec.cells.push_back(Value::number(amt));
      cache.mutable_records().push_back(std::move(rec));
    }
  }
  return cache;
}

/// Outer and Inner on `axis`, Sum of Amt as the lone data field, no grand totals.
PivotTable build_same_text_table(PivotAxis axis, PivotLayout layout) {
  PivotTable table;
  table.set_name("PivotTable1");
  table.set_pivot_cache_id(kCacheId);
  table.set_anchor(2, 0, 1, 1);
  for (const char* name : {"Outer", "Inner", "Amt"}) {
    PivotField field;
    field.source_name = name;
    field.axis = PivotAxis::None;
    table.mutable_fields().push_back(std::move(field));
  }
  table.mutable_fields()[0].axis = axis;
  table.mutable_fields()[1].axis = axis;
  table.mutable_fields()[2].axis = PivotAxis::Value;
  if (axis == PivotAxis::Row) {
    table.mutable_row_field_order() = {0, 1};
  } else {
    table.mutable_col_field_order() = {0, 1};
  }
  PivotDataField sum;
  sum.name = "Sum of Amt";
  sum.field_index = 2;
  sum.aggregation = Aggregation::Sum;
  table.mutable_data_fields().push_back(std::move(sum));
  table.set_grand_totals(false, false);
  table.set_layout(layout);
  return table;
}

PivotCells ProjectWithLines(const PivotTable& table, const PivotCache& cache, PivotLineItems& lines) {
  const PivotLayoutOptions options = ja_jp_layout_options();
  auto result_or = evaluate(table, cache, options);
  EXPECT_TRUE(static_cast<bool>(result_or)) << result_or.error().message();
  if (!result_or) {
    return {};
  }
  auto cells_or = layout(table, result_or.value(), options, &lines);
  EXPECT_TRUE(static_cast<bool>(cells_or)) << cells_or.error().message();
  return cells_or ? std::move(cells_or.value()) : PivotCells{};
}

/// The non-empty item labels of the outermost field on one axis, in cell order.
std::vector<std::string> OuterLabels(const PivotCells& cells, PivotCellRole role) {
  std::vector<std::string> labels;
  for (const PivotCell& cell : cells.cells) {
    if (cell.role == role && cell.depth == 0 && cell.value.is_text() && !cell.value.as_text().empty()) {
      labels.emplace_back(cell.value.as_text());
    }
  }
  return labels;
}

TEST(PivotLayoutOptions, TabularLabelsEachRowItemThatDrawsThePreviousItemsText) {
  for (const bool dates : {false, true}) {
    const PivotCache cache = build_same_text_cache(dates);
    PivotLineItems lines;
    const PivotCells cells =
        ProjectWithLines(build_same_text_table(PivotAxis::Row, PivotLayout::Tabular), cache, lines);
    const std::vector<std::string> labels = OuterLabels(cells, PivotCellRole::RowItem);
    ASSERT_EQ(labels.size(), 2U) << dates;
    EXPECT_EQ(labels[0], labels[1]) << dates;
  }
}

TEST(PivotLayoutOptions, ColumnHeaderLabelsEachItemThatDrawsThePreviousItemsText) {
  for (const bool dates : {false, true}) {
    const PivotCache cache = build_same_text_cache(dates);
    PivotLineItems lines;
    const PivotCells cells =
        ProjectWithLines(build_same_text_table(PivotAxis::Col, PivotLayout::Compact), cache, lines);
    const std::vector<std::string> labels = OuterLabels(cells, PivotCellRole::ColItem);
    ASSERT_EQ(labels.size(), 2U) << dates;
    EXPECT_EQ(labels[0], labels[1]) << dates;
  }
}

TEST(PivotLayoutOptions, ColumnHeaderStillBlanksARepeatedDistinctItem) {
  const PivotCache cache = build_region_product_cache();
  PivotTable table = build_region_product_table(PivotLayout::Compact);
  table.mutable_data_fields().pop_back();
  table.mutable_fields()[3].axis = PivotAxis::None;
  table.mutable_fields()[0].axis = PivotAxis::Col;
  table.mutable_fields()[1].axis = PivotAxis::Col;
  table.mutable_row_field_order().clear();
  table.mutable_col_field_order() = {0, 1};
  PivotLineItems lines;
  const PivotCells cells = ProjectWithLines(table, cache, lines);
  EXPECT_EQ(OuterLabels(cells, PivotCellRole::ColItem), (std::vector<std::string>{"East", "North", "South"}));
}

// An outer field listing items without data draws an item a refresh left without records in its place, with its
// subtotal, all without values; over an inner field whose cache lists no items it takes its siblings' inner items.
TEST(PivotLayoutOptions, OuterItemWithoutDataDrawsItsSiblingsInnerItems) {
  const auto [table, cache] = build_missing_outer_item_report();
  EXPECT_EQ(RenderGrid(table, cache), (std::vector<std::string>{
                                          "Outer|Inner|Sum of Amt",
                                          "a|A|10",
                                          "|B|20",
                                          "a" SUBTOTAL "||30",
                                          "b|A|",
                                          "|B|",
                                          "b" SUBTOTAL "||",
                                          "c|A|10",
                                          "|B|20",
                                          "c" SUBTOTAL "||30",
                                      }));
}

// The same report over listed inner items A, B, C and a missing M, with records a/A and c/C only.
std::pair<PivotTable, PivotCache> build_missing_outer_item_over_listed_inner_items() {
  auto [table, cache] = build_missing_outer_item_report();
  for (const char* item : {"A", "B", "C", "M"}) {
    cache.mutable_fields()[1].shared_items.push_back(owned_text(cache, item));
  }
  cache.mutable_fields()[1].shared_item_is_missing = {false, false, false, true};
  std::vector<PivotCacheRecord> records(2U);
  records[0].cells = {owned_text(cache, "a"), owned_text(cache, "A"), Value::number(10.0)};
  records[1].cells = {owned_text(cache, "c"), owned_text(cache, "C"), Value::number(30.0)};
  cache.mutable_records() = std::move(records);
  return {std::move(table), std::move(cache)};
}

// An outer item without data draws every inner item that is neither hidden nor missing, whatever its siblings hold.
TEST(PivotLayoutOptions, OuterItemWithoutDataDrawsEveryInnerItemThatIsNotMissing) {
  const auto [table, cache] = build_missing_outer_item_over_listed_inner_items();
  EXPECT_EQ(RenderGrid(table, cache), (std::vector<std::string>{
                                          "Outer|Inner|Sum of Amt",
                                          "a|A|10",
                                          "a" SUBTOTAL "||10",
                                          "b|A|",
                                          "|B|",
                                          "|C|",
                                          "b" SUBTOTAL "||",
                                          "c|C|30",
                                          "c" SUBTOTAL "||30",
                                      }));
  const std::unique_ptr<PivotTable> hidden = table.clone();
  PivotItem b;
  b.has_cache_index = true;
  b.cache_index = 1U;
  b.visible = false;
  hidden->mutable_fields()[1].items = {b};
  EXPECT_EQ(RenderGrid(*hidden, cache), (std::vector<std::string>{
                                            "Outer|Inner|Sum of Amt",
                                            "a|A|10",
                                            "a" SUBTOTAL "||10",
                                            "b|A|",
                                            "|C|",
                                            "b" SUBTOTAL "||",
                                            "c|C|30",
                                            "c" SUBTOTAL "||30",
                                        }));
}

// With the inner field listing items without data too, every outer item draws every inner item, the missing M too.
TEST(PivotLayoutOptions, InnerFieldListingItemsWithoutDataAddsItsMissingItems) {
  auto [table, cache] = build_missing_outer_item_over_listed_inner_items();
  table.mutable_fields()[1].show_all = true;
  EXPECT_EQ(RenderGrid(table, cache), (std::vector<std::string>{
                                          "Outer|Inner|Sum of Amt",
                                          "a|A|10",
                                          "|B|",
                                          "|C|",
                                          "|M|",
                                          "a" SUBTOTAL "||10",
                                          "b|A|",
                                          "|B|",
                                          "|C|",
                                          "|M|",
                                          "b" SUBTOTAL "||",
                                          "c|A|",
                                          "|B|",
                                          "|C|30",
                                          "|M|",
                                          "c" SUBTOTAL "||30",
                                      }));
}

// Each written row line repeats as many leading levels as the drawn row leaves blank.
// Outer, Mid and Inner on the rows in tabular form, with Mid item A collapsed, so
// each outer block opens on a collapsed row.
std::pair<PivotTable, PivotCache> build_collapsed_middle_report() {
  PivotCache cache;
  cache.set_cache_id(kCacheId);
  for (const char* name : {"Outer", "Mid", "Inner", "Amt"}) {
    cache.mutable_fields().push_back(PivotCacheField{name, {}});
  }
  for (const char* path : {"NAx", "NAy", "NBx", "SAx", "SBx"}) {
    PivotCacheRecord rec;
    for (std::size_t level = 0; level < 3U; ++level) {
      rec.cells.push_back(owned_text(cache, std::string(1, path[level])));
    }
    rec.cells.push_back(Value::number(1.0));
    cache.mutable_records().push_back(std::move(rec));
  }
  PivotTable table;
  table.set_name("PivotTable1");
  table.set_pivot_cache_id(kCacheId);
  table.set_anchor(2, 0, 1, 1);
  for (const char* name : {"Outer", "Mid", "Inner", "Amt"}) {
    PivotField field;
    field.source_name = name;
    field.axis = PivotAxis::Row;
    table.mutable_fields().push_back(std::move(field));
  }
  table.mutable_fields()[3].axis = PivotAxis::Value;
  for (const char* name : {"A", "B"}) {
    PivotItem item;
    item.name = name;
    item.show_detail = std::string(name) != "A";
    table.mutable_fields()[1].items.push_back(std::move(item));
  }
  table.mutable_row_field_order() = {0, 1, 2};
  PivotDataField sum;
  sum.name = "Sum of Amt";
  sum.field_index = 3;
  sum.aggregation = Aggregation::Sum;
  table.mutable_data_fields().push_back(std::move(sum));
  table.set_layout(PivotLayout::Tabular);
  return {std::move(table), std::move(cache)};
}

// A block that opens on a collapsed middle item still shows its outer label.
TEST(PivotLayoutOptions, TabularBlockOpeningOnACollapsedItemShowsItsOuterLabel) {
  const auto [table, cache] = build_collapsed_middle_report();
  const std::vector<std::string> grid = RenderGrid(table, cache);
  ASSERT_GE(grid.size(), 2U);
  EXPECT_EQ(grid[1].rfind("N|A|", 0), 0U) << grid[1];
}

TEST(PivotLayoutOptions, RowLineRepeatCountMatchesTheBlankedLabelCells) {
  std::vector<std::pair<PivotTable, PivotCache>> cases;
  PivotTable collapsed = build_region_product_table(PivotLayout::Tabular);
  CollapseItem(collapsed, 0);
  cases.emplace_back(std::move(collapsed), build_region_product_cache());
  cases.emplace_back(build_same_text_table(PivotAxis::Row, PivotLayout::Tabular), build_same_text_cache(false));
  cases.push_back(build_collapsed_middle_report());
  for (std::size_t n = 0; n < cases.size(); ++n) {
    const std::uint32_t label_cols = static_cast<std::uint32_t>(cases[n].first.row_field_order().size());
    PivotLineItems lines;
    const PivotCells cells = ProjectWithLines(cases[n].first, cases[n].second, lines);
    ASSERT_FALSE(lines.row_refusal.has_value()) << n;
    ASSERT_GE(cells.rows, lines.rows.size()) << n;
    const std::uint32_t header_rows = cells.rows - static_cast<std::uint32_t>(lines.rows.size());
    std::vector<std::vector<bool>> filled(cells.rows, std::vector<bool>(cells.cols, false));
    for (const PivotCell& cell : cells.cells) {
      const std::uint32_t r = cell.row - cells.top;
      const std::uint32_t c = cell.col - cells.left;
      if (r < cells.rows && c < cells.cols) {
        filled[r][c] = !CellText(cell.value).empty();
      }
    }
    for (std::size_t k = 0; k < lines.rows.size(); ++k) {
      const PivotLine& line = lines.rows[k];
      if (line.type == PivotLineType::kBlank || line.type == PivotLineType::kGrand) {
        continue;
      }
      std::uint32_t blanked = 0;
      while (blanked < label_cols && !filled[header_rows + k][blanked]) {
        ++blanked;
      }
      EXPECT_EQ(line.r, blanked) << n << " line " << k;
    }
  }
}

}  // namespace
}  // namespace formulon::pivot
