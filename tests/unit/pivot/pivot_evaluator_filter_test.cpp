// Evaluator value-filter compaction and leaf-index invariants.

#include <algorithm>
#include <cmath>
#include <cstddef>
#include <cstdint>
#include <limits>
#include <optional>
#include <string>
#include <utility>
#include <vector>

#include "gtest/gtest.h"
#include "pivot/filter_engine.h"
#include "pivot/pivot_cache.h"
#include "pivot/pivot_evaluator.h"
#include "pivot/pivot_layout.h"
#include "pivot/pivot_result.h"
#include "pivot/pivot_table.h"
#include "pivot/pivot_types.h"
#include "pivot/record_access.h"
#include "pivot_evaluator_fixtures.h"
#include "utils/checked_index.h"
#include "utils/error.h"
#include "value.h"

namespace formulon::pivot {
namespace {

using test::build_basic_cache;
using test::build_sum_amount_table;
using test::owned_text;
using test::row_index;

PivotCache build_subtotal_grid_cache() {
  PivotCache cache;
  cache.set_cache_id(1);
  cache.mutable_fields().push_back(PivotCacheField{"Region", {}});
  cache.mutable_fields().push_back(PivotCacheField{"Product", {}});
  cache.mutable_fields().push_back(PivotCacheField{"Year", {}});
  cache.mutable_fields().push_back(PivotCacheField{"Quarter", {}});
  cache.mutable_fields().push_back(PivotCacheField{"Amount", {}});

  const struct {
    const char* region;
    const char* product;
    double base;
  } rows[] = {{"North", "A", 1.0}, {"North", "B", 2.0}, {"South", "A", 10.0}, {"South", "B", 20.0}};
  const struct {
    const char* year;
    const char* quarter;
    double multiplier;
  } cols[] = {{"2024", "Q1", 1.0}, {"2024", "Q2", 2.0}, {"2025", "Q1", 10.0}, {"2025", "Q2", 20.0}};

  for (const auto& row : rows) {
    for (const auto& col : cols) {
      PivotCacheRecord rec;
      rec.cells.push_back(owned_text(cache, row.region));
      rec.cells.push_back(owned_text(cache, row.product));
      rec.cells.push_back(owned_text(cache, col.year));
      rec.cells.push_back(owned_text(cache, col.quarter));
      rec.cells.push_back(Value::number(row.base * col.multiplier));
      cache.mutable_records().push_back(std::move(rec));
    }
  }
  return cache;
}

// Table over `build_subtotal_grid_cache()`: rows Region -> Product, columns
// Year -> Quarter, one SUM(Amount) data field.
PivotTable build_subtotal_grid_table() {
  PivotTable table;
  table.set_pivot_cache_id(1);
  const char* names[] = {"Region", "Product", "Year", "Quarter", "Amount"};
  for (std::size_t i = 0; i < 5; ++i) {
    PivotField field;
    field.source_name = names[i];
    field.axis = i == 4 ? PivotAxis::Value : PivotAxis::Row;
    table.mutable_fields().push_back(std::move(field));
  }
  table.mutable_row_field_order() = {0, 1};
  table.mutable_col_field_order() = {2, 3};
  PivotDataField sum;
  sum.name = "Sum of Amount";
  sum.field_index = 4;
  sum.aggregation = Aggregation::Sum;
  table.mutable_data_fields().push_back(std::move(sum));
  return table;
}

TEST(PivotEvaluator, ValueTop10FilterSaturatesOutOfDomainCounts) {
  PivotCache cache;
  cache.set_cache_id(1);
  cache.mutable_fields().push_back(PivotCacheField{"Region", {}});
  cache.mutable_fields().push_back(PivotCacheField{"Amount", {}});
  auto add = [&](const char* region, double amount) {
    PivotCacheRecord rec;
    rec.cells.push_back(owned_text(cache, region));
    rec.cells.push_back(Value::number(amount));
    cache.mutable_records().push_back(std::move(rec));
  };
  add("A", 10.0);
  add("B", 50.0);
  add("C", 30.0);
  add("D", 20.0);

  // Returns how many row leaves survive a Top-N filter asking for `requested`.
  auto rows_kept = [&cache](double requested) -> std::size_t {
    PivotTable table;
    table.set_pivot_cache_id(1);
    PivotField rf;
    rf.source_name = "Region";
    rf.axis = PivotAxis::Row;
    PivotField af;
    af.source_name = "Amount";
    af.axis = PivotAxis::Value;
    table.mutable_fields().push_back(std::move(rf));
    table.mutable_fields().push_back(std::move(af));
    table.mutable_row_field_order() = {0};
    PivotDataField sum;
    sum.name = "Sum of Amount";
    sum.field_index = 1;
    sum.aggregation = Aggregation::Sum;
    table.mutable_data_fields().push_back(std::move(sum));
    table.set_grand_totals(/*rows=*/false, /*cols=*/false);

    PivotFilter f;
    f.axis = PivotAxis::Row;
    f.field_name = "Region";
    f.type = FilterType::ValueTop10;
    f.value = requested;
    table.mutable_active_filters().push_back(f);

    auto r_or = evaluate(table, cache);
    EXPECT_TRUE(static_cast<bool>(r_or)) << "requested=" << requested;
    if (!r_or) {
      return 0;
    }
    return r_or.value().rows.size();
  };

  // NaN loses every comparison and a negative count asks for nothing; a count
  // of 0, or below 1, still keeps the first leaf.
  EXPECT_EQ(rows_kept(std::numeric_limits<double>::quiet_NaN()), 0U);
  EXPECT_EQ(rows_kept(-1.0), 0U);
  EXPECT_EQ(rows_kept(0.0), 1U);
  EXPECT_EQ(rows_kept(0.5), 1U);
  EXPECT_EQ(rows_kept(2.5), 2U);
  // A count at or beyond the axis keeps every leaf.
  EXPECT_EQ(rows_kept(1e30), 4U);
  EXPECT_EQ(rows_kept(std::numeric_limits<double>::infinity()), 4U);
  EXPECT_EQ(rows_kept(4.0), 4U);
  // And an ordinary count still ranks.
  EXPECT_EQ(rows_kept(2.0), 2U);
}

// The items a filter on the innermost row field keeps, as "K01 K02". `amounts` holds the amount of each item K01, K02,
// ... per outer item, NaN for one without a record; one outer item is left out of the report, more are listed as R1,
// R2, ...
std::string kept_items(const std::vector<std::vector<double>>& amounts, FilterType type, double amount) {
  PivotCache cache;
  cache.set_cache_id(1);
  cache.mutable_fields().push_back(PivotCacheField{"Region", {}});
  cache.mutable_fields().push_back(PivotCacheField{"Product", {}});
  cache.mutable_fields().push_back(PivotCacheField{"Amount", {}});
  for (std::size_t r = 0; r < amounts.size(); ++r) {
    for (std::size_t i = 0; i < amounts[r].size(); ++i) {
      if (std::isnan(amounts[r][i])) {
        continue;
      }
      const std::string item = std::string(i < 9U ? "K0" : "K") + std::to_string(i + 1U);
      PivotCacheRecord rec;
      rec.cells = {owned_text(cache, "R" + std::to_string(r + 1U)), owned_text(cache, item),
                   Value::number(amounts[r][i])};
      cache.mutable_records().push_back(std::move(rec));
    }
  }
  const bool nested = amounts.size() > 1U;
  PivotTable table =
      build_sum_amount_table(nested ? std::vector<std::uint32_t>{0, 1} : std::vector<std::uint32_t>{1}, {});
  PivotFilter f;
  f.axis = PivotAxis::Row;
  f.field_name = "Product";
  f.type = type;
  f.value = amount;
  table.mutable_active_filters().push_back(f);
  const auto r_or = evaluate(table, cache);
  EXPECT_TRUE(static_cast<bool>(r_or));
  std::string out;
  const auto add = [&out](const std::string& label) { out += (out.empty() ? "" : " ") + label; };
  if (r_or) {
    for (const auto& row : r_or.value().rows) {
      add(row.label);
      for (const auto& child : row.children) {
        add(child.label);
      }
    }
  }
  return out;
}

// Measured in Excel: a percent or sum filter that stops among tied items keeps the ones a sort by exchange puts first,
// not the first or the last of them in the field.
TEST(PivotEvaluator, ValuePercentAndSumFiltersStopInsideATie) {
  struct Case {
    std::vector<double> amounts;
    FilterType type;
    double amount;
    const char* kept;
  };
  const Case cases[] = {
      {{10, 30, 30, 30, 20, 30, 30}, FilterType::ValueTopSum, 65, "K03 K06 K07"},
      {{20, 20, 20, 20, 30, 20, 20}, FilterType::ValueBottomSum, 42, "K01 K02 K04"},
      {{10, 20, 20, 20, 10, 30, 20}, FilterType::ValueTopPercent, 37, "K03 K06"},
      {{30, 20, 20, 20, 20, 10, 20}, FilterType::ValueBottomPercent, 27, "K04 K05 K06"},
      {{30, 30, 20, 10, 20, 20, 30, 20, 20, 20, 30, 10, 10},
       FilterType::ValueTopSum,
       173,
       "K01 K02 K05 K07 K08 K10 K11"},
      {{30, 20, 10, 20, 20, 10, 20, 30, 10, 20, 30, 10, 20}, FilterType::ValueBottomSum, 69, "K03 K04 K06 K07 K09 K12"},
      {{30, 20, 20, 20, 10, 20, 20, 20, 20, 10, 30, 20, 10},
       FilterType::ValueTopPercent,
       60,
       "K01 K02 K03 K08 K09 K11 K12"},
      {{20, 20, 10, 20, 20, 10, 20, 20, 30, 10, 20, 20, 30},
       FilterType::ValueBottomPercent,
       43,
       "K03 K05 K06 K07 K08 K10 K12"},
      {{20, 5,  10, 10, 15, 20, 5,  20, 20, 15, 5, 10, 20, 15, 15, 20, 10,
        20, 20, 15, 20, 5,  20, 20, 20, 5,  20, 5, 20, 20, 10, 10, 15},
       FilterType::ValueTopPercent,
       27,
       "K06 K08 K19 K21 K23 K25 K29"},
      {{10, 10, 10, 10, 10, 10, 10, 10, 10, 10, 10, 10, 10, 10, 10, 10, 10, 10, 10, 10},
       FilterType::ValueTopSum,
       45,
       "K02 K12 K14 K16 K20"},
      {{10, 10, 10, 10, 10, 10, 10, 10, 10, 10, 10, 10, 10, 10, 10, 10, 10, 10, 10, 10},
       FilterType::ValueBottomSum,
       45,
       "K02 K04 K10 K11 K12"},
  };
  for (const Case& c : cases) {
    EXPECT_EQ(kept_items({c.amounts}, c.type, c.amount), c.kept) << static_cast<int>(c.type) << " " << c.amount;
  }
}

// Measured in Excel: a percent filter stops once the running total / total * 100 reaches the percent, rounded in that
// order, so 29 of 50 falls just short of 58 percent. A total below zero needs no rule of its own, and a zero total
// keeps every item. A percent of 0 keeps the first ranked item alone, whatever its sign and the total's.
TEST(PivotEvaluator, ValuePercentFilterWithTiesComparesTheShareTaken) {
  struct Case {
    std::vector<double> amounts;
    FilterType type;
    double percent;
    const char* kept;
  };
  const char* const all_nine = "K01 K02 K03 K04 K05 K06 K07 K08 K09";
  const Case cases[] = {
      {{4, 2, 9, 2, 2, 9, 9, 2, 11}, FilterType::ValueTopPercent, 58, "K03 K06 K07 K09"},
      {{7, 16, 13, 7, 16, 13, 13, 2, 13}, FilterType::ValueBottomPercent, 29, "K01 K04 K06 K07 K08"},
      {{-17, 14, -20, -17, -17, -17, -17, 11, -17, -17, 14},
       FilterType::ValueTopPercent,
       29,
       "K02 K04 K05 K07 K08 K09 K10 K11"},
      {{-20, -14, -17, -17, 10, -14, 10, 10, -17, -14, -17},
       FilterType::ValueTopPercent,
       29,
       "K02 K04 K05 K06 K07 K08 K10 K11"},
      {{-11, -5, -9, -5, 4, -9, 4, 4, -9, -5, -9}, FilterType::ValueBottomPercent, 58, "K01 K06 K09 K11"},
      {{-5, -9, -14, -13, -5, -14, -13, -14, -13}, FilterType::ValueTopPercent, 58, "K01 K02 K04 K05 K07 K08 K09"},
      {{-3, -3, -6, -6, -10, -6, -7, -3, -6}, FilterType::ValueBottomPercent, 58, "K04 K05 K06 K07 K09"},
      {{-20, -30, -10, -10, -10, -30, -10, -20, -10}, FilterType::ValueTopPercent, 50, "K01 K03 K04 K05 K07 K08 K09"},
      {{10, 10, -20, 20, -20, 20, -20, -10, 10}, FilterType::ValueBottomPercent, 50, all_nine},
      {{0, 0, 0, 0, 0, 0, 0, 0, 0}, FilterType::ValueBottomPercent, 50, all_nine},
      {{20, -10, -20, -10, -20, 20, -10, 10, 20}, FilterType::ValueTopPercent, 50, all_nine},
      {{-5, 10, 20}, FilterType::ValueBottomPercent, 0, "K01"},
      {{-5, 10, 20}, FilterType::ValueBottomPercent, 0.5, "K01 K02"},
      {{-5, 10, 20}, FilterType::ValueTopPercent, 0, "K03"},
      {{10, 20, -30}, FilterType::ValueBottomPercent, 0, "K03"},
      {{10, 20, -30}, FilterType::ValueBottomPercent, 0.5, "K01 K02 K03"},
      {{10, 20, -30}, FilterType::ValueTopPercent, 0, "K02"},
      {{10, 20, -30}, FilterType::ValueTopPercent, 0.5, "K01 K02 K03"},
      {{-5, -10, -20}, FilterType::ValueBottomPercent, 0, "K03"},
      {{-5, -10, -20}, FilterType::ValueTopPercent, 0, "K01"},
  };
  for (const Case& c : cases) {
    EXPECT_EQ(kept_items({c.amounts}, c.type, c.percent), c.kept) << static_cast<int>(c.type) << " " << c.percent;
  }
}

// Measured in Excel: on an inner field each outer item is filtered apart, without the items it has no record of.
TEST(PivotEvaluator, ValueSumFilterOfAnInnerFieldStopsInsideATie) {
  struct Case {
    std::vector<double> first;
    std::vector<double> second;
    FilterType type;
    double amount;
    const char* kept;
  };
  constexpr double kNone = std::numeric_limits<double>::quiet_NaN();
  const Case cases[] = {
      {{20, 10, 20, 20, 30, 20},
       {10, 20, 20, 10, 20, 20},
       FilterType::ValueTopSum,
       55,
       "R1 K04 K05 K06 R2 K02 K05 K06"},
      {{20, 10, 20, 20, 30, 20},
       {10, 20, 20, 10, 20, 20},
       FilterType::ValueBottomSum,
       45,
       "R1 K02 K03 K04 R2 K01 K03 K04 K05"},
      {{20, kNone, 20, 20, kNone, 20, 20},
       {kNone, 20, 20, 20, 20, 20, 20},
       FilterType::ValueTopSum,
       45,
       "R1 K01 K06 K07 R2 K05 K06 K07"},
      {{20, kNone, 20, 20, kNone, 20, 20},
       {kNone, 20, 20, 20, 20, 20, 20},
       FilterType::ValueBottomSum,
       45,
       "R1 K01 K04 K06 R2 K03 K04 K05"},
  };
  for (const Case& c : cases) {
    EXPECT_EQ(kept_items({c.first, c.second}, c.type, c.amount), c.kept) << static_cast<int>(c.type) << " " << c.amount;
  }
}

// The items a filter on Product keeps, in name order, as "K01 K02". `amounts` holds the amounts of each item K01, K02,
// ... per outer item R1, R2, ... Product is laid out on `axis`; on the columns the outer items are the rows.
// `descending` sorts Product by its amount.
std::string kept_products(const std::vector<std::vector<double>>& amounts, PivotAxis axis, FilterType type,
                          double amount, std::optional<bool> descending) {
  PivotCache cache;
  cache.set_cache_id(1);
  cache.mutable_fields().push_back(PivotCacheField{"Region", {}});
  cache.mutable_fields().push_back(PivotCacheField{"Product", {}});
  cache.mutable_fields().push_back(PivotCacheField{"Amount", {}});
  const bool across = axis == PivotAxis::Col;
  PivotTable table = across ? build_sum_amount_table({0}, {1}) : build_sum_amount_table({1}, {});
  for (std::size_t i = 0; i < amounts.size(); ++i) {
    const Value label = owned_text(cache, std::string(i < 9U ? "K0" : "K") + std::to_string(i + 1U));
    cache.mutable_fields()[1].shared_items.push_back(label);
    PivotItem item;
    item.has_cache_index = true;
    item.cache_index = static_cast<std::uint32_t>(i);
    table.mutable_fields()[1].items.push_back(item);
    for (std::size_t r = 0; r < amounts[i].size(); ++r) {
      PivotCacheRecord rec;
      rec.cells = {owned_text(cache, "R" + std::to_string(r + 1U)), label, Value::number(amounts[i][r])};
      cache.mutable_records().push_back(std::move(rec));
    }
  }
  if (descending.has_value()) {
    table.mutable_fields()[1].sort.by_field = "Amount";
    table.mutable_fields()[1].sort.ascending = !*descending;
  }
  PivotFilter f;
  f.axis = axis;
  f.field_name = "Product";
  f.type = type;
  f.value = amount;
  table.mutable_active_filters().push_back(f);
  const auto r_or = evaluate(table, cache);
  EXPECT_TRUE(static_cast<bool>(r_or));
  std::vector<std::string> labels;
  if (r_or) {
    for (const auto& node : across ? r_or.value().cols : r_or.value().rows) {
      labels.push_back(node.label);
    }
  }
  std::sort(labels.begin(), labels.end());
  std::string out;
  for (const std::string& label : labels) {
    out += (out.empty() ? "" : " ") + label;
  }
  return out;
}

// Measured in Excel: in a field sorted by value the ties are taken from the stored order of its items, not from the
// order shown.
TEST(PivotEvaluator, ValueFilterTiesOfAFieldSortedByValueFollowTheStoredItems) {
  EXPECT_EQ(kept_products({{20}, {20}, {20}, {20}, {30}, {30}, {10}, {20}, {10}}, PivotAxis::Row,
                          FilterType::ValueBottomSum, 66, /*descending=*/true),
            "K01 K03 K04 K07 K09");
  EXPECT_EQ(kept_products({{20}, {20}, {20}, {20}, {20}, {10}, {10}, {20}, {20}, {20}, {30}}, PivotAxis::Row,
                          FilterType::ValueTopPercent, 33, /*descending=*/false),
            "K01 K09 K11");
}

// Measured in Excel: a column field keeps the same tied items a row field does.
TEST(PivotEvaluator, ValueFilterOfAColumnFieldStopsInsideATie) {
  EXPECT_EQ(kept_products({{5, 35}, {15, 25}, {10, 30}, {15, 25}, {10, 10}, {5, 15}, {10, 20}}, PivotAxis::Col,
                          FilterType::ValueTopSum, 78, std::nullopt),
            "K01 K03");
  EXPECT_EQ(kept_products({{15, 15}, {15, 15}, {5, 25}, {15, 15}, {5, 15}, {10, 10}, {5, 25}, {15, 5}, {10, 30}},
                          PivotAxis::Col, FilterType::ValueBottomPercent, 48, std::nullopt),
            "K01 K05 K06 K07 K08");
  EXPECT_EQ(kept_products({{10, 10}, {5, 35}, {5, 15}, {15, 5}, {15, 5}, {5, 15}, {15, 5}, {15, 5}, {15, 5}},
                          PivotAxis::Col, FilterType::ValueTopPercent, 49, std::nullopt),
            "K01 K02 K06 K08");
}

// Many equal items cost no more than a few passes, whatever lies above or below them.
TEST(PivotEvaluator, ValueSumFilterOverManyTiedItemsFinishes) {
  constexpr std::size_t kItems = 300000;
  for (const double other : {0.0, 2.0}) {
    AxisScores axis;
    axis.scores.assign(kItems, 1.0);
    axis.all_blank.assign(kItems, false);
    axis.scores[kItems / 3U] = other;
    for (const FilterType type : {FilterType::ValueTopSum, FilterType::ValueBottomSum}) {
      PivotFilter f;
      f.type = type;
      f.value = 1000.0;
      const auto keep = build_value_filter_keep(f, axis);
      ASSERT_TRUE(keep.has_value());
      const bool takes_other = (type == FilterType::ValueTopSum) == (other > 1.0);
      EXPECT_EQ((*keep)[kItems / 3U], takes_other);
      EXPECT_EQ(std::count(keep->begin(), keep->end(), true), takes_other ? 1001 - static_cast<int>(other) : 1000);
    }
  }
}

// A top percent or top sum of 0 keeps the highest item, as a count of 0 does.
TEST(PivotEvaluator, ValueTopPercentAndSumOfZeroKeepTheHighestItem) {
  PivotCache cache;
  cache.set_cache_id(1);
  cache.mutable_fields().push_back(PivotCacheField{"Region", {}});
  cache.mutable_fields().push_back(PivotCacheField{"Amount", {}});
  const std::pair<const char*, double> items[] = {{"a", 1.0}, {"b", 2.0}, {"c", 3.0}, {"d", 4.0}, {"e", 5.0}};
  for (const auto& [label, amount] : items) {
    PivotCacheRecord rec;
    rec.cells = {owned_text(cache, label), Value::number(amount)};
    cache.mutable_records().push_back(std::move(rec));
  }
  const auto kept = [&cache](FilterType type, double amount) {
    PivotTable table;
    table.set_pivot_cache_id(1);
    PivotField rf;
    rf.source_name = "Region";
    rf.axis = PivotAxis::Row;
    PivotField af;
    af.source_name = "Amount";
    af.axis = PivotAxis::Value;
    table.mutable_fields().push_back(std::move(rf));
    table.mutable_fields().push_back(std::move(af));
    table.mutable_row_field_order() = {0};
    PivotDataField sum;
    sum.name = "Sum of Amount";
    sum.field_index = 1;
    sum.aggregation = Aggregation::Sum;
    table.mutable_data_fields().push_back(std::move(sum));
    table.set_grand_totals(/*rows=*/false, /*cols=*/false);
    PivotFilter f;
    f.axis = PivotAxis::Row;
    f.field_name = "Region";
    f.type = type;
    f.value = amount;
    table.mutable_active_filters().push_back(f);
    auto r_or = evaluate(table, cache);
    EXPECT_TRUE(static_cast<bool>(r_or));
    std::string labels;
    if (r_or) {
      for (const auto& row : r_or.value().rows) {
        labels += row.label;
      }
    }
    return labels;
  };
  EXPECT_EQ(kept(FilterType::ValueTopPercent, 0.0), "e");
  EXPECT_EQ(kept(FilterType::ValueTopSum, 0.0), "e");
  EXPECT_EQ(kept(FilterType::ValueTopPercent, 100.0), "abcde");
  EXPECT_EQ(kept(FilterType::ValueTopPercent, 101.0), "abcde");
  EXPECT_EQ(kept(FilterType::ValueTop10, 0.0), "e");
  EXPECT_EQ(kept(FilterType::ValueTop10, 2.5), "de");
  EXPECT_EQ(kept(FilterType::ValueTop10, 501.0), "abcde");
  EXPECT_EQ(kept(FilterType::ValueTopSum, -1.0), "");
}

TEST(PivotEvaluator, AxisFieldsOverAnEmptyCacheEvaluateToNoLeaves) {
  // Row and column fields with no records leave zero leaves on both axes,
  // so the value-filter pass sees an empty bucket matrix.
  PivotCache cache;
  cache.set_cache_id(1);
  for (const char* name : {"Region", "Product", "Amount"}) {
    cache.mutable_fields().push_back(PivotCacheField{name, {}});
  }
  for (const auto& col : {std::vector<std::uint32_t>{}, std::vector<std::uint32_t>{1}}) {
    const PivotTable table = build_sum_amount_table({0}, col);
    const auto r_or = evaluate(table, cache);
    ASSERT_TRUE(static_cast<bool>(r_or));
    EXPECT_TRUE(r_or.value().rows.empty());
  }
}

TEST(PivotEvaluator, RowValueFilterCompactsEveryLeafIndexedStructure) {
  PivotCache cache = build_subtotal_grid_cache();
  PivotTable table = build_subtotal_grid_table();

  // Region scores are North=99 and South=990, so Top-1 keeps both South
  // leaves and prunes the whole North group.
  PivotFilter f;
  f.axis = PivotAxis::Row;
  f.field_name = "Region";
  f.type = FilterType::ValueTop10;
  f.value = 1;
  table.mutable_active_filters().push_back(std::move(f));

  auto r_or = evaluate(table, cache);
  ASSERT_TRUE(static_cast<bool>(r_or)) << r_or.error().message();
  const PivotResult& r = r_or.value();

  // Two surviving row leaves; every row-leaf-indexed structure agrees.
  const std::size_t surviving_rows = 2U;
  ASSERT_EQ(r.values.size(), surviving_rows);
  EXPECT_EQ(r.row_leaf_totals.size(), surviving_rows);
  ASSERT_EQ(r.col_subtotals.size(), 2U);  // One per Year.
  for (const ColSubtotal& col_subtotal : r.col_subtotals) {
    EXPECT_EQ(col_subtotal.values.size(), surviving_rows);
  }

  // The pruned group's subtotal is gone.
  ASSERT_EQ(r.row_subtotals.size(), 1U);
  ASSERT_EQ(r.row_subtotals[0].labels.size(), 1U);
  EXPECT_EQ(r.row_subtotals[0].labels[0], "South");
  ASSERT_EQ(r.rows.size(), 1U);
  EXPECT_EQ(r.rows[0].label, "South");

  // Cross-axis structures on the surviving subtotal keep the column index
  // space untouched.
  EXPECT_EQ(r.row_subtotals[0].col_values.size(), 4U);
  EXPECT_EQ(r.row_subtotals[0].col_subtotal_values.size(), r.col_subtotals.size());

  // A column subtotal now reads the surviving rows: South/A over 2024 is
  // 10*(1+2)=30 and South/B is 20*(1+2)=60. Reading the pre-filter index
  // space would surface the pruned North rows (3 and 6).
  ASSERT_EQ(r.col_subtotals[0].values[0].size(), 1U);
  EXPECT_EQ(r.col_subtotals[0].values[0][0].as_number(), 30.0);
  EXPECT_EQ(r.col_subtotals[0].values[1][0].as_number(), 60.0);
  EXPECT_EQ(r.col_subtotals[1].values[0][0].as_number(), 300.0);
  EXPECT_EQ(r.col_subtotals[1].values[1][0].as_number(), 600.0);
}

TEST(PivotEvaluator, ColValueFilterCompactsEveryLeafIndexedStructure) {
  PivotCache cache = build_subtotal_grid_cache();
  PivotTable table = build_subtotal_grid_table();

  // Year scores are 2024=99 and 2025=990, so Top-1 keeps the 2025 quarters
  // and prunes the whole 2024 group.
  PivotFilter f;
  f.axis = PivotAxis::Col;
  f.field_name = "Year";
  f.type = FilterType::ValueTop10;
  f.value = 1;
  table.mutable_active_filters().push_back(std::move(f));

  auto r_or = evaluate(table, cache);
  ASSERT_TRUE(static_cast<bool>(r_or)) << r_or.error().message();
  const PivotResult& r = r_or.value();

  // Two surviving column leaves; every column-leaf-indexed structure agrees.
  const std::size_t surviving_cols = 2U;
  ASSERT_EQ(r.values.size(), 4U);  // The row axis is untouched.
  for (const auto& row_slot : r.values) {
    EXPECT_EQ(row_slot.size(), surviving_cols);
  }
  EXPECT_EQ(r.col_leaf_totals.size(), surviving_cols);
  ASSERT_EQ(r.row_subtotals.size(), 2U);  // One per Region.
  for (const RowSubtotal& row_subtotal : r.row_subtotals) {
    EXPECT_EQ(row_subtotal.col_values.size(), surviving_cols);
  }

  // The pruned group's column subtotal is gone, and so is its slot in every
  // row x column subtotal intersection.
  ASSERT_EQ(r.col_subtotals.size(), 1U);
  ASSERT_EQ(r.col_subtotals[0].labels.size(), 1U);
  EXPECT_EQ(r.col_subtotals[0].labels[0], "2025");
  for (const RowSubtotal& row_subtotal : r.row_subtotals) {
    EXPECT_EQ(row_subtotal.col_subtotal_values.size(), r.col_subtotals.size());
  }
  ASSERT_EQ(r.cols.size(), 1U);
  EXPECT_EQ(r.cols[0].label, "2025");

  // North's subtotal row now reads the surviving columns: (1+2)*10=30 at
  // 2025/Q1 and (1+2)*20=60 at 2025/Q2, with 90 at the 2025 subtotal column.
  const RowSubtotal& north = r.row_subtotals[0];
  ASSERT_EQ(north.labels.size(), 1U);
  ASSERT_EQ(north.labels[0], "North");
  ASSERT_EQ(north.col_values[0].size(), 1U);
  EXPECT_EQ(north.col_values[0][0].as_number(), 30.0);
  EXPECT_EQ(north.col_values[1][0].as_number(), 60.0);
  EXPECT_EQ(north.col_subtotal_values[0][0].as_number(), 90.0);
}

TEST(PivotEvaluator, ThreeLevelRowAxisNumbersLeavesAndSubtotalsPerDepth) {
  PivotCache cache = build_subtotal_grid_cache();
  PivotTable table = build_subtotal_grid_table();
  table.mutable_row_field_order() = {0, 1, 2};  // Region / Product / Year.
  table.mutable_col_field_order() = {3};        // Quarter.
  table.set_grand_totals(/*rows=*/false, /*cols=*/false);

  auto r_or = evaluate(table, cache);
  ASSERT_TRUE(static_cast<bool>(r_or)) << r_or.error().message();
  const PivotResult& r = r_or.value();

  // 2 regions x 2 products x 2 years = 8 leaves, 2 quarter columns.
  ASSERT_EQ(r.rows.size(), 2U);
  ASSERT_EQ(r.rows[0].label, "North");
  ASSERT_EQ(r.rows[0].children.size(), 2U);
  ASSERT_EQ(r.rows[0].children[0].label, "A");
  ASSERT_EQ(r.rows[0].children[0].children.size(), 2U);
  EXPECT_EQ(r.rows[0].children[0].children[0].label, "2024");
  EXPECT_EQ(r.rows[0].children[0].children[1].label, "2025");
  ASSERT_EQ(r.values.size(), 8U);
  ASSERT_EQ(r.values[0].size(), 2U);

  // Leaf order is DFS pre-order over the three levels; the record buckets
  // have to follow the same numbering or the values land on the wrong rows.
  // Cell value is `row base * quarter multiplier` (North/A base 1,
  // North/B 2, South/A 10, South/B 20; 2024 Q1/Q2 = 1/2, 2025 = 10/20).
  const std::vector<std::vector<double>> expected = {
      {1.0, 2.0}, {10.0, 20.0}, {2.0, 4.0}, {20.0, 40.0}, {10.0, 20.0}, {100.0, 200.0}, {20.0, 40.0}, {200.0, 400.0},
  };
  for (std::size_t leaf = 0; leaf < expected.size(); ++leaf) {
    for (std::size_t col = 0; col < 2U; ++col) {
      EXPECT_EQ(r.values[leaf][col][0].as_number(), expected[leaf][col]) << "leaf=" << leaf << " col=" << col;
    }
  }

  // One subtotal per interior owner: four at Region/Product, two at Region,
  // emitted in the post-order the row walk produces.
  ASSERT_EQ(r.row_subtotals.size(), 6U);
  const std::vector<std::vector<std::string>> expected_labels = {
      {"North", "A"}, {"North", "B"}, {"North"}, {"South", "A"}, {"South", "B"}, {"South"},
  };
  const std::vector<double> expected_totals = {33.0, 66.0, 99.0, 330.0, 660.0, 990.0};
  for (std::size_t i = 0; i < r.row_subtotals.size(); ++i) {
    EXPECT_EQ(r.row_subtotals[i].labels, expected_labels[i]) << "subtotal=" << i;
    EXPECT_EQ(r.row_subtotals[i].depth, expected_labels[i].size() - 1U) << "subtotal=" << i;
    ASSERT_EQ(r.row_subtotals[i].values.size(), 1U);
    EXPECT_EQ(r.row_subtotals[i].values[0].as_number(), expected_totals[i]) << "subtotal=" << i;
  }
}

TEST(PivotEvaluator, RowValueFilterCollapsesEmptiedBranchesOfAThreeLevelAxis) {
  PivotCache cache = build_subtotal_grid_cache();
  PivotTable table = build_subtotal_grid_table();
  table.mutable_row_field_order() = {0, 1, 2};
  table.mutable_col_field_order() = {3};
  table.set_grand_totals(/*rows=*/false, /*cols=*/false);

  // Year scores across the two quarter columns are 3, 30, 6, 60, 30, 300,
  // 60, 600. Greater-than-100 keeps South/A/2025 and South/B/2025 only, so
  // all of North and both 2024 leaves under South disappear.
  PivotFilter f;
  f.axis = PivotAxis::Row;
  f.field_name = "Year";
  f.type = FilterType::ValueGreaterThan;
  f.value = 100.0;
  table.mutable_active_filters().push_back(std::move(f));

  auto r_or = evaluate(table, cache);
  ASSERT_TRUE(static_cast<bool>(r_or)) << r_or.error().message();
  const PivotResult& r = r_or.value();

  // The North branch is gone at every depth; South keeps both products but
  // only their 2025 child.
  ASSERT_EQ(r.rows.size(), 1U);
  EXPECT_EQ(r.rows[0].label, "South");
  ASSERT_EQ(r.rows[0].children.size(), 2U);
  for (const AxisHierarchyNode& product : r.rows[0].children) {
    ASSERT_EQ(product.children.size(), 1U);
    EXPECT_EQ(product.children[0].label, "2025");
  }

  ASSERT_EQ(r.values.size(), 2U);
  EXPECT_EQ(r.values[0][0][0].as_number(), 100.0);  // South/A/2025 Q1.
  EXPECT_EQ(r.values[0][1][0].as_number(), 200.0);  // South/A/2025 Q2.
  EXPECT_EQ(r.values[1][0][0].as_number(), 200.0);  // South/B/2025 Q1.
  EXPECT_EQ(r.values[1][1][0].as_number(), 400.0);  // South/B/2025 Q2.
  EXPECT_EQ(r.row_leaf_totals.size(), 2U);

  // Only the owners that still cover a surviving leaf keep a subtotal.
  ASSERT_EQ(r.row_subtotals.size(), 3U);
  const std::vector<std::vector<std::string>> expected_labels = {{"South", "A"}, {"South", "B"}, {"South"}};
  for (std::size_t i = 0; i < r.row_subtotals.size(); ++i) {
    EXPECT_EQ(r.row_subtotals[i].labels, expected_labels[i]) << "subtotal=" << i;
  }
  // A surviving subtotal is re-aggregated from just its surviving leaves,
  // matching Excel's own Top-N grand total (verified against
  // pivot_value_date_filters.xlsx / pivot_recurring_period_filter.xlsx):
  // South/A = 100 + 200 = 300; South (both products) = 300 + 200 + 400 = 900.
  EXPECT_EQ(r.row_subtotals[0].values[0].as_number(), 300.0);
  EXPECT_EQ(r.row_subtotals[2].values[0].as_number(), 900.0);
}

TEST(PivotEvaluator, ValueFilterRecalculatesGrandTotalFromSurvivingLeavesOnly) {
  PivotCache cache = build_basic_cache();
  PivotTable table = build_sum_amount_table(/*row=*/{0}, /*col=*/{});
  table.set_grand_totals(/*rows=*/true, /*cols=*/true);

  // North totals 175 (100+50+25), South totals 500 (200+300). Top-1
  // keeps South only.
  PivotFilter f;
  f.axis = PivotAxis::Row;
  f.field_name = "Region";
  f.type = FilterType::ValueTop10;
  f.value = 1;
  table.mutable_active_filters().push_back(std::move(f));

  auto r_or = evaluate(table, cache);
  ASSERT_TRUE(static_cast<bool>(r_or)) << r_or.error().message();
  const PivotResult& r = r_or.value();

  ASSERT_EQ(r.rows.size(), 1U);
  EXPECT_EQ(r.rows[0].label, "South");
  ASSERT_FALSE(r.grand_totals.empty());
  EXPECT_EQ(r.grand_totals[0].as_number(), 500.0);
  ASSERT_TRUE(r.grand_total.is_number());
  EXPECT_EQ(r.grand_total.as_number(), 500.0);
}

TEST(PivotEvaluator, ValueFiltersPreserveCustomRowSubtotalAggregations) {
  struct Case {
    const char* field;
    PivotAxis axis;
    double threshold;
    double north_average;
    double north_max;
    double north_column_base;
    std::size_t subtotal_count;
    std::vector<double> multipliers;
  };
  const Case cases[] = {
      {"Product", PivotAxis::Row, 0.0, 12.375, 40.0, 1.5, 4U, {1.0, 2.0, 10.0, 20.0}},
      {"Product", PivotAxis::Row, 500.0, 16.5, 40.0, 2.0, 2U, {1.0, 2.0, 10.0, 20.0}},
      {"Year", PivotAxis::Col, 500.0, 22.5, 40.0, 1.5, 4U, {10.0, 20.0}},
  };
  for (const Case& c : cases) {
    SCOPED_TRACE(std::string(c.field) + ":" + std::to_string(c.threshold));
    PivotCache cache = build_subtotal_grid_cache();
    PivotTable table = build_subtotal_grid_table();
    table.mutable_fields()[0].subtotal_fns = {SubtotalFn::Average, SubtotalFn::Max};
    PivotFilter filter;
    filter.axis = c.axis;
    filter.field_name = c.field;
    filter.type = FilterType::ValueGreaterThan;
    filter.value = c.threshold;
    table.mutable_active_filters().push_back(std::move(filter));

    auto evaluated = evaluate(table, cache);
    ASSERT_TRUE(static_cast<bool>(evaluated));
    const PivotResult& result = evaluated.value();
    ASSERT_EQ(result.row_subtotals.size(), c.subtotal_count);
    for (std::size_t i = 0; i < result.row_subtotals.size(); ++i) {
      const RowSubtotal& subtotal = result.row_subtotals[i];
      ASSERT_EQ(subtotal.labels.size(), 1U);
      if (c.subtotal_count == 2U) {
        EXPECT_EQ(subtotal.labels[0], "South");
      }
      const double region_scale = subtotal.labels[0] == "North" ? 1.0 : 10.0;
      EXPECT_TRUE(subtotal.labels[0] == "North" || subtotal.labels[0] == "South");
      const bool average = i % 2U == 0U;
      const double total = (average ? c.north_average : c.north_max) * region_scale;
      ASSERT_EQ(subtotal.values.size(), 1U);
      ASSERT_TRUE(subtotal.values[0].is_number());
      EXPECT_EQ(subtotal.values[0].as_number(), total);
      ASSERT_EQ(subtotal.col_values.size(), c.multipliers.size());
      for (std::size_t col = 0; col < c.multipliers.size(); ++col) {
        ASSERT_EQ(subtotal.col_values[col].size(), 1U);
        ASSERT_TRUE(subtotal.col_values[col][0].is_number());
        const double column_base = average ? c.north_column_base : 2.0;
        EXPECT_EQ(subtotal.col_values[col][0].as_number(), column_base * region_scale * c.multipliers[col]);
      }
    }
  }
}

TEST(CheckedIndex, RejectsEveryDoubleOutsideTheContainerBound) {
  constexpr double kNaN = std::numeric_limits<double>::quiet_NaN();
  constexpr double kInf = std::numeric_limits<double>::infinity();
  constexpr std::size_t kLimit = 4;

  EXPECT_FALSE(index_from_double(kNaN, kLimit).has_value());
  EXPECT_FALSE(index_from_double(kInf, kLimit).has_value());
  EXPECT_FALSE(index_from_double(-kInf, kLimit).has_value());
  EXPECT_FALSE(index_from_double(-1.0, kLimit).has_value());
  EXPECT_FALSE(index_from_double(static_cast<double>(kLimit), kLimit).has_value());
  EXPECT_FALSE(index_from_double(static_cast<double>(kLimit) + 1.0, kLimit).has_value());
  EXPECT_FALSE(index_from_double(1e30, kLimit).has_value());
  EXPECT_FALSE(index_from_double(9007199254740992.0, kLimit).has_value());  // 2^53.

  // In-domain values, including the negative zero that compares equal to 0.
  EXPECT_EQ(index_from_double(0.0, kLimit), std::optional<std::size_t>{0});
  EXPECT_EQ(index_from_double(-0.0, kLimit), std::optional<std::size_t>{0});
  EXPECT_EQ(index_from_double(0.5, kLimit), std::optional<std::size_t>{0});
  EXPECT_EQ(index_from_double(static_cast<double>(kLimit) - 1.0, kLimit), std::optional<std::size_t>{kLimit - 1});

  // An empty container has no valid index at all.
  EXPECT_FALSE(index_from_double(0.0, 0U).has_value());
  EXPECT_FALSE(index_from_double(kNaN, 0U).has_value());
}

}  // namespace
}  // namespace formulon::pivot
