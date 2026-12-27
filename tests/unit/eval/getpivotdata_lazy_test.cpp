//
// Unit tests for the GETPIVOTDATA lazy form. The Ref-anchor path
// requires a workbook + pivot fixture so it cannot be expressed via
// the formula-only `EvalSource` helper. This file builds the workbook
// directly via the storage-layer + pivot-data-model APIs (no xlsx /
// no OOXML reader) and exercises the lookup path:
//
//   * data-field name + anchor only -> grand total
//   * single (row-axis field, item) pair -> per-leaf aggregation
//   * unknown field / item -> #REF!
//   * anchor not over a pivot -> #REF!
//   * arity / shape errors -> #REF!
//   * argument errors propagate verbatim
//
// All values are constructed in-memory; the OOXML wiring lands in a
// follow-up PR (the pivot reader will populate the same `PivotCache`
// and `PivotTable` structures these tests build by hand).

#include "eval/getpivotdata_lazy.h"

#include <algorithm>
#include <cstdint>
#include <memory>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "eval/eval_context.h"
#include "eval/eval_state.h"
#include "eval/function_registry.h"
#include "eval/recalc_engine.h"
#include "eval/tree_walker.h"
#include "excel_profile.h"
#include "gtest/gtest.h"
#include "parser/ast.h"
#include "parser/parser.h"
#include "pivot/field_grouping.h"
#include "pivot/pivot_cache.h"
#include "pivot/pivot_index.h"
#include "pivot/pivot_locale.h"
#include "pivot/pivot_table.h"
#include "pivot/pivot_types.h"
#include "sheet.h"
#include "utils/arena.h"
#include "utils/date_time.h"
#include "utils/error.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace eval {
namespace {

// Parses `src` and evaluates against `ctx`.
Value EvalWith(std::string_view src, const EvalContext& ctx) {
  static thread_local Arena arena;
  arena.reset();
  parser::Parser p(src, arena);
  parser::AstNode* root = p.parse();
  EXPECT_NE(root, nullptr) << "parse failed for: " << src;
  if (root == nullptr) {
    return Value::error(ErrorCode::Name);
  }
  return evaluate(*root, arena, default_registry(), ctx);
}

// Pushes `s` into the cache's text storage so the returned `Value::text`
// holds a stable view for the lifetime of the cache.
Value owned_text(pivot::PivotCache& cache, std::string s) {
  cache.mutable_text_storage().push_back(std::move(s));
  return Value::text(cache.text_storage().back());
}

// ---------------------------------------------------------------------------
// Fixture: a one-sheet workbook with a Region/Amount pivot anchored at
// A3:B7.
//
//   Cache (cache_id=1):
//     Field 0 = "Region"  (shared_items: ["North", "South"])
//     Field 1 = "Amount"  (range-typed)
//
//   Records:
//     North 100
//     North 200
//     South 300
//     South 400
//
//   Table (cache_id=1, anchor 2..6 row, 0..1 col):
//     row_field_order = [0]      // Region
//     col_field_order = []        // no col axis
//     data_fields     = [{"Sum of Amount", 1, Sum}]
//
//   Expected aggregates:
//     North leaf    = 300
//     South leaf    = 700
//     grand total   = 1000
// ---------------------------------------------------------------------------

// Builds the cache (cache_id = 1).
std::unique_ptr<pivot::PivotCache> BuildBasicCache() {
  auto cache = std::make_unique<pivot::PivotCache>();
  cache->set_cache_id(1U);

  pivot::PivotCacheField region_field;
  region_field.name = "Region";
  region_field.shared_items.push_back(owned_text(*cache, "North"));
  region_field.shared_items.push_back(owned_text(*cache, "South"));
  cache->mutable_fields().push_back(std::move(region_field));

  pivot::PivotCacheField amount_field;
  amount_field.name = "Amount";
  cache->mutable_fields().push_back(std::move(amount_field));

  auto add = [&](double region_idx, double amount) {
    pivot::PivotCacheRecord rec;
    rec.cells.push_back(Value::number(region_idx));
    rec.cells.push_back(Value::number(amount));
    cache->mutable_records().push_back(std::move(rec));
  };
  add(0.0, 100.0);  // North 100
  add(0.0, 200.0);  // North 200
  add(1.0, 300.0);  // South 300
  add(1.0, 400.0);  // South 400
  return cache;
}

// Builds the pivot table (cache_id = 1) anchored at (2, 0)..(6, 1).
std::unique_ptr<pivot::PivotTable> BuildBasicTable() {
  auto table = std::make_unique<pivot::PivotTable>();
  table->set_name("PivotTable1");
  table->set_pivot_cache_id(1U);

  pivot::PivotField region_f;
  region_f.source_name = "Region";
  region_f.axis = pivot::PivotAxis::Row;
  table->mutable_fields().push_back(std::move(region_f));

  pivot::PivotField amount_f;
  amount_f.source_name = "Amount";
  amount_f.axis = pivot::PivotAxis::Value;
  table->mutable_fields().push_back(std::move(amount_f));

  pivot::PivotDataField sum_amount;
  sum_amount.name = "Sum of Amount";
  sum_amount.field_index = 1U;  // Amount in `fields()`.
  sum_amount.aggregation = pivot::Aggregation::Sum;
  table->mutable_data_fields().push_back(std::move(sum_amount));

  table->mutable_row_field_order().push_back(0U);  // Region.
  table->set_anchor(2U, 0U, 5U, 2U);
  return table;
}

// Builds a single-sheet workbook with the basic pivot wired in. The
// pivot anchor is at row 2 col 0 (A3 in 1-based). Cells are not
// populated; the storage layer treats unset coordinates as blank.
Workbook BuildBasicWorkbook() {
  Workbook wb = Workbook::create();
  wb.add_pivot_cache(BuildBasicCache());
  wb.sheet(0).add_pivot_table(BuildBasicTable());
  return wb;
}

// A one-field pivot whose two source values render to the same caption. The
// underlying types remain distinct so GETPIVOTDATA must use typed identity
// before it considers a display-label fallback.
Workbook BuildNumericTextCollisionWorkbook() {
  auto cache = std::make_unique<pivot::PivotCache>();
  cache->set_cache_id(1U);
  pivot::PivotCacheField region_field;
  region_field.name = "Region";
  cache->mutable_fields().push_back(std::move(region_field));
  pivot::PivotCacheField amount_field;
  amount_field.name = "Amount";
  cache->mutable_fields().push_back(std::move(amount_field));

  pivot::PivotCacheRecord numeric;
  numeric.cells = {Value::number(1.0), Value::number(30.0)};
  cache->mutable_records().push_back(std::move(numeric));
  pivot::PivotCacheRecord text;
  text.cells = {owned_text(*cache, "1"), Value::number(40.0)};
  cache->mutable_records().push_back(std::move(text));

  auto table = BuildBasicTable();
  Workbook wb = Workbook::create();
  wb.add_pivot_cache(std::move(cache));
  wb.sheet(0).add_pivot_table(std::move(table));
  return wb;
}

// A two-axis pivot where both distinct fields expose the same custom caption.
// A GETPIVOTDATA field name matching that caption is ambiguous and must not
// silently bind to whichever axis happens to appear first in the model.
Workbook BuildDuplicateCaptionWorkbook() {
  auto cache = std::make_unique<pivot::PivotCache>();
  cache->set_cache_id(1U);
  for (const char* name : {"Region", "Product", "Amount"}) {
    pivot::PivotCacheField field;
    field.name = name;
    cache->mutable_fields().push_back(std::move(field));
  }
  auto add = [&](const char* region, const char* product, double amount) {
    pivot::PivotCacheRecord record;
    record.cells = {owned_text(*cache, region), owned_text(*cache, product), Value::number(amount)};
    cache->mutable_records().push_back(std::move(record));
  };
  add("North", "A", 10.0);
  add("North", "B", 20.0);
  add("South", "A", 30.0);
  add("South", "B", 40.0);

  auto table = std::make_unique<pivot::PivotTable>();
  table->set_name("PivotTable1");
  table->set_pivot_cache_id(1U);
  pivot::PivotField region;
  region.source_name = "Region";
  region.custom_name = "Axis";
  region.axis = pivot::PivotAxis::Row;
  table->mutable_fields().push_back(std::move(region));
  pivot::PivotField product;
  product.source_name = "Product";
  product.custom_name = "Axis";
  product.axis = pivot::PivotAxis::Col;
  table->mutable_fields().push_back(std::move(product));
  pivot::PivotField amount;
  amount.source_name = "Amount";
  amount.axis = pivot::PivotAxis::Value;
  table->mutable_fields().push_back(std::move(amount));
  pivot::PivotDataField sum_amount;
  sum_amount.name = "Sum of Amount";
  sum_amount.field_index = 2U;
  sum_amount.aggregation = pivot::Aggregation::Sum;
  table->mutable_data_fields().push_back(std::move(sum_amount));
  table->mutable_row_field_order().push_back(0U);
  table->mutable_col_field_order().push_back(1U);
  table->set_anchor(2U, 0U, 6U, 4U);

  Workbook wb = Workbook::create();
  wb.add_pivot_cache(std::move(cache));
  wb.sheet(0).add_pivot_table(std::move(table));
  return wb;
}

// A two-level row-axis pivot keeps the numeric/text collision under two
// different parents so the lookup must preserve both typed identity and the
// preceding-parent leaf offset.
Workbook BuildNestedCollisionWorkbook() {
  auto cache = std::make_unique<pivot::PivotCache>();
  cache->set_cache_id(1U);
  for (const char* name : {"Region", "Product", "Amount"}) {
    pivot::PivotCacheField field;
    field.name = name;
    cache->mutable_fields().push_back(std::move(field));
  }
  auto add = [&](const char* region, Value product, double amount) {
    pivot::PivotCacheRecord record;
    record.cells = {owned_text(*cache, region), product, Value::number(amount)};
    cache->mutable_records().push_back(std::move(record));
  };
  add("North", Value::number(1.0), 30.0);
  add("North", owned_text(*cache, "1"), 40.0);
  add("South", Value::number(1.0), 50.0);
  add("South", owned_text(*cache, "1"), 60.0);

  auto table = std::make_unique<pivot::PivotTable>();
  table->set_name("PivotTable1");
  table->set_pivot_cache_id(1U);
  for (const char* name : {"Region", "Product", "Amount"}) {
    pivot::PivotField field;
    field.source_name = name;
    field.axis = std::string_view(name) == "Amount" ? pivot::PivotAxis::Value : pivot::PivotAxis::Row;
    table->mutable_fields().push_back(std::move(field));
  }
  pivot::PivotDataField sum_amount;
  sum_amount.name = "Sum of Amount";
  sum_amount.field_index = 2U;
  sum_amount.aggregation = pivot::Aggregation::Sum;
  table->mutable_data_fields().push_back(std::move(sum_amount));
  table->mutable_row_field_order() = {0U, 1U};
  table->set_anchor(2U, 0U, 8U, 2U);

  Workbook wb = Workbook::create();
  wb.add_pivot_cache(std::move(cache));
  wb.sheet(0).add_pivot_table(std::move(table));
  return wb;
}

// Date / Amount with Date grouped by `periods` (en-US labels).
Workbook BuildGroupedDateWorkbook(std::uint32_t periods = pivot::date_period_bit(pivot::GroupBy::Years)) {
  auto cache = std::make_unique<pivot::PivotCache>();
  cache->set_cache_id(1U);
  cache->mutable_fields().push_back(pivot::PivotCacheField{"Date", {}});
  cache->mutable_fields().push_back(pivot::PivotCacheField{"Amount", {}});
  auto add = [&](int year, unsigned month, unsigned day, double amount) {
    pivot::PivotCacheRecord record;
    record.cells = {Value::number(date_time::serial_from_ymd(year, month, day, false)), Value::number(amount)};
    record.cell_is_date = {true, false};
    cache->mutable_records().push_back(std::move(record));
  };
  add(2024, 1U, 1U, 10.0);
  add(2024, 6U, 15U, 20.0);
  add(2025, 3U, 1U, 40.0);

  auto table = std::make_unique<pivot::PivotTable>();
  table->set_name("PivotTable1");
  table->set_pivot_cache_id(1U);
  pivot::PivotField date;
  date.source_name = "Date";
  date.axis = pivot::PivotAxis::Row;
  table->mutable_fields().push_back(std::move(date));
  pivot::PivotField amount;
  amount.source_name = "Amount";
  amount.axis = pivot::PivotAxis::Value;
  table->mutable_fields().push_back(std::move(amount));
  pivot::PivotDataField sum_amount;
  sum_amount.name = "Sum of Amount";
  sum_amount.field_index = 1U;
  sum_amount.aggregation = pivot::Aggregation::Sum;
  table->mutable_data_fields().push_back(std::move(sum_amount));
  table->mutable_row_field_order() = {0U};
  table->set_anchor(2U, 0U, 5U, 2U);

  Workbook wb = Workbook::create();
  wb.add_pivot_cache(std::move(cache));
  wb.sheet(0).add_pivot_table(std::move(table));
  EXPECT_TRUE(static_cast<bool>(pivot::set_date_group(wb, 0U, 0U, 0U, periods, pivot::CalendarSystem::Gregorian, 1U,
                                                      std::nullopt, std::nullopt)));
  return wb;
}

// The basic workbook plus one record whose Region cell carries no value —
// the shape a source row with an empty row-field cell produces.
Workbook BuildBlankRegionWorkbook() {
  Workbook wb = Workbook::create();
  auto cache = BuildBasicCache();
  pivot::PivotCacheRecord blank_region;
  blank_region.cells.push_back(Value::blank());
  blank_region.cells.push_back(Value::number(500.0));
  cache->mutable_records().push_back(std::move(blank_region));
  wb.add_pivot_cache(std::move(cache));
  wb.sheet(0).add_pivot_table(BuildBasicTable());
  return wb;
}

Workbook BuildMultiDataWorkbook() {
  Workbook wb = Workbook::create();
  wb.add_pivot_cache(BuildBasicCache());
  auto table = BuildBasicTable();
  pivot::PivotDataField count_amount;
  count_amount.name = "Count of Amount";
  count_amount.field_index = 1U;
  count_amount.aggregation = pivot::Aggregation::Count;
  table->mutable_data_fields().push_back(std::move(count_amount));
  wb.sheet(0).add_pivot_table(std::move(table));
  return wb;
}

// Region / Product / Amt / Qty over twelve records, Sum of Amt and Sum of Qty, with `rows` and `cols` as
// the axis field orders (0 = Region, 1 = Product). East totals Amt 220 and Qty 10; Apple totals Amt 300.
Workbook BuildRegionProductWorkbook(std::vector<std::uint32_t> rows, std::vector<std::uint32_t> cols) {
  auto cache = std::make_unique<pivot::PivotCache>();
  cache->set_cache_id(1U);
  for (const char* name : {"Region", "Product", "Amt", "Qty"}) {
    pivot::PivotCacheField field;
    field.name = name;
    cache->mutable_fields().push_back(std::move(field));
  }
  auto add = [&](const char* region, const char* product, double amt, double qty) {
    pivot::PivotCacheRecord record;
    record.cells = {owned_text(*cache, region), owned_text(*cache, product), Value::number(amt), Value::number(qty)};
    cache->mutable_records().push_back(std::move(record));
  };
  add("East", "Apple", 10.0, 1.0);
  add("West", "Apple", 20.0, 2.0);
  add("North", "Apple", 30.0, 3.0);
  add("East", "Pear", 40.0, 4.0);
  add("West", "Pear", 50.0, 1.0);
  add("North", "Pear", 60.0, 2.0);
  add("East", "Apple", 70.0, 3.0);
  add("West", "Apple", 80.0, 4.0);
  add("North", "Apple", 90.0, 1.0);
  add("East", "Pear", 100.0, 2.0);
  add("West", "Pear", 110.0, 3.0);
  add("North", "Pear", 120.0, 4.0);

  auto table = std::make_unique<pivot::PivotTable>();
  table->set_name("PivotTable1");
  table->set_pivot_cache_id(1U);
  for (std::uint32_t i = 0; i < 4U; ++i) {
    pivot::PivotField field;
    field.source_name = cache->fields()[i].name;
    field.axis = pivot::PivotAxis::Row;
    if (i >= 2U) {
      field.axis = pivot::PivotAxis::Value;
    } else if (std::find(cols.begin(), cols.end(), i) != cols.end()) {
      field.axis = pivot::PivotAxis::Col;
    }
    table->mutable_fields().push_back(std::move(field));
  }
  for (const auto& [name, index] : {std::pair<const char*, std::uint32_t>{"Sum of Amt", 2U}, {"Sum of Qty", 3U}}) {
    pivot::PivotDataField data;
    data.name = name;
    data.field_index = index;
    data.aggregation = pivot::Aggregation::Sum;
    table->mutable_data_fields().push_back(std::move(data));
  }
  table->mutable_row_field_order() = std::move(rows);
  table->mutable_col_field_order() = std::move(cols);
  table->set_anchor(2U, 0U, 20U, 10U);

  Workbook wb = Workbook::create();
  wb.add_pivot_cache(std::move(cache));
  wb.sheet(0).add_pivot_table(std::move(table));
  return wb;
}

// ---------------------------------------------------------------------------
// Happy path
// ---------------------------------------------------------------------------

TEST(GetPivotDataLazy, AnchorOnlyReturnsGrandTotal) {
  Workbook wb = BuildBasicWorkbook();
  EvalState state;
  const EvalContext ctx(wb, wb.sheet(0), state);
  const Value v = EvalWith("=GETPIVOTDATA(\"Sum of Amount\", A3)", ctx);
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 1000.0);
}

TEST(GetPivotDataLazy, AnchorOnlyReturnsGrandTotalForSecondDataField) {
  Workbook wb = BuildMultiDataWorkbook();
  EvalState state;
  const EvalContext ctx(wb, wb.sheet(0), state);
  const Value v = EvalWith("=GETPIVOTDATA(\"Count of Amount\", A3)", ctx);
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 4.0);
}

TEST(GetPivotDataLazy, RowFieldNorthReturnsLeafSum) {
  Workbook wb = BuildBasicWorkbook();
  EvalState state;
  const EvalContext ctx(wb, wb.sheet(0), state);
  const Value v = EvalWith("=GETPIVOTDATA(\"Sum of Amount\", A3, \"Region\", \"North\")", ctx);
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 300.0);
}

TEST(GetPivotDataLazy, RowFieldSouthReturnsLeafSum) {
  Workbook wb = BuildBasicWorkbook();
  EvalState state;
  const EvalContext ctx(wb, wb.sheet(0), state);
  const Value v = EvalWith("=GETPIVOTDATA(\"Sum of Amount\", A3, \"Region\", \"South\")", ctx);
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 700.0);
}

TEST(GetPivotDataLazy, NumericAndTextItemsWithSameLabelUseTypedIdentity) {
  Workbook wb = BuildNumericTextCollisionWorkbook();
  EvalState state;
  const EvalContext ctx(wb, wb.sheet(0), state);
  const Value numeric = EvalWith("=GETPIVOTDATA(\"Sum of Amount\", A3, \"Region\", 1)", ctx);
  const Value text = EvalWith("=GETPIVOTDATA(\"Sum of Amount\", A3, \"Region\", \"1\")", ctx);
  ASSERT_TRUE(numeric.is_number());
  ASSERT_TRUE(text.is_number());
  EXPECT_EQ(numeric.as_number(), 30.0);
  EXPECT_EQ(text.as_number(), 40.0);
}

TEST(GetPivotDataLazy, DuplicateCustomCaptionAcrossAxesReturnsRef) {
  Workbook wb = BuildDuplicateCaptionWorkbook();
  EvalState state;
  const EvalContext ctx(wb, wb.sheet(0), state);
  const Value v = EvalWith("=GETPIVOTDATA(\"Sum of Amount\", A3, \"Axis\", \"North\")", ctx);
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Ref);
}

TEST(GetPivotDataLazy, RowInsertPushingThePivotOffGridIsRefused) {
  Workbook wb = BuildBasicWorkbook();
  ASSERT_TRUE(static_cast<bool>(
      wb.set_cell_formula(0U, 0U, 5U, "=GETPIVOTDATA(\"Sum of Amount\", A3, \"Region\", \"North\")")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  const Cell* before = wb.sheet(0).cell_at(0U, 5U);
  ASSERT_NE(before, nullptr);
  ASSERT_TRUE(before->cached_value.is_number());
  EXPECT_EQ(before->cached_value.as_number(), 300.0);

  const auto refused = wb.insert_rows(0U, 1U, Sheet::kMaxRows - 2U);
  ASSERT_FALSE(static_cast<bool>(refused));
  EXPECT_EQ(refused.error().code, FormulonErrorCode::kPreconditionFailed);
  ASSERT_EQ(wb.sheet(0).pivot_tables().size(), 1U);
  EXPECT_EQ(wb.sheet(0).pivot_tables()[0]->anchor_row(), 2U);
  EXPECT_EQ(wb.sheet(0).pivot_tables()[0]->anchor_col(), 0U);
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  const Cell* after = wb.sheet(0).cell_at(0U, 5U);
  ASSERT_NE(after, nullptr);
  ASSERT_TRUE(after->cached_value.is_number());
  EXPECT_EQ(after->cached_value.as_number(), 300.0);
}

TEST(GetPivotDataLazy, DistinctRowAndColumnFieldsUseTheirLeafOffsets) {
  Workbook wb = BuildDuplicateCaptionWorkbook();
  EvalState state;
  const EvalContext ctx(wb, wb.sheet(0), state);
  const Value v = EvalWith("=GETPIVOTDATA(\"Sum of Amount\", A3, \"Region\", \"South\", \"Product\", \"B\")", ctx);
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 40.0);
}

TEST(GetPivotDataLazy, NestedParentsPreserveTypedLeafIdentity) {
  Workbook wb = BuildNestedCollisionWorkbook();
  EvalState state;
  const EvalContext ctx(wb, wb.sheet(0), state);
  const Value numeric = EvalWith("=GETPIVOTDATA(\"Sum of Amount\", A3, \"Region\", \"South\", \"Product\", 1)", ctx);
  const Value text = EvalWith("=GETPIVOTDATA(\"Sum of Amount\", A3, \"Region\", \"South\", \"Product\", \"1\")", ctx);
  ASSERT_TRUE(numeric.is_number());
  ASSERT_TRUE(text.is_number());
  EXPECT_EQ(numeric.as_number(), 50.0);
  EXPECT_EQ(text.as_number(), 60.0);
}

TEST(GetPivotDataLazy, GroupedDisplayLabelIsUniqueFallback) {
  Workbook wb = BuildGroupedDateWorkbook();
  EvalState state;
  const EvalContext ctx(wb, wb.sheet(0), state);
  const Value v = EvalWith("=GETPIVOTDATA(\"Sum of Amount\", A3, \"Years (Date)\", \"2024\")", ctx);
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 30.0);
}

TEST(GetPivotDataLazy, DateGroupItemNumberIsNotAnItem) {
  // A record holds the group item's number, which is no source value and must
  // not address the group, while the group's label still does.
  Workbook wb = BuildGroupedDateWorkbook(pivot::date_period_bit(pivot::GroupBy::Months));
  EvalState state;
  const EvalContext ctx(wb, wb.sheet(0), state);
  const Value by_key = EvalWith("=GETPIVOTDATA(\"Sum of Amount\", A3, \"Months (Date)\", 1)", ctx);
  ASSERT_TRUE(by_key.is_error());
  EXPECT_EQ(by_key.as_error(), ErrorCode::Ref);
  const Value by_label = EvalWith("=GETPIVOTDATA(\"Sum of Amount\", A3, \"Months (Date)\", \"Jan\")", ctx);
  ASSERT_TRUE(by_label.is_number());
  EXPECT_EQ(by_label.as_number(), 10.0);
}

TEST(GetPivotDataLazy, AxisIdentityOwnsCopiedText) {
  Workbook wb = BuildBasicWorkbook();
  EvalState state;
  const EvalContext ctx(wb, wb.sheet(0), state);
  const Value first = EvalWith("=GETPIVOTDATA(\"Sum of Amount\", A3, \"Region\", \"North\")", ctx);
  ASSERT_TRUE(first.is_number());
  EXPECT_EQ(first.as_number(), 300.0);

  const auto& table = *wb.sheet(0).pivot_tables().front();
  const std::shared_ptr<const pivot::PivotResult> snapshot = table.last_result();
  ASSERT_NE(snapshot, nullptr);
  ASSERT_EQ(snapshot->rows.size(), 2U);
  ASSERT_TRUE(snapshot->rows[0].identity.has_value());
  ASSERT_TRUE(snapshot->rows[0].identity->is_text());
  EXPECT_EQ(snapshot->rows[0].identity->as_text(), "North");

  auto& cache = *wb.mutable_pivot_caches().front();
  ASSERT_FALSE(cache.mutable_text_storage().empty());
  cache.mutable_text_storage().front() = "Changed";
  EXPECT_EQ(snapshot->rows[0].identity->as_text(), "North");
}

// The lookup matches axis labels exactly, so the group formed by blank source
// cells is only reachable if it carries the workbook locale's placeholder
// label. An unnamed group would leave those records addressable by nothing at
// all. The expected literal is read back out of the locale vocabulary rather
// than spelled here, so the test pins addressability, not the placeholder text.
TEST(GetPivotDataLazy, BlankRowFieldGroupIsAddressableByItsPlaceholderLabel) {
  Workbook wb = BuildBlankRegionWorkbook();
  EvalState state;
  const EvalContext ctx(wb, wb.sheet(0), state);
  const std::string placeholder =
      pivot::pivot_layout_options_for(wb.excel_profile(), wb.text_index_unit()).blank_item_label;
  ASSERT_FALSE(placeholder.empty());
  const std::string formula = "=GETPIVOTDATA(\"Sum of Amount\", A3, \"Region\", \"" + placeholder + "\")";
  const Value v = EvalWith(formula, ctx);
  ASSERT_TRUE(v.is_number()) << "the blank group has no label a formula can name";
  EXPECT_EQ(v.as_number(), 500.0);
}

// ---------------------------------------------------------------------------
// Negative paths
// ---------------------------------------------------------------------------

TEST(GetPivotDataLazy, UnknownItemReturnsRef) {
  Workbook wb = BuildBasicWorkbook();
  EvalState state;
  const EvalContext ctx(wb, wb.sheet(0), state);
  // "East" is not in the Region shared_items.
  const Value v = EvalWith("=GETPIVOTDATA(\"Sum of Amount\", A3, \"Region\", \"East\")", ctx);
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Ref);
}

TEST(GetPivotDataLazy, UnknownDataFieldReturnsRef) {
  Workbook wb = BuildBasicWorkbook();
  EvalState state;
  const EvalContext ctx(wb, wb.sheet(0), state);
  const Value v = EvalWith("=GETPIVOTDATA(\"MissingField\", A3)", ctx);
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Ref);
}

TEST(GetPivotDataLazy, AnchorOutsidePivotReturnsRef) {
  Workbook wb = BuildBasicWorkbook();
  EvalState state;
  const EvalContext ctx(wb, wb.sheet(0), state);
  // Z99 is well outside the pivot bounds (anchor at A3 spans 5x2).
  const Value v = EvalWith("=GETPIVOTDATA(\"Sum of Amount\", Z99)", ctx);
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Ref);
}

TEST(GetPivotDataLazy, OddFieldItemArityReturnsRef) {
  Workbook wb = BuildBasicWorkbook();
  EvalState state;
  const EvalContext ctx(wb, wb.sheet(0), state);
  // Odd number of trailing args (3 args total -> 1 trailing, not paired).
  const Value v = EvalWith("=GETPIVOTDATA(\"Sum of Amount\", A3, \"Region\")", ctx);
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Ref);
}

TEST(GetPivotDataLazy, ThreeDAnchorReturnsValue) {
  Workbook wb = BuildBasicWorkbook();
  wb.add_sheet("Sheet2");
  EvalState state;
  const EvalContext ctx(wb, wb.sheet(1), state);
  const Value v = EvalWith("=GETPIVOTDATA(\"Sum of Amount\", Sheet1:Sheet2!A3)", ctx);
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
  // A union of areas on the pivot's sheet stays #REF!.
  const Value areas = EvalWith("=GETPIVOTDATA(\"Sum of Amount\", (Sheet1!A3, Sheet1!B5))", ctx);
  ASSERT_TRUE(areas.is_error());
  EXPECT_EQ(areas.as_error(), ErrorCode::Ref);
  const Value control = EvalWith("=GETPIVOTDATA(\"Sum of Amount\", Sheet1!A3)", ctx);
  ASSERT_TRUE(control.is_number());
  EXPECT_EQ(control.as_number(), 1000.0);
}

TEST(GetPivotDataLazy, ZeroArityReturnsRef) {
  Workbook wb = BuildBasicWorkbook();
  EvalState state;
  const EvalContext ctx(wb, wb.sheet(0), state);
  const Value v = EvalWith("=GETPIVOTDATA()", ctx);
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Ref);
}

TEST(GetPivotDataLazy, OneArityReturnsRef) {
  Workbook wb = BuildBasicWorkbook();
  EvalState state;
  const EvalContext ctx(wb, wb.sheet(0), state);
  const Value v = EvalWith("=GETPIVOTDATA(\"Sum of Amount\")", ctx);
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Ref);
}

// ---------------------------------------------------------------------------
// Error propagation
// ---------------------------------------------------------------------------

TEST(GetPivotDataLazy, FirstArgErrorPropagates) {
  Workbook wb = BuildBasicWorkbook();
  EvalState state;
  const EvalContext ctx(wb, wb.sheet(0), state);
  // The data-field arg is evaluated first; #DIV/0! must surface even
  // though the call also has an unrecognised anchor target downstream.
  const Value v = EvalWith("=GETPIVOTDATA(1/0, A3)", ctx);
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Div0);
}

TEST(GetPivotDataLazy, FieldItemErrorPropagates) {
  Workbook wb = BuildBasicWorkbook();
  EvalState state;
  const EvalContext ctx(wb, wb.sheet(0), state);
  // An error inside a (field, item) pair must propagate before the
  // structural #REF! reject fires.
  const Value v = EvalWith("=GETPIVOTDATA(\"Sum of Amount\", A3, 1/0, \"North\")", ctx);
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Div0);
}

TEST(GetPivotDataLazy, FieldErrorPrecedesTheShapeRef) {
  Workbook wb = BuildBasicWorkbook();
  EvalState state;
  const EvalContext ctx(wb, wb.sheet(0), state);
  // A field's error answers ahead of an unpaired trailing field and of a non-reference anchor.
  const Value unpaired = EvalWith("=GETPIVOTDATA(\"Sum of Amount\", A3, 1/0)", ctx);
  ASSERT_TRUE(unpaired.is_error());
  EXPECT_EQ(unpaired.as_error(), ErrorCode::Div0);
  const Value value_anchor = EvalWith("=GETPIVOTDATA(1, 1, NA(), \"North\")", ctx);
  ASSERT_TRUE(value_anchor.is_error());
  EXPECT_EQ(value_anchor.as_error(), ErrorCode::NA);
}

TEST(GetPivotDataLazy, ItemErrorDoesNotPropagate) {
  Workbook wb = BuildBasicWorkbook();
  EvalState state;
  const EvalContext ctx(wb, wb.sheet(0), state);
  const Value v = EvalWith("=GETPIVOTDATA(1, 1, \"Region\", 1/0)", ctx);
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Ref);
}

TEST(GetPivotDataLazy, NonRefAnchorWithErrorPropagates) {
  Workbook wb = BuildBasicWorkbook();
  EvalState state;
  const EvalContext ctx(wb, wb.sheet(0), state);
  // Arg 1 is not a Ref; the impl eagerly evaluates it for error
  // propagation, so an embedded error must surface instead of #REF!.
  const Value v = EvalWith("=GETPIVOTDATA(\"Sum of Amount\", 1/0)", ctx);
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Div0);
}

// ---------------------------------------------------------------------------
// Anchor variants
// ---------------------------------------------------------------------------

TEST(GetPivotDataLazy, RangeAnchorUsesTopLeftCell) {
  // RangeOp `A3:B7` parses as a range; the impl uses the leftmost
  // descendant Ref (`A3`) as the anchor and resolves the same pivot.
  Workbook wb = BuildBasicWorkbook();
  EvalState state;
  const EvalContext ctx(wb, wb.sheet(0), state);
  const Value v = EvalWith("=GETPIVOTDATA(\"Sum of Amount\", A3:B7)", ctx);
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 1000.0);
}

TEST(GetPivotDataLazy, AnchorReachedThroughANameOrACallResolvesAsTheWrittenReference) {
  Workbook wb = BuildBasicWorkbook();
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("PA", "Sheet1!$A$3")));
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("PB", "Sheet1!$B$5")));
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("PD", "LAMBDA(p,GETPIVOTDATA(\"Sum of Amount\",p))")));
  EvalState state;
  const EvalContext ctx(wb, wb.sheet(0), state);
  for (const char* src :
       {"=LET(a,A3,GETPIVOTDATA(\"Sum of Amount\",a))", "=LET(a,A3:C6,GETPIVOTDATA(\"Sum of Amount\",a))",
        "=LET(a,B5,GETPIVOTDATA(\"Sum of Amount\",a))", "=LAMBDA(p,GETPIVOTDATA(\"Sum of Amount\",p))(A3)", "=PD(A3)",
        "=GETPIVOTDATA(\"Sum of Amount\",PA)", "=GETPIVOTDATA(\"Sum of Amount\",PB)",
        "=GETPIVOTDATA(\"Sum of Amount\",INDEX(A3:C6,1,1))", "=GETPIVOTDATA(\"Sum of Amount\",INDEX(A3:C6,3,2))"}) {
    SCOPED_TRACE(src);
    const Value v = EvalWith(src, ctx);
    ASSERT_TRUE(v.is_number());
    EXPECT_EQ(v.as_number(), 1000.0);
  }
}

TEST(GetPivotDataLazy, AnchorNameBoundToAValueIsRef) {
  Workbook wb = BuildBasicWorkbook();
  EvalState state;
  const EvalContext ctx(wb, wb.sheet(0), state);
  const Value value = EvalWith("=LET(a,5,GETPIVOTDATA(\"Sum of Amount\",a))", ctx);
  ASSERT_TRUE(value.is_error());
  EXPECT_EQ(value.as_error(), ErrorCode::Ref);
  const Value error = EvalWith("=LET(a,1/0,GETPIVOTDATA(\"Sum of Amount\",a))", ctx);
  ASSERT_TRUE(error.is_error());
  EXPECT_EQ(error.as_error(), ErrorCode::Div0);
}

TEST(GetPivotDataLazy, NonRefAnchorReturnsRef) {
  // Arg 1 is a literal text (not a Ref / RangeOp); the structural
  // check rejects it as #REF!.
  Workbook wb = BuildBasicWorkbook();
  EvalState state;
  const EvalContext ctx(wb, wb.sheet(0), state);
  const Value v = EvalWith("=GETPIVOTDATA(\"Sum of Amount\", \"PivotTable1\")", ctx);
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Ref);
}

// ---------------------------------------------------------------------------
// Item captions, group fields and formatted item labels
// ---------------------------------------------------------------------------

// The basic workbook with Region bound to shared items and North renamed "zz".
Workbook BuildCaptionWorkbook() {
  auto cache = BuildBasicCache();
  auto table = BuildBasicTable();
  for (std::uint32_t x = 0; x < 2U; ++x) {
    pivot::PivotItem item;
    item.has_cache_index = true;
    item.cache_index = x;
    item.caption = x == 0U ? "zz" : "";
    table->mutable_fields()[0].items.push_back(std::move(item));
  }
  Workbook wb = Workbook::create();
  wb.add_pivot_cache(std::move(cache));
  wb.sheet(0).add_pivot_table(std::move(table));
  return wb;
}

TEST(GetPivotDataLazy, RenamedItemMatchesItsCaptionAndItsSourceName) {
  Workbook wb = BuildCaptionWorkbook();
  EvalState state;
  const EvalContext ctx(wb, wb.sheet(0), state);
  for (const char* item : {"zz", "North", "north"}) {
    const Value v = EvalWith(std::string("=GETPIVOTDATA(\"Sum of Amount\", A3, \"Region\", \"") + item + "\")", ctx);
    ASSERT_TRUE(v.is_number()) << item;
    EXPECT_EQ(v.as_number(), 300.0) << item;
  }
  const Value other = EvalWith("=GETPIVOTDATA(\"Sum of Amount\", A3, \"Region\", \"South\")", ctx);
  ASSERT_TRUE(other.is_number());
  EXPECT_EQ(other.as_number(), 700.0);
}

// Date / Amount with a months group field over Date on the rows, loaded the
// way a file that Excel grouped arrives.
Workbook BuildMonthGroupWorkbook() {
  auto cache = std::make_unique<pivot::PivotCache>();
  cache->set_cache_id(1U);
  cache->mutable_fields().push_back(pivot::PivotCacheField{"Date", {}});
  cache->mutable_fields().push_back(pivot::PivotCacheField{"Amount", {}});
  pivot::FieldGroup months;
  months.base = 0U;
  months.kind = pivot::GroupKind::Range;
  months.range.by = pivot::GroupBy::Months;
  months.range.is_date = true;
  months.range.start_date = "2024-01-15T00:00:00";
  months.range.end_date = "2024-03-11T00:00:00";
  months.group_items.push_back(owned_text(*cache, "<2024/1/15"));
  for (int m = 1; m <= 12; ++m) {
    months.group_items.push_back(owned_text(*cache, std::to_string(m) + "\xE6\x9C\x88"));
  }
  months.group_items.push_back(owned_text(*cache, ">2024/3/11"));
  pivot::PivotCacheField months_field{"Months", {}};
  months_field.is_database_field = false;
  months_field.field_group = std::move(months);
  cache->mutable_fields().push_back(std::move(months_field));
  auto add = [&](unsigned month, unsigned day, double amount) {
    pivot::PivotCacheRecord record;
    record.cells = {Value::number(date_time::serial_from_ymd(2024, month, day, false)), Value::number(amount)};
    cache->mutable_records().push_back(std::move(record));
  };
  add(1U, 15U, 100.0);
  add(1U, 25U, 80.0);
  add(3U, 10U, 200.0);

  auto table = std::make_unique<pivot::PivotTable>();
  table->set_name("PivotTable1");
  table->set_pivot_cache_id(1U);
  for (const char* name : {"Date", "Amount", "Months"}) {
    pivot::PivotField field;
    field.source_name = name;
    field.axis = std::string_view(name) == "Amount"   ? pivot::PivotAxis::Value
                 : std::string_view(name) == "Months" ? pivot::PivotAxis::Row
                                                      : pivot::PivotAxis::None;
    table->mutable_fields().push_back(std::move(field));
  }
  pivot::PivotDataField sum_amount;
  sum_amount.name = "Sum of Amount";
  sum_amount.field_index = 1U;
  sum_amount.aggregation = pivot::Aggregation::Sum;
  table->mutable_data_fields().push_back(std::move(sum_amount));
  table->mutable_row_field_order() = {2U};
  table->set_anchor(2U, 0U, 5U, 2U);

  Workbook wb = Workbook::create();
  wb.add_pivot_cache(std::move(cache));
  wb.sheet(0).add_pivot_table(std::move(table));
  pivot::resolve_all_pivot_names(wb);
  return wb;
}

TEST(GetPivotDataLazy, GroupFieldItemMatchesItsGroupLabel) {
  Workbook wb = BuildMonthGroupWorkbook();
  EvalState state;
  const EvalContext ctx(wb, wb.sheet(0), state);
  const Value january = EvalWith("=GETPIVOTDATA(\"Sum of Amount\", A3, \"Months\", \"1\xE6\x9C\x88\")", ctx);
  ASSERT_TRUE(january.is_number());
  EXPECT_EQ(january.as_number(), 180.0);
  const Value march = EvalWith("=GETPIVOTDATA(\"Sum of Amount\", A3, \"Months\", \"3\xE6\x9C\x88\")", ctx);
  ASSERT_TRUE(march.is_number());
  EXPECT_EQ(march.as_number(), 200.0);
  // The group item number is internal: 3 does not address "3月".
  const Value by_number = EvalWith("=GETPIVOTDATA(\"Sum of Amount\", A3, \"Months\", 3)", ctx);
  ASSERT_TRUE(by_number.is_error());
  EXPECT_EQ(by_number.as_error(), ErrorCode::Ref);
  // A month with no records has no item on the axis.
  const Value february = EvalWith("=GETPIVOTDATA(\"Sum of Amount\", A3, \"Months\", \"2\xE6\x9C\x88\")", ctx);
  ASSERT_TRUE(february.is_error());
  EXPECT_EQ(february.as_error(), ErrorCode::Ref);
}

TEST(GetPivotDataLazy, FormattedDateItemMatchesItsLabelAndItsSerial) {
  Workbook wb = BuildMonthGroupWorkbook();
  wb.set_excel_profile(mac_365_ja_jp_profile());
  auto& table = *wb.sheet(0).mutable_pivot_tables().front();
  table.mutable_fields()[0].axis = pivot::PivotAxis::Row;
  table.mutable_fields()[0].number_format = "14";
  table.mutable_fields()[2].axis = pivot::PivotAxis::None;
  table.mutable_row_field_order() = {0U};
  EvalState state;
  const EvalContext ctx(wb, wb.sheet(0), state);
  const Value by_label = EvalWith("=GETPIVOTDATA(\"Sum of Amount\", A3, \"Date\", \"2024/1/25\")", ctx);
  ASSERT_TRUE(by_label.is_number());
  EXPECT_EQ(by_label.as_number(), 80.0);
  const Value by_serial = EvalWith("=GETPIVOTDATA(\"Sum of Amount\", A3, \"Date\", DATE(2024,3,10))", ctx);
  ASSERT_TRUE(by_serial.is_number());
  EXPECT_EQ(by_serial.as_number(), 200.0);
}

TEST(GetPivotDataLazy, OuterRowFieldReadsItsDrawnSubtotal) {
  Workbook wb = BuildRegionProductWorkbook({0U, 1U}, {});
  EvalState state;
  const EvalContext ctx(wb, wb.sheet(0), state);
  const Value amt = EvalWith("=GETPIVOTDATA(\"Sum of Amt\", A3, \"Region\", \"East\")", ctx);
  const Value qty = EvalWith("=GETPIVOTDATA(\"Sum of Qty\", A3, \"Region\", \"East\")", ctx);
  ASSERT_TRUE(amt.is_number());
  ASSERT_TRUE(qty.is_number());
  EXPECT_EQ(amt.as_number(), 220.0);
  EXPECT_EQ(qty.as_number(), 10.0);
}

TEST(GetPivotDataLazy, InnerRowFieldWithoutItsOuterFieldIsRef) {
  Workbook wb = BuildRegionProductWorkbook({0U, 1U}, {});
  EvalState state;
  const EvalContext ctx(wb, wb.sheet(0), state);
  const Value v = EvalWith("=GETPIVOTDATA(\"Sum of Amt\", A3, \"Product\", \"Apple\")", ctx);
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Ref);
}

TEST(GetPivotDataLazy, OuterColumnFieldReadsItsDrawnSubtotal) {
  Workbook wb = BuildRegionProductWorkbook({}, {1U, 0U});
  EvalState state;
  const EvalContext ctx(wb, wb.sheet(0), state);
  const Value outer = EvalWith("=GETPIVOTDATA(\"Sum of Amt\", A3, \"Product\", \"Apple\")", ctx);
  ASSERT_TRUE(outer.is_number());
  EXPECT_EQ(outer.as_number(), 300.0);
  const Value inner = EvalWith("=GETPIVOTDATA(\"Sum of Amt\", A3, \"Region\", \"East\")", ctx);
  ASSERT_TRUE(inner.is_error());
  EXPECT_EQ(inner.as_error(), ErrorCode::Ref);
}

// A report withheld behind an occupant answers only through its anchor: #SPILL! for the cell that would be its
// first data cell, #REF! for anything else.
Value EvalBlocked(Workbook& wb, std::string_view src) {
  wb.sheet(0).mutable_pivot_tables().front()->set_blocked(pivot::BlockedReport{});
  EvalState state;
  const EvalContext ctx(wb, wb.sheet(0), state);
  return EvalWith(src, ctx);
}

void ExpectError(const Value& v, ErrorCode code) {
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), code);
}

TEST(GetPivotDataLazy, BlockedRowReportSpillsOnlyForItsFirstDataCell) {
  Workbook wb = BuildRegionProductWorkbook({0U, 1U}, {});
  ExpectError(EvalBlocked(wb, "=GETPIVOTDATA(\"Sum of Amt\", A3, \"Region\", \"East\")"), ErrorCode::Spill);
  ExpectError(EvalBlocked(wb, "=GETPIVOTDATA(\"Sum of Amt\", A3)"), ErrorCode::Ref);
  ExpectError(EvalBlocked(wb, "=GETPIVOTDATA(\"Sum of Amt\", A3, \"Region\", \"West\")"), ErrorCode::Ref);
  ExpectError(EvalBlocked(wb, "=GETPIVOTDATA(\"Sum of Qty\", A3, \"Region\", \"East\")"), ErrorCode::Ref);
  ExpectError(EvalBlocked(wb, "=GETPIVOTDATA(\"Sum of Amt\", A3, \"Region\", \"East\", \"Product\", \"Apple\")"),
              ErrorCode::Ref);
  ExpectError(EvalBlocked(wb, "=GETPIVOTDATA(\"Sum of Amt\", A3, \"Region\", \"South\")"), ErrorCode::Ref);
}

TEST(GetPivotDataLazy, BlockedTwoAxisReportSpillsOnlyForItsFirstDataCell) {
  Workbook wb = BuildRegionProductWorkbook({0U}, {1U});
  ExpectError(EvalBlocked(wb, "=GETPIVOTDATA(\"Sum of Amt\", A3, \"Region\", \"East\", \"Product\", \"Apple\")"),
              ErrorCode::Spill);
  ExpectError(EvalBlocked(wb, "=GETPIVOTDATA(\"Sum of Amt\", A3, \"Region\", \"East\")"), ErrorCode::Ref);
  ExpectError(EvalBlocked(wb, "=GETPIVOTDATA(\"Sum of Amt\", A3, \"Region\", \"East\", \"Product\", \"Pear\")"),
              ErrorCode::Ref);
  ExpectError(EvalBlocked(wb, "=GETPIVOTDATA(\"Sum of Qty\", A3, \"Region\", \"East\", \"Product\", \"Apple\")"),
              ErrorCode::Ref);
  ExpectError(EvalBlocked(wb, "=GETPIVOTDATA(\"Sum of Amt\", A3)"), ErrorCode::Ref);
}

// Columns Product > Region: the first data cell is Apple / East. A request naming the inner East with the outer
// Product left open reaches it; one naming only the outer Apple reads the Apple subtotal and does not.
TEST(GetPivotDataLazy, BlockedColumnReportSpillsWhenOnlyOuterFieldsAreLeftOpen) {
  Workbook wb = BuildRegionProductWorkbook({}, {1U, 0U});
  ExpectError(EvalBlocked(wb, "=GETPIVOTDATA(\"Sum of Amt\", A3, \"Region\", \"East\")"), ErrorCode::Spill);
  ExpectError(EvalBlocked(wb, "=GETPIVOTDATA(\"Sum of Amt\", A3, \"Region\", \"East\", \"Product\", \"Apple\")"),
              ErrorCode::Spill);
  ExpectError(EvalBlocked(wb, "=GETPIVOTDATA(\"Sum of Amt\", A3, \"Product\", \"Apple\")"), ErrorCode::Ref);
  ExpectError(EvalBlocked(wb, "=GETPIVOTDATA(\"Sum of Amt\", A3)"), ErrorCode::Ref);
  ExpectError(EvalBlocked(wb, "=GETPIVOTDATA(\"Sum of Amt\", A3, \"Region\", \"West\")"), ErrorCode::Ref);
  ExpectError(EvalBlocked(wb, "=GETPIVOTDATA(\"Sum of Amt\", A3, \"Region\", \"East\", \"Product\", \"Pear\")"),
              ErrorCode::Ref);
  ExpectError(EvalBlocked(wb, "=GETPIVOTDATA(\"Sum of Qty\", A3, \"Region\", \"East\")"), ErrorCode::Ref);
}

// Tabular rows Region > Product > Qty: the first data cell is East / Apple / 1. A request reaches it when it names
// the innermost Qty and matching items, whichever outer fields it leaves open, the middle one included.
TEST(GetPivotDataLazy, BlockedReportSpillsWhenTheInnermostFieldIsNamedAndAMiddleFieldIsOpen) {
  Workbook wb = BuildRegionProductWorkbook({0U, 1U}, {});
  pivot::PivotTable& table = *wb.sheet(0).mutable_pivot_tables().front();
  table.mutable_fields()[3].axis = pivot::PivotAxis::Row;
  table.mutable_row_field_order() = {0U, 1U, 3U};
  table.set_layout(pivot::PivotLayout::Tabular);
  for (const char* src :
       {"=GETPIVOTDATA(\"Sum of Amt\", A3, \"Qty\", 1)",
        "=GETPIVOTDATA(\"Sum of Amt\", A3, \"Region\", \"East\", \"Qty\", 1)",
        "=GETPIVOTDATA(\"Sum of Amt\", A3, \"Product\", \"Apple\", \"Qty\", 1)",
        "=GETPIVOTDATA(\"Sum of Amt\", A3, \"Region\", \"East\", \"Product\", \"Apple\", \"Qty\", 1)"}) {
    SCOPED_TRACE(src);
    ExpectError(EvalBlocked(wb, src), ErrorCode::Spill);
  }
  for (const char* src : {"=GETPIVOTDATA(\"Sum of Amt\", A3, \"Region\", \"East\")",
                          "=GETPIVOTDATA(\"Sum of Amt\", A3, \"Region\", \"East\", \"Product\", \"Apple\")",
                          "=GETPIVOTDATA(\"Sum of Amt\", A3, \"Region\", \"North\", \"Qty\", 1)",
                          "=GETPIVOTDATA(\"Sum of Amt\", A3, \"Region\", \"East\", \"Qty\", 3)",
                          "=GETPIVOTDATA(\"Sum of Qty\", A3, \"Region\", \"East\", \"Qty\", 1)"}) {
    SCOPED_TRACE(src);
    ExpectError(EvalBlocked(wb, src), ErrorCode::Ref);
  }
}

TEST(GetPivotDataLazy, BlockedReportIsRefThroughAFormerBodyCell) {
  Workbook wb = BuildRegionProductWorkbook({0U, 1U}, {});
  ExpectError(EvalBlocked(wb, "=GETPIVOTDATA(\"Sum of Amt\", B5, \"Region\", \"East\")"), ErrorCode::Ref);
}

// The anchor of a blocked report shows #SPILL!; an argument reaching it indirectly still names the report, not
// that value.
TEST(GetPivotDataLazy, BlockedReportReachedThroughALetOrALambdaAnswersAsTheWrittenAnchor) {
  Workbook wb = BuildRegionProductWorkbook({0U, 1U}, {});
  wb.sheet(0).set_cell_value(2U, 0U, Value::error(ErrorCode::Spill));
  for (const char* src :
       {"=LET(a,A3,GETPIVOTDATA(\"Sum of Amt\",a))", "=LAMBDA(p,GETPIVOTDATA(\"Sum of Amt\",p))(A3)"}) {
    SCOPED_TRACE(src);
    ExpectError(EvalBlocked(wb, src), ErrorCode::Ref);
  }
  ExpectError(EvalBlocked(wb, "=LET(a,A3,GETPIVOTDATA(\"Sum of Amt\",a,\"Region\",\"East\"))"), ErrorCode::Spill);
}

}  // namespace
}  // namespace eval
}  // namespace formulon
