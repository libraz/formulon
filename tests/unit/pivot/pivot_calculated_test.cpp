//
// Calculated fields and items: the model operations on a cache and its
// tables, and the cells the evaluator gives them. The data is the
// Region / Product / Amt / Qty set the Excel fixtures under
// tests/fixtures/excel/pivot_calc/ were built from.

#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <utility>
#include <variant>
#include <vector>

#include "eval/eval_profile_scope.h"
#include "eval/pivot_formula.h"
#include "excel_profile.h"
#include "gtest/gtest.h"
#include "pivot/calculated.h"
#include "pivot/filter_engine.h"
#include "pivot/pivot_cache.h"
#include "pivot/pivot_evaluator.h"
#include "pivot/pivot_result.h"
#include "pivot/pivot_table.h"
#include "pivot/pivot_types.h"
#include "utils/error.h"
#include "value.h"

namespace formulon::pivot {
namespace {

constexpr std::uint32_t kRegion = 0;
constexpr std::uint32_t kProduct = 1;
constexpr std::uint32_t kAmt = 2;
constexpr std::uint32_t kQty = 3;

Value Owned(PivotCache& cache, const char* text) {
  cache.mutable_text_storage().emplace_back(text);
  return Value::text(cache.text_storage().back());
}

/// Region (North, South, East) / Product (A, B) as shared items, Amt and Qty
/// inline:
///   North A 120 4, North B 90 3, South A 300 5, South B 50 2, East A 70 6.
PivotCache BuildCache() {
  PivotCache cache;
  cache.set_cache_id(7);
  PivotCacheField region("Region", {});
  region.shared_items = {Owned(cache, "North"), Owned(cache, "South"), Owned(cache, "East")};
  PivotCacheField product("Product", {});
  product.shared_items = {Owned(cache, "A"), Owned(cache, "B")};
  cache.mutable_fields().push_back(std::move(region));
  cache.mutable_fields().push_back(std::move(product));
  cache.mutable_fields().push_back(PivotCacheField{"Amt", {}});
  cache.mutable_fields().push_back(PivotCacheField{"Qty", {}});
  const auto add = [&](double region_index, double product_index, double amt, double qty) {
    PivotCacheRecord record;
    record.cells = {Value::number(region_index), Value::number(product_index), Value::number(amt), Value::number(qty)};
    cache.mutable_records().push_back(std::move(record));
  };
  add(0, 0, 120, 4);
  add(0, 1, 90, 3);
  add(1, 0, 300, 5);
  add(1, 1, 50, 2);
  add(2, 0, 70, 6);
  return cache;
}

PivotDataField DataField(const char* name, std::uint32_t field, Aggregation aggregation = Aggregation::Sum) {
  PivotDataField data_field;
  data_field.name = name;
  data_field.field_index = field;
  data_field.aggregation = aggregation;
  return data_field;
}

/// Region on rows in the order East, North, South (manual, as Excel lists
/// them), Product unplaced or on columns, Sum of Amt and Sum of Qty.
PivotTable BuildTable(bool product_on_columns = false) {
  PivotTable table;
  table.set_pivot_cache_id(7);
  PivotField region;
  region.source_name = "Region";
  region.axis = PivotAxis::Row;
  region.sort.manual = true;
  for (const std::uint32_t x : {2U, 0U, 1U}) {
    PivotItem item;
    item.has_cache_index = true;
    item.cache_index = x;
    region.items.push_back(std::move(item));
  }
  PivotField product;
  product.source_name = "Product";
  product.axis = product_on_columns ? PivotAxis::Col : PivotAxis::None;
  product.sort.manual = true;
  for (const std::uint32_t x : {0U, 1U}) {
    PivotItem item;
    item.has_cache_index = true;
    item.cache_index = x;
    product.items.push_back(std::move(item));
  }
  PivotField amt;
  amt.source_name = "Amt";
  amt.axis = PivotAxis::Value;
  PivotField qty;
  qty.source_name = "Qty";
  qty.axis = PivotAxis::Value;
  table.mutable_fields() = {std::move(region), std::move(product), std::move(amt), std::move(qty)};
  table.mutable_row_field_order() = {kRegion};
  if (product_on_columns) {
    table.mutable_col_field_order() = {kProduct};
  }
  table.mutable_data_fields() = {DataField("Sum of Amt", kAmt), DataField("Sum of Qty", kQty)};
  return table;
}

PivotResult Evaluate(const PivotTable& table, const PivotCache& cache, bool with_host = true) {
  eval::PivotFormulaEvaluator host;
  PivotFilterEnv env;
  env.formulas = with_host ? &host : nullptr;
  auto result_or = evaluate(table, cache, PivotLayoutOptions{}, env);
  EXPECT_TRUE(static_cast<bool>(result_or)) << (result_or ? "" : result_or.error().message());
  return result_or ? std::move(result_or.value()) : PivotResult{};
}

std::vector<std::string> RowLabels(const PivotResult& result) {
  std::vector<std::string> labels;
  for (const AxisHierarchyNode& node : result.rows) {
    labels.push_back(node.label);
  }
  return labels;
}

std::vector<std::string> ColLabels(const PivotResult& result) {
  std::vector<std::string> labels;
  for (const AxisHierarchyNode& node : result.cols) {
    labels.push_back(node.label);
  }
  return labels;
}

/// Slot `slot` of every row leaf in column 0, then the grand total.
std::vector<Value> Column(const PivotResult& result, std::size_t slot) {
  std::vector<Value> out;
  for (const auto& row : result.values) {
    out.push_back(row[0][slot]);
  }
  out.push_back(result.grand_totals.at(slot));
  return out;
}

void ExpectNumbers(const std::vector<Value>& actual, const std::vector<double>& expected) {
  ASSERT_EQ(actual.size(), expected.size());
  for (std::size_t i = 0; i < expected.size(); ++i) {
    ASSERT_TRUE(actual[i].is_number()) << "position " << i;
    EXPECT_EQ(actual[i].as_number(), expected[i]) << "position " << i;
  }
}

class PivotCalculated : public ::testing::Test {
 protected:
  const eval::ScopedEvalProfile scope_{mac_365_ja_jp_profile()};
  eval::PivotFormulaEvaluator host_;
  PivotCache cache_ = BuildCache();
};

TEST_F(PivotCalculated, AddedFieldAppliesItsFormulaToTheSumsOfEveryCellAndTotal) {
  PivotTable table = BuildTable();
  auto added = add_calculated_field(cache_, {&table}, "Price", "=Amt/Qty", host_);
  ASSERT_TRUE(static_cast<bool>(added)) << added.error().message();
  EXPECT_EQ(added.value(), 4U);
  const PivotCacheField& field = cache_.fields()[4];
  EXPECT_EQ(field.formula.value_or(""), "Amt/Qty");
  EXPECT_FALSE(field.is_database_field);
  EXPECT_TRUE(field.shared_items.empty());

  table.mutable_data_fields().push_back(DataField("合計 / Price", 4));
  const PivotResult result = Evaluate(table, cache_);
  EXPECT_EQ(RowLabels(result), (std::vector<std::string>{"East", "North", "South"}));
  ExpectNumbers(Column(result, 2), {70.0 / 6.0, 30, 50, 31.5});
  ExpectNumbers(Column(result, 0), {70, 210, 350, 630});
  EXPECT_EQ(result.values[0][0].size(), 3U) << "the hidden Sum slots are dropped";
}

TEST_F(PivotCalculated, FieldValuesIgnoreTheDataFieldFunction) {
  PivotTable table = BuildTable();
  ASSERT_TRUE(static_cast<bool>(add_calculated_field(cache_, {&table}, "Price", "Amt/Qty", host_)));
  table.mutable_data_fields().push_back(DataField("個数 / Price", 4, Aggregation::Count));
  ExpectNumbers(Column(Evaluate(table, cache_), 2), {70.0 / 6.0, 30, 50, 31.5});
}

TEST_F(PivotCalculated, FieldMayNameAnotherCalculatedField) {
  PivotTable table = BuildTable();
  ASSERT_TRUE(static_cast<bool>(add_calculated_field(cache_, {&table}, "Price", "Amt/Qty", host_)));
  ASSERT_TRUE(static_cast<bool>(add_calculated_field(cache_, {&table}, "Price2", "Price*2", host_)));
  table.mutable_data_fields().push_back(DataField("合計 / Price2", 5));
  ExpectNumbers(Column(Evaluate(table, cache_), 2), {2.0 * (70.0 / 6.0), 60, 100, 63});
}

TEST_F(PivotCalculated, FieldErrorReachesEveryCell) {
  PivotTable table = BuildTable();
  ASSERT_TRUE(static_cast<bool>(add_calculated_field(cache_, {&table}, "Bad", "Amt/0", host_)));
  table.mutable_data_fields().push_back(DataField("合計 / Bad", 4));
  for (const Value& value : Column(Evaluate(table, cache_), 2)) {
    ASSERT_TRUE(value.is_error());
    EXPECT_EQ(value.as_error(), ErrorCode::Div0);
  }
}

TEST_F(PivotCalculated, WithoutAHostCalculatedCellsAreBlank) {
  PivotTable table = BuildTable();
  ASSERT_TRUE(static_cast<bool>(add_calculated_field(cache_, {&table}, "Price", "Amt/Qty", host_)));
  table.mutable_data_fields().push_back(DataField("合計 / Price", 4));
  const PivotResult result = Evaluate(table, cache_, /*with_host=*/false);
  for (const Value& value : Column(result, 2)) {
    EXPECT_TRUE(value.is_blank());
  }
  ExpectNumbers(Column(result, 0), {70, 210, 350, 630});
}

TEST_F(PivotCalculated, AddedFieldIsAnUnplacedFieldInEveryTable) {
  PivotTable first = BuildTable();
  PivotTable second = BuildTable();
  ASSERT_TRUE(static_cast<bool>(add_calculated_field(cache_, {&first, &second}, "Price", "Amt/Qty", host_)));
  for (const PivotTable* table : {&first, &second}) {
    ASSERT_EQ(table->fields().size(), 5U);
    const PivotField& field = table->fields()[4];
    EXPECT_EQ(field.source_name, "Price");
    EXPECT_EQ(field.axis, PivotAxis::None);
    EXPECT_FALSE(field.show_all);
    EXPECT_FALSE(field.default_subtotal);
    EXPECT_EQ(field.passthrough_attrs, (std::vector<std::pair<std::string, std::string>>{
                                           {"dragToRow", "0"}, {"dragToCol", "0"}, {"dragToPage", "0"}}));
  }
}

TEST_F(PivotCalculated, SyncExtendsTablesToTheCacheFieldCount) {
  PivotTable table = BuildTable();
  cache_.mutable_fields().push_back(PivotCacheField{"Extra", {}});
  sync_table_fields(cache_, {&table});
  ASSERT_EQ(table.fields().size(), 5U);
  EXPECT_EQ(table.fields()[4].source_name, "Extra");
  EXPECT_EQ(table.fields()[4].axis, PivotAxis::None);
  EXPECT_TRUE(table.fields()[4].default_subtotal);
  EXPECT_TRUE(table.fields()[4].passthrough_attrs.empty());
}

TEST_F(PivotCalculated, FieldNamesAndFormulasAreChecked) {
  PivotTable table = BuildTable();
  for (const char* name : {"", "All", "blank", "a[b", "a]"}) {
    auto added = add_calculated_field(cache_, {&table}, name, "Amt", host_);
    ASSERT_FALSE(static_cast<bool>(added)) << name;
    EXPECT_EQ(added.error().code, FormulonErrorCode::kInvalidArgument) << name;
  }
  auto taken = add_calculated_field(cache_, {&table}, "region", "Amt", host_);
  ASSERT_FALSE(static_cast<bool>(taken));
  EXPECT_EQ(taken.error().code, FormulonErrorCode::kAlreadyExists);
  auto bad_formula = add_calculated_field(cache_, {&table}, "Price", "Nope*2", host_);
  ASSERT_FALSE(static_cast<bool>(bad_formula));
  EXPECT_EQ(bad_formula.error().code, FormulonErrorCode::kInvalidArgument);
  EXPECT_EQ(cache_.fields().size(), 4U);
  EXPECT_EQ(table.fields().size(), 4U);
}

TEST_F(PivotCalculated, SetFormulaRejectsACycle) {
  PivotTable table = BuildTable();
  ASSERT_TRUE(static_cast<bool>(add_calculated_field(cache_, {&table}, "Price", "Amt/Qty", host_)));
  ASSERT_TRUE(static_cast<bool>(add_calculated_field(cache_, {&table}, "Price2", "Price*2", host_)));
  auto cycle = set_calculated_field_formula(cache_, 4, "Price2+1", host_);
  ASSERT_FALSE(static_cast<bool>(cycle));
  EXPECT_EQ(cycle.error().code, FormulonErrorCode::kInvalidArgument);
  EXPECT_EQ(cache_.fields()[4].formula.value_or(""), "Amt/Qty");

  ASSERT_TRUE(static_cast<bool>(set_calculated_field_formula(cache_, 4, "=Amt*2", host_)));
  EXPECT_EQ(cache_.fields()[4].formula.value_or(""), "Amt*2");
  EXPECT_FALSE(static_cast<bool>(set_calculated_field_formula(cache_, kAmt, "Qty", host_)));
}

TEST_F(PivotCalculated, RemovingAFieldRenumbersTheFieldsAfterIt) {
  PivotTable table = BuildTable();
  ASSERT_TRUE(static_cast<bool>(add_calculated_field(cache_, {&table}, "Price", "Amt/Qty", host_)));
  ASSERT_TRUE(static_cast<bool>(add_calculated_field(cache_, {&table}, "Double", "Amt*2", host_)));
  table.mutable_data_fields().push_back(DataField("合計 / Price", 4));
  table.mutable_data_fields().push_back(DataField("合計 / Double", 5));

  ASSERT_TRUE(static_cast<bool>(remove_calculated_field(cache_, {&table}, 4, host_)));
  ASSERT_EQ(cache_.fields().size(), 5U);
  EXPECT_EQ(cache_.fields()[4].name, "Double");
  ASSERT_EQ(table.fields().size(), 5U);
  EXPECT_EQ(table.fields()[4].source_name, "Double");
  ASSERT_EQ(table.data_fields().size(), 3U);
  EXPECT_EQ(table.data_fields()[2].name, "合計 / Double");
  EXPECT_EQ(table.data_fields()[2].field_index, 4U);
  ExpectNumbers(Column(Evaluate(table, cache_), 2), {140, 420, 700, 1260});
}

TEST_F(PivotCalculated, RemovingAFieldRemovesTheFormatsOnItsDataField) {
  PivotTable table = BuildTable();
  ASSERT_TRUE(static_cast<bool>(add_calculated_field(cache_, {&table}, "Price", "Amt/Qty", host_)));
  ASSERT_TRUE(static_cast<bool>(add_calculated_field(cache_, {&table}, "Double", "Amt*2", host_)));
  table.mutable_data_fields().push_back(DataField("合計 / Price", 4));
  table.mutable_data_fields().push_back(DataField("合計 / Double", 5));
  const auto price = static_cast<std::uint32_t>(table.data_fields().size() - 2U);
  const auto on_data_field = [](std::uint32_t dxf, std::uint32_t data_field) {
    pivot::PivotFormat format;
    format.dxf_id = dxf;
    pivot::PivotTableAreaReference reference;
    reference.field = static_cast<std::uint32_t>(pivot::kValuesFieldPosition);
    reference.items.assign(1U, data_field);
    format.area.references = {reference};
    return format;
  };
  table.mutable_formats() = {on_data_field(1U, price), on_data_field(0U, price + 1U)};

  ASSERT_TRUE(static_cast<bool>(remove_calculated_field(cache_, {&table}, 4, host_)));
  // A deleted field's formats go, and a later data field's format shifts down.
  ASSERT_EQ(table.formats().size(), 1U);
  EXPECT_EQ(table.formats()[0].dxf_id, std::optional<std::uint32_t>(0U));
  ASSERT_EQ(table.formats()[0].area.references[0].items.size(), 1U);
  EXPECT_EQ(table.formats()[0].area.references[0].items[0], price);
}

TEST_F(PivotCalculated, RemovingAFieldKeepsTheDataPseudoFieldReferenceOfACalculatedItem) {
  PivotTable table = BuildTable();
  ASSERT_TRUE(static_cast<bool>(add_calculated_field(cache_, {&table}, "Price", "Amt/Qty", host_)));
  ASSERT_TRUE(static_cast<bool>(add_calculated_item(cache_, {&table}, kRegion, "X", "North+South", host_)));
  constexpr auto kValues = static_cast<std::uint32_t>(kValuesFieldPosition);
  PivotAreaReference values;
  values.field = kValues;
  values.items = {1U};
  PivotAreaReference on_removed;
  on_removed.field = 4U;
  on_removed.items = {0U};
  PivotAreaReference after;
  after.field = 5U;
  std::vector<PivotAreaReference>& references = cache_.mutable_calculated_items()[0].area.references;
  references.push_back(values);
  references.push_back(on_removed);
  references.push_back(after);

  ASSERT_TRUE(static_cast<bool>(remove_calculated_field(cache_, {&table}, 4, host_)));
  ASSERT_EQ(cache_.calculated_items()[0].area.references.size(), 3U);
  EXPECT_EQ(cache_.calculated_items()[0].area.references[0].field, std::optional<std::uint32_t>(kRegion));
  EXPECT_EQ(cache_.calculated_items()[0].area.references[1].field, std::optional<std::uint32_t>(kValues));
  EXPECT_EQ(cache_.calculated_items()[0].area.references[1].items, (std::vector<std::uint32_t>{1U}));
  EXPECT_EQ(cache_.calculated_items()[0].area.references[2].field, std::optional<std::uint32_t>(4U));
}

TEST_F(PivotCalculated, RemovingAnItemMovesTheShowAsBaseAndFormatPositionsOnItsField) {
  PivotTable table = BuildTable();
  ASSERT_TRUE(static_cast<bool>(add_calculated_item(cache_, {&table}, kRegion, "X", "North+South", host_)));
  ASSERT_TRUE(static_cast<bool>(add_calculated_item(cache_, {&table}, kRegion, "Y", "East*2", host_)));
  // Items list East, North, South, X, Y: X is position 3, Y position 4.
  const auto show_as = [](std::uint32_t base_item) {
    PivotDataField data_field = DataField("Diff", kAmt);
    data_field.show_as = ShowValuesAs::DifferenceFrom;
    data_field.show_as_base_field = kRegion;
    data_field.show_as_base_item = base_item;
    return data_field;
  };
  table.mutable_data_fields() = {show_as(4U), show_as(3U), show_as(1U), show_as(kShowAsBasePrev)};
  const auto format_on = [](std::uint32_t position) {
    PivotTableAreaReference reference;
    reference.field = kRegion;
    reference.items = {position};
    PivotTableArea area;
    area.references = {reference};
    return area;
  };
  for (const std::uint32_t position : {4U, 3U, 1U}) {
    PivotFormat format;
    format.dxf_id = position;
    format.area = format_on(position);
    table.mutable_formats().push_back(std::move(format));
    PivotChartFormat chart;
    chart.format = position;
    chart.area = format_on(position);
    table.mutable_chart_formats().push_back(std::move(chart));
  }

  ASSERT_TRUE(static_cast<bool>(remove_calculated_item(cache_, {&table}, 0, host_)));
  EXPECT_EQ(table.data_fields()[0].show_as_base_item, std::optional<std::uint32_t>(3U));
  EXPECT_EQ(table.data_fields()[1].show_as_base_item, std::nullopt);
  EXPECT_EQ(table.data_fields()[2].show_as_base_item, std::optional<std::uint32_t>(1U));
  EXPECT_EQ(table.data_fields()[3].show_as_base_item, std::optional<std::uint32_t>(kShowAsBasePrev));
  ASSERT_EQ(table.formats().size(), 2U);
  EXPECT_EQ(table.formats()[0].dxf_id, std::optional<std::uint32_t>(4U));
  EXPECT_EQ(table.formats()[0].area.references[0].items, (std::vector<std::uint32_t>{3U}));
  EXPECT_EQ(table.formats()[1].area.references[0].items, (std::vector<std::uint32_t>{1U}));
  ASSERT_EQ(table.chart_formats().size(), 2U);
  EXPECT_EQ(table.chart_formats()[0].format, 4U);
  EXPECT_EQ(table.chart_formats()[0].area.references[0].items, (std::vector<std::uint32_t>{3U}));
  EXPECT_EQ(table.chart_formats()[1].area.references[0].items, (std::vector<std::uint32_t>{1U}));
}

// A blank marker counts the real items before it; removing one of those keeps it after the same item.
TEST_F(PivotCalculated, RemovingAnItemKeepsABlankMarkerAfterTheSameItem) {
  PivotTable table = BuildTable();
  ASSERT_TRUE(static_cast<bool>(add_calculated_item(cache_, {&table}, kRegion, "X", "North+South", host_)));
  ASSERT_TRUE(static_cast<bool>(add_calculated_item(cache_, {&table}, kRegion, "Y", "East*2", host_)));
  // Items list East, North, South, X, Y: blank markers after Y, after X and after East.
  auto& markers = table.mutable_fields()[kRegion].marker_items;
  for (const std::size_t after : {5U, 4U, 1U}) {
    PivotMarkerItem marker;
    marker.type = "blank";
    marker.after_items = after;
    markers.push_back(marker);
  }
  ASSERT_TRUE(static_cast<bool>(remove_calculated_item(cache_, {&table}, 0, host_)));
  ASSERT_EQ(table.fields()[kRegion].items.size(), 4U);
  const auto& kept = table.fields()[kRegion].marker_items;
  ASSERT_EQ(kept.size(), 3U);
  EXPECT_EQ(kept[0].after_items, 4U);
  EXPECT_EQ(kept[1].after_items, 3U);
  EXPECT_EQ(kept[2].after_items, 1U);
}

// Removing an item renumbers the shared-item indices after it; a date stored in that field is a value, not an index.
TEST_F(PivotCalculated, RemovingAnItemLeavesADateInItsFieldUnchanged) {
  PivotTable table = BuildTable();
  ASSERT_TRUE(static_cast<bool>(add_calculated_item(cache_, {&table}, kRegion, "X", "North+South", host_)));
  ASSERT_TRUE(static_cast<bool>(add_calculated_item(cache_, {&table}, kRegion, "Y", "East*2", host_)));
  PivotCacheRecord dated;
  dated.cells = {Value::number(46000.0), Value::number(0.0), Value::number(1.0), Value::number(1.0)};
  dated.cell_is_date = {true, false, false, false};
  cache_.mutable_records().push_back(std::move(dated));
  ASSERT_TRUE(static_cast<bool>(remove_calculated_item(cache_, {&table}, 0, host_)));
  EXPECT_EQ(cache_.records().back().cells[kRegion].as_number(), 46000.0);
  EXPECT_EQ(cache_.records().front().cells[kRegion].as_number(), 0.0);
}

// An index read from an unreadable <x v> is a Blank cell with its index flag set; removal leaves it Blank.
TEST_F(PivotCalculated, RemovingAnItemLeavesAnUnreadableIndexBlank) {
  PivotTable table = BuildTable();
  ASSERT_TRUE(static_cast<bool>(add_calculated_item(cache_, {&table}, kRegion, "X", "North+South", host_)));
  PivotCacheRecord unreadable;
  unreadable.cells = {Value::blank(), Value::number(0.0), Value::number(1.0), Value::number(1.0)};
  unreadable.cell_is_index = {true, true, false, false};
  cache_.mutable_records().push_back(std::move(unreadable));
  ASSERT_TRUE(static_cast<bool>(remove_calculated_item(cache_, {&table}, 0, host_)));
  EXPECT_TRUE(cache_.records().back().cells[kRegion].is_blank());
}

TEST_F(PivotCalculated, AFieldAnotherFormulaNamesCannotBeRemoved) {
  PivotTable table = BuildTable();
  ASSERT_TRUE(static_cast<bool>(add_calculated_field(cache_, {&table}, "Price", "Amt/Qty", host_)));
  ASSERT_TRUE(static_cast<bool>(add_calculated_field(cache_, {&table}, "Price2", "Price*2", host_)));
  auto removed = remove_calculated_field(cache_, {&table}, 4, host_);
  ASSERT_FALSE(static_cast<bool>(removed));
  EXPECT_EQ(removed.error().code, FormulonErrorCode::kPreconditionFailed);
  EXPECT_EQ(cache_.fields().size(), 6U);
  EXPECT_FALSE(static_cast<bool>(remove_calculated_field(cache_, {&table}, kAmt, host_)));
}

TEST_F(PivotCalculated, ItemSumsTheNamedItemsAndTheTotalsIncludeIt) {
  PivotTable table = BuildTable();
  auto added = add_calculated_item(cache_, {&table}, kRegion, "X", "=North+South", host_);
  ASSERT_TRUE(static_cast<bool>(added)) << added.error().message();
  EXPECT_EQ(added.value(), 0U);

  const PivotCacheField& region = cache_.fields()[kRegion];
  ASSERT_EQ(region.shared_items.size(), 4U);
  EXPECT_EQ(region.shared_items[3].as_text(), "X");
  EXPECT_EQ(region.shared_item_is_calculated, (std::vector<bool>{false, false, false, true}));
  const PivotCalculatedItem& entry = cache_.calculated_items()[0];
  EXPECT_EQ(entry.cache_field_index, kRegion);
  EXPECT_EQ(entry.formula, "Region[North]+Region[South]");
  EXPECT_EQ(entry.area.cache_index, std::optional<bool>(true));
  EXPECT_EQ(entry.area.outline, std::optional<bool>(false));
  EXPECT_EQ(entry.area.field_position, std::optional<std::uint32_t>(0U));
  ASSERT_EQ(entry.area.references.size(), 1U);
  EXPECT_EQ(entry.area.references[0].field, std::optional<std::uint32_t>(kRegion));
  EXPECT_EQ(entry.area.references[0].items, (std::vector<std::uint32_t>{3U}));
  const PivotItem& item = table.fields()[kRegion].items.back();
  EXPECT_TRUE(item.calculated);
  EXPECT_EQ(item.cache_index, 3U);

  const PivotResult result = Evaluate(table, cache_);
  EXPECT_EQ(RowLabels(result), (std::vector<std::string>{"East", "North", "South", "X"}));
  ExpectNumbers(Column(result, 0), {70, 210, 350, 560, 1190});
  ExpectNumbers(Column(result, 1), {6, 7, 7, 14, 34});
}

TEST_F(PivotCalculated, ItemReadsTheDataFieldFunction) {
  PivotTable table = BuildTable();
  table.mutable_data_fields()[0] = DataField("個数 / Amt", kAmt, Aggregation::Count);
  ASSERT_TRUE(static_cast<bool>(add_calculated_item(cache_, {&table}, kRegion, "X", "North+South", host_)));
  ExpectNumbers(Column(Evaluate(table, cache_), 0), {1, 2, 2, 4, 9});
}

TEST_F(PivotCalculated, ItemTotalsFoldCellsWithTheDataFieldFunction) {
  PivotTable table = BuildTable();
  ASSERT_TRUE(static_cast<bool>(add_calculated_item(cache_, {&table}, kRegion, "X", "North+South", host_)));
  table.mutable_data_fields()[0] = DataField("最大 / Amt", kAmt, Aggregation::Max);
  ExpectNumbers(Column(Evaluate(table, cache_), 0), {70, 120, 300, 420, 420});
  table.mutable_data_fields()[0] = DataField("最小 / Amt", kAmt, Aggregation::Min);
  ExpectNumbers(Column(Evaluate(table, cache_), 0), {70, 90, 50, 140, 50});
}

// Measured in Excel: a calculated item changes nothing in how a Sum total is made. A total over both axes adds the row
// totals and keeps what does not cancel.
TEST_F(PivotCalculated, AnItemLeavesTheSumTotalsOfCancellingCells) {
  for (const std::uint32_t field : {kRegion, kProduct}) {
    PivotCache cache = BuildCache();
    cache.mutable_records().resize(3U);
    cache.mutable_records()[0].cells[kAmt] = Value::number(0.1);
    cache.mutable_records()[1].cells[kAmt] = Value::number(0.2);
    cache.mutable_records()[2].cells[kAmt] = Value::number(-0.3);
    PivotTable table = BuildTable(/*product_on_columns=*/true);
    ASSERT_TRUE(static_cast<bool>(
        add_calculated_item(cache, {&table}, field, "Z", field == kRegion ? "North*0" : "Product[A]*0", host_)));
    const PivotResult result = Evaluate(table, cache);
    ASSERT_EQ(result.grand_totals.size(), 2U);
    EXPECT_EQ(result.grand_totals[0].as_number(), 5.551115123125783e-17) << field;
  }
}

// Measured in Excel: an item whose formula gives a text is #VALUE! in its cells and in the totals over them.
TEST_F(PivotCalculated, AnItemWithATextResultIsAValueError) {
  for (const bool product_on_columns : {false, true}) {
    PivotCache cache = BuildCache();
    PivotTable table = BuildTable(product_on_columns);
    ASSERT_TRUE(static_cast<bool>(add_calculated_item(cache, {&table}, kRegion, "X", "=\"x\"", host_)));
    const PivotResult result = Evaluate(table, cache);
    ASSERT_EQ(RowLabels(result).size(), 4U);
    ASSERT_FALSE(result.values.back().empty());
    for (const std::vector<Value>& slots : result.values.back()) {
      for (const Value& cell : slots) {
        ASSERT_TRUE(cell.is_error());
        EXPECT_EQ(cell.as_error(), ErrorCode::Value);
      }
    }
    ASSERT_FALSE(result.grand_totals.empty());
    for (const Value& total : result.grand_totals) {
      ASSERT_TRUE(total.is_error());
      EXPECT_EQ(total.as_error(), ErrorCode::Value);
    }
    EXPECT_TRUE(result.values.front().front().front().is_number());
  }
}

TEST_F(PivotCalculated, PositionalReferencesCountDisplayedItems) {
  PivotTable table = BuildTable();
  ASSERT_TRUE(static_cast<bool>(add_calculated_item(cache_, {&table}, kRegion, "Prev", "Region[-1]", host_)));
  ASSERT_TRUE(static_cast<bool>(add_calculated_item(cache_, {&table}, kRegion, "Next", "Region[+1]", host_)));
  ASSERT_TRUE(static_cast<bool>(add_calculated_item(cache_, {&table}, kRegion, "Far", "Region[-9]", host_)));
  EXPECT_EQ(cache_.calculated_items()[0].formula, "Region[-1]");
  EXPECT_EQ(cache_.calculated_items()[1].formula, "Region[+1]");
  const PivotResult result = Evaluate(table, cache_);
  EXPECT_EQ(RowLabels(result), (std::vector<std::string>{"East", "North", "South", "Prev", "Next", "Far"}));
  const std::vector<Value> amt = Column(result, 0);
  ASSERT_EQ(amt.size(), 7U);
  EXPECT_EQ(amt[3].as_number(), 350);
  for (const std::size_t i : {4U, 5U, 6U}) {
    ASSERT_TRUE(amt[i].is_error()) << i;
    EXPECT_EQ(amt[i].as_error(), ErrorCode::Ref) << i;
  }
}

TEST_F(PivotCalculated, ItemsSortByNameInASortedField) {
  PivotTable table = BuildTable();
  table.mutable_fields()[kRegion].sort.manual = false;
  ASSERT_TRUE(static_cast<bool>(add_calculated_item(cache_, {&table}, kRegion, "M1", "North+South", host_)));
  EXPECT_EQ(RowLabels(Evaluate(table, cache_)), (std::vector<std::string>{"East", "M1", "North", "South"}));
}

TEST_F(PivotCalculated, LaterItemWinsAtAnIntersectionAndMoveSwapsTheWinner) {
  PivotTable table = BuildTable(/*product_on_columns=*/true);
  ASSERT_TRUE(static_cast<bool>(add_calculated_item(cache_, {&table}, kRegion, "RX", "North+South", host_)));
  ASSERT_TRUE(static_cast<bool>(add_calculated_item(cache_, {&table}, kProduct, "PY", "=A+100", host_)));
  EXPECT_EQ(cache_.calculated_items()[0].formula, "Region[North]+Region[South]");
  EXPECT_EQ(cache_.calculated_items()[1].formula, "Product[A]+100");
  {
    const PivotResult result = Evaluate(table, cache_);
    EXPECT_EQ(RowLabels(result), (std::vector<std::string>{"East", "North", "South", "RX"}));
    EXPECT_EQ(ColLabels(result), (std::vector<std::string>{"A", "B", "PY"}));
    EXPECT_TRUE(result.values[0][1][0].is_blank()) << "East has no B";
    EXPECT_EQ(result.values[0][2][0].as_number(), 170);
    EXPECT_EQ(result.values[3][2][0].as_number(), 520);
    EXPECT_EQ(result.values[3][2][1].as_number(), 109);
    EXPECT_EQ(result.row_leaf_totals[3][0].as_number(), 1080);
    EXPECT_EQ(result.col_leaf_totals[2][0].as_number(), 1310);
    EXPECT_EQ(result.grand_totals[0].as_number(), 2500);
  }
  ASSERT_TRUE(static_cast<bool>(move_calculated_item(cache_, 1, 0)));
  EXPECT_EQ(cache_.calculated_items()[0].formula, "Product[A]+100");
  {
    const PivotResult result = Evaluate(table, cache_);
    EXPECT_EQ(result.values[3][2][0].as_number(), 620);
    EXPECT_EQ(result.values[3][2][1].as_number(), 209);
    EXPECT_EQ(result.row_leaf_totals[3][0].as_number(), 1180);
    EXPECT_EQ(result.grand_totals[0].as_number(), 2600);
  }
  EXPECT_FALSE(static_cast<bool>(move_calculated_item(cache_, 0, 2)));
}

TEST_F(PivotCalculated, CalculatedFieldOnACalculatedItemRowSumsTheItemCells) {
  PivotTable table = BuildTable();
  ASSERT_TRUE(static_cast<bool>(add_calculated_item(cache_, {&table}, kRegion, "X", "North+South", host_)));
  ASSERT_TRUE(static_cast<bool>(add_calculated_field(cache_, {&table}, "Price", "Amt/Qty", host_)));
  table.mutable_data_fields().push_back(DataField("合計 / Price", 4));
  ExpectNumbers(Column(Evaluate(table, cache_), 2), {70.0 / 6.0, 30, 50, 40, 35});
}

TEST_F(PivotCalculated, AveragingFunctionsExcludeCalculatedItems) {
  PivotTable table = BuildTable();
  table.mutable_data_fields()[0].aggregation = Aggregation::Average;
  auto rejected = add_calculated_item(cache_, {&table}, kRegion, "X", "North+South", host_);
  ASSERT_FALSE(static_cast<bool>(rejected));
  EXPECT_EQ(rejected.error().code, FormulonErrorCode::kPreconditionFailed);
  EXPECT_TRUE(cache_.calculated_items().empty());

  table.mutable_data_fields()[0].aggregation = Aggregation::Max;
  ASSERT_TRUE(static_cast<bool>(add_calculated_item(cache_, {&table}, kRegion, "X", "North+South", host_)));
  for (const Aggregation aggregation :
       {Aggregation::Average, Aggregation::StdDev, Aggregation::StdDevP, Aggregation::Var, Aggregation::VarP}) {
    auto checked = check_aggregation_with_calculated_items(cache_, aggregation);
    ASSERT_FALSE(static_cast<bool>(checked));
    EXPECT_EQ(checked.error().code, FormulonErrorCode::kPreconditionFailed);
  }
  for (const Aggregation aggregation : {Aggregation::Sum, Aggregation::Count, Aggregation::Max, Aggregation::Min,
                                        Aggregation::Product, Aggregation::CountNumbers}) {
    EXPECT_TRUE(static_cast<bool>(check_aggregation_with_calculated_items(cache_, aggregation)));
  }
}

TEST_F(PivotCalculated, ItemTargetsAndNamesAreChecked) {
  PivotTable table = BuildTable();
  auto off_axis = add_calculated_item(cache_, {&table}, kProduct, "Y", "A", host_);
  ASSERT_FALSE(static_cast<bool>(off_axis));
  EXPECT_EQ(off_axis.error().code, FormulonErrorCode::kPreconditionFailed);

  ASSERT_TRUE(static_cast<bool>(add_calculated_field(cache_, {&table}, "Price", "Amt/Qty", host_)));
  table.mutable_fields()[4].axis = PivotAxis::Row;
  auto on_field = add_calculated_item(cache_, {&table}, 4, "Y", "1", host_);
  ASSERT_FALSE(static_cast<bool>(on_field));
  EXPECT_EQ(on_field.error().code, FormulonErrorCode::kPreconditionFailed);
  table.mutable_fields()[4].axis = PivotAxis::None;

  cache_.mutable_fields()[kRegion].field_group = FieldGroup{};
  auto grouped = add_calculated_item(cache_, {&table}, kRegion, "Y", "North", host_);
  ASSERT_FALSE(static_cast<bool>(grouped));
  EXPECT_EQ(grouped.error().code, FormulonErrorCode::kPreconditionFailed);
  cache_.mutable_fields()[kRegion].field_group.reset();

  for (const char* name : {"", "All", "a[1]"}) {
    auto added = add_calculated_item(cache_, {&table}, kRegion, name, "North", host_);
    ASSERT_FALSE(static_cast<bool>(added)) << name;
    EXPECT_EQ(added.error().code, FormulonErrorCode::kInvalidArgument) << name;
  }
  auto item_taken = add_calculated_item(cache_, {&table}, kRegion, "north", "North", host_);
  ASSERT_FALSE(static_cast<bool>(item_taken));
  EXPECT_EQ(item_taken.error().code, FormulonErrorCode::kAlreadyExists);
  for (const char* formula : {"Product[A]", "North+Amt"}) {
    auto added = add_calculated_item(cache_, {&table}, kRegion, "Y", formula, host_);
    ASSERT_FALSE(static_cast<bool>(added)) << formula;
    EXPECT_EQ(added.error().code, FormulonErrorCode::kInvalidArgument) << formula;
  }
  EXPECT_TRUE(cache_.calculated_items().empty());
  EXPECT_EQ(cache_.fields()[kRegion].shared_items.size(), 3U);
}

TEST_F(PivotCalculated, SetItemFormulaRejectsACycle) {
  PivotTable table = BuildTable();
  ASSERT_TRUE(static_cast<bool>(add_calculated_item(cache_, {&table}, kRegion, "X", "North+South", host_)));
  ASSERT_TRUE(static_cast<bool>(add_calculated_item(cache_, {&table}, kRegion, "Y", "X*2", host_)));
  auto cycle = set_calculated_item_formula(cache_, 0, "Y+1", host_);
  ASSERT_FALSE(static_cast<bool>(cycle));
  EXPECT_EQ(cycle.error().code, FormulonErrorCode::kInvalidArgument);
  ASSERT_TRUE(static_cast<bool>(set_calculated_item_formula(cache_, 0, "=North*3", host_)));
  EXPECT_EQ(cache_.calculated_items()[0].formula, "Region[North]*3");
  ExpectNumbers(Column(Evaluate(table, cache_), 0), {70, 210, 350, 630, 1260, 2520});
}

TEST_F(PivotCalculated, AddingAndRemovingAnItemKeepsARefreshedCacheRefreshed) {
  PivotTable table = BuildTable();
  cache_.mark_records_from_source();
  ASSERT_TRUE(static_cast<bool>(add_calculated_item(cache_, {&table}, kRegion, "X", "North+South", host_)));
  EXPECT_TRUE(cache_.records_from_source());
  ASSERT_TRUE(static_cast<bool>(remove_calculated_item(cache_, {&table}, 0, host_)));
  EXPECT_TRUE(cache_.records_from_source());

  // A hand-filled cache stays hand-filled.
  cache_.mutable_records();
  ASSERT_TRUE(static_cast<bool>(add_calculated_item(cache_, {&table}, kRegion, "X", "North+South", host_)));
  EXPECT_FALSE(cache_.records_from_source());
  ASSERT_TRUE(static_cast<bool>(remove_calculated_item(cache_, {&table}, 0, host_)));
  EXPECT_FALSE(cache_.records_from_source());
}

TEST_F(PivotCalculated, RemovingAnItemRenumbersTheSharedItemsAfterIt) {
  PivotTable table = BuildTable();
  ASSERT_TRUE(static_cast<bool>(add_calculated_item(cache_, {&table}, kRegion, "X", "North+South", host_)));
  ASSERT_TRUE(static_cast<bool>(add_calculated_item(cache_, {&table}, kRegion, "Y", "East*2", host_)));
  auto used = add_calculated_item(cache_, {&table}, kRegion, "Z", "X+1", host_);
  ASSERT_TRUE(static_cast<bool>(used));
  auto blocked = remove_calculated_item(cache_, {&table}, 0, host_);
  ASSERT_FALSE(static_cast<bool>(blocked));
  EXPECT_EQ(blocked.error().code, FormulonErrorCode::kPreconditionFailed);
  ASSERT_TRUE(static_cast<bool>(remove_calculated_item(cache_, {&table}, 2, host_)));

  ASSERT_TRUE(static_cast<bool>(remove_calculated_item(cache_, {&table}, 0, host_)));
  const PivotCacheField& region = cache_.fields()[kRegion];
  ASSERT_EQ(region.shared_items.size(), 4U);
  EXPECT_EQ(region.shared_items[3].as_text(), "Y");
  EXPECT_EQ(region.shared_item_is_calculated, (std::vector<bool>{false, false, false, true}));
  ASSERT_EQ(cache_.calculated_items().size(), 1U);
  EXPECT_EQ(cache_.calculated_items()[0].area.references[0].items, (std::vector<std::uint32_t>{3U}));
  const std::vector<PivotItem>& items = table.fields()[kRegion].items;
  ASSERT_EQ(items.size(), 4U);
  EXPECT_EQ(items[3].cache_index, 3U);
  EXPECT_TRUE(items[3].calculated);

  const PivotResult result = Evaluate(table, cache_);
  EXPECT_EQ(RowLabels(result), (std::vector<std::string>{"East", "North", "South", "Y"}));
  ExpectNumbers(Column(result, 0), {70, 210, 350, 140, 770});
}

// A file may give one item a formula for the whole report and another for part of it.
TEST_F(PivotCalculated, RemovingOneFormulaOfAnItemKeepsTheItemForTheOther) {
  for (const std::size_t removed : {0U, 1U}) {
    SCOPED_TRACE(removed);
    PivotCache cache = BuildCache();
    PivotTable table = BuildTable(/*product_on_columns=*/true);
    ASSERT_TRUE(static_cast<bool>(add_calculated_item(cache, {&table}, kRegion, "X", "North+South", host_)));
    PivotCalculatedItem only_b = cache.calculated_items()[0];
    only_b.formula = "Region[North]*10";
    PivotAreaReference product;
    product.field = kProduct;
    product.items = {1U};
    only_b.area.references.push_back(product);
    cache.mutable_calculated_items().push_back(only_b);
    {
      const PivotResult result = Evaluate(table, cache);
      ASSERT_EQ(RowLabels(result), (std::vector<std::string>{"East", "North", "South", "X"}));
      EXPECT_EQ(result.values[3][0][0].as_number(), 420);
      EXPECT_EQ(result.values[3][1][0].as_number(), 900);
    }

    ASSERT_TRUE(static_cast<bool>(remove_calculated_item(cache, {&table}, removed, host_)));
    ASSERT_EQ(cache.calculated_items().size(), 1U);
    EXPECT_EQ(cache.calculated_items()[0].area.references[0].items, (std::vector<std::uint32_t>{3U}));
    EXPECT_EQ(cache.fields()[kRegion].shared_items.size(), 4U);
    EXPECT_EQ(table.fields()[kRegion].items.size(), 4U);
    const PivotResult result = Evaluate(table, cache);
    ASSERT_EQ(RowLabels(result), (std::vector<std::string>{"East", "North", "South", "X"}));
    EXPECT_EQ(result.values[1][0][0].as_number(), 120);
    EXPECT_EQ(result.values[1][1][0].as_number(), 90);
    EXPECT_EQ(result.values[3][1][0].as_number(), removed == 0U ? 900 : 140);

    // The last formula takes the item with it.
    ASSERT_TRUE(static_cast<bool>(remove_calculated_item(cache, {&table}, 0, host_)));
    EXPECT_EQ(cache.fields()[kRegion].shared_items.size(), 3U);
    EXPECT_EQ(table.fields()[kRegion].items.size(), 3U);
  }
}

// Measured: an item whose last formula a refresh dropped stays in the cache and its rows leave the report.
TEST_F(PivotCalculated, AnItemWithoutAFormulaIsNotInTheReport) {
  PivotTable table = BuildTable();
  ASSERT_TRUE(static_cast<bool>(add_calculated_item(cache_, {&table}, kRegion, "X", "North+South", host_)));
  cache_.mutable_calculated_items().clear();
  for (const bool show_all : {false, true}) {
    SCOPED_TRACE(show_all);
    table.mutable_fields()[kRegion].show_all = show_all;
    const PivotResult result = Evaluate(table, cache_);
    EXPECT_EQ(RowLabels(result), (std::vector<std::string>{"East", "North", "South"}));
    ExpectNumbers(Column(result, 0), {70, 210, 350, 630});
  }
}

TEST_F(PivotCalculated, ItemsNamingEachOtherFromAFileAreRefErrorsAndEvaluationEnds) {
  PivotTable table = BuildTable();
  for (const char* name : {"A", "B", "C"}) {
    ASSERT_TRUE(static_cast<bool>(add_calculated_item(cache_, {&table}, kRegion, name, "North", host_)));
  }
  // A loaded definition is not checked for cycles the way authoring is.
  cache_.mutable_calculated_items()[0].formula = "Region[B]+Region[C]";
  cache_.mutable_calculated_items()[1].formula = "Region[A]+Region[C]";
  cache_.mutable_calculated_items()[2].formula = "Region[A]+Region[B]";

  const PivotResult result = Evaluate(table, cache_);
  ASSERT_EQ(result.values.size(), 6U);
  for (std::size_t row = 3; row < 6; ++row) {
    for (std::size_t slot = 0; slot < 2; ++slot) {
      const Value& cell = result.values[row][0][slot];
      ASSERT_TRUE(cell.is_error()) << "row " << row << " slot " << slot;
      EXPECT_EQ(cell.as_error(), ErrorCode::Ref);
    }
  }
  EXPECT_EQ(result.values[1][0][0].as_number(), 210);
}

TEST_F(PivotCalculated, ItemsNamingBothItemsOfTheNextLevelEvaluateEachCellOnce) {
  PivotTable table = BuildTable();
  constexpr int kLevels = 30;
  const auto name = [](char side, int level) { return std::string(1, side) + std::to_string(level); };
  for (const char side : {'P', 'Q'}) {
    ASSERT_TRUE(static_cast<bool>(add_calculated_item(cache_, {&table}, kRegion, name(side, kLevels), "North", host_)));
  }
  for (int level = kLevels - 1; level >= 1; --level) {
    const std::string sum = name('P', level + 1) + "+" + name('Q', level + 1);
    for (const char side : {'P', 'Q'}) {
      ASSERT_TRUE(static_cast<bool>(add_calculated_item(cache_, {&table}, kRegion, name(side, level), sum, host_)));
    }
  }

  const PivotResult result = Evaluate(table, cache_);
  ASSERT_EQ(result.values.size(), 3U + 2U * kLevels);
  EXPECT_EQ(result.values[3][0][0].as_number(), 210);
  EXPECT_EQ(result.values.back()[0][0].as_number(), 210.0 * static_cast<double>(1ULL << (kLevels - 1)));
}

TEST_F(PivotCalculated, ItemOnAFieldWithoutItemsLandsAfterTheImplicitOnes) {
  PivotTable table = BuildTable();
  table.mutable_fields()[kRegion].items.clear();
  ASSERT_TRUE(static_cast<bool>(add_calculated_item(cache_, {&table}, kRegion, "X", "North+South", host_)));
  const std::vector<PivotItem>& items = table.fields()[kRegion].items;
  ASSERT_EQ(items.size(), 4U);
  for (std::uint32_t k = 0; k < 4U; ++k) {
    EXPECT_EQ(items[k].cache_index, k);
    EXPECT_EQ(items[k].calculated, k == 3U);
  }
  EXPECT_EQ(table.fields()[kProduct].items.size(), 2U);
}

TEST_F(PivotCalculated, ShowAllDrawsItemsOtherFieldsFilteredEmpty) {
  PivotTable table = BuildTable(/*product_on_columns=*/true);
  table.mutable_fields()[kProduct].items[0].visible = false;  // Hide A: East keeps no record.
  EXPECT_EQ(RowLabels(Evaluate(table, cache_)), (std::vector<std::string>{"North", "South"}));

  table.mutable_fields()[kRegion].show_all = true;
  const PivotResult result = Evaluate(table, cache_);
  EXPECT_EQ(RowLabels(result), (std::vector<std::string>{"East", "North", "South"}));
  EXPECT_EQ(ColLabels(result), (std::vector<std::string>{"B"}));
  EXPECT_TRUE(result.values[0][0][0].is_blank());
  EXPECT_TRUE(result.row_leaf_totals[0][0].is_blank());
  EXPECT_EQ(result.grand_totals[0].as_number(), 140);

  // An item hidden on the field itself stays hidden.
  table.mutable_fields()[kRegion].items[0].visible = false;
  EXPECT_EQ(RowLabels(Evaluate(table, cache_)), (std::vector<std::string>{"North", "South"}));
}

TEST_F(PivotCalculated, ShowAllOnColumnsDrawsAnEmptyColumn) {
  PivotTable table = BuildTable(/*product_on_columns=*/true);
  table.mutable_fields()[kRegion].items[1].visible = false;  // North
  table.mutable_fields()[kRegion].items[2].visible = false;  // South
  EXPECT_EQ(ColLabels(Evaluate(table, cache_)), (std::vector<std::string>{"A"}));

  table.mutable_fields()[kProduct].show_all = true;
  const PivotResult result = Evaluate(table, cache_);
  EXPECT_EQ(RowLabels(result), (std::vector<std::string>{"East"}));
  EXPECT_EQ(ColLabels(result), (std::vector<std::string>{"A", "B"}));
  EXPECT_EQ(result.values[0][0][0].as_number(), 70);
  EXPECT_TRUE(result.values[0][1][0].is_blank());
  EXPECT_TRUE(result.col_leaf_totals[1][0].is_blank());
}

PivotFilter ValueFilter(const char* field, FilterType type, double value, std::uint32_t data_field = 0) {
  PivotFilter filter;
  filter.axis = PivotAxis::Row;
  filter.field_name = field;
  filter.type = type;
  filter.value = value;
  filter.data_field_index = data_field;
  return filter;
}

TEST_F(PivotCalculated, RemovingACalculatedFieldDropsTheValueFiltersScoringIt) {
  PivotTable table = BuildTable();
  ASSERT_TRUE(static_cast<bool>(add_calculated_field(cache_, {&table}, "Price", "Amt/Qty", host_)));
  table.mutable_data_fields().clear();
  table.mutable_data_fields().push_back(DataField("Price", 4));
  table.mutable_data_fields().push_back(DataField("Sum of Amt", kAmt));
  table.mutable_active_filters().push_back(ValueFilter("Region", FilterType::ValueGreaterThan, 1, 0));
  table.mutable_active_filters().push_back(ValueFilter("Region", FilterType::ValueGreaterThan, 2, 1));

  ASSERT_TRUE(static_cast<bool>(remove_calculated_field(cache_, {&table}, 4, host_)));
  ASSERT_EQ(table.data_fields().size(), 1U);
  ASSERT_EQ(table.active_filters().size(), 1U);
  EXPECT_EQ(std::get<double>(table.active_filters()[0].value), 2.0);
  EXPECT_EQ(table.active_filters()[0].data_field_index, 0U);
}

/// The U0b P12 report: Product on columns filtered to B, Region `showAll`,
/// so East (no B record) is listed empty.
PivotTable EmptyEastTable() {
  PivotTable table = BuildTable(/*product_on_columns=*/true);
  table.mutable_fields()[kProduct].items[0].visible = false;
  table.mutable_fields()[kRegion].show_all = true;
  return table;
}

struct EmptyItemCase {
  FilterType type;
  double value;
  double value_high;
  std::vector<std::string> rows;
  double grand;
};

TEST_F(PivotCalculated, AnEmptyShowAllItemComparesAsZero) {
  const std::vector<EmptyItemCase> cases = {
      {FilterType::ValueGreaterThan, 60, 0, {"North"}, 90},
      {FilterType::ValueLessThan, 60, 0, {"East", "South"}, 50},
      // Only the empty item passes: the totals stay those of the whole report.
      {FilterType::ValueEqual, 0, 0, {"East"}, 140},
      {FilterType::ValueGreaterThanOrEqual, 0, 0, {"East", "North", "South"}, 140},
      {FilterType::ValueNotEqual, 90, 0, {"East", "South"}, 50},
      {FilterType::ValueNotBetween, 10, 20, {"East", "North", "South"}, 140},
  };
  for (const EmptyItemCase& c : cases) {
    PivotTable table = EmptyEastTable();
    PivotFilter filter = ValueFilter("Region", c.type, c.value);
    if (c.type == FilterType::ValueNotBetween) {
      filter.value_high = c.value_high;
    }
    table.mutable_active_filters().push_back(std::move(filter));
    const PivotResult result = Evaluate(table, cache_);
    EXPECT_EQ(RowLabels(result), c.rows) << static_cast<int>(c.type);
    ASSERT_FALSE(result.grand_totals.empty());
    ASSERT_TRUE(result.grand_totals[0].is_number()) << static_cast<int>(c.type);
    EXPECT_EQ(result.grand_totals[0].as_number(), c.grand) << static_cast<int>(c.type);
    ASSERT_EQ(result.col_leaf_totals.size(), 1U);
    EXPECT_EQ(result.col_leaf_totals[0][0].as_number(), c.grand) << static_cast<int>(c.type);
  }
}

TEST_F(PivotCalculated, AnEmptyShowAllItemRanksAsZero) {
  PivotTable table = EmptyEastTable();
  table.mutable_active_filters().push_back(ValueFilter("Region", FilterType::ValueBottomCount, 1));
  EXPECT_EQ(RowLabels(Evaluate(table, cache_)), (std::vector<std::string>{"East"}));
}

/// The U0b P10 report: Apple 100/1, Apricot 300/3, Banana 400/4, Cherry 200/2,
/// *star 50/10 and X = Banana+Apricot, Sum of Amt and Sum of Qty.
struct FruitReport {
  PivotCache cache;
  PivotTable table;
};

FruitReport BuildFruitReport(PivotFormulaHost& host) {
  FruitReport report;
  PivotCache& cache = report.cache;
  cache.set_cache_id(7);
  PivotCacheField fruit("Fruit", {});
  for (const char* name : {"Apple", "Apricot", "Banana", "Cherry", "*star"}) {
    fruit.shared_items.push_back(Owned(cache, name));
  }
  cache.mutable_fields().push_back(std::move(fruit));
  cache.mutable_fields().push_back(PivotCacheField{"Amt", {}});
  cache.mutable_fields().push_back(PivotCacheField{"Qty", {}});
  const double data[][2] = {{100, 1}, {300, 3}, {400, 4}, {200, 2}, {50, 10}};
  for (std::size_t i = 0; i < 5; ++i) {
    PivotCacheRecord record;
    record.cells = {Value::number(static_cast<double>(i)), Value::number(data[i][0]), Value::number(data[i][1])};
    cache.mutable_records().push_back(std::move(record));
  }
  PivotTable& table = report.table;
  table.set_pivot_cache_id(7);
  PivotField field;
  field.source_name = "Fruit";
  field.axis = PivotAxis::Row;
  field.sort.manual = true;
  for (std::uint32_t x = 0; x < 5U; ++x) {
    PivotItem item;
    item.has_cache_index = true;
    item.cache_index = x;
    field.items.push_back(std::move(item));
  }
  PivotField amt;
  amt.source_name = "Amt";
  amt.axis = PivotAxis::Value;
  PivotField qty;
  qty.source_name = "Qty";
  qty.axis = PivotAxis::Value;
  table.mutable_fields() = {std::move(field), std::move(amt), std::move(qty)};
  table.mutable_row_field_order() = {0U};
  table.mutable_data_fields() = {DataField("Summe von Amt", 1), DataField("Summe von Qty", 2)};
  EXPECT_TRUE(static_cast<bool>(add_calculated_item(cache, {&table}, 0, "X", "Fruit[Banana]+Fruit[Apricot]", host)));
  return report;
}

struct FruitCase {
  FilterType type;
  double value;
  std::vector<std::string> rows;
  double amt;
  double qty;
};

TEST_F(PivotCalculated, ACalculatedItemTakesPartInValueFiltersWithItsCellValue) {
  const std::vector<FruitCase> cases = {
      {FilterType::ValueTop10, 2, {"Banana", "X"}, 1100, 11},
      {FilterType::ValueBottomCount, 2, {"Apple", "*star"}, 150, 11},
      {FilterType::ValueGreaterThan, 350, {"Banana", "X"}, 1100, 11},
      {FilterType::ValueTopPercent, 50, {"Banana", "X"}, 1100, 11},
  };
  for (const FruitCase& c : cases) {
    FruitReport report = BuildFruitReport(host_);
    report.table.mutable_active_filters().push_back(ValueFilter("Fruit", c.type, c.value));
    const PivotResult result = Evaluate(report.table, report.cache);
    EXPECT_EQ(RowLabels(result), c.rows) << static_cast<int>(c.type);
    ASSERT_EQ(result.grand_totals.size(), 2U);
    EXPECT_EQ(result.grand_totals[0].as_number(), c.amt) << static_cast<int>(c.type);
    EXPECT_EQ(result.grand_totals[1].as_number(), c.qty) << static_cast<int>(c.type);
  }
}

TEST_F(PivotCalculated, ValueFiltersScoreTheTotalsTheRowsShow) {
  // Row totals with PY = A+100 on columns: East 240, North 430, South 750, RX 1080.
  PivotTable table = BuildTable(/*product_on_columns=*/true);
  ASSERT_TRUE(static_cast<bool>(add_calculated_item(cache_, {&table}, kRegion, "RX", "North+South", host_)));
  ASSERT_TRUE(static_cast<bool>(add_calculated_item(cache_, {&table}, kProduct, "PY", "Product[A]+100", host_)));
  table.mutable_active_filters().push_back(ValueFilter("Region", FilterType::ValueGreaterThan, 300));
  const PivotResult result = Evaluate(table, cache_);
  EXPECT_EQ(RowLabels(result), (std::vector<std::string>{"North", "South", "RX"}));
  EXPECT_EQ(result.grand_totals[0].as_number(), 2260);
}

TEST_F(PivotCalculated, AValueFilterOnACalculatedFieldReadsItsValues) {
  PivotTable table = BuildTable();
  ASSERT_TRUE(static_cast<bool>(add_calculated_field(cache_, {&table}, "Price", "Amt/Qty", host_)));
  table.mutable_data_fields().push_back(DataField("合計 / Price", 4));
  table.mutable_active_filters().push_back(ValueFilter("Region", FilterType::ValueGreaterThan, 20, 2));
  const PivotResult result = Evaluate(table, cache_);
  EXPECT_EQ(RowLabels(result), (std::vector<std::string>{"North", "South"}));
  ExpectNumbers(Column(result, 2), {30, 50, 40});
  ExpectNumbers(Column(result, 0), {210, 350, 560});

  PivotTable top = BuildTable();
  sync_table_fields(cache_, {&top});
  top.mutable_data_fields().push_back(DataField("合計 / Price", 4));
  top.mutable_active_filters().push_back(ValueFilter("Region", FilterType::ValueTop10, 1, 2));
  EXPECT_EQ(RowLabels(Evaluate(top, cache_)), (std::vector<std::string>{"South"}));
}

TEST_F(PivotCalculated, ACalculatedItemSortsByItsValue) {
  PivotTable table = BuildTable();
  ASSERT_TRUE(static_cast<bool>(add_calculated_item(cache_, {&table}, kRegion, "X", "North+South", host_)));
  PivotField& region = table.mutable_fields()[kRegion];
  region.sort.manual = false;
  region.sort.ascending = false;
  region.sort.by_field = "Sum of Amt";
  EXPECT_EQ(RowLabels(Evaluate(table, cache_)), (std::vector<std::string>{"X", "South", "North", "East"}));
}

// Spread = (Amt-200)*(Amt-200) over each region's Sums: North 100, East 16900, South 22500.
TEST_F(PivotCalculated, AFieldSortsByACalculatedFieldsValues) {
  for (const bool ascending : {true, false}) {
    PivotTable table = BuildTable();
    ASSERT_TRUE(static_cast<bool>(add_calculated_field(cache_, {&table}, "Spread", "(Amt-200)*(Amt-200)", host_)));
    table.mutable_data_fields().push_back(DataField("Sum of Spread", 4));
    PivotField& region = table.mutable_fields()[kRegion];
    region.sort.manual = false;
    region.sort.ascending = ascending;
    region.sort.by_field = "Sum of Spread";
    const std::vector<std::string> expected = ascending ? std::vector<std::string>{"North", "East", "South"}
                                                        : std::vector<std::string>{"South", "East", "North"};
    EXPECT_EQ(RowLabels(Evaluate(table, cache_)), expected) << ascending;
    cache_ = BuildCache();
  }
}

TEST_F(PivotCalculated, ASortByAPlainDataFieldBesideACalculatedFieldKeepsItsOrder) {
  PivotTable table = BuildTable();
  ASSERT_TRUE(static_cast<bool>(add_calculated_field(cache_, {&table}, "Spread", "(Amt-200)*(Amt-200)", host_)));
  table.mutable_data_fields().push_back(DataField("Sum of Spread", 4));
  PivotField& region = table.mutable_fields()[kRegion];
  region.sort.manual = false;
  region.sort.ascending = false;
  region.sort.by_field = "Sum of Amt";
  EXPECT_EQ(RowLabels(Evaluate(table, cache_)), (std::vector<std::string>{"South", "North", "East"}));
}

}  // namespace
}  // namespace formulon::pivot
