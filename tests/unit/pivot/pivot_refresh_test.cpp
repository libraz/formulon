#include "pivot/pivot_refresh.h"

#include <cstddef>
#include <cstdint>
#include <cstdio>
#include <cstring>
#include <map>
#include <memory>
#include <optional>
#include <set>
#include <string>
#include <string_view>
#include <tuple>
#include <utility>
#include <vector>

#include "cell.h"
#include "eval/eval_profile_scope.h"
#include "eval/function_registry.h"
#include "eval/recalc_engine.h"
#include "excel_profile.h"
#include "gtest/gtest.h"
#include "io/ooxml_reader.h"
#include "io/ooxml_writer.h"
#include "io/read_options.h"
#include "io/xlsb/pivot_cache_bridge.h"
#include "io/xlsb/reader.h"
#include "merge_range.h"
#include "miniz.h"
#include "pivot/field_grouping.h"
#include "pivot/field_remap.h"
#include "pivot/pivot_cache.h"
#include "pivot/pivot_evaluator.h"
#include "pivot/pivot_layout.h"
#include "pivot/pivot_locale.h"
#include "pivot/pivot_source.h"
#include "pivot/pivot_table.h"
#include "pivot/pivot_types.h"
#include "pivot/record_access.h"
#include "pivot/shared_items_hints.h"
#include "sheet.h"
#include "styles.h"
#include "table.h"
#include "utils/error.h"
#include "utils/resource_budget.h"
#include "utils/text_ops.h"
#include "value.h"
#include "workbook.h"
#include "workbook_format.h"

namespace formulon {
namespace {

using pivot::FieldRemap;
using pivot::PivotAxis;
using pivot::PivotCache;
using pivot::PivotCacheField;
using pivot::PivotCacheRecord;
using pivot::PivotDataField;
using pivot::PivotField;
using pivot::PivotItem;
using pivot::PivotTable;
using pivot::RefreshContext;
using pivot::RefreshPlan;
using pivot::RefreshSource;
using pivot::SharedItemsHints;

constexpr std::size_t kDataSheet = 0U;
constexpr std::size_t kPivotSheet = 1U;
constexpr std::uint32_t kCacheId = 1U;
constexpr std::uint32_t kRegion = 0U;
constexpr std::uint32_t kAmt = 2U;

// 2026-01-01 and 2026-03-01 as 1900-system serials.
constexpr double kJan1 = 46023.0;
constexpr double kMar1 = 46082.0;

std::optional<std::uint32_t> At(std::uint32_t v) {
  return v;
}

PivotItem Item(std::uint32_t x, std::string name = {}) {
  PivotItem item;
  item.has_cache_index = true;
  item.cache_index = x;
  item.name = std::move(name);
  return item;
}

PivotField Field(std::string name, PivotAxis axis = PivotAxis::None) {
  PivotField field;
  field.source_name = std::move(name);
  field.axis = axis;
  return field;
}

bool HasAttr(const PivotItem& item, const std::string& name) {
  for (const auto& attr : item.passthrough_attrs) {
    if (attr.first == name && attr.second == "1") {
      return true;
    }
  }
  return false;
}

std::vector<std::string> ItemTexts(const PivotCacheField& field) {
  std::vector<std::string> out;
  for (const Value& v : field.shared_items) {
    out.emplace_back(v.is_text() ? std::string(v.as_text()) : std::string("#"));
  }
  return out;
}

// --- Source and pure-build fixtures ----------------------------------------

RefreshSource Source(std::vector<std::string> headers, const std::vector<std::vector<Value>>& rows,
                     const std::vector<std::vector<bool>>& dates = {}) {
  RefreshSource source;
  source.columns = static_cast<std::uint32_t>(headers.size());
  source.rows = static_cast<std::uint32_t>(rows.size());
  source.headers = std::move(headers);
  source.num_fmt_ids.assign(source.columns, 0U);
  for (std::size_t r = 0; r < rows.size(); ++r) {
    for (std::size_t c = 0; c < source.columns; ++c) {
      source.cells.push_back(c < rows[r].size() ? rows[r][c] : Value::blank());
      source.cell_is_date.push_back(r < dates.size() && c < dates[r].size() && dates[r][c]);
    }
  }
  return source;
}

RefreshContext Context(std::vector<bool> axis_fields, ExcelProfile profile = mac_365_ja_jp_profile()) {
  RefreshContext context;
  context.axis_fields = std::move(axis_fields);
  context.blank_header_word = pivot::blank_header_field_word(profile);
  context.profile = profile;
  return context;
}

PivotCache RegionCache(std::vector<Value> items) {
  PivotCache cache;
  cache.set_cache_id(kCacheId);
  cache.mutable_fields().push_back(PivotCacheField{"Region", std::move(items)});
  return cache;
}

RefreshPlan Build(const PivotCache& old, const RefreshSource& source, const RefreshContext& context) {
  auto plan = pivot::build_refreshed_cache(old, source, context);
  EXPECT_TRUE(static_cast<bool>(plan)) << (plan ? std::string() : plan.error().message());
  return std::move(plan.value());
}

// --- Workbook fixture --------------------------------------------------------

void SetText(Workbook& wb, std::uint32_t row, std::uint32_t col, const char* text) {
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_text(kDataSheet, row, col, text)));
}

void SetNumber(Workbook& wb, std::uint32_t row, std::uint32_t col, double v) {
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(kDataSheet, row, col, Value::number(v))));
}

// The cache the base source reads to: Region and Product shared, Amt inline.
PivotCache BaseCache(const std::string& sheet_name) {
  PivotCache cache;
  cache.set_cache_id(kCacheId);
  cache.mutable_fields().push_back(
      PivotCacheField{"Region", {Value::text("North"), Value::text("South"), Value::text("East")}});
  cache.mutable_fields().push_back(PivotCacheField{"Product", {Value::text("A"), Value::text("B")}});
  cache.mutable_fields().push_back(PivotCacheField{"Amt", {}});
  const double rows[][3] = {{0, 0, 100}, {1, 1, 200}, {2, 0, 300}, {0, 1, 400}, {1, 0, 500}};
  for (const auto& row : rows) {
    PivotCacheRecord record;
    record.cells = {Value::number(row[0]), Value::number(row[1]), Value::number(row[2])};
    record.cell_is_index = {true, true, false};
    cache.mutable_records().push_back(std::move(record));
  }
  pivot::WorksheetSource& source = cache.mutable_worksheet_source();
  source.present = true;
  source.ref = "A1:C6";
  source.sheet = sheet_name;
  return cache;
}

std::unique_ptr<PivotTable> RegionPivot(const char* name, std::uint32_t row, std::uint32_t col) {
  auto table = std::make_unique<PivotTable>();
  table->set_name(name);
  table->set_pivot_cache_id(kCacheId);
  table->mutable_fields().push_back(Field("Region", PivotAxis::Row));
  table->mutable_fields().push_back(Field("Product"));
  table->mutable_fields().push_back(Field("Amt", PivotAxis::Value));
  for (std::uint32_t x = 0; x < 3U; ++x) {
    table->mutable_fields()[kRegion].items.push_back(Item(x));
  }
  table->mutable_row_field_order() = {kRegion};
  PivotDataField sum;
  sum.name = "Sum of Amt";
  sum.field_index = kAmt;
  table->mutable_data_fields().push_back(std::move(sum));
  table->set_anchor(row, col, 1U, 1U);
  return table;
}

// Region / Product / Amt on the first sheet, one or two Region pivots on `Pivot`.
Workbook Book(int pivots = 1, ExcelProfile profile = mac_365_en_us_profile()) {
  Workbook wb = Workbook::create_for_profile(profile);
  const char* regions[] = {"North", "South", "East", "North", "South"};
  const char* products[] = {"A", "B", "A", "B", "A"};
  SetText(wb, 0U, 0U, "Region");
  SetText(wb, 0U, 1U, "Product");
  SetText(wb, 0U, 2U, "Amt");
  for (std::uint32_t r = 0; r < 5U; ++r) {
    SetText(wb, r + 1U, 0U, regions[r]);
    SetText(wb, r + 1U, 1U, products[r]);
    SetNumber(wb, r + 1U, 2U, 100.0 * (r + 1U));
  }
  wb.add_pivot_cache(std::make_unique<PivotCache>(BaseCache(wb.sheet(kDataSheet).name())));
  EXPECT_TRUE(static_cast<bool>(wb.add_sheet_entered("Pivot")));
  EXPECT_TRUE(static_cast<bool>(wb.add_pivot(kPivotSheet, RegionPivot("PT1", 2U, 0U))));
  EXPECT_TRUE(static_cast<bool>(wb.project_pivot(kPivotSheet, 0U, ReportPlacement::kBlock)));
  if (pivots > 1) {
    EXPECT_TRUE(static_cast<bool>(wb.add_pivot(kPivotSheet, RegionPivot("PT2", 2U, 6U))));
    EXPECT_TRUE(static_cast<bool>(wb.project_pivot(kPivotSheet, 1U, ReportPlacement::kBlock)));
  }
  return wb;
}

PivotCache& CacheOf(Workbook& wb) {
  return *wb.mutable_pivot_caches().front();
}

PivotTable& PivotAt(Workbook& wb, std::size_t index = 0U) {
  return *wb.sheet(kPivotSheet).mutable_pivot_tables()[index];
}

Expected<void, Error> Refresh(Workbook& wb) {
  return wb.refresh_pivot_cache(kCacheId, eval::default_registry());
}

// What a refusal must leave as it was: the cache object, its fields and
// records, the pivots' definitions and the cells of their reports.
struct Snapshot {
  const PivotCache* cache = nullptr;
  std::vector<std::string> field_names;
  std::size_t records = 0;
  std::vector<std::size_t> item_counts;
  std::vector<std::vector<std::string>> report;

  static Snapshot Of(Workbook& wb) {
    Snapshot s;
    s.cache = wb.find_pivot_cache(kCacheId);
    for (const PivotCacheField& field : s.cache->fields()) {
      s.field_names.push_back(field.name);
    }
    s.records = s.cache->records().size();
    for (const auto& table : wb.sheet(kPivotSheet).pivot_tables()) {
      s.item_counts.push_back(table->fields()[kRegion].items.size());
    }
    const Sheet& sheet = wb.sheet(kPivotSheet);
    for (std::uint32_t r = 0; r < 16U; ++r) {
      std::vector<std::string> row;
      for (std::uint32_t c = 0; c < 12U; ++c) {
        const Value v = sheet.resolve_cell_value(r, c);
        row.push_back(v.is_text() ? std::string(v.as_text())
                                  : (v.is_number() ? std::to_string(static_cast<long long>(v.as_number())) : ""));
      }
      s.report.push_back(std::move(row));
    }
    return s;
  }

  bool operator==(const Snapshot& o) const {
    return cache == o.cache && field_names == o.field_names && records == o.records && item_counts == o.item_counts &&
           report == o.report;
  }
};

void ExpectRefused(Workbook& wb, FormulonErrorCode code) {
  const Snapshot before = Snapshot::Of(wb);
  const Expected<void, Error> refreshed = Refresh(wb);
  ASSERT_FALSE(static_cast<bool>(refreshed));
  EXPECT_EQ(refreshed.error().code, code) << refreshed.error().message();
  EXPECT_TRUE(Snapshot::Of(wb) == before) << "a refused refresh changed the workbook";
}

bool ReportShows(Workbook& wb, std::size_t pivot_index, double value) {
  const PivotTable& table = PivotAt(wb, pivot_index);
  if (!table.projected_extent().has_value()) {
    return false;
  }
  const pivot::PivotRect& r = *table.projected_extent();
  for (std::uint32_t row = r.row0; row <= r.row1; ++row) {
    for (std::uint32_t col = r.col0; col <= r.col1; ++col) {
      const Value v = wb.sheet(kPivotSheet).resolve_cell_value(row, col);
      if (v.is_number() && v.as_number() == value) {
        return true;
      }
    }
  }
  return false;
}

// ===========================================================================
// Rules: the measured header, typing, item and reconciliation rules
// ===========================================================================

// Saves `wb` as .xlsx and reads it back.
Workbook SaveAndReload(const Workbook& wb) {
  auto bytes = io::write_ooxml(wb);
  EXPECT_TRUE(static_cast<bool>(bytes));
  auto read = io::read_ooxml(io::ByteSpan{bytes.value().data(), bytes.value().size()});
  EXPECT_TRUE(static_cast<bool>(read));
  return std::move(read.value().workbook);
}

TEST(PivotRefresh, SaveHandFilledCacheAsksExcelToRefreshOnLoad) {
  Workbook wb = Book();
  Workbook saved = SaveAndReload(wb);
  EXPECT_TRUE(saved.pivot_caches().front()->refresh_on_load());
  // The built table still saves the lines of its projected report.
  EXPECT_NE(saved.sheet(kPivotSheet).pivot_tables().front()->raw_passthrough_after_row_fields().find("<rowItems"),
            std::string::npos);
}

TEST(PivotRefresh, SaveRefreshedCacheNeedsNoRefreshOnLoad) {
  Workbook wb = Book();
  ASSERT_TRUE(static_cast<bool>(Refresh(wb)));
  ASSERT_TRUE(CacheOf(wb).records_from_source());
  Workbook saved = SaveAndReload(wb);
  EXPECT_FALSE(saved.pivot_caches().front()->refresh_on_load());
  EXPECT_NE(saved.sheet(kPivotSheet).pivot_tables().front()->raw_passthrough_after_row_fields().find("<rowItems"),
            std::string::npos);
}

// A file whose cache asks for a refresh on open is refreshed at the first
// evaluation after the load, before any formula reads the report.
TEST(PivotRefresh, OnLoadRefreshesAStaleCacheAtTheFirstEvaluation) {
  Workbook wb = Book();
  SetNumber(wb, 1U, 2U, 999.0);  // North: 999 + 400, while the cache still holds 100 + 400.
  Workbook loaded = SaveAndReload(wb);
  ASSERT_TRUE(loaded.pivot_caches().front()->refresh_on_load());
  EXPECT_FALSE(ReportShows(loaded, 0U, 1399.0));
  ASSERT_TRUE(static_cast<bool>(loaded.ensure_calculated(eval::default_registry())));
  EXPECT_TRUE(ReportShows(loaded, 0U, 1399.0));
}

TEST(PivotRefresh, OnLoadKeepsTheStoredCacheWhenTheSourceDoesNotResolve) {
  Workbook wb = Book();
  CacheOf(wb).mutable_worksheet_source().sheet = "Gone";
  Workbook loaded = SaveAndReload(wb);
  ASSERT_TRUE(loaded.pivot_caches().front()->refresh_on_load());
  const Snapshot before = Snapshot::Of(loaded);
  ASSERT_TRUE(static_cast<bool>(loaded.ensure_calculated(eval::default_registry())));
  EXPECT_TRUE(Snapshot::Of(loaded) == before);
}

// A cache whose records a refresh filled is saved without refreshOnLoad; opening it refreshes nothing.
TEST(PivotRefresh, OnLoadLeavesABookWithoutRefreshOnLoadAlone) {
  Workbook wb = Book();
  ASSERT_TRUE(static_cast<bool>(Refresh(wb)));
  SetNumber(wb, 1U, 2U, 999.0);
  Workbook loaded = SaveAndReload(wb);
  ASSERT_FALSE(loaded.pivot_caches().front()->refresh_on_load());
  const Snapshot before = Snapshot::Of(loaded);
  loaded.settle_pivot_refresh_on_load(eval::default_registry());
  ASSERT_TRUE(static_cast<bool>(loaded.ensure_calculated(eval::default_registry())));
  EXPECT_TRUE(Snapshot::Of(loaded) == before);
  EXPECT_FALSE(ReportShows(loaded, 0U, 1399.0));
}

// Marking a cache in a session does not refresh it: Excel refreshes only on open.
TEST(PivotRefresh, OnLoadDoesNotRunForACacheMarkedInTheSession) {
  Workbook wb = Book();
  SetNumber(wb, 1U, 2U, 999.0);
  CacheOf(wb).set_refresh_on_load(true);
  ASSERT_TRUE(static_cast<bool>(wb.ensure_calculated(eval::default_registry())));
  EXPECT_FALSE(ReportShows(wb, 0U, 1399.0));
}

TEST(PivotRefresh, AFieldLeftWithoutSharedItemsListsNoItems) {
  Workbook wb = Book();
  PivotTable& table = PivotAt(wb);
  // Product sits on no axis, so a refresh drops its shared items.
  table.mutable_fields()[1].items = {Item(0U), Item(1U)};
  pivot::PivotMarkerItem marker;
  marker.type = "default";
  marker.after_items = 2U;
  table.mutable_fields()[1].marker_items.push_back(marker);
  ASSERT_TRUE(static_cast<bool>(Refresh(wb)));
  ASSERT_TRUE(CacheOf(wb).fields()[1].shared_items.empty());
  EXPECT_TRUE(PivotAt(wb).fields()[1].items.empty());
  EXPECT_TRUE(PivotAt(wb).fields()[1].marker_items.empty());
}

TEST(PivotRefresh, EditingARefreshedCacheMakesItHandFilled) {
  Workbook wb = Book();
  ASSERT_TRUE(static_cast<bool>(Refresh(wb)));
  CacheOf(wb).mutable_records().front().cells[2] = Value::number(1.0);
  EXPECT_FALSE(CacheOf(wb).records_from_source());
}

TEST(PivotRefresh, RulesBlankHeaderTakesLocaleWordAfterLiterals) {
  EXPECT_EQ(pivot::refreshed_field_names({"", "フィールド1"}, "フィールド"),
            (std::vector<std::string>{"フィールド12", "フィールド1"}));
  EXPECT_EQ(pivot::refreshed_field_names({"Region", ""}, "Field"), (std::vector<std::string>{"Region", "Field2"}));
}

TEST(PivotRefresh, RulesDuplicateHeadersTakeSmallestFreeSuffix) {
  const auto names = [](std::vector<std::string> headers) { return pivot::refreshed_field_names(headers, "Field"); };
  EXPECT_EQ(names({"Dup", "Dup", "dup"}), (std::vector<std::string>{"Dup", "Dup2", "dup3"}));
  EXPECT_EQ(names({"Dup", "Dup", "Dup2"}), (std::vector<std::string>{"Dup", "Dup2", "Dup22"}));
  EXPECT_EQ(names({"Amt", "Amt", "Amt"}), (std::vector<std::string>{"Amt", "Amt2", "Amt3"}));
  EXPECT_EQ(names({"Amt", "Amt "}), (std::vector<std::string>{"Amt", "Amt "}));
}

TEST(PivotRefresh, RulesHeaderFoldIgnoresCaseWidthAndKanaButNotSpaces) {
  EXPECT_TRUE(pivot::same_header("A", "Ａ"));
  EXPECT_TRUE(pivot::same_header("a", "Ａ"));
  EXPECT_TRUE(pivot::same_header("ア", "ｱ"));
  EXPECT_TRUE(pivot::same_header("ア", "あ"));
  EXPECT_TRUE(pivot::same_header("Dup", "dup"));
  EXPECT_FALSE(pivot::same_header("Amt", "Amt "));
}

TEST(PivotRefresh, RulesBlankHeaderTakesTheLocaleFieldWordAndColumn) {
  const std::vector<std::pair<ExcelLocale, std::string>> expected = {
      {ExcelLocale::kJaJP, "フィールド2"}, {ExcelLocale::kEnUS, "Field2"}, {ExcelLocale::kDeDE, "Feld2"},
      {ExcelLocale::kFrFR, "Champ2"},      {ExcelLocale::kEsES, "Campo2"}, {ExcelLocale::kEsMX, "Campo2"},
      {ExcelLocale::kItIT, "Campo2"},      {ExcelLocale::kPtBR, "Campo2"}, {ExcelLocale::kZhCN, "字段2"},
      {ExcelLocale::kZhTW, "欄位2"},       {ExcelLocale::kKoKR, "필드2"},  {ExcelLocale::kThTH, "เขตข้อมูล2"},
      {ExcelLocale::kRuRU, "Поле2"},       {ExcelLocale::kNlNL, "Veld2"},
  };
  for (const auto& [locale, name] : expected) {
    for (const ExcelHost host : {ExcelHost::kMac365, ExcelHost::kWin365}) {
      const auto names = pivot::refreshed_field_names({"Region", ""}, pivot::blank_header_field_word({host, locale}));
      EXPECT_EQ(names, (std::vector<std::string>{"Region", name})) << static_cast<int>(locale);
    }
  }
}

TEST(PivotRefresh, RulesItemFoldIsCaseOnlyAndKeepsFirstSpelling) {
  const eval::ScopedEvalProfile scope(mac_365_ja_jp_profile());
  const PivotCache old = RegionCache({Value::text("North")});
  const RefreshSource source = Source({"Region"}, {{Value::text("NORTH")},
                                                   {Value::text("North")},
                                                   {Value::text("ｎｏｒｔｈ")},
                                                   {Value::number(1)},
                                                   {Value::text("1")}});
  const RefreshPlan plan = Build(old, source, Context({true}));
  const PivotCacheField& field = plan.cache.fields()[0];
  ASSERT_EQ(field.shared_items.size(), 4U);
  EXPECT_EQ(field.shared_items[0].as_text(), "NORTH");
  EXPECT_EQ(field.shared_items[1].as_text(), "ｎｏｒｔｈ");
  EXPECT_TRUE(field.shared_items[2].is_number());
  EXPECT_EQ(field.shared_items[3].as_text(), "1");
  EXPECT_EQ(plan.remap.items[0], (std::vector<std::optional<std::uint32_t>>{At(0U)}));
  EXPECT_EQ(plan.cache.records()[1].cells[0].as_number(), 0.0);
}

TEST(PivotRefresh, RulesDateAndSameSerialNumberAreDistinctItems) {
  const eval::ScopedEvalProfile scope(mac_365_ja_jp_profile());
  const RefreshSource source = Source({"Region"}, {{Value::number(kJan1)}, {Value::number(kJan1)}}, {{true}, {false}});
  const RefreshPlan plan = Build(RegionCache({}), source, Context({true}));
  const PivotCacheField& field = plan.cache.fields()[0];
  ASSERT_EQ(field.shared_items.size(), 2U);
  EXPECT_EQ(field.shared_item_is_date, (std::vector<bool>{true, false}));
}

TEST(PivotRefresh, RulesMissingItemsFollowPresentOnesInOldOrder) {
  const eval::ScopedEvalProfile scope(mac_365_ja_jp_profile());
  const PivotCache old = RegionCache({Value::text("North"), Value::text("South"), Value::text("East")});
  const RefreshPlan plan =
      Build(old, Source({"Region"}, {{Value::text("South")}, {Value::text("West")}}), Context({true}));
  const PivotCacheField& field = plan.cache.fields()[0];
  EXPECT_EQ(ItemTexts(field), (std::vector<std::string>{"South", "West", "North", "East"}));
  EXPECT_EQ(field.shared_item_is_missing, (std::vector<bool>{false, false, true, true}));
  EXPECT_EQ(plan.remap.items[0], (std::vector<std::optional<std::uint32_t>>{At(2U), At(0U), At(3U)}));
  EXPECT_EQ(plan.cache.records().size(), 2U);
}

TEST(PivotRefresh, RulesMissingItemsLimitZeroPurgesThem) {
  const eval::ScopedEvalProfile scope(mac_365_ja_jp_profile());
  PivotCache old = RegionCache({Value::text("North"), Value::text("South")});
  old.set_missing_items_limit(0U);
  const RefreshPlan plan = Build(old, Source({"Region"}, {{Value::text("South")}}), Context({true}));
  EXPECT_EQ(ItemTexts(plan.cache.fields()[0]), (std::vector<std::string>{"South"}));
  EXPECT_EQ(plan.remap.items[0], (std::vector<std::optional<std::uint32_t>>{std::nullopt, At(0U)}));
  EXPECT_EQ(plan.cache.missing_items_limit(), std::optional<std::uint32_t>(0U));
}

// 2024-01-15 09:00, 12:00 and 15:00 as 1900-system serials.
constexpr double kJan15At9 = 45306.375;
constexpr double kJan15At12 = 45306.5;
constexpr double kJan15At15 = 45306.625;

TEST(PivotRefresh, RulesKeptStringItemsBesideDatesMarkTheFieldMixed) {
  const eval::ScopedEvalProfile scope(mac_365_ja_jp_profile());
  const PivotCache old = RegionCache({Value::text("N"), Value::text("S")});
  const RefreshSource source =
      Source({"Region"}, {{Value::number(kJan15At9)}, {Value::number(kJan15At15)}}, {{true}, {true}});
  const RefreshPlan plan = Build(old, source, Context({true}));
  const PivotCacheField& field = plan.cache.fields()[0];
  ASSERT_EQ(field.shared_items.size(), 4U);
  EXPECT_EQ(field.shared_item_is_missing, (std::vector<bool>{false, false, true, true}));
  const SharedItemsHints& h = field.shared_items_hints;
  EXPECT_TRUE(h.has_contains_mixed_types && h.contains_mixed_types);
  EXPECT_FALSE(h.has_contains_string);
  EXPECT_FALSE(h.has_contains_semi_mixed);
  EXPECT_TRUE(h.has_contains_non_date && !h.contains_non_date);
  EXPECT_TRUE(h.has_contains_date && h.contains_date);
  EXPECT_EQ(h.min_date, "2024-01-15T09:00:00");
  EXPECT_EQ(h.max_date, "2024-01-15T15:00:00");
}

TEST(PivotRefresh, RulesKeptNumberItemsBesideTextCountAsNumbers) {
  const eval::ScopedEvalProfile scope(mac_365_ja_jp_profile());
  const PivotCache old = RegionCache({Value::number(1.5), Value::number(2)});
  const RefreshPlan plan = Build(old, Source({"Region"}, {{Value::text("a")}, {Value::text("b")}}), Context({true}));
  const PivotCacheField& field = plan.cache.fields()[0];
  EXPECT_EQ(field.shared_item_is_missing, (std::vector<bool>{false, false, true, true}));
  const SharedItemsHints& h = field.shared_items_hints;
  EXPECT_TRUE(h.has_contains_mixed_types && h.contains_mixed_types);
  EXPECT_TRUE(h.has_contains_number && h.contains_number);
  EXPECT_FALSE(h.has_contains_integer);
  EXPECT_EQ(h.min_value, "1.5");
  EXPECT_EQ(h.max_value, "2");
  EXPECT_FALSE(h.has_contains_date);
}

TEST(PivotRefresh, RulesKeptNumberItemsBesideDatesJoinTheDateSlots) {
  const eval::ScopedEvalProfile scope(mac_365_ja_jp_profile());
  const PivotCache old = RegionCache({Value::number(kJan15At9), Value::number(kJan15At12), Value::number(kJan15At15)});
  const RefreshSource source =
      Source({"Region"}, {{Value::number(kJan15At9)}, {Value::number(kJan15At12)}, {Value::number(kJan15At15)}},
             {{true}, {true}, {true}});
  const RefreshPlan plan = Build(old, source, Context({true}));
  const PivotCacheField& field = plan.cache.fields()[0];
  EXPECT_EQ(field.shared_item_is_date, (std::vector<bool>{true, true, true, false, false, false}));
  EXPECT_EQ(field.shared_item_is_missing, (std::vector<bool>{false, false, false, true, true, true}));
  const SharedItemsHints& h = field.shared_items_hints;
  EXPECT_TRUE(h.has_contains_mixed_types && h.contains_mixed_types);
  EXPECT_TRUE(h.has_contains_string && !h.contains_string);
  EXPECT_TRUE(h.has_contains_semi_mixed && !h.contains_semi_mixed);
  EXPECT_TRUE(h.has_contains_non_date && !h.contains_non_date);
  EXPECT_FALSE(h.has_contains_number);
  EXPECT_EQ(h.min_date, "2024-01-15T09:00:00");
  // The latest slot ends on a kept number, read through its bytes.
  EXPECT_EQ(h.max_date, "1900-01-01T10:51:04");
}

TEST(PivotRefresh, RulesNumbersWithoutDatesDropOnlyTheOldDateItems) {
  const eval::ScopedEvalProfile scope(mac_365_ja_jp_profile());
  PivotCache old = RegionCache({Value::number(kJan15At9), Value::number(kJan15At15), Value::text("x")});
  old.mutable_fields()[0].shared_item_is_date = {true, true, false};
  const RefreshPlan plan = Build(old, Source({"Region"}, {{Value::number(1)}, {Value::number(2)}}), Context({true}));
  const PivotCacheField& field = plan.cache.fields()[0];
  ASSERT_EQ(field.shared_items.size(), 3U);
  EXPECT_EQ(field.shared_items[0].as_number(), 1.0);
  EXPECT_EQ(field.shared_items[1].as_number(), 2.0);
  EXPECT_EQ(field.shared_items[2].as_text(), "x");
  EXPECT_EQ(plan.remap.items[0], (std::vector<std::optional<std::uint32_t>>{std::nullopt, std::nullopt, At(2U)}));
  const SharedItemsHints& h = field.shared_items_hints;
  EXPECT_TRUE(h.has_contains_number && h.contains_number);
  EXPECT_EQ(h.min_value, "1");
  EXPECT_EQ(h.max_value, "2");
  EXPECT_FALSE(h.has_contains_date);
}

TEST(PivotRefresh, RulesNumbersWithoutDatesDropTheOldDateItems) {
  const eval::ScopedEvalProfile scope(mac_365_ja_jp_profile());
  PivotCache old = RegionCache({Value::number(kJan15At9), Value::number(kJan15At15)});
  old.mutable_fields()[0].shared_item_is_date = {true, true};
  const RefreshPlan plan = Build(old, Source({"Region"}, {{Value::number(1)}, {Value::number(2)}}), Context({true}));
  const PivotCacheField& field = plan.cache.fields()[0];
  ASSERT_EQ(field.shared_items.size(), 2U);
  EXPECT_EQ(field.shared_item_is_missing, (std::vector<bool>{false, false}));
  EXPECT_FALSE(field.shared_items_hints.has_contains_mixed_types);
}

TEST(PivotRefresh, RulesTextOrNumbersBesideDatesDropTheOldDateItems) {
  const eval::ScopedEvalProfile scope(mac_365_ja_jp_profile());
  PivotCache old = RegionCache({Value::number(kJan15At9)});
  old.mutable_fields()[0].shared_item_is_date = {true};
  const RefreshPlan text = Build(old, Source({"Region"}, {{Value::text("a")}, {Value::text("b")}}), Context({true}));
  EXPECT_EQ(ItemTexts(text.cache.fields()[0]), (std::vector<std::string>{"a", "b"}));
  EXPECT_EQ(text.remap.items[0], (std::vector<std::optional<std::uint32_t>>{std::nullopt}));
  EXPECT_FALSE(text.cache.fields()[0].shared_items_hints.has_contains_mixed_types);

  // 2023-03-15 left behind by a General 5 and a date.
  constexpr double kMar15 = 45000.0;
  PivotCache dated = RegionCache({Value::number(kMar15)});
  dated.mutable_fields()[0].shared_item_is_date = {true};
  const RefreshSource mixed = Source({"Region"}, {{Value::number(5)}, {Value::number(kJan15At9)}}, {{false}, {true}});
  const RefreshPlan plan = Build(dated, mixed, Context({true}));
  const PivotCacheField& field = plan.cache.fields()[0];
  EXPECT_EQ(field.shared_item_is_date, (std::vector<bool>{false, true}));
  EXPECT_EQ(field.shared_item_is_missing, (std::vector<bool>{false, false}));
  const SharedItemsHints& h = field.shared_items_hints;
  EXPECT_TRUE(h.has_contains_mixed_types && h.contains_mixed_types);
  EXPECT_EQ(h.min_date, "1899-12-31T00:21:04");
  EXPECT_EQ(h.max_date, "2024-01-15T09:00:00");
}

TEST(PivotRefresh, RulesDatesBesideDatesDropTheOldDateItems) {
  const eval::ScopedEvalProfile scope(mac_365_ja_jp_profile());
  // 2023-03-15 left behind by two dates.
  PivotCache old = RegionCache({Value::number(45000.0)});
  old.mutable_fields()[0].shared_item_is_date = {true};
  const RefreshSource dates =
      Source({"Region"}, {{Value::number(kJan15At9)}, {Value::number(kJan15At15)}}, {{true}, {true}});
  const RefreshPlan plan = Build(old, dates, Context({true}));
  const PivotCacheField& field = plan.cache.fields()[0];
  EXPECT_EQ(field.shared_item_is_date, (std::vector<bool>{true, true}));
  EXPECT_EQ(field.shared_item_is_missing, (std::vector<bool>{false, false}));
  EXPECT_EQ(plan.remap.items[0], (std::vector<std::optional<std::uint32_t>>{std::nullopt}));
  const SharedItemsHints& h = field.shared_items_hints;
  EXPECT_EQ(h.min_date, "2024-01-15T09:00:00");
  EXPECT_EQ(h.max_date, "2024-01-15T15:00:00");
}

TEST(PivotRefresh, RulesCalculatedItemsComeLastAndKeepWhatTheyName) {
  const eval::ScopedEvalProfile scope(mac_365_ja_jp_profile());
  PivotCache old = RegionCache({Value::text("North"), Value::text("South"), Value::text("NS")});
  old.mutable_fields()[0].shared_item_is_calculated = {false, false, true};
  old.set_missing_items_limit(0U);
  const RefreshPlan plan = Build(old, Source({"Region"}, {{Value::text("South")}}), Context({true}));
  const PivotCacheField& field = plan.cache.fields()[0];
  EXPECT_EQ(ItemTexts(field), (std::vector<std::string>{"South", "North", "NS"}));
  EXPECT_EQ(field.shared_item_is_missing, (std::vector<bool>{false, true, false}));
  EXPECT_EQ(field.shared_item_is_calculated, (std::vector<bool>{false, false, true}));
}

TEST(PivotRefresh, RulesOnlyAxisFieldsKeepSharedItems) {
  const eval::ScopedEvalProfile scope(mac_365_ja_jp_profile());
  PivotCache old = RegionCache({Value::text("North")});
  old.mutable_fields().push_back(PivotCacheField{"Product", {Value::text("A")}});
  const RefreshPlan plan =
      Build(old, Source({"Region", "Product"}, {{Value::text("North"), Value::text("A")}}), Context({true, false}));
  EXPECT_EQ(plan.cache.fields()[0].shared_items.size(), 1U);
  EXPECT_TRUE(plan.cache.fields()[1].shared_items.empty());
  EXPECT_TRUE(plan.cache.records()[0].cell_is_index[0]);
  EXPECT_FALSE(plan.cache.records()[0].cell_is_index[1]);
  EXPECT_EQ(plan.cache.records()[0].cells[1].as_text(), "A");
  EXPECT_EQ(plan.remap.items[1], (std::vector<std::optional<std::uint32_t>>{std::nullopt}));
}

TEST(PivotRefresh, RulesFieldsMatchByHeaderFoldAndFollowSourceOrder) {
  const eval::ScopedEvalProfile scope(mac_365_ja_jp_profile());
  PivotCache old = RegionCache({Value::text("North")});
  old.mutable_fields().push_back(PivotCacheField{"Product", {}});
  old.mutable_fields().push_back(PivotCacheField{"Amt", {}});
  const RefreshSource source =
      Source({"Amt", "ＲＥＧＩＯＮ", "Prod"}, {{Value::number(1), Value::text("North"), Value::text("A")}});
  const RefreshPlan plan = Build(old, source, Context({true, false, false}));
  EXPECT_EQ(plan.remap.fields, (std::vector<std::optional<std::uint32_t>>{At(1U), std::nullopt, At(0U)}));
  EXPECT_EQ(plan.remap.names, (std::vector<std::string>{"Amt", "ＲＥＧＩＯＮ", "Prod"}));
}

TEST(PivotRefresh, RulesNumericGroupOverFractionalDataTakesTheDecimalForm) {
  PivotCache old = RegionCache({});
  PivotCacheField group;
  group.name = "Amt2";
  group.is_database_field = false;
  group.field_group = pivot::FieldGroup{};
  group.field_group->base = 0U;
  group.field_group->kind = pivot::GroupKind::Range;
  group.field_group->range.start_num = 0.0;
  group.field_group->range.end_num = 400.0;
  group.field_group->range.interval = 100.0;
  old.mutable_fields().push_back(std::move(group));
  const RefreshPlan plan = Build(old, Source({"Region"}, {{Value::number(5.5)}}), Context({true}));
  const pivot::FieldGroup& refreshed = *plan.cache.fields()[1].field_group;
  EXPECT_EQ(refreshed.range.start_num, 5.5);
  EXPECT_EQ(refreshed.range.end_num, 5.5);
  std::vector<std::string> texts;
  for (const Value& v : refreshed.group_items) {
    texts.emplace_back(v.is_text() ? std::string(v.as_text()) : std::string("#"));
  }
  EXPECT_EQ(texts, (std::vector<std::string>{"<5.5", "5.5-105.5", ">105.5"}));
}

TEST(PivotRefresh, RulesRefreshReadsCurrentValuesAndReprojects) {
  Workbook wb = Book();
  SetNumber(wb, 1U, 2U, 1000.0);  // North 100 -> 1000
  SetText(wb, 3U, 0U, "West");    // East -> West
  const Expected<void, Error> refreshed = Refresh(wb);
  ASSERT_TRUE(static_cast<bool>(refreshed)) << refreshed.error().message();
  const PivotCache& cache = *wb.find_pivot_cache(kCacheId);
  EXPECT_EQ(ItemTexts(cache.fields()[kRegion]), (std::vector<std::string>{"North", "South", "West", "East"}));
  EXPECT_EQ(cache.fields()[kRegion].shared_item_is_missing, (std::vector<bool>{false, false, false, true}));
  EXPECT_EQ(cache.records()[0].cells[kAmt].as_number(), 1000.0);
  EXPECT_FALSE(PivotAt(wb).projection_pending());
  EXPECT_TRUE(ReportShows(wb, 0U, 1400.0));  // North: 1000 + 400
  const std::vector<PivotItem>& items = PivotAt(wb).fields()[kRegion].items;
  ASSERT_EQ(items.size(), 4U);
  EXPECT_TRUE(HasAttr(items[2], "m"));  // East, kept in place as missing
  EXPECT_EQ(items[3].cache_index, 2U);  // West, appended
}

TEST(PivotRefresh, RulesHeaderDisplayTextNamesTheField) {
  Workbook wb = Book();
  SetNumber(wb, 0U, 2U, 123.0);
  ASSERT_TRUE(static_cast<bool>(Refresh(wb)));
  const PivotCache& cache = *wb.find_pivot_cache(kCacheId);
  EXPECT_EQ(cache.fields()[kAmt].name, "123");
  // The renamed column is a new field, and the data field on Amt went with it.
  EXPECT_TRUE(PivotAt(wb).data_fields().empty());
  EXPECT_EQ(PivotAt(wb).fields()[kAmt].axis, PivotAxis::None);
}

TEST(PivotRefresh, RulesDateTypingAndNumFmtFollowTheCellFormat) {
  Workbook wb = Book();
  CellXf xf = wb.styles().cell_xfs.empty() ? CellXf{} : wb.styles().cell_xfs.front();
  xf.num_fmt_id = 14U;
  xf.apply_number_format = true;
  const std::uint32_t date_xf = intern_cell_xf(wb.mutable_styles(), xf);
  for (std::uint32_t r = 1; r <= 5U; ++r) {
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_xf_index(kDataSheet, r, 2U, date_xf)));
  }
  ASSERT_TRUE(static_cast<bool>(Refresh(wb)));
  const PivotCache& cache = *wb.find_pivot_cache(kCacheId);
  const PivotCacheField& amt = cache.fields()[kAmt];
  EXPECT_EQ(amt.num_fmt_id, std::optional<std::uint32_t>(14U));
  EXPECT_TRUE(amt.shared_items_hints.contains_date);
  EXPECT_TRUE(cache.records()[0].cell_is_date[kAmt]);
  EXPECT_EQ(cache.fields()[kRegion].num_fmt_id, std::optional<std::uint32_t>(0U));
}

// ===========================================================================
// Remap: every index- or name-keyed piece of a table definition
// ===========================================================================

PivotCache NamedCache(const std::vector<std::string>& names) {
  PivotCache cache;
  cache.set_cache_id(kCacheId);
  for (const std::string& name : names) {
    cache.mutable_fields().push_back(PivotCacheField{name, {}});
  }
  return cache;
}

TEST(PivotRefresh, RemapFieldListPlacesNewFieldsUnplaced) {
  const eval::ScopedEvalProfile scope(mac_365_ja_jp_profile());
  PivotTable table;
  table.mutable_fields() = {Field("A", PivotAxis::Row), Field("B"), Field("C", PivotAxis::Value)};
  FieldRemap remap;
  remap.fields = {At(1U), std::nullopt, At(0U)};
  remap.names = {"C", "A", "D"};
  pivot::remap_table(table, NamedCache({"C", "A", "D"}), remap);
  ASSERT_EQ(table.fields().size(), 3U);
  EXPECT_EQ(table.fields()[0].source_name, "C");
  EXPECT_EQ(table.fields()[0].axis, PivotAxis::Value);
  EXPECT_EQ(table.fields()[1].axis, PivotAxis::Row);
  EXPECT_EQ(table.fields()[2].source_name, "D");
  EXPECT_EQ(table.fields()[2].axis, PivotAxis::None);
}

TEST(PivotRefresh, RemapAxisOrdersAndValuesPosition) {
  const eval::ScopedEvalProfile scope(mac_365_ja_jp_profile());
  PivotTable table;
  table.mutable_fields() = {Field("A", PivotAxis::Row), Field("B", PivotAxis::Row), Field("C", PivotAxis::Col)};
  table.mutable_row_field_order() = {0U, 1U};
  table.set_row_values_position(2U);
  table.mutable_col_field_order() = {2U};
  FieldRemap remap;
  remap.fields = {std::nullopt, At(1U), At(0U)};
  pivot::remap_table(table, NamedCache({"C", "B"}), remap);
  EXPECT_EQ(table.row_field_order(), (std::vector<std::uint32_t>{1U}));
  EXPECT_EQ(table.row_values_position(), std::optional<std::size_t>(1U));
  EXPECT_EQ(table.col_field_order(), (std::vector<std::uint32_t>{0U}));
}

TEST(PivotRefresh, RemapPageFieldAndItsSelectedItem) {
  const eval::ScopedEvalProfile scope(mac_365_ja_jp_profile());
  PivotTable table;
  table.mutable_fields() = {Field("A"), Field("B")};
  table.set_field_axis(1U, PivotAxis::Page);
  table.mutable_fields()[1].items = {Item(0U), Item(1U)};
  table.mutable_page_fields()[0].item_index = 1U;
  PivotCache cache = NamedCache({"B", "A"});
  cache.mutable_fields()[0].shared_items = {Value::text("y")};
  FieldRemap remap;
  remap.fields = {At(1U), At(0U)};
  remap.items = {{}, {std::nullopt, At(0U)}};
  pivot::remap_table(table, cache, remap);
  ASSERT_EQ(table.page_fields().size(), 1U);
  EXPECT_EQ(table.page_fields()[0].field_index, 0U);
  EXPECT_EQ(table.page_fields()[0].item_index, std::optional<std::uint32_t>(0U));
}

// A filter kept as read follows the fields it names, in its XML too, and goes with one that is dropped.
TEST(PivotRefresh, RemapMovesTheRetainedFiltersToTheirFields) {
  const eval::ScopedEvalProfile scope(mac_365_ja_jp_profile());
  PivotTable table;
  table.mutable_fields() = {Field("A"), Field("B"), Field("C")};
  const auto retained = [](std::uint32_t field, std::optional<std::uint32_t> member) {
    pivot::RetainedPivotFilter entry;
    entry.xml = "<filter fld=\"" + std::to_string(field) + "\" type=\"other\"";
    if (member.has_value()) {
      entry.xml += " mpFld=\"" + std::to_string(*member) + "\"";
    }
    entry.xml += "/>";
    entry.field_index = field;
    entry.member_field_index = member;
    return entry;
  };
  table.mutable_retained_filters() = {retained(2U, std::nullopt), retained(0U, std::nullopt), retained(1U, 2U),
                                      retained(1U, 0U), retained(9U, std::nullopt)};
  FieldRemap remap;
  remap.fields = {std::nullopt, At(1U), At(0U)};
  pivot::remap_table(table, NamedCache({"C", "B"}), remap);
  ASSERT_EQ(table.retained_filters().size(), 3U);
  EXPECT_EQ(table.retained_filters()[0].xml, "<filter fld=\"0\" type=\"other\"/>");
  EXPECT_EQ(table.retained_filters()[0].field_index, std::optional<std::uint32_t>(0U));
  EXPECT_EQ(table.retained_filters()[1].xml, "<filter fld=\"1\" type=\"other\" mpFld=\"0\"/>");
  EXPECT_EQ(table.retained_filters()[2].xml, "<filter fld=\"9\" type=\"other\"/>");
}

TEST(PivotRefresh, RemapDataFieldsAndDroppedFieldAggregates) {
  const eval::ScopedEvalProfile scope(mac_365_ja_jp_profile());
  PivotTable table;
  table.mutable_fields() = {Field("A", PivotAxis::Value), Field("B", PivotAxis::Value)};
  PivotDataField on_a;
  on_a.name = "Sum of A";
  on_a.field_index = 0U;
  PivotDataField on_b;
  on_b.name = "Sum of B";
  on_b.field_index = 1U;
  table.mutable_data_fields() = {on_a, on_b};
  FieldRemap remap;
  remap.fields = {std::nullopt, At(0U)};
  pivot::remap_table(table, NamedCache({"B"}), remap);
  ASSERT_EQ(table.data_fields().size(), 1U);
  EXPECT_EQ(table.data_fields()[0].name, "Sum of B");
  EXPECT_EQ(table.data_fields()[0].field_index, 0U);
}

TEST(PivotRefresh, RemapShowAsBaseFieldAndItem) {
  const eval::ScopedEvalProfile scope(mac_365_ja_jp_profile());
  PivotTable table;
  table.mutable_fields() = {Field("V", PivotAxis::Value), Field("R", PivotAxis::Row)};
  table.mutable_fields()[1].items = {Item(0U), Item(1U)};
  PivotDataField diff;
  diff.name = "Diff";
  diff.field_index = 0U;
  diff.show_as = pivot::ShowValuesAs::DifferenceFrom;
  diff.show_as_base_field = 1U;
  diff.show_as_base_item = 1U;
  PivotDataField prev = diff;
  prev.name = "Prev";
  prev.show_as_base_item = pivot::kShowAsBasePrev;
  table.mutable_data_fields() = {diff, prev};
  PivotCache cache = NamedCache({"R", "V"});
  cache.mutable_fields()[0].shared_items = {Value::text("y")};
  FieldRemap remap;
  remap.fields = {At(1U), At(0U)};
  remap.items = {{}, {std::nullopt, At(0U)}};
  pivot::remap_table(table, cache, remap);
  EXPECT_EQ(table.data_fields()[0].field_index, 1U);
  EXPECT_EQ(table.data_fields()[0].show_as_base_field, std::optional<std::uint32_t>(0U));
  EXPECT_EQ(table.data_fields()[0].show_as_base_item, std::optional<std::uint32_t>(0U));
  EXPECT_EQ(table.data_fields()[1].show_as_base_item, std::optional<std::uint32_t>(pivot::kShowAsBasePrev));
}

TEST(PivotRefresh, RemapFilterSourceDropsWhenItsFieldMoves) {
  const eval::ScopedEvalProfile scope(mac_365_ja_jp_profile());
  PivotTable table;
  table.mutable_fields() = {Field("A", PivotAxis::Row), Field("B", PivotAxis::Row), Field("C")};
  pivot::PivotFilter stays;
  stays.field_name = "A";
  stays.type = pivot::FilterType::LabelContains;
  stays.source = pivot::PivotFilterSource{"<filter fld=\"0\"/>", 0U, 0U, 1U};
  pivot::PivotFilter moves = stays;
  moves.field_name = "B";
  moves.source = pivot::PivotFilterSource{"<filter fld=\"1\"/>", 1U, 0U, 2U};
  table.mutable_active_filters() = {stays, moves};
  FieldRemap remap;
  remap.fields = {At(0U), At(2U), At(1U)};
  pivot::remap_table(table, NamedCache({"A", "C", "B"}), remap);
  ASSERT_EQ(table.active_filters().size(), 2U);
  EXPECT_TRUE(table.active_filters()[0].source.has_value());
  EXPECT_FALSE(table.active_filters()[1].source.has_value());
}

TEST(PivotRefresh, RemapFilterFieldNameFollowsTheNewSpelling) {
  const eval::ScopedEvalProfile scope(mac_365_ja_jp_profile());
  PivotTable table;
  table.mutable_fields() = {Field("region", PivotAxis::Row)};
  pivot::PivotFilter filter;
  filter.field_name = "region";
  filter.type = pivot::FilterType::LabelContains;
  table.mutable_active_filters() = {filter};
  FieldRemap remap;
  remap.fields = {At(0U)};
  remap.names = {"Region"};
  pivot::remap_table(table, NamedCache({"Region"}), remap);
  EXPECT_EQ(table.active_filters()[0].field_name, "Region");
}

TEST(PivotRefresh, RemapSortByFieldFollowsTheNewSpelling) {
  const eval::ScopedEvalProfile scope(mac_365_ja_jp_profile());
  PivotTable table;
  table.mutable_fields() = {Field("R", PivotAxis::Row), Field("amt", PivotAxis::Value)};
  table.mutable_fields()[0].sort.by_field = "amt";
  FieldRemap remap;
  remap.fields = {At(0U), At(1U)};
  remap.names = {"R", "Amt"};
  pivot::remap_table(table, NamedCache({"R", "Amt"}), remap);
  EXPECT_EQ(table.fields()[0].sort.by_field, "Amt");
}

TEST(PivotRefresh, RemapSourceNameTakesNewSpellingAndCustomNameStays) {
  const eval::ScopedEvalProfile scope(mac_365_ja_jp_profile());
  PivotTable table;
  PivotField field = Field("region", PivotAxis::Row);
  field.custom_name = "Reg";
  table.mutable_fields() = {field};
  FieldRemap remap;
  remap.fields = {At(0U)};
  remap.names = {"Region"};
  pivot::remap_table(table, NamedCache({"Region"}), remap);
  EXPECT_EQ(table.fields()[0].source_name, "Region");
  EXPECT_EQ(table.fields()[0].custom_name, "Reg");
}

// Old items East(2), North(0) "N!", South(1) hidden; South and West present,
// North and East kept missing.
PivotCache RegionAfterRefresh() {
  PivotCache cache =
      RegionCache({Value::text("South"), Value::text("West"), Value::text("North"), Value::text("East")});
  cache.mutable_fields()[0].shared_item_is_missing = {false, false, true, true};
  return cache;
}

PivotTable RegionBeforeRefresh() {
  PivotTable table;
  table.mutable_fields() = {Field("Region", PivotAxis::Row)};
  table.mutable_row_field_order() = {0U};
  PivotItem north = Item(0U, "North");
  north.caption = "N!";
  PivotItem south = Item(1U, "South");
  south.visible = false;
  table.mutable_fields()[0].items = {Item(2U, "East"), north, south};
  return table;
}

FieldRemap RegionItemRemap() {
  FieldRemap remap;
  remap.fields = {At(0U)};
  remap.items = {{At(2U), At(0U), At(3U)}};
  return remap;
}

TEST(PivotRefresh, RemapPivotItemsKeepOrderMarkMissingAndAppendNewHidden) {
  const eval::ScopedEvalProfile scope(mac_365_ja_jp_profile());
  PivotTable table = RegionBeforeRefresh();
  pivot::remap_table(table, RegionAfterRefresh(), RegionItemRemap());
  const std::vector<PivotItem>& items = table.fields()[0].items;
  ASSERT_EQ(items.size(), 4U);
  EXPECT_EQ(items[0].cache_index, 3U);
  EXPECT_TRUE(HasAttr(items[0], "m"));
  EXPECT_EQ(items[1].cache_index, 2U);
  EXPECT_EQ(items[1].caption, "N!");
  EXPECT_TRUE(HasAttr(items[1], "m"));
  EXPECT_EQ(items[2].cache_index, 0U);
  EXPECT_FALSE(items[2].visible);
  EXPECT_FALSE(HasAttr(items[2], "m"));
  EXPECT_EQ(items[3].cache_index, 1U);  // West
  EXPECT_FALSE(items[3].visible);       // the field still hides South
}

TEST(PivotRefresh, RemapSortedFieldIsResortedWithMissingItems) {
  const eval::ScopedEvalProfile scope(mac_365_ja_jp_profile());
  PivotTable table = RegionBeforeRefresh();
  table.mutable_fields()[0].sort.ascending = false;
  table.mutable_fields()[0].sort.stated = true;
  pivot::remap_table(table, RegionAfterRefresh(), RegionItemRemap());
  std::vector<std::uint32_t> order;
  for (const PivotItem& item : table.fields()[0].items) {
    order.push_back(item.cache_index);
  }
  // West, South, North, East.
  EXPECT_EQ(order, (std::vector<std::uint32_t>{1U, 0U, 2U, 3U}));
}

TEST(PivotRefresh, RemapDroppedFieldLeavesAxesPagesAndFilters) {
  const eval::ScopedEvalProfile scope(mac_365_ja_jp_profile());
  PivotTable table;
  table.mutable_fields() = {Field("A", PivotAxis::Row), Field("B")};
  table.set_field_axis(1U, PivotAxis::Page);
  table.mutable_row_field_order() = {0U};
  pivot::PivotFilter filter;
  filter.field_name = "B";
  filter.type = pivot::FilterType::LabelContains;
  table.mutable_active_filters() = {filter};
  FieldRemap remap;
  remap.fields = {At(0U), std::nullopt};
  pivot::remap_table(table, NamedCache({"A"}), remap);
  EXPECT_EQ(table.fields().size(), 1U);
  EXPECT_TRUE(table.page_fields().empty());
  EXPECT_TRUE(table.active_filters().empty());
}

TEST(PivotRefresh, RemapCalculatedItemFieldAndAreaReferences) {
  const eval::ScopedEvalProfile scope(mac_365_ja_jp_profile());
  PivotCache old = RegionCache({Value::text("North"), Value::text("South"), Value::text("NS")});
  old.mutable_fields()[0].shared_item_is_calculated = {false, false, true};
  old.mutable_fields().push_back(PivotCacheField{"Amt", {}});
  pivot::PivotCalculatedItem entry;
  entry.cache_field_index = 0U;
  entry.formula = "Region[North]+Region[South]";
  entry.area.field_position = 0U;
  pivot::PivotAreaReference reference;
  reference.field = 0U;
  reference.items = {2U};
  entry.area.references.push_back(reference);
  old.mutable_calculated_items().push_back(entry);
  const RefreshPlan plan =
      Build(old, Source({"Amt", "Region"}, {{Value::number(1), Value::text("South")}}), Context({true, false}));
  ASSERT_EQ(plan.cache.calculated_items().size(), 1U);
  const pivot::PivotCalculatedItem& moved = plan.cache.calculated_items()[0];
  EXPECT_EQ(moved.cache_field_index, 1U);
  ASSERT_EQ(moved.area.references.size(), 1U);
  EXPECT_EQ(moved.area.references[0].field, std::optional<std::uint32_t>(1U));
  EXPECT_EQ(moved.area.references[0].items, (std::vector<std::uint32_t>{2U}));  // South, North(u), NS(f)
}

// Measured: a second formula of an item, for one item of another field, goes when a refresh purges that item or renames
// the field's header, and stays on the item while the cache keeps it as missing.
TEST(PivotRefresh, RemapDropsAPartFormulaWithTheItemOrFieldItIsFor) {
  const eval::ScopedEvalProfile scope(mac_365_ja_jp_profile());
  PivotCache old = RegionCache({Value::text("North"), Value::text("RX")});
  old.mutable_fields()[0].shared_item_is_calculated = {false, true};
  old.mutable_fields().push_back(PivotCacheField{"Product", {Value::text("A"), Value::text("B")}});
  pivot::PivotCalculatedItem entry;
  entry.has_area = true;
  entry.cache_field_index = 0U;
  entry.formula = "Region[North]";
  pivot::PivotAreaReference reference;
  reference.field = 0U;
  reference.items = {1U};
  entry.area.references.push_back(reference);
  old.mutable_calculated_items().push_back(entry);
  entry.formula = "Region[North]*10";
  reference.field = 1U;
  reference.items = {1U};
  entry.area.references.push_back(reference);
  old.mutable_calculated_items().push_back(entry);

  const std::vector<std::vector<Value>> rows = {{Value::text("North"), Value::text("A")},
                                                {Value::text("North"), Value::text("C")}};
  const RefreshPlan missing = Build(old, Source({"Region", "Product"}, rows), Context({true, true}));
  ASSERT_EQ(missing.cache.calculated_items().size(), 2U);
  EXPECT_EQ(ItemTexts(missing.cache.fields()[1]), (std::vector<std::string>{"A", "C", "B"}));
  ASSERT_EQ(missing.cache.calculated_items()[1].area.references.size(), 2U);
  EXPECT_EQ(missing.cache.calculated_items()[1].area.references[1].items, (std::vector<std::uint32_t>{2U}));

  const RefreshPlan renamed = Build(old, Source({"Region", "Kind"}, rows), Context({true, true}));
  ASSERT_EQ(renamed.cache.calculated_items().size(), 1U);
  EXPECT_EQ(renamed.cache.calculated_items()[0].formula, "Region[North]");

  old.set_missing_items_limit(0U);
  const RefreshPlan purged = Build(old, Source({"Region", "Product"}, rows), Context({true, true}));
  EXPECT_EQ(ItemTexts(purged.cache.fields()[1]), (std::vector<std::string>{"A", "C"}));
  ASSERT_EQ(purged.cache.calculated_items().size(), 1U);
  EXPECT_EQ(purged.cache.calculated_items()[0].formula, "Region[North]");
}

// Measured: an item whose only formula is for a purged item or a renamed field loses it and stays in the cache.
TEST(PivotRefresh, RemapDropsTheOnlyFormulaOfAnItemWithThePartItIsFor) {
  const eval::ScopedEvalProfile scope(mac_365_ja_jp_profile());
  PivotCache old = RegionCache({Value::text("North"), Value::text("RX")});
  old.mutable_fields()[0].shared_item_is_calculated = {false, true};
  old.mutable_fields().push_back(PivotCacheField{"Product", {Value::text("A"), Value::text("B")}});
  pivot::PivotCalculatedItem entry;
  entry.has_area = true;
  entry.cache_field_index = 0U;
  entry.formula = "Region[North]";
  pivot::PivotAreaReference reference;
  reference.field = 0U;
  reference.items = {1U};
  entry.area.references.push_back(reference);
  reference.field = 1U;
  entry.area.references.push_back(reference);
  old.mutable_calculated_items().push_back(entry);
  old.set_missing_items_limit(0U);

  const std::vector<std::vector<Value>> rows = {{Value::text("North"), Value::text("A")},
                                                {Value::text("North"), Value::text("C")}};
  for (const char* header : {"Product", "Kind"}) {
    SCOPED_TRACE(header);
    const RefreshPlan plan = Build(old, Source({"Region", header}, rows), Context({true, true}));
    EXPECT_TRUE(plan.cache.calculated_items().empty());
    EXPECT_EQ(ItemTexts(plan.cache.fields()[0]), (std::vector<std::string>{"North", "RX"}));
    EXPECT_EQ(plan.cache.fields()[0].shared_item_is_calculated, (std::vector<bool>{false, true}));
  }
}

TEST(PivotRefresh, RemapKeepsTheDataPseudoFieldReferenceOfACalculatedItem) {
  const eval::ScopedEvalProfile scope(mac_365_ja_jp_profile());
  PivotCache old = RegionCache({Value::text("North"), Value::text("South"), Value::text("NS")});
  old.mutable_fields()[0].shared_item_is_calculated = {false, false, true};
  old.mutable_fields().push_back(PivotCacheField{"Amt", {}});
  pivot::PivotCalculatedItem entry;
  entry.cache_field_index = 0U;
  pivot::PivotAreaReference values;
  values.field = static_cast<std::uint32_t>(pivot::kValuesFieldPosition);
  values.items = {0U};
  entry.area.references.push_back(values);
  old.mutable_calculated_items().push_back(entry);
  const RefreshPlan plan =
      Build(old, Source({"Amt", "Region"}, {{Value::number(1), Value::text("South")}}), Context({true, false}));
  ASSERT_EQ(plan.cache.calculated_items().size(), 1U);
  const std::vector<pivot::PivotAreaReference>& references = plan.cache.calculated_items()[0].area.references;
  ASSERT_EQ(references.size(), 1U);
  EXPECT_EQ(references[0].field, std::optional<std::uint32_t>(static_cast<std::uint32_t>(pivot::kValuesFieldPosition)));
  EXPECT_EQ(references[0].items, (std::vector<std::uint32_t>{0U}));
}

TEST(PivotRefresh, RemapPivotAreaFieldPosition) {
  PivotCache cache = RegionCache({Value::text("North")});
  cache.mutable_fields().push_back(PivotCacheField{"Product", {}});
  pivot::PivotCalculatedItem entry;
  entry.cache_field_index = 1U;
  entry.area.field_position = 0U;
  cache.mutable_calculated_items().push_back(entry);
  PivotTable table;
  table.mutable_fields() = {Field("Region", PivotAxis::Row), Field("Product", PivotAxis::Row)};
  table.mutable_row_field_order() = {0U, 1U};
  pivot::place_calculated_item_areas(cache, table);
  EXPECT_EQ(cache.calculated_items()[0].area.field_position, std::optional<std::uint32_t>(1U));
}

TEST(PivotRefresh, RemapFieldGroupParAndBase) {
  const eval::ScopedEvalProfile scope(mac_365_ja_jp_profile());
  PivotCache old;
  old.set_cache_id(kCacheId);
  PivotCacheField date{"Date", {}};
  date.field_group = pivot::FieldGroup{};
  date.field_group->par = 2U;
  old.mutable_fields().push_back(std::move(date));
  old.mutable_fields().push_back(PivotCacheField{"Amt", {}});
  PivotCacheField months;
  months.name = "Months";
  months.is_database_field = false;
  months.field_group = pivot::FieldGroup{};
  months.field_group->base = 0U;
  months.field_group->kind = pivot::GroupKind::Range;
  months.field_group->range.by = pivot::GroupBy::Months;
  months.field_group->range.is_date = true;
  months.field_group->range.start_date = "2026-01-01T00:00:00";
  months.field_group->range.end_date = "2026-03-02T00:00:00";
  for (const char* label : {"<2026/1/1", "1月", ">2026/3/2"}) {
    months.field_group->group_items.push_back(Value::text(label));
  }
  old.mutable_fields().push_back(std::move(months));
  const RefreshPlan plan = Build(
      old,
      Source({"Amt", "Date"}, {{Value::number(1), Value::number(kJan1)}, {Value::number(2), Value::number(kMar1)}},
             {{false, true}, {false, true}}),
      Context({false, false, true}));
  ASSERT_EQ(plan.cache.fields().size(), 3U);
  EXPECT_EQ(plan.cache.fields()[1].field_group->par, std::optional<std::uint32_t>(2U));
  EXPECT_EQ(plan.cache.fields()[2].field_group->base, std::optional<std::uint32_t>(1U));
  EXPECT_EQ(plan.remap.fields, (std::vector<std::optional<std::uint32_t>>{At(1U), At(0U), At(2U)}));
}

TEST(PivotRefresh, RemapDateGroupBoundsAndBoundaryLabelsFollowTheData) {
  const eval::ScopedEvalProfile scope(mac_365_ja_jp_profile());
  PivotCache old;
  old.set_cache_id(kCacheId);
  old.mutable_fields().push_back(PivotCacheField{"Date", {}});
  PivotCacheField months;
  months.name = "Months";
  months.is_database_field = false;
  months.field_group = pivot::FieldGroup{};
  months.field_group->base = 0U;
  months.field_group->kind = pivot::GroupKind::Range;
  months.field_group->range.by = pivot::GroupBy::Months;
  months.field_group->range.is_date = true;
  months.field_group->range.start_date = "2025-01-01T00:00:00";
  months.field_group->range.end_date = "2025-01-02T00:00:00";
  for (const char* label : {"<2025/1/1", "1月", ">2025/1/2"}) {
    months.field_group->group_items.push_back(Value::text(label));
  }
  old.mutable_fields().push_back(std::move(months));
  const RefreshPlan plan =
      Build(old, Source({"Date"}, {{Value::number(kJan1)}, {Value::number(kMar1)}}, {{true}, {true}}),
            Context({false, true}));
  const pivot::FieldGroup& group = *plan.cache.fields()[1].field_group;
  EXPECT_EQ(group.range.start_date, "2026-01-01T00:00:00");
  EXPECT_EQ(group.range.end_date, "2026-03-02T00:00:00");
  EXPECT_EQ(group.group_items.front().as_text(), "<2026/1/1");
  EXPECT_EQ(group.group_items.back().as_text(), ">2026/3/2");
}

// A months group read without date bounds is still a date group: its base refreshes as a bounded one's does.
TEST(PivotRefresh, MonthsGroupWithoutDateBoundsRefreshesItsBaseAsADateGroup) {
  const eval::ScopedEvalProfile scope(mac_365_ja_jp_profile());
  const auto refreshed_base_items = [](bool bounded) {
    PivotCache old;
    old.set_cache_id(kCacheId);
    old.mutable_fields().push_back(PivotCacheField{"Date", {}});
    PivotCacheField months;
    months.name = "Months";
    months.is_database_field = false;
    months.field_group = pivot::FieldGroup{};
    months.field_group->base = 0U;
    months.field_group->kind = pivot::GroupKind::Range;
    months.field_group->range.by = pivot::GroupBy::Months;
    if (bounded) {
      months.field_group->range.is_date = true;
      months.field_group->range.start_date = "2026-01-01T00:00:00";
      months.field_group->range.end_date = "2026-03-02T00:00:00";
    }
    for (const char* label : {"<2026/1/1", "1月", ">2026/3/2"}) {
      months.field_group->group_items.push_back(Value::text(label));
    }
    old.mutable_fields().push_back(std::move(months));
    const RefreshPlan plan =
        Build(old, Source({"Date"}, {{Value::number(kJan1)}, {Value::number(kMar1)}}, {{true}, {true}}),
              Context({false, true}));
    return plan.cache.fields()[0].shared_items.size();
  };
  EXPECT_EQ(refreshed_base_items(false), refreshed_base_items(true));
}

// A Date field grouped by `by` (`interval` days a bucket) over 2024-01-15..2024-07-23, with `labels` as its items.
PivotCache RangeGroupedDateCache(pivot::GroupBy by, double interval, std::vector<const char*> labels) {
  PivotCache old;
  old.set_cache_id(kCacheId);
  old.mutable_fields().push_back(PivotCacheField{"Date", {}});
  PivotCacheField grouped;
  grouped.name = "Grouped";
  grouped.is_database_field = false;
  grouped.field_group = pivot::FieldGroup{};
  grouped.field_group->base = 0U;
  grouped.field_group->kind = pivot::GroupKind::Range;
  grouped.field_group->range.by = by;
  grouped.field_group->range.is_date = true;
  grouped.field_group->range.interval = interval;
  grouped.field_group->range.start_date = "2024-01-15T00:00:00";
  grouped.field_group->range.end_date = "2024-07-23T00:00:00";
  for (const char* label : labels) {
    grouped.field_group->group_items.push_back(Value::text(label));
  }
  old.mutable_fields().push_back(std::move(grouped));
  return old;
}

RefreshPlan RefreshDates(const PivotCache& old, std::vector<double> serials) {
  std::vector<std::vector<Value>> rows;
  std::vector<std::vector<bool>> dates;
  for (const double serial : serials) {
    rows.push_back({Value::number(serial)});
    dates.push_back({true});
  }
  return Build(old, Source({"Date"}, rows, dates), Context({false, true}));
}

std::vector<std::string> Labels(const pivot::FieldGroup& group) {
  std::vector<std::string> out;
  for (const Value& item : group.group_items) {
    out.emplace_back(item.as_text());
  }
  return out;
}

// The group sits on the date field itself, so the field's shared dates and its pivot items are numbered apart.
TEST(PivotRefresh, InPlaceDateGroupKeepsItsItemsWhenTheDatesChange) {
  const eval::ScopedEvalProfile scope(mac_365_ja_jp_profile());
  struct Case {
    pivot::GroupBy by;
    double interval;
    std::vector<const char*> labels;
  };
  for (const Case& c : {Case{pivot::GroupBy::Months,
                             1.0,
                             {"<2024/1/15", "1月", "2月", "3月", "4月", "5月", "6月", "7月", "8月", "9月", "10月",
                              "11月", "12月", ">2024/7/23"}},
                        Case{pivot::GroupBy::Days,
                             100.0,
                             {"<2024/1/15", "2024/1/15 - 2024/4/23", "2024/4/24 - 2024/7/23", ">2024/7/23"}}}) {
    SCOPED_TRACE(static_cast<int>(c.by));
    PivotCache old = RangeGroupedDateCache(c.by, c.interval, c.labels);
    PivotCacheField date{"Date", {}};
    date.shared_items = {Value::number(45306.0), Value::number(45361.0), Value::number(45495.0)};
    date.shared_item_is_date = {true, true, true};
    date.field_group = old.fields()[1].field_group;
    date.field_group->range.auto_start = false;
    date.field_group->range.auto_end = false;
    old.mutable_fields().clear();
    old.mutable_fields().push_back(std::move(date));
    PivotTable table;
    table.mutable_fields() = {Field("Date", PivotAxis::Row)};
    for (std::uint32_t n = 0; n < c.labels.size(); ++n) {
      table.mutable_fields()[0].items.push_back(Item(n));
    }
    table.mutable_fields()[0].items[2].visible = false;

    // 2024-01-15 is gone, 2024-03-10 comes first.
    const RefreshPlan plan = Build(
        old, Source({"Date"}, {{Value::number(45361.0)}, {Value::number(45495.0)}}, {{true}, {true}}), Context({true}));
    ASSERT_EQ(plan.cache.fields().size(), 1U);
    EXPECT_EQ(plan.cache.fields()[0].field_group->group_items.size(), c.labels.size());
    pivot::remap_table(table, plan.cache, plan.remap);
    const std::vector<PivotItem>& items = table.fields()[0].items;
    ASSERT_EQ(items.size(), c.labels.size());
    for (std::uint32_t n = 0; n < items.size(); ++n) {
      EXPECT_EQ(items[n].cache_index, n);
      EXPECT_EQ(items[n].visible, n != 2U) << n;
    }
  }
}

TEST(PivotRefresh, RemapNamesGroupItemsAfterTheirNewLabels) {
  const eval::ScopedEvalProfile scope(mac_365_ja_jp_profile());
  PivotCache old = RangeGroupedDateCache(pivot::GroupBy::Months, 1.0, {"<2025/1/1", "1月", ">2025/1/2"});
  PivotTable table;
  table.mutable_fields() = {Field("Date"), Field("Months", PivotAxis::Row)};
  for (std::uint32_t n = 0; n < 3U; ++n) {
    PivotItem item = Item(n);
    item.name = old.fields()[1].field_group->group_items[n].as_text();
    table.mutable_fields()[1].items.push_back(std::move(item));
  }
  const RefreshPlan plan =
      Build(old, Source({"Date"}, {{Value::number(kJan1)}, {Value::number(kMar1)}}, {{true}, {true}}),
            Context({false, true}));
  pivot::remap_table(table, plan.cache, plan.remap);
  const std::vector<PivotItem>& items = table.fields()[1].items;
  ASSERT_EQ(items.size(), 3U);
  EXPECT_EQ(items[0].name, "<2026/1/1");
  EXPECT_EQ(items[1].name, "1月");
  EXPECT_EQ(items[2].name, ">2026/3/2");
}

// Excel rebuilds a years group's items as creation does; old items keep only a surviving label.
TEST(PivotRefresh, RemapYearsGroupRebuildsItsItemsWhenTheBoundsMove) {
  const eval::ScopedEvalProfile scope(mac_365_ja_jp_profile());
  const PivotCache old = RangeGroupedDateCache(pivot::GroupBy::Years, 1.0, {"<2024/1/15", "2024年", ">2024/7/23"});
  const RefreshPlan plan = RefreshDates(old, {45078.0, 45361.0, 45719.0});  // 2023-06-01, 2024-03-10, 2025-03-03
  const pivot::FieldGroup& group = *plan.cache.fields()[1].field_group;
  EXPECT_EQ(group.range.start_date, "2023-06-01T00:00:00");
  EXPECT_EQ(group.range.end_date, "2025-03-04T00:00:00");
  EXPECT_EQ(Labels(group), (std::vector<std::string>{"<2023/6/1", "2023年", "2024年", "2025年", ">2025/3/4"}));
  EXPECT_EQ(plan.remap.items[1], (std::vector<std::optional<std::uint32_t>>{std::nullopt, At(2U), std::nullopt}));
}

TEST(PivotRefresh, RemapMultiDayGroupRebuildsItsBucketsWhenTheBoundsMove) {
  const eval::ScopedEvalProfile scope(mac_365_ja_jp_profile());
  const PivotCache old = RangeGroupedDateCache(
      pivot::GroupBy::Days, 7.0, {"<2024/1/15", "2024/1/15 - 2024/1/21", "2024/7/22 - 2024/7/23", ">2024/7/23"});
  {
    SCOPED_TRACE("the end moves");
    const RefreshPlan plan = RefreshDates(old, {45306.0, 45514.0});  // 2024-01-15, 2024-08-10
    const std::vector<std::string> labels = Labels(*plan.cache.fields()[1].field_group);
    ASSERT_EQ(labels.size(), 32U);
    EXPECT_EQ(labels[1], "2024/1/15 - 2024/1/21");
    EXPECT_EQ(labels[28], "2024/7/22 - 2024/7/28");
    EXPECT_EQ(labels[30], "2024/8/5 - 2024/8/11");
    EXPECT_EQ(labels[31], ">2024/8/11");
    EXPECT_EQ(plan.remap.items[1],
              (std::vector<std::optional<std::uint32_t>>{At(0U), At(1U), std::nullopt, std::nullopt}));
  }
  {
    SCOPED_TRACE("both bounds move: the last bucket stops at the end");
    const RefreshPlan plan = RefreshDates(old, {45301.0, 45514.0});  // 2024-01-10, 2024-08-10
    const std::vector<std::string> labels = Labels(*plan.cache.fields()[1].field_group);
    ASSERT_EQ(labels.size(), 33U);
    EXPECT_EQ(labels[0], "<2024/1/10");
    EXPECT_EQ(labels[1], "2024/1/10 - 2024/1/16");
    EXPECT_EQ(labels[31], "2024/8/7 - 2024/8/11");
    EXPECT_EQ(plan.remap.items[1], (std::vector<std::optional<std::uint32_t>>(4U, std::nullopt)));
  }
}

// A multi-day group whose automatic bounds move past what a field holds is refused, as a numeric group is.
TEST(PivotRefresh, RemapMultiDayGroupBeyondAFieldsItemsIsRefused) {
  const eval::ScopedEvalProfile scope(mac_365_ja_jp_profile());
  const PivotCache old = RangeGroupedDateCache(
      pivot::GroupBy::Days, 2.0, {"<2024/1/15", "2024/1/15 - 2024/1/16", "2024/7/22 - 2024/7/23", ">2024/7/23"});
  std::vector<std::vector<Value>> rows{{Value::number(1.0)}, {Value::number(2097149.0)}};
  std::vector<std::vector<bool>> dates{{true}, {true}};
  const auto plan = pivot::build_refreshed_cache(old, Source({"Date"}, rows, dates), Context({false, true}));
  ASSERT_FALSE(static_cast<bool>(plan));
  EXPECT_EQ(plan.error().code, FormulonErrorCode::kPreconditionFailed);
  EXPECT_EQ(plan.error().context().rfind("part=pivot_field_items requested=", 0U), 0U) << plan.error().context();
  EXPECT_NE(plan.error().context().find(" limit=1048576"), std::string::npos) << plan.error().context();
}

PivotCache MonthGroupedDateCache(const char* start, const char* end, bool auto_start, bool auto_end) {
  PivotCache old;
  old.set_cache_id(kCacheId);
  old.mutable_fields().push_back(PivotCacheField{"Date", {}});
  PivotCacheField months;
  months.name = "Months";
  months.is_database_field = false;
  months.field_group = pivot::FieldGroup{};
  months.field_group->base = 0U;
  months.field_group->kind = pivot::GroupKind::Range;
  months.field_group->range.by = pivot::GroupBy::Months;
  months.field_group->range.is_date = true;
  months.field_group->range.auto_start = auto_start;
  months.field_group->range.auto_end = auto_end;
  months.field_group->range.start_date = start;
  months.field_group->range.end_date = end;
  for (const char* label : {"<2025/1/1", "1月", ">2025/1/2"}) {
    months.field_group->group_items.push_back(Value::text(label));
  }
  old.mutable_fields().push_back(std::move(months));
  return old;
}

// Fixed bounds stay, but the runs between them are listed again as grouping lists them.
TEST(PivotRefresh, RefreshRelistsTheRunsOfADaysGroupWithFixedBounds) {
  const eval::ScopedEvalProfile scope(mac_365_ja_jp_profile());
  PivotCache old = MonthGroupedDateCache("2023-03-20T00:00:00", "2023-04-10T00:00:00", false, false);
  pivot::FieldGroup& group = *old.mutable_fields()[1].field_group;
  group.range.by = pivot::GroupBy::Days;
  group.range.interval = 7.0;
  group.group_items.clear();
  for (const char* label : {"<2023/3/20", "2023/3/20 - 2023/3/26", "2023/3/27 - 2023/4/2", "2023/4/3 - 2023/4/9",
                            "2023/4/10 - 2023/4/10", ">2023/4/10"}) {
    group.group_items.push_back(Value::text(label));
  }
  const RefreshPlan plan =
      Build(old, Source({"Date"}, {{Value::number(kJan1)}, {Value::number(kMar1)}}, {{true}, {true}}),
            Context({false, true}));
  const pivot::FieldGroup& refreshed = *plan.cache.fields()[1].field_group;
  EXPECT_EQ(refreshed.range.start_date, "2023-03-20T00:00:00");
  EXPECT_EQ(refreshed.range.end_date, "2023-04-10T00:00:00");
  std::vector<std::string> labels;
  for (const Value& item : refreshed.group_items) {
    labels.emplace_back(item.as_text());
  }
  EXPECT_EQ(labels, (std::vector<std::string>{"<2023/3/20", "2023/3/20 - 2023/3/26", "2023/3/27 - 2023/4/2",
                                              "2023/4/3 - 2023/4/9", ">2023/4/10"}));
}

TEST(PivotRefresh, RefreshDeletesADateGroupWhoseBaseIsNoLongerAllDates) {
  const eval::ScopedEvalProfile scope(mac_365_ja_jp_profile());
  const PivotCache old = MonthGroupedDateCache("2025-01-01T00:00:00", "2025-01-02T00:00:00", true, true);
  // Plain numbers, and numbers beside one date, are no dates.
  const RefreshPlan numbers =
      Build(old, Source({"Date"}, {{Value::number(kJan1)}, {Value::number(kMar1)}}), Context({false, true}));
  ASSERT_EQ(numbers.cache.fields().size(), 1U);
  EXPECT_EQ(numbers.remap.fields, (std::vector<std::optional<std::uint32_t>>{At(0U), std::nullopt}));
  const RefreshPlan mixed =
      Build(old, Source({"Date"}, {{Value::number(kJan1)}, {Value::number(kMar1)}}, {{true}, {false}}),
            Context({false, true}));
  EXPECT_EQ(mixed.cache.fields().size(), 1U);
  const RefreshPlan dates =
      Build(old, Source({"Date"}, {{Value::number(kJan1)}, {Value::number(kMar1)}}, {{true}, {true}}),
            Context({false, true}));
  EXPECT_EQ(dates.cache.fields().size(), 2U);
}

TEST(PivotRefresh, RefreshRecomputesAMissingOrUnreadableDateGroupBound) {
  const eval::ScopedEvalProfile scope(mac_365_ja_jp_profile());
  struct Case {
    const char* start;
    const char* end;
    const char* want_start;
    const char* want_end;
  };
  for (const Case& c : {Case{"notadate", "2025-01-02T00:00:00", "2026-01-01T00:00:00", "2025-01-02T00:00:00"},
                        Case{"2025-01-01T00:00:00", "", "2025-01-01T00:00:00", "2026-03-02T00:00:00"}}) {
    const PivotCache old = MonthGroupedDateCache(c.start, c.end, false, false);
    const RefreshPlan plan =
        Build(old, Source({"Date"}, {{Value::number(kJan1)}, {Value::number(kMar1)}}, {{true}, {true}}),
              Context({false, true}));
    const pivot::FieldGroup& group = *plan.cache.fields()[1].field_group;
    EXPECT_EQ(group.range.start_date, c.want_start);
    EXPECT_EQ(group.range.end_date, c.want_end);
  }
}

TEST(PivotRefresh, RefreshDiscardsDateFiltersOnAFieldThatIsNotAllDates) {
  const eval::ScopedEvalProfile scope(mac_365_ja_jp_profile());
  const auto cache_with = [](bool first_is_date, bool second_is_date) {
    PivotCache cache;
    cache.set_cache_id(kCacheId);
    cache.mutable_fields().push_back(PivotCacheField{"Amt", {}});
    const std::pair<double, bool> rows[] = {{45000.0, first_is_date}, {45001.0, second_is_date}};
    for (const auto& [serial, is_date] : rows) {
      pivot::PivotCacheRecord record;
      record.cells = {Value::number(serial)};
      record.cell_is_date = {is_date};
      cache.mutable_records().push_back(std::move(record));
    }
    return cache;
  };
  const auto table_with_filters = [] {
    PivotTable table;
    table.mutable_fields() = {Field("Amt", PivotAxis::Row)};
    pivot::PivotFilter date;
    date.field_name = "Amt";
    date.type = pivot::FilterType::DateEqual;
    pivot::PivotFilter label = date;
    label.type = pivot::FilterType::LabelContains;
    table.mutable_active_filters() = {date, label};
    return table;
  };
  for (const auto& [first, second, kept] :
       {std::tuple<bool, bool, std::size_t>{false, false, 1U}, std::tuple<bool, bool, std::size_t>{true, false, 1U},
        std::tuple<bool, bool, std::size_t>{true, true, 2U}}) {
    PivotTable table = table_with_filters();
    pivot::discard_date_filters_on_non_date_fields(table, cache_with(first, second));
    EXPECT_EQ(table.active_filters().size(), kept) << first << second;
    EXPECT_EQ(table.active_filters().back().type, pivot::FilterType::LabelContains);
  }
}

TEST(PivotRefresh, RemapDiscreteGroupMapGivesNewItemsTheirOwnGroup) {
  const eval::ScopedEvalProfile scope(mac_365_ja_jp_profile());
  PivotCache old;
  old.set_cache_id(kCacheId);
  old.mutable_fields().push_back(PivotCacheField{"Item", {Value::text("a"), Value::text("b")}});
  PivotCacheField grouped;
  grouped.name = "Item2";
  grouped.is_database_field = false;
  grouped.field_group = pivot::FieldGroup{};
  grouped.field_group->base = 0U;
  grouped.field_group->kind = pivot::GroupKind::Discrete;
  grouped.field_group->discrete_map = {0U, 0U};
  grouped.field_group->group_items = {Value::text("G1")};
  old.mutable_fields().push_back(std::move(grouped));
  const RefreshPlan plan =
      Build(old, Source({"Item"}, {{Value::text("b")}, {Value::text("c")}}), Context({false, true}));
  EXPECT_EQ(ItemTexts(plan.cache.fields()[0]), (std::vector<std::string>{"b", "c", "a"}));
  const pivot::FieldGroup& group = *plan.cache.fields()[1].field_group;
  EXPECT_EQ(group.discrete_map, (std::vector<std::uint32_t>{0U, 1U, 0U}));
  ASSERT_EQ(group.group_items.size(), 2U);
  EXPECT_EQ(group.group_items[1].as_text(), "c");
  EXPECT_EQ(plan.remap.items[1], (std::vector<std::optional<std::uint32_t>>{At(0U)}));
}

TEST(PivotRefresh, RemapRemovalOnlyKeepsItemsAsTheyAre) {
  const eval::ScopedEvalProfile scope(mac_365_ja_jp_profile());
  PivotTable table;
  table.mutable_fields() = {Field("A", PivotAxis::Row), Field("Calc"), Field("B", PivotAxis::Col)};
  table.mutable_fields()[0].items = {Item(1U), Item(0U)};
  table.mutable_row_field_order() = {0U};
  table.mutable_col_field_order() = {2U};
  PivotCache cache = NamedCache({"A", "B"});
  cache.mutable_fields()[0].shared_items = {Value::text("x"), Value::text("y"), Value::text("z")};
  FieldRemap remap;
  remap.fields = {At(0U), std::nullopt, At(1U)};
  pivot::remap_table(table, cache, remap);
  ASSERT_EQ(table.fields()[0].items.size(), 2U);
  EXPECT_EQ(table.fields()[0].items[0].cache_index, 1U);
  EXPECT_EQ(table.col_field_order(), (std::vector<std::uint32_t>{1U}));
}

// ===========================================================================
// Source: every source that does not resolve refuses with nothing changed
// ===========================================================================

TEST(PivotRefresh, SourceUnknownCacheIsNotFound) {
  Workbook wb = Book();
  const Expected<void, Error> refreshed = wb.refresh_pivot_cache(99U, eval::default_registry());
  ASSERT_FALSE(static_cast<bool>(refreshed));
  EXPECT_EQ(refreshed.error().code, FormulonErrorCode::kNotFound);
}

TEST(PivotRefresh, SourceAbsentIsRefused) {
  Workbook wb = Book();
  CacheOf(wb).mutable_worksheet_source().present = false;
  ExpectRefused(wb, FormulonErrorCode::kPreconditionFailed);
}

TEST(PivotRefresh, SourceInAnotherWorkbookIsRefused) {
  Workbook wb = Book();
  CacheOf(wb).mutable_worksheet_source().sheet = "[Other.xlsx]Data";
  ExpectRefused(wb, FormulonErrorCode::kPreconditionFailed);
}

TEST(PivotRefresh, SourceOfAnotherKindIsRefused) {
  Workbook wb = Book();
  CacheOf(wb).mutable_cache_source_attrs() = {{"type", "external"}, {"connectionId", "1"}};
  ExpectRefused(wb, FormulonErrorCode::kPreconditionFailed);
}

TEST(PivotRefresh, SourceOnMissingSheetIsRefused) {
  Workbook wb = Book();
  CacheOf(wb).mutable_worksheet_source().sheet = "Gone";
  ExpectRefused(wb, FormulonErrorCode::kPreconditionFailed);
}

TEST(PivotRefresh, SourceNamingNothingIsRefused) {
  Workbook wb = Book();
  CacheOf(wb).mutable_worksheet_source().name = "NoSuchName";
  ExpectRefused(wb, FormulonErrorCode::kPreconditionFailed);
}

TEST(PivotRefresh, SourceNameDefinedAsRefErrorIsRefused) {
  Workbook wb = Book();
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("Src", "#REF!")));
  CacheOf(wb).mutable_worksheet_source().name = "Src";
  ExpectRefused(wb, FormulonErrorCode::kPreconditionFailed);
}

TEST(PivotRefresh, SourceNameWithComputedBodyIsRefused) {
  Workbook wb = Book();
  const std::string sheet = wb.sheet(kDataSheet).name();
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("Src", "OFFSET(" + sheet + "!$A$1,0,0,6,3)")));
  CacheOf(wb).mutable_worksheet_source().name = "Src";
  ExpectRefused(wb, FormulonErrorCode::kPreconditionFailed);
}

TEST(PivotRefresh, SourceRangeDoesNotGrow) {
  Workbook wb = Book();
  SetText(wb, 6U, 0U, "West");
  SetText(wb, 6U, 1U, "A");
  SetNumber(wb, 6U, 2U, 700.0);
  ASSERT_TRUE(static_cast<bool>(Refresh(wb)));
  EXPECT_EQ(wb.find_pivot_cache(kCacheId)->records().size(), 5U);
}

TEST(PivotRefresh, SourceDefinedNameFollowsItsCurrentDefinition) {
  Workbook wb = Book();
  SetText(wb, 6U, 0U, "West");
  SetText(wb, 6U, 1U, "A");
  SetNumber(wb, 6U, 2U, 700.0);
  const std::string sheet = wb.sheet(kDataSheet).name();
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("Src", sheet + "!$A$1:$C$7")));
  pivot::WorksheetSource& source = CacheOf(wb).mutable_worksheet_source();
  source.ref.clear();
  source.name = "Src";
  const Expected<void, Error> refreshed = Refresh(wb);
  ASSERT_TRUE(static_cast<bool>(refreshed)) << refreshed.error().message();
  EXPECT_EQ(wb.find_pivot_cache(kCacheId)->records().size(), 6U);
}

TEST(PivotRefresh, SourceTableUsesItsCurrentRange) {
  Workbook wb = Book();
  TableMetadata table;
  table.name = "Tbl_Src";
  table.display_name = "Tbl_Src";
  table.ref = "A1:C6";
  table.sheet_index = kDataSheet;
  for (const char* name : {"Region", "Product", "Amt"}) {
    TableColumn column;
    column.name = name;
    table.columns.push_back(std::move(column));
  }
  ASSERT_TRUE(static_cast<bool>(wb.add_table(std::move(table))));
  pivot::WorksheetSource& source = CacheOf(wb).mutable_worksheet_source();
  source.ref.clear();
  source.name = "Tbl_Src";
  const Expected<void, Error> refreshed = Refresh(wb);
  ASSERT_TRUE(static_cast<bool>(refreshed)) << refreshed.error().message();
  EXPECT_EQ(wb.find_pivot_cache(kCacheId)->records().size(), 5U);
}

// ===========================================================================
// Limit
// ===========================================================================

TEST(PivotRefresh, LimitNominalWholeColumnSourceIsRefused) {
  Workbook wb = Book();
  CacheOf(wb).mutable_worksheet_source().ref = "A:XFD";
  ExpectRefused(wb, FormulonErrorCode::kSecurityResourceLimit);
}

TEST(PivotRefresh, LimitSourceWithinTheCeilingRefreshes) {
  Workbook wb = Book();
  CacheOf(wb).mutable_worksheet_source().ref = "A1:C6";
  EXPECT_TRUE(static_cast<bool>(Refresh(wb)));
  static_assert(5U * 3U < kMaxPivotCacheRecordCells, "the base source is under the ceiling");
}

// ===========================================================================
// Growth into an occupant: the refresh applies and the report is blocked
// ===========================================================================

PivotTable& PivotNamed(Workbook& wb, const char* name) {
  for (const auto& table : wb.sheet(kPivotSheet).mutable_pivot_tables()) {
    if (table->name() == name) {
      return *table;
    }
  }
  ADD_FAILURE() << "no pivot " << name;
  return PivotAt(wb);
}

bool HoldsSpill(const Workbook& wb, std::uint32_t row, std::uint32_t col) {
  const Value v = wb.sheet(kPivotSheet).resolve_cell_value(row, col);
  return v.is_error() && v.as_error() == ErrorCode::Spill;
}

// Two Region reports on the one cache, PT2 directly below PT1; with `lower_first` PT2 comes first on the sheet.
// ===========================================================================
// Structure: the source range follows row, column and sheet edits
// ===========================================================================

// The source rectangle as (first_row, first_col, last_row, last_col), or all
// ones when it does not resolve.
std::tuple<std::uint32_t, std::uint32_t, std::uint32_t, std::uint32_t> SourceRect(const Workbook& wb) {
  auto range = pivot::resolve_worksheet_source(wb, *wb.pivot_caches().front());
  if (!range) {
    return {~0U, ~0U, ~0U, ~0U};
  }
  const MergeRange& r = range.value().rect;
  return {r.first_row, r.first_col, r.last_row, r.last_col};
}

using Rect = std::tuple<std::uint32_t, std::uint32_t, std::uint32_t, std::uint32_t>;

TEST(PivotRefresh, StructureRowsInsertedInsideGrowTheSource) {
  Workbook wb = Book();
  ASSERT_TRUE(static_cast<bool>(wb.insert_rows(kDataSheet, 2U, 2U)));
  EXPECT_EQ(SourceRect(wb), (Rect{0U, 0U, 7U, 2U}));
}

TEST(PivotRefresh, StructureRowsInsertedAtTheLastRowGrowTheSource) {
  Workbook wb = Book();
  ASSERT_TRUE(static_cast<bool>(wb.insert_rows(kDataSheet, 5U, 1U)));
  EXPECT_EQ(SourceRect(wb), (Rect{0U, 0U, 6U, 2U}));
}

TEST(PivotRefresh, StructureRowsInsertedAboveMoveTheSource) {
  Workbook wb = Book();
  ASSERT_TRUE(static_cast<bool>(wb.insert_rows(kDataSheet, 0U, 1U)));
  EXPECT_EQ(SourceRect(wb), (Rect{1U, 0U, 6U, 2U}));
}

TEST(PivotRefresh, StructureRowsInsertedBelowLeaveTheSource) {
  Workbook wb = Book();
  ASSERT_TRUE(static_cast<bool>(wb.insert_rows(kDataSheet, 6U, 1U)));
  EXPECT_EQ(SourceRect(wb), (Rect{0U, 0U, 5U, 2U}));
}

TEST(PivotRefresh, StructureColumnsInsertedInsideGrowTheSource) {
  Workbook wb = Book();
  ASSERT_TRUE(static_cast<bool>(wb.insert_cols(kDataSheet, 1U, 1U)));
  EXPECT_EQ(SourceRect(wb), (Rect{0U, 0U, 5U, 3U}));
}

TEST(PivotRefresh, StructureColumnsInsertedAtTheLastColumnGrowTheSource) {
  Workbook wb = Book();
  ASSERT_TRUE(static_cast<bool>(wb.insert_cols(kDataSheet, 2U, 1U)));
  EXPECT_EQ(SourceRect(wb), (Rect{0U, 0U, 5U, 3U}));
}

TEST(PivotRefresh, StructureColumnsInsertedLeftMoveTheSource) {
  Workbook wb = Book();
  ASSERT_TRUE(static_cast<bool>(wb.insert_cols(kDataSheet, 0U, 2U)));
  EXPECT_EQ(SourceRect(wb), (Rect{0U, 2U, 5U, 4U}));
}

TEST(PivotRefresh, StructureColumnsInsertedRightLeaveTheSource) {
  Workbook wb = Book();
  ASSERT_TRUE(static_cast<bool>(wb.insert_cols(kDataSheet, 3U, 1U)));
  EXPECT_EQ(SourceRect(wb), (Rect{0U, 0U, 5U, 2U}));
}

TEST(PivotRefresh, StructureRowsAndColumnsDeletedShrinkTheSource) {
  Workbook wb = Book();
  ASSERT_TRUE(static_cast<bool>(wb.delete_rows(kDataSheet, 2U, 1U)));
  ASSERT_TRUE(static_cast<bool>(wb.delete_cols(kDataSheet, 1U, 1U)));
  EXPECT_EQ(SourceRect(wb), (Rect{0U, 0U, 4U, 1U}));
  ASSERT_TRUE(static_cast<bool>(Refresh(wb)));
  EXPECT_EQ(CacheOf(wb).records().size(), 4U);
}

TEST(PivotRefresh, StructureSheetRenameAndMoveKeepTheSource) {
  Workbook wb = Book();
  ASSERT_TRUE(static_cast<bool>(wb.rename_sheet(static_cast<std::uint32_t>(kDataSheet), "Renamed")));
  ASSERT_TRUE(static_cast<bool>(wb.move_sheet(0U, 1U)));
  const auto range = pivot::resolve_worksheet_source(wb, *wb.pivot_caches().front());
  ASSERT_TRUE(static_cast<bool>(range));
  EXPECT_EQ(wb.sheet(range.value().sheet).name(), "Renamed");
  EXPECT_EQ(SourceRect(wb), (Rect{0U, 0U, 5U, 2U}));
}

TEST(PivotRefresh, StructureDeletedSourceSheetIsRefused) {
  Workbook wb = Book();
  ASSERT_TRUE(static_cast<bool>(wb.add_sheet_entered("Spare")));
  ASSERT_TRUE(static_cast<bool>(wb.remove_sheet(static_cast<std::uint32_t>(kDataSheet))));
  const Expected<void, Error> refreshed = wb.refresh_pivot_cache(kCacheId, eval::default_registry());
  ASSERT_FALSE(static_cast<bool>(refreshed));
  EXPECT_EQ(refreshed.error().code, FormulonErrorCode::kPreconditionFailed);
}

// The cache keeps its records and the source as written; opening refreshes nothing.
TEST(PivotRefresh, StructureDeletedSourceSurvivesSaveAndReload) {
  Workbook wb = Book();
  ASSERT_TRUE(static_cast<bool>(wb.add_sheet_entered("Spare")));
  const std::string data_name = wb.sheet(kDataSheet).name();
  ASSERT_TRUE(static_cast<bool>(wb.remove_sheet(static_cast<std::uint32_t>(kDataSheet))));
  Workbook loaded = SaveAndReload(wb);
  ASSERT_TRUE(static_cast<bool>(loaded.recalc(eval::default_registry())));
  ASSERT_EQ(loaded.pivot_caches().size(), 1U);
  const PivotCache& cache = *loaded.pivot_caches()[0];
  EXPECT_EQ(cache.worksheet_source().sheet, data_name);
  EXPECT_EQ(cache.worksheet_source().ref, "A1:C6");
  EXPECT_EQ(cache.records().size(), 5U);
  ASSERT_EQ(loaded.sheet(0).pivot_tables().size(), 1U);
  const Expected<void, Error> refreshed = loaded.refresh_pivot_cache(kCacheId, eval::default_registry());
  ASSERT_FALSE(static_cast<bool>(refreshed));
  EXPECT_EQ(refreshed.error().code, FormulonErrorCode::kPreconditionFailed);
}

// The pivotCacheDefinition / pivotCacheRecords parts of `package`, by name.
std::map<std::string, std::string> PivotCacheParts(const std::vector<std::uint8_t>& package) {
  std::map<std::string, std::string> parts;
  mz_zip_archive zip{};
  if (mz_zip_reader_init_mem(&zip, package.data(), package.size(), 0) == MZ_FALSE) {
    return parts;
  }
  for (mz_uint i = 0; i < mz_zip_reader_get_num_files(&zip); ++i) {
    char name[256];
    mz_zip_reader_get_filename(&zip, i, name, sizeof name);
    const std::string_view entry(name);
    if (entry.rfind("xl/pivotCache/pivotCache", 0) != 0) {
      continue;
    }
    std::size_t size = 0;
    void* data = mz_zip_reader_extract_to_heap(&zip, i, &size, 0);
    parts.emplace(name, std::string(static_cast<const char*>(data), size));
    mz_free(data);
  }
  mz_zip_reader_end(&zip);
  return parts;
}

// An Excel-saved .xlsb whose seven pivots read Sheet1!A1:D9 keeps every cache part byte for byte
// when Sheet1 is deleted, the source included, past the Autorefresh stamp of each definition, and opens again.
TEST(PivotRefresh, StructureDeletedSourceSurvivesAnXlsbSave) {
  const std::string path = std::string(FORMULON_FIXTURES_DIR) + "/excel/xlsb_pivot_source_sheet.xlsb";
  std::vector<std::uint8_t> bytes;
  if (FILE* handle = std::fopen(path.c_str(), "rb"); handle != nullptr) {
    for (int c = std::fgetc(handle); c != EOF; c = std::fgetc(handle)) {
      bytes.push_back(static_cast<std::uint8_t>(c));
    }
    std::fclose(handle);
  }
  ASSERT_FALSE(bytes.empty()) << path;
  auto first = io::xlsb::read_xlsb(io::ByteSpan{bytes.data(), bytes.size()});
  ASSERT_TRUE(static_cast<bool>(first)) << first.error().message();
  Workbook wb = std::move(first.value().workbook);
  std::size_t data = wb.sheet_count();
  for (std::size_t s = 0; s < wb.sheet_count(); ++s) {
    if (wb.sheet(s).name() == "Sheet1") {
      data = s;
    }
  }
  ASSERT_LT(data, wb.sheet_count());
  ASSERT_TRUE(static_cast<bool>(wb.remove_sheet(static_cast<std::uint32_t>(data))));
  auto saved = wb.save_as(WorkbookFormat::Xlsb);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
  auto before = PivotCacheParts(bytes);
  ASSERT_FALSE(before.empty());
  for (auto& [name, part] : before) {
    if (name.find("pivotCacheDefinition") != std::string::npos) {
      const auto stamped = io::xlsb::with_saved_version_info(std::vector<std::uint8_t>(part.begin(), part.end()));
      part.assign(stamped.begin(), stamped.end());
    }
  }
  EXPECT_EQ(PivotCacheParts(saved.value()), before);
  auto again = io::xlsb::read_xlsb(io::ByteSpan{saved.value().data(), saved.value().size()});
  ASSERT_TRUE(static_cast<bool>(again)) << again.error().message();
}

Workbook StackedBook(bool lower_first) {
  Workbook wb = Book();
  const std::uint32_t below = PivotAt(wb, 0U).projected_extent()->row1 + 1U;
  EXPECT_TRUE(static_cast<bool>(wb.add_pivot(kPivotSheet, RegionPivot("PT2", below, 0U))));
  EXPECT_TRUE(static_cast<bool>(wb.project_pivot(kPivotSheet, 1U, ReportPlacement::kBlock)));
  if (lower_first) {
    std::swap(wb.sheet(kPivotSheet).mutable_pivot_tables()[0], wb.sheet(kPivotSheet).mutable_pivot_tables()[1]);
  }
  return wb;
}

TEST(PivotRefresh, RollbackSecondPivotBlockedLeavesBothUnchanged) {
  Workbook wb = Book(/*pivots=*/2);
  ASSERT_TRUE(PivotAt(wb, 1U).projected_extent().has_value());
  const pivot::PivotRect first = *PivotAt(wb, 0U).projected_extent();
  const pivot::PivotRect second = *PivotAt(wb, 1U).projected_extent();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_text(kPivotSheet, second.row1 + 1U, second.col0, "keep me")));
  SetText(wb, 3U, 0U, "West");  // a fourth region: each report grows one row
  SetText(wb, 1U, 0U, "Central");
  const Expected<void, Error> refreshed = Refresh(wb);
  ASSERT_TRUE(static_cast<bool>(refreshed)) << refreshed.error().message();
  // The first report grows freely; the second keeps its new definition but is withheld.
  EXPECT_FALSE(PivotAt(wb, 0U).blocked().has_value());
  EXPECT_EQ(PivotAt(wb, 0U).projected_extent()->row1, first.row1 + 1U);
  const PivotTable& blocked = PivotAt(wb, 1U);
  ASSERT_TRUE(blocked.blocked().has_value());
  EXPECT_EQ(blocked.blocked()->rows, second.row1 - second.row0 + 2U);
  EXPECT_EQ(blocked.blocked()->cols, second.col1 - second.col0 + 1U);
  EXPECT_FALSE(blocked.blocked()->past_edge);
  EXPECT_TRUE(HoldsSpill(wb, second.row0, second.col0));
  EXPECT_FALSE(wb.sheet(kPivotSheet).resolve_cell_value(second.row0 + 1U, second.col0).is_text());
  EXPECT_EQ(wb.sheet(kPivotSheet).resolve_cell_value(second.row1 + 1U, second.col0).as_text(), "keep me");
}

TEST(PivotRefresh, GrowthOverACellBlocksWithTheRefreshedSize) {
  Workbook wb = Book();
  const pivot::PivotRect first = *PivotAt(wb, 0U).projected_extent();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_text(kPivotSheet, first.row1 + 1U, first.col0, "x")));
  SetText(wb, 4U, 0U, "West");  // the second North becomes a fourth region
  const Expected<void, Error> refreshed = Refresh(wb);
  ASSERT_TRUE(static_cast<bool>(refreshed)) << refreshed.error().message();
  ASSERT_TRUE(PivotAt(wb, 0U).blocked().has_value());
  EXPECT_EQ(PivotAt(wb, 0U).blocked()->rows, first.row1 - first.row0 + 2U);
  EXPECT_FALSE(PivotAt(wb, 0U).auto_formatting());
  EXPECT_TRUE(HoldsSpill(wb, first.row0, first.col0));
  EXPECT_EQ(wb.sheet(kPivotSheet).resolve_cell_value(first.row1 + 1U, first.col0).as_text(), "x");
}

TEST(PivotRefresh, TwoPivotsTheOneMeetingTheOthersCurrentRangeBlocks) {
  for (const bool lower_first : {false, true}) {
    SCOPED_TRACE(lower_first ? "lower pivot first" : "upper pivot first");
    Workbook wb = StackedBook(lower_first);
    const pivot::PivotRect upper = *PivotNamed(wb, "PT1").projected_extent();
    const pivot::PivotRect lower = *PivotNamed(wb, "PT2").projected_extent();
    SetText(wb, 3U, 0U, "West");  // a fourth region: each report grows one row
    SetText(wb, 1U, 0U, "Central");
    const Expected<void, Error> refreshed = Refresh(wb);
    ASSERT_TRUE(static_cast<bool>(refreshed)) << refreshed.error().message();
    // The upper report's new range reaches the lower one's first row, so it blocks; the lower one renders.
    ASSERT_TRUE(PivotNamed(wb, "PT1").blocked().has_value());
    EXPECT_EQ(PivotNamed(wb, "PT1").blocked()->rows, upper.row1 - upper.row0 + 2U);
    EXPECT_TRUE(HoldsSpill(wb, upper.row0, upper.col0));
    EXPECT_FALSE(PivotNamed(wb, "PT2").blocked().has_value());
    ASSERT_TRUE(PivotNamed(wb, "PT2").projected_extent().has_value());
    EXPECT_EQ(PivotNamed(wb, "PT2").projected_extent()->row0, lower.row0);
    EXPECT_EQ(PivotNamed(wb, "PT2").projected_extent()->row1, lower.row1 + 1U);
  }
}

// ===========================================================================
// Hints: the <sharedItems> flags and bounds
// ===========================================================================

SharedItemsHints Hints(const std::vector<Value>& values, const std::vector<bool>& dates = {}) {
  return pivot::derive_shared_items_hints(values, dates, /*date1904=*/false);
}

TEST(PivotRefresh, HintsBoolsAndErrorsCountAsStrings) {
  const SharedItemsHints only_bools = Hints({Value::boolean(true), Value::boolean(false)});
  EXPECT_TRUE(only_bools.present);
  EXPECT_FALSE(only_bools.has_contains_string);
  EXPECT_FALSE(only_bools.has_contains_mixed_types);
  const SharedItemsHints mixed = Hints({Value::error(ErrorCode::Div0), Value::number(2)});
  EXPECT_TRUE(mixed.has_contains_mixed_types && mixed.contains_mixed_types);
  EXPECT_TRUE(mixed.has_contains_number && mixed.contains_number);
  EXPECT_FALSE(mixed.has_contains_string);
  EXPECT_EQ(mixed.min_value, "2");
}

TEST(PivotRefresh, HintsAllBlankField) {
  const SharedItemsHints h = Hints({Value::blank(), Value::blank()});
  EXPECT_TRUE(h.has_contains_non_date && !h.contains_non_date);
  EXPECT_TRUE(h.has_contains_string && !h.contains_string);
  EXPECT_TRUE(h.has_contains_blank && h.contains_blank);
  EXPECT_FALSE(h.has_contains_semi_mixed);
}

TEST(PivotRefresh, HintsLongTextFromTheTwoHundredFiftySixthUnit) {
  const std::string at_limit(255U, 'x');
  const std::string over(256U, 'x');
  EXPECT_FALSE(Hints({Value::text(at_limit)}).has_long_text);
  const SharedItemsHints h = Hints({Value::text(over)});
  EXPECT_TRUE(h.has_long_text);
  EXPECT_TRUE(h.long_text);
  EXPECT_TRUE(h.extra_attrs.empty());
}

TEST(PivotRefresh, HintsMaxDateIsTheNextMidnightUnlessTimed) {
  SharedItemsHints h = Hints({Value::number(kJan1), Value::number(kMar1)}, {true, true});
  EXPECT_EQ(h.min_date, "2026-01-01T00:00:00");
  EXPECT_EQ(h.max_date, "2026-03-02T00:00:00");
  h = Hints({Value::number(kJan1 + 4.25)}, {true});
  EXPECT_EQ(h.max_date, "2026-01-05T06:00:00");
}

TEST(PivotRefresh, HintsMixedDateSlotTextReinterpretsTheNumber) {
  EXPECT_EQ(pivot::excel_mixed_date_slot_text(5.0, false), "1899-12-31T00:21:04");
  EXPECT_EQ(pivot::excel_mixed_date_slot_text(0.1, false), "1900-01-06T12:06:03");
  EXPECT_EQ(pivot::excel_mixed_date_slot_text(-5.0, false), "1899-12-31T00:23:12");
  EXPECT_EQ(pivot::excel_mixed_date_slot_text(1.0 / 3.0, false), "1899-12-30T00:00:00");
  EXPECT_EQ(pivot::excel_mixed_date_slot_text(1e300, false), "1899-12-30T00:00:00");
  EXPECT_EQ(pivot::excel_mixed_date_slot_text(45306.625, false), "1900-01-01T10:51:04");
}

TEST(PivotRefresh, HintsMixedDateSlotTextCountsFromTheBooksDayZero) {
  // A date1904 book counts the time from 1904-01-01 rather than 1899-12-31.
  EXPECT_EQ(pivot::excel_mixed_date_slot_text(45306.625, true), "1904-01-02T10:51:04");
  EXPECT_EQ(pivot::excel_mixed_date_slot_text(5.0, true), "1904-01-01T00:21:04");
  // A calendar year in the bytes is the date itself, in either system.
  EXPECT_EQ(pivot::excel_mixed_date_slot_text(0.01, true), "6772-09-17T04:13:03");
  // A year past 9999 gives the date of serial 0.
  EXPECT_EQ(pivot::excel_mixed_date_slot_text(1e300, true), "1904-01-01T00:00:00");
  EXPECT_EQ(pivot::excel_mixed_date_slot_text(1e300, false), "1899-12-30T00:00:00");
}

TEST(PivotRefresh, HintsMixedDateSlotsFollowRecordOrder) {
  std::vector<Value> values = {Value::number(kJan1), Value::number(5)};
  std::vector<bool> dates = {true, false};
  SharedItemsHints h = Hints(values, dates);
  EXPECT_FALSE(h.has_contains_number);
  EXPECT_FALSE(h.has_min_date);
  pivot::apply_mixed_date_slots(values, dates, false, h);
  EXPECT_EQ(h.min_date, "2026-01-01T00:00:00");
  EXPECT_EQ(h.max_date, "1899-12-31T00:21:04");

  values = {Value::number(5), Value::number(kJan1)};
  dates = {false, true};
  h = Hints(values, dates);
  pivot::apply_mixed_date_slots(values, dates, false, h);
  EXPECT_EQ(h.min_date, "1899-12-31T00:21:04");
  EXPECT_EQ(h.max_date, "2026-01-02T00:00:00");
}

TEST(PivotRefresh, HintsEmptyValuesAreNotPresent) {
  EXPECT_FALSE(Hints({}).present);
}

// ===========================================================================
// Numeric groups: items regenerate, automatic bounds first following the data
// ===========================================================================

std::vector<std::string> GroupTexts(const PivotCacheField& field) {
  std::vector<std::string> out;
  for (const Value& v : field.field_group->group_items) {
    out.emplace_back(v.is_text() ? std::string(v.as_text()) : std::string("#"));
  }
  return out;
}

// Amt (inline) and its numeric group Amt2 over [0..400] by 100.
PivotCache AmountGroupCache(bool fixed, std::vector<const char*> labels) {
  PivotCache old;
  old.set_cache_id(kCacheId);
  old.mutable_fields().push_back(PivotCacheField{"Amt", {}});
  old.mutable_fields()[0].field_group = pivot::FieldGroup{};
  old.mutable_fields()[0].field_group->par = 1U;
  PivotCacheField group;
  group.name = "Amt2";
  group.is_database_field = false;
  group.field_group = pivot::FieldGroup{};
  group.field_group->base = 0U;
  group.field_group->kind = pivot::GroupKind::Range;
  group.field_group->range.start_num = 0.0;
  group.field_group->range.end_num = 400.0;
  group.field_group->range.interval = 100.0;
  group.field_group->range.auto_start = !fixed;
  group.field_group->range.auto_end = !fixed;
  for (const char* label : labels) {
    group.field_group->group_items.push_back(Value::text(label));
  }
  old.mutable_fields().push_back(std::move(group));
  return old;
}

TEST(PivotRefresh, RulesNumericGroupAutoBoundsRegenerateItems) {
  const PivotCache old = AmountGroupCache(false, {"<0", "0-99", "100-199", "200-299", "300-399", "400-499", ">500"});
  const RefreshPlan plan = Build(
      old, Source({"Amt"}, {{Value::number(20)}, {Value::number(300)}, {Value::number(140)}}), Context({false, true}));
  const pivot::FieldGroup& group = *plan.cache.fields()[1].field_group;
  EXPECT_EQ(group.range.start_num, 20.0);
  EXPECT_EQ(group.range.end_num, 300.0);
  EXPECT_TRUE(group.range.auto_start);
  EXPECT_TRUE(group.range.auto_end);
  EXPECT_EQ(GroupTexts(plan.cache.fields()[1]),
            (std::vector<std::string>{"<20", "20-119", "120-219", "220-319", ">320"}));
  // No label survives, so every old item goes and the pivot field takes the new ones in order.
  EXPECT_EQ(plan.remap.items[1], (std::vector<std::optional<std::uint32_t>>(7U, std::nullopt)));
}

TEST(PivotRefresh, RulesNumericGroupKeepsItemsWhoseLabelsStay) {
  const PivotCache old = AmountGroupCache(false, {"<0", "0-99", "100-199", "200-299", "300-399", "400-499", ">500"});
  const RefreshPlan plan =
      Build(old, Source({"Amt"}, {{Value::number(0)}, {Value::number(550)}}), Context({false, true}));
  EXPECT_EQ(GroupTexts(plan.cache.fields()[1]),
            (std::vector<std::string>{"<0", "0-99", "100-199", "200-299", "300-399", "400-499", "500-599", ">600"}));
  EXPECT_EQ(plan.remap.items[1],
            (std::vector<std::optional<std::uint32_t>>{At(0U), At(1U), At(2U), At(3U), At(4U), At(5U), std::nullopt}));
}

TEST(PivotRefresh, RulesNumericGroupFixedBoundsRegenerateItemsFromTheBounds) {
  // A refresh rebuilds the items from the stored bounds, replacing stale labels.
  const PivotCache old = AmountGroupCache(true, {"<0", "0-99", "100-199", "200-299", "300-399", "400-499", ">500"});
  RefreshPlan plan = Build(old, Source({"Amt"}, {{Value::number(-10)}, {Value::number(150)}, {Value::number(999)}}),
                           Context({false, true}));
  const pivot::FieldGroup& group = *plan.cache.fields()[1].field_group;
  EXPECT_EQ(group.range.start_num, 0.0);
  EXPECT_EQ(group.range.end_num, 400.0);
  EXPECT_FALSE(group.range.auto_start);
  EXPECT_FALSE(group.range.auto_end);
  // The stale labels give way; the end 400 on a range edge closes the last range, `300-400`.
  EXPECT_EQ(GroupTexts(plan.cache.fields()[1]),
            (std::vector<std::string>{"<0", "0-99", "100-199", "200-299", "300-400", ">400"}));
  EXPECT_EQ(plan.remap.items[1], (std::vector<std::optional<std::uint32_t>>{At(0U), At(1U), At(2U), At(3U),
                                                                            std::nullopt, std::nullopt, std::nullopt}));
  pivot::materialize_group_fields(plan.cache, /*date1904=*/false);
  std::vector<double> numbers;
  for (const PivotCacheRecord& record : plan.cache.records()) {
    numbers.push_back(record.cells[1].as_number());
  }
  EXPECT_EQ(numbers, (std::vector<double>{0, 2, 5}));
}

TEST(PivotRefresh, RulesNumericGroupFixedFractionalBoundTakesTheDecimalForm) {
  PivotCache old = AmountGroupCache(true, {"<0", "0-99", ">100"});
  old.mutable_fields()[1].field_group->range.end_num = 99.5;
  const RefreshPlan plan = Build(old, Source({"Amt"}, {{Value::number(5)}}), Context({false, true}));
  EXPECT_EQ(GroupTexts(plan.cache.fields()[1]), (std::vector<std::string>{"<0", "0-100", ">100"}));
}

// Base A of the measured workbook: 0.3 .. 3.6 in steps of 0.3.
std::vector<std::vector<Value>> BaseARows() {
  std::vector<std::vector<Value>> rows;
  for (const double v : {0.3, 0.6, 0.9, 1.2, 1.5, 1.8, 2.1, 2.4, 2.7, 3.0, 3.3, 3.6}) {
    rows.push_back({Value::number(v)});
  }
  return rows;
}

std::vector<double> MaterializedNumbers(PivotCache& cache) {
  pivot::materialize_group_fields(cache, /*date1904=*/false);
  std::vector<double> numbers;
  for (const PivotCacheRecord& record : cache.records()) {
    numbers.push_back(record.cells[1].as_number());
  }
  return numbers;
}

TEST(PivotRefresh, RulesAnAutomaticStartPastAFixedEndKeepsOneRange) {
  // Automatic start (data minimum 0.3), fixed end 0.1, By 0.5: every value goes to `>0.8`.
  PivotCache old = AmountGroupCache(false, {"<0", ">0"});
  pivot::RangeGroup& range = old.mutable_fields()[1].field_group->range;
  range.auto_end = false;
  range.end_num = 0.1;
  range.interval = 0.5;
  RefreshPlan plan = Build(old, Source({"Amt"}, BaseARows()), Context({false, true}));
  const pivot::RangeGroup& refreshed = plan.cache.fields()[1].field_group->range;
  EXPECT_EQ(refreshed.start_num, 0.3);
  EXPECT_EQ(refreshed.end_num, 0.1);
  EXPECT_TRUE(refreshed.auto_start);
  EXPECT_FALSE(refreshed.auto_end);
  EXPECT_EQ(GroupTexts(plan.cache.fields()[1]), (std::vector<std::string>{"<0.3", "0.3-0.8", ">0.8"}));
  EXPECT_EQ(MaterializedNumbers(plan.cache), std::vector<double>(12U, 2.0));
}

TEST(PivotRefresh, RulesAnAutomaticEndBeforeAFixedStartTakesTheEndValueIntoTheRange) {
  // Fixed start 5, automatic end (data maximum 3.6), By 0.5: 3.6 equals the end and lands in `5-5.5`.
  PivotCache old = AmountGroupCache(false, {"<0", ">0"});
  pivot::RangeGroup& range = old.mutable_fields()[1].field_group->range;
  range.auto_start = false;
  range.start_num = 5.0;
  range.interval = 0.5;
  RefreshPlan plan = Build(old, Source({"Amt"}, BaseARows()), Context({false, true}));
  const pivot::RangeGroup& refreshed = plan.cache.fields()[1].field_group->range;
  EXPECT_EQ(refreshed.start_num, 5.0);
  EXPECT_EQ(refreshed.end_num, 3.6);
  EXPECT_EQ(GroupTexts(plan.cache.fields()[1]), (std::vector<std::string>{"<5", "5-5.5", ">5.5"}));
  std::vector<double> expected(12U, 0.0);
  expected.back() = 1.0;
  EXPECT_EQ(MaterializedNumbers(plan.cache), expected);
}

TEST(PivotRefresh, RulesFractionalGroupRewritesAutomaticBoundsAndItems) {
  // Bogus stored bounds 0 / 99 with both bounds automatic become the data's 0.3 / 3.6.
  PivotCache old = AmountGroupCache(false, {"<0", "0-0.5", ">0.5"});
  pivot::RangeGroup& range = old.mutable_fields()[1].field_group->range;
  range.start_num = 0.0;
  range.end_num = 99.0;
  range.interval = 0.5;
  const RefreshPlan plan = Build(old, Source({"Amt"}, BaseARows()), Context({false, true}));
  const pivot::FieldGroup& group = *plan.cache.fields()[1].field_group;
  EXPECT_EQ(group.range.start_num, 0.3);
  EXPECT_EQ(group.range.end_num, 3.6);
  EXPECT_EQ(group.range.interval, 0.5);
  EXPECT_EQ(GroupTexts(plan.cache.fields()[1]),
            (std::vector<std::string>{"<0.3", "0.3-0.8", "0.8-1.3", "1.3-1.8", "1.8-2.3", "2.3-2.8", "2.8-3.3",
                                      "3.3-3.8", ">3.8"}));
}

TEST(PivotRefresh, RulesFractionalGroupLabelsUseTheRefreshingLocale) {
  // A group saved with German labels regenerates in the profile that refreshes it.
  PivotCache old = AmountGroupCache(false, {"<0,3", "0,3-0,8", ">0,8"});
  pivot::RangeGroup& range = old.mutable_fields()[1].field_group->range;
  range.start_num = 0.3;
  range.end_num = 3.6;
  range.interval = 0.5;
  const RefreshPlan ja = Build(old, Source({"Amt"}, BaseARows()), Context({false, true}));
  EXPECT_EQ(GroupTexts(ja.cache.fields()[1]).front(), "<0.3");
  EXPECT_EQ(GroupTexts(ja.cache.fields()[1])[1], "0.3-0.8");
  const ExcelProfile de{ExcelHost::kMac365, ExcelLocale::kDeDE};
  const RefreshPlan german = Build(old, Source({"Amt"}, BaseARows()), Context({false, true}, de));
  EXPECT_EQ(GroupTexts(german.cache.fields()[1]),
            (std::vector<std::string>{"<0,3", "0,3-0,8", "0,8-1,3", "1,3-1,8", "1,8-2,3", "2,3-2,8", "2,8-3,3",
                                      "3,3-3,8", ">3,8"}));
  EXPECT_EQ(german.cache.fields()[1].field_group->range.start_num, 0.3);
}

TEST(PivotRefresh, NumericGroupRefreshFollowsTheSourceOnEveryPivot) {
  Workbook wb = Book(2);
  for (std::size_t p = 0; p < 2U; ++p) {
    PivotAt(wb, p).set_field_axis(kAmt, PivotAxis::Row);
    PivotAt(wb, p).mutable_row_field_order().push_back(kAmt);
  }
  {
    const eval::ScopedEvalProfile scope(wb.excel_profile());
    ASSERT_TRUE(
        static_cast<bool>(pivot::set_numeric_group(wb, kPivotSheet, 0U, kAmt, std::nullopt, std::nullopt, 100.0)));
  }
  EXPECT_EQ(GroupTexts(CacheOf(wb).fields()[kAmt]),
            (std::vector<std::string>{"<100", "100-199", "200-299", "300-399", "400-500", ">500"}));
  SetNumber(wb, 1U, 2U, 1000.0);  // 100 -> 1000: the data now spans 200..1000
  const Expected<void, Error> refreshed = Refresh(wb);
  ASSERT_TRUE(static_cast<bool>(refreshed)) << refreshed.error().message();
  const PivotCache& cache = *wb.find_pivot_cache(kCacheId);
  ASSERT_EQ(cache.fields().size(), 3U);
  EXPECT_EQ(cache.fields()[kAmt].field_group->range.start_num, 200.0);
  EXPECT_EQ(cache.fields()[kAmt].field_group->range.end_num, 1000.0);
  EXPECT_EQ(cache.fields()[kAmt].field_group->group_items.size(), 10U);
  EXPECT_EQ(pivot::axis_cell_value(cache, cache.records()[0], kAmt, /*date1904=*/false).as_number(),
            8.0);  // 1000 in 900-1000
  for (std::size_t p = 0; p < 2U; ++p) {
    const std::vector<PivotItem>& items = PivotAt(wb, p).fields()[kAmt].items;
    ASSERT_EQ(items.size(), 10U);
    for (std::uint32_t x = 0; x < 10U; ++x) {
      EXPECT_EQ(items[x].cache_index, x);
    }
  }
}

// ===========================================================================
// Inline fold and sharing a field that joins an axis
// ===========================================================================

// The source column measured in Excel: pear, Apple, (blank), Pear, apple, Fig,
// (blank), Apple, Fig, PEAR, fig, Apple.
std::vector<Value> MeasuredProducts() {
  return {Value::text("pear"),  Value::text("Apple"), Value::blank(),     Value::text("Pear"),
          Value::text("apple"), Value::text("Fig"),   Value::blank(),     Value::text("Apple"),
          Value::text("Fig"),   Value::text("PEAR"),  Value::text("fig"), Value::text("Apple")};
}

// A cache whose one field, Product, holds `values` inline, one record each;
// `dates` marks the cells spelled as dates.
PivotCache InlineCache(const std::vector<Value>& values, const std::vector<bool>& dates = {}) {
  PivotCache cache;
  cache.set_cache_id(kCacheId);
  cache.mutable_fields().push_back(PivotCacheField{"Product", {}});
  for (std::size_t r = 0; r < values.size(); ++r) {
    PivotCacheRecord record;
    record.cells = {values[r]};
    record.cell_is_index = {false};
    record.cell_is_date = {r < dates.size() && dates[r]};
    cache.mutable_records().push_back(std::move(record));
  }
  return cache;
}

std::vector<double> RecordIndices(const PivotCache& cache, std::size_t field) {
  std::vector<double> out;
  for (const PivotCacheRecord& record : cache.records()) {
    EXPECT_TRUE(record.cell_is_index[field]);
    out.push_back(record.cells[field].as_number());
  }
  return out;
}

TEST(PivotRefresh, RulesInlineTextFoldsToTheFirstSpelling) {
  const eval::ScopedEvalProfile scope(mac_365_ja_jp_profile());
  std::vector<std::vector<Value>> rows;
  for (const Value& v : MeasuredProducts()) {
    rows.push_back({v});
  }
  const RefreshPlan plan = Build(RegionCache({}), Source({"Product"}, rows), Context({false}));
  ASSERT_TRUE(plan.cache.fields()[0].shared_items.empty());
  std::vector<std::string> cells;
  for (const PivotCacheRecord& record : plan.cache.records()) {
    EXPECT_FALSE(record.cell_is_index[0]);
    cells.emplace_back(record.cells[0].is_text() ? std::string(record.cells[0].as_text()) : std::string("#"));
  }
  EXPECT_EQ(cells, (std::vector<std::string>{"pear", "Apple", "#", "pear", "Apple", "Fig", "#", "Apple", "Fig", "pear",
                                             "Fig", "Apple"}));
}

TEST(PivotRefresh, ShareKeepsFirstSpellingAndPutsTheBlankInRecordOrder) {
  PivotCache cache = InlineCache(MeasuredProducts());
  ASSERT_TRUE(pivot::share_field_items(cache, 0U));
  const PivotCacheField& field = cache.fields()[0];
  ASSERT_EQ(field.shared_items.size(), 4U);
  EXPECT_EQ(field.shared_items[0].as_text(), "pear");
  EXPECT_EQ(field.shared_items[1].as_text(), "Apple");
  EXPECT_TRUE(field.shared_items[2].is_blank());
  EXPECT_EQ(field.shared_items[3].as_text(), "Fig");
  EXPECT_EQ(RecordIndices(cache, 0U), (std::vector<double>{0, 1, 2, 0, 1, 3, 2, 1, 3, 0, 3, 1}));
  EXPECT_EQ(field.shared_item_is_date, (std::vector<bool>(4U, false)));
  EXPECT_EQ(field.shared_item_is_missing, (std::vector<bool>(4U, false)));
  EXPECT_EQ(field.shared_item_is_calculated, (std::vector<bool>(4U, false)));
}

TEST(PivotRefresh, ShareKeepsNumbersAndTextApart) {
  PivotCache cache = InlineCache({Value::number(30), Value::number(10), Value::number(30), Value::text("10"),
                                  Value::number(-0.0), Value::number(0)});
  ASSERT_TRUE(pivot::share_field_items(cache, 0U));
  const PivotCacheField& field = cache.fields()[0];
  ASSERT_EQ(field.shared_items.size(), 4U);
  EXPECT_EQ(field.shared_items[0].as_number(), 30.0);
  EXPECT_EQ(field.shared_items[1].as_number(), 10.0);
  EXPECT_EQ(field.shared_items[2].as_text(), "10");
  EXPECT_EQ(field.shared_items[3].as_number(), 0.0);
  EXPECT_EQ(RecordIndices(cache, 0U), (std::vector<double>{0, 1, 0, 2, 3, 3}));
}

TEST(PivotRefresh, ShareKeepsTheDateMarkPerItem) {
  PivotCache cache =
      InlineCache({Value::number(kJan1), Value::number(kJan1), Value::number(kMar1), Value::number(kJan1)},
                  {true, false, true, true});
  ASSERT_TRUE(pivot::share_field_items(cache, 0U));
  const PivotCacheField& field = cache.fields()[0];
  ASSERT_EQ(field.shared_items.size(), 3U);
  EXPECT_EQ(field.shared_items[0].as_number(), kJan1);
  EXPECT_EQ(field.shared_items[1].as_number(), kJan1);
  EXPECT_EQ(field.shared_items[2].as_number(), kMar1);
  EXPECT_EQ(field.shared_item_is_date, (std::vector<bool>{true, false, true}));
  EXPECT_EQ(RecordIndices(cache, 0U), (std::vector<double>{0, 1, 2, 0}));
  for (const PivotCacheRecord& record : cache.records()) {
    EXPECT_FALSE(record.cell_is_date[0]);
  }
}

TEST(PivotRefresh, ShareLeavesASharedFieldAsItIs) {
  PivotCache cache = RegionCache({Value::text("North"), Value::text("South")});
  for (const double x : {1.0, 0.0}) {
    PivotCacheRecord record;
    record.cells = {Value::number(x)};
    record.cell_is_index = {true};
    cache.mutable_records().push_back(std::move(record));
  }
  EXPECT_FALSE(pivot::share_field_items(cache, 0U));
  EXPECT_EQ(ItemTexts(cache.fields()[0]), (std::vector<std::string>{"North", "South"}));
  EXPECT_EQ(RecordIndices(cache, 0U), (std::vector<double>{1, 0}));
}

TEST(PivotRefresh, ShareRefusesWhatHasNoRecordValues) {
  PivotCache empty = InlineCache({});
  EXPECT_FALSE(pivot::share_field_items(empty, 0U));
  PivotCache cache = InlineCache({Value::text("A")});
  cache.mutable_fields().push_back(PivotCacheField{"Calc", {}});
  cache.mutable_fields().back().formula = "Product*2";
  cache.mutable_fields().back().is_database_field = false;
  EXPECT_FALSE(pivot::share_field_items(cache, 1U));
  EXPECT_FALSE(pivot::share_field_items(cache, 2U));
  EXPECT_TRUE(cache.fields()[1].shared_items.empty());
}

TEST(PivotRefresh, SharePinsTheOtherFieldsAndKeepsTheCacheRefreshed) {
  // Region is shared with its encoding inferred (no per-cell flags), Product inline.
  PivotCache cache = RegionCache({Value::text("North"), Value::text("South")});
  cache.mutable_fields().push_back(PivotCacheField{"Product", {}});
  const double regions_in[] = {1.0, 0.0, 1.0};
  const char* const products[] = {"B", "A", "b"};
  for (std::size_t r = 0; r < 3U; ++r) {
    PivotCacheRecord record;
    record.cells = {Value::number(regions_in[r]), Value::text(products[r])};
    cache.mutable_records().push_back(std::move(record));
  }
  cache.mark_records_from_source();
  ASSERT_TRUE(pivot::share_field_items(cache, 1U));
  EXPECT_TRUE(cache.records_from_source());
  EXPECT_EQ(ItemTexts(cache.fields()[1]), (std::vector<std::string>{"B", "A"}));
  EXPECT_EQ(RecordIndices(cache, 1U), (std::vector<double>{0, 1, 0}));
  std::vector<std::string> regions;
  for (const PivotCacheRecord& record : cache.records()) {
    regions.emplace_back(pivot::cell_value(cache, record, 0U).as_text());
  }
  EXPECT_EQ(regions, (std::vector<std::string>{"South", "North", "South"}));
}

TEST(PivotRefresh, ShareSurvivesALaterWriteToTheSameCell) {
  PivotCache cache = InlineCache({Value::blank()});
  ASSERT_TRUE(cache.set_record_text(0U, 0U, "First"));
  ASSERT_TRUE(pivot::share_field_items(cache, 0U));
  ASSERT_TRUE(cache.set_record_text(0U, 0U, "Second"));
  EXPECT_EQ(ItemTexts(cache.fields()[0]), (std::vector<std::string>{"First"}));
}

TEST(PivotRefresh, ShareMakesRecordWritesGoThroughTheItems) {
  PivotCache cache = InlineCache({Value::text("pear"), Value::number(10)});
  ASSERT_TRUE(pivot::share_field_items(cache, 0U));
  EXPECT_TRUE(cache.fields()[0].items_follow_values);
  cache.mutable_records().emplace_back();
  cache.mutable_records().emplace_back();
  cache.mutable_records().emplace_back();
  // A number is a value, a case variant reuses its item, and a date is not the number of its serial.
  pivot::write_shared_record_value(cache, 2U, 0U, Value::number(10), false);
  pivot::write_shared_record_value(cache, 3U, 0U, Value::text("PEAR"), false);
  pivot::write_shared_record_value(cache, 4U, 0U, Value::number(10), true);
  const PivotCacheField& field = cache.fields()[0];
  ASSERT_EQ(field.shared_items.size(), 3U);
  EXPECT_EQ(field.shared_items[2].as_number(), 10.0);
  EXPECT_EQ(field.shared_item_is_date, (std::vector<bool>{false, false, true}));
  EXPECT_EQ(RecordIndices(cache, 0U), (std::vector<double>{0, 1, 1, 0, 2}));
  EXPECT_EQ(pivot::cell_value(cache, cache.records()[3], 0U).as_text(), "pear");
}

TEST(PivotRefresh, FindSharedItemFoldsCaseOnly) {
  PivotCacheField field{"Product", {Value::text("Apple"), Value::number(kJan1), Value::blank()}};
  field.shared_item_is_date = {false, true, false};
  EXPECT_EQ(pivot::find_shared_item(field, Value::text("APPLE"), false), std::optional<std::uint32_t>(0U));
  EXPECT_EQ(pivot::find_shared_item(field, Value::text("Ａｐｐｌｅ"), false), std::nullopt);
  EXPECT_EQ(pivot::find_shared_item(field, Value::number(kJan1), true), std::optional<std::uint32_t>(1U));
  EXPECT_EQ(pivot::find_shared_item(field, Value::number(kJan1), false), std::nullopt);
  EXPECT_EQ(pivot::find_shared_item(field, Value::blank(), false), std::optional<std::uint32_t>(2U));
}

std::vector<std::uint32_t> ItemIndices(const PivotField& field) {
  std::vector<std::uint32_t> out;
  for (const PivotItem& item : field.items) {
    EXPECT_TRUE(item.has_cache_index);
    out.push_back(item.cache_index);
  }
  return out;
}

TEST(PivotRefresh, KeptItemsFollowTheFieldSort) {
  const eval::ScopedEvalProfile scope(mac_365_en_us_profile());
  PivotCache cache = InlineCache(MeasuredProducts());
  ASSERT_TRUE(pivot::share_field_items(cache, 0U));
  // Shared items: pear, Apple, (blank), Fig.
  PivotField ascending = Field("Product");
  pivot::keep_field_items(ascending, cache.fields()[0]);
  EXPECT_EQ(ItemIndices(ascending), (std::vector<std::uint32_t>{1, 3, 0, 2}));
  PivotField descending = Field("Product");
  descending.sort.ascending = false;
  pivot::keep_field_items(descending, cache.fields()[0]);
  EXPECT_EQ(ItemIndices(descending), (std::vector<std::uint32_t>{2, 0, 3, 1}));
  PivotField manual = Field("Product");
  manual.sort.manual = true;
  pivot::keep_field_items(manual, cache.fields()[0]);
  EXPECT_EQ(ItemIndices(manual), (std::vector<std::uint32_t>{0, 1, 2, 3}));
}

TEST(PivotRefresh, KeptItemsCompleteAnAuthoredListAndSkipMissingOnes) {
  const eval::ScopedEvalProfile scope(mac_365_en_us_profile());
  PivotCacheField shared{"Product", {Value::text("a"), Value::text("b"), Value::text("c"), Value::text("gone")}};
  shared.shared_item_is_missing = {false, false, false, true};
  PivotField field = Field("Product");
  PivotItem hidden = Item(2U);
  hidden.visible = false;
  field.items.push_back(hidden);
  field.items.push_back(Item(0U, ""));
  field.items.back().has_cache_index = false;
  field.items.back().name = "a";
  pivot::keep_field_items(field, shared);
  EXPECT_EQ(field.items.size(), 3U);
  EXPECT_FALSE(field.items[0].visible);
  EXPECT_EQ(field.items[2].cache_index, 1U);
  EXPECT_TRUE(field.items[2].visible);
}

TEST(PivotRefresh, AddingAPivotSharesTheFieldsItPlaces) {
  Workbook wb = Book();
  ASSERT_TRUE(CacheOf(wb).fields()[kAmt].shared_items.empty());
  auto table = RegionPivot("PT2", 2U, 12U);
  table->mutable_fields()[kAmt].axis = PivotAxis::Row;
  table->mutable_row_field_order().push_back(kAmt);
  ASSERT_TRUE(static_cast<bool>(wb.add_pivot(kPivotSheet, std::move(table))));
  const PivotCacheField& amt = CacheOf(wb).fields()[kAmt];
  EXPECT_EQ(amt.shared_items.size(), 5U);
  EXPECT_TRUE(amt.items_follow_values);
}

TEST(PivotRefresh, SettingAGroupSharesItsBase) {
  Workbook wb = Book();
  const eval::ScopedEvalProfile scope(wb.excel_profile());
  ASSERT_TRUE(CacheOf(wb).fields()[kAmt].shared_items.empty());
  ASSERT_TRUE(
      static_cast<bool>(pivot::set_numeric_group(wb, kPivotSheet, 0U, kAmt, std::nullopt, std::nullopt, 100.0)));
  EXPECT_EQ(CacheOf(wb).fields()[kAmt].shared_items.size(), 5U);
  ASSERT_TRUE(static_cast<bool>(pivot::clear_numeric_group(wb, kPivotSheet, 0U, kAmt)));
  EXPECT_EQ(CacheOf(wb).fields()[kAmt].shared_items.size(), 5U);
  EXPECT_FALSE(CacheOf(wb).fields()[kAmt].field_group.has_value());
}

/// The items of `all` the first pivot of xlsb_parity/pivot/<name>.xlsx shows in column A once the engine has
/// refreshed it over a cleared report.
/// The items of `all` the engine's refresh of `name`'s pivot shows; with `entered`, its filters as if entered in the
/// session rather than read.
std::set<std::string> RefreshedCaptionItems(const std::string& name, const std::set<std::string>& all,
                                            bool entered = false) {
  const std::string path = std::string(FORMULON_FIXTURES_DIR) + "/excel/xlsb_parity/pivot/" + name + ".xlsx";
  std::vector<std::uint8_t> bytes;
  if (FILE* handle = std::fopen(path.c_str(), "rb"); handle != nullptr) {
    for (int ch = std::fgetc(handle); ch != EOF; ch = std::fgetc(handle)) {
      bytes.push_back(static_cast<std::uint8_t>(ch));
    }
    std::fclose(handle);
  }
  std::set<std::string> shown;
  if (bytes.empty()) {
    ADD_FAILURE() << path;
    return shown;
  }
  io::ReadOptions options;
  options.profile = mac_365_ja_jp_profile();
  auto read = io::read_ooxml(io::ByteSpan{bytes.data(), bytes.size()}, options);
  if (!read) {
    ADD_FAILURE() << read.error().message();
    return shown;
  }
  Workbook wb = std::move(read.value().workbook);
  Sheet& sheet = wb.sheet(0);
  if (sheet.pivot_tables().size() != 1U) {
    ADD_FAILURE() << "expected one pivot";
    return shown;
  }
  if (entered) {
    for (pivot::PivotFilter& filter : sheet.mutable_pivot_tables().front()->mutable_active_filters()) {
      filter.literal = false;
    }
  }
  // Clear the report Excel saved so only the engine's refresh can fill it.
  for (std::uint32_t r = 0; r < 20U; ++r) {
    EXPECT_TRUE(static_cast<bool>(wb.set_cell_value(0, r, 0U, Value::blank())));
  }
  const Expected<void, Error> refreshed =
      wb.refresh_pivot_cache(sheet.pivot_tables().front()->pivot_cache_id(), eval::default_registry());
  EXPECT_TRUE(static_cast<bool>(refreshed)) << (refreshed ? "" : refreshed.error().message());
  EXPECT_TRUE(static_cast<bool>(wb.ensure_calculated(eval::default_registry())));
  for (std::uint32_t r = 0; r < 20U; ++r) {
    const Value v = sheet.resolve_cell_value(r, 0U);
    if (v.is_text() && all.count(std::string(v.as_text())) != 0U) {
      shown.insert(std::string(v.as_text()));
    }
  }
  return shown;
}

// Excel's refresh of a caption filter with an ordering operator, one save per operand kind
// (xlsb_parity/pivot/caption_flag): <= keeps the items a pattern matches and > the rest, `~*` and `~?` match the
// literal character, and an operand without `*` or `?` (~~B included) orders as literal text.
TEST(PivotRefresh, CaptionOrderingAgainstPatternsMatchesExcel) {
  const std::set<std::string> all = {"Apple", "B",   "B*", "B?",     "BX",    "B~",
                                     "BC",    "BxC", "~B", "Banana", "*star", "Cherry"};
  const struct {
    const char* name;
    std::set<std::string> visible;
  } kCases[] = {
      {"P_gt_B", {"B*", "B?", "BC", "BX", "Banana", "BxC", "B~", "Cherry"}},
      {"P_gt_Bq", {"*star", "Apple", "B", "Banana", "BxC", "Cherry", "~B"}},
      {"P_gt_Bescq", {"*star", "Apple", "B", "B*", "BC", "BX", "Banana", "BxC", "B~", "Cherry", "~B"}},
      {"P_gt_Bescstar", {"*star", "Apple", "B", "B?", "BC", "BX", "Banana", "BxC", "B~", "Cherry", "~B"}},
      {"P_gt_BstarC", {"*star", "Apple", "B", "B*", "B?", "BX", "Banana", "B~", "Cherry", "~B"}},
      {"P_gt_esctildeB", {"Apple", "B", "B*", "B?", "BC", "BX", "Banana", "BxC", "B~", "Cherry", "~B"}},
      {"P_gt_star", {}},
      {"P_le_B", {"*star", "Apple", "B", "~B"}},
      {"P_le_Bq", {"B*", "B?", "BC", "BX", "B~"}},
      {"P_le_Bescq", {"B?"}},
      {"P_le_Bescstar", {"B*"}},
      {"P_le_BstarC", {"BC", "BxC"}},
      {"P_le_esctildeB", {"*star"}},
      {"P_le_star", {"*star", "Apple", "B", "B*", "B?", "BC", "BX", "Banana", "BxC", "B~", "Cherry", "~B"}},
  };
  for (const auto& c : kCases) {
    SCOPED_TRACE(c.name);
    EXPECT_EQ(RefreshedCaptionItems(std::string("caption_flag/") + c.name, all), c.visible);
  }
}

// Excel's refresh of a reopened caption filter under = and <>, one save per operand kind
// (xlsb_parity/pivot/caption_equal): an = saved as a value list matches that list's text literally (=~~B shows ~~B),
// and a pattern = and every <> match as a pattern, so <>~B keeps B out and <>~~B keeps ~B out.
TEST(PivotRefresh, ReopenedCaptionEqualityMatchesExcelsRefresh) {
  const std::set<std::string> all = {"B", "~B", "~~B", "B*", "B?", "Bx", "*star"};
  const struct {
    const char* name;
    std::set<std::string> visible;
  } kCases[] = {
      {"P_eq_B", {"B"}},
      {"P_eq_Bstar", {"B", "B*", "B?", "Bx"}},
      {"P_eq_Bescstar", {"B*"}},
      {"P_eq_Bescq", {"B?"}},
      {"P_eq_tildeB", {"~B"}},
      {"P_eq_esctildeB", {"~~B"}},
      {"P_ne_B", {"*star", "B*", "B?", "Bx", "~B", "~~B"}},
      {"P_ne_Bstar", {"*star", "~B", "~~B"}},
      {"P_ne_Bescstar", {"*star", "B", "B?", "Bx", "~B", "~~B"}},
      {"P_ne_Bescq", {"*star", "B", "B*", "Bx", "~B", "~~B"}},
      {"P_ne_tildeB", {"*star", "B*", "B?", "Bx", "~B", "~~B"}},
      {"P_ne_esctildeB", {"*star", "B", "B*", "B?", "Bx", "~~B"}},
  };
  for (const auto& c : kCases) {
    SCOPED_TRACE(c.name);
    EXPECT_EQ(RefreshedCaptionItems(std::string("caption_equal/") + c.name, all), c.visible);
  }
}

// The same = filters as entered in the session, before a save turns the literal ones into a value list: the operand
// matches as a pattern, so =~B shows B and =~~B shows ~B, as Excel's dialog shows them.
TEST(PivotRefresh, EnteredCaptionEqualityMatchesAsAPattern) {
  const std::set<std::string> all = {"B", "~B", "~~B", "B*", "B?", "Bx", "*star"};
  const struct {
    const char* name;
    std::set<std::string> visible;
  } kCases[] = {
      {"P_eq_B", {"B"}},      {"P_eq_Bescstar", {"B*"}},  {"P_eq_Bescq", {"B?"}},
      {"P_eq_tildeB", {"B"}}, {"P_eq_esctildeB", {"~B"}},
  };
  for (const auto& c : kCases) {
    SCOPED_TRACE(c.name);
    EXPECT_EQ(RefreshedCaptionItems(std::string("caption_equal/") + c.name, all, /*entered=*/true), c.visible);
  }
}

// A numeric range group in place on its database field (xlsb_parity/pivot/groups, Excel 16.115's ja-JP saves): Qty
// 1..12 by 4 keeps its shared items and carries `<fieldGroup base>` naming itself. Every variant, automatic or manual
// bounds, shows 1-4 / 5-8 / 9-12 summing Amount to 102 / 122 / 142, 366 in all.
constexpr std::uint32_t kGroupedQty = 4U;
constexpr const char* kNumericGroupCases[] = {"numgroup_rows_auto", "numgroup_rows_manual_start",
                                              "numgroup_rows_manual_end", "numgroup_rows_manual_both"};

std::optional<Workbook> ReadNumericGroupFixture(const std::string& name) {
  const std::string path = std::string(FORMULON_FIXTURES_DIR) + "/excel/xlsb_parity/pivot/groups/" + name + ".xlsx";
  std::vector<std::uint8_t> bytes;
  if (FILE* handle = std::fopen(path.c_str(), "rb"); handle != nullptr) {
    for (int ch = std::fgetc(handle); ch != EOF; ch = std::fgetc(handle)) {
      bytes.push_back(static_cast<std::uint8_t>(ch));
    }
    std::fclose(handle);
  }
  if (bytes.empty()) {
    ADD_FAILURE() << path;
    return std::nullopt;
  }
  io::ReadOptions options;
  options.profile = mac_365_ja_jp_profile();
  auto read = io::read_ooxml(io::ByteSpan{bytes.data(), bytes.size()}, options);
  if (!read) {
    ADD_FAILURE() << read.error().message();
    return std::nullopt;
  }
  return std::move(read.value().workbook);
}

// The report A3:B7 shows the three inner ranges and the grand total.
void ExpectNumericGroupReport(const std::map<std::pair<std::uint32_t, std::uint32_t>, Value>& cells) {
  const auto text_at = [&cells](std::uint32_t row, std::uint32_t col) {
    const auto it = cells.find({row, col});
    return it != cells.end() && it->second.is_text() ? std::string(it->second.as_text()) : std::string();
  };
  const auto number_at = [&cells](std::uint32_t row, std::uint32_t col) {
    const auto it = cells.find({row, col});
    return it != cells.end() && it->second.is_number() ? it->second.as_number() : -1.0;
  };
  EXPECT_EQ(text_at(3U, 0U), "1-4");
  EXPECT_EQ(text_at(4U, 0U), "5-8");
  EXPECT_EQ(text_at(5U, 0U), "9-12");
  EXPECT_EQ(number_at(3U, 1U), 102.0);
  EXPECT_EQ(number_at(4U, 1U), 122.0);
  EXPECT_EQ(number_at(5U, 1U), 142.0);
  EXPECT_EQ(number_at(6U, 1U), 366.0);
}

// The group's labels and the pivot field's items in Excel's order: <1, >13, then the inner ranges.
void ExpectNumericGroupItems(Workbook& wb) {
  const PivotTable& table = PivotAt(wb);
  const PivotCache* cache = wb.find_pivot_cache(table.pivot_cache_id());
  ASSERT_NE(cache, nullptr);
  const PivotCacheField& qty = cache->fields()[kGroupedQty];
  ASSERT_TRUE(pivot::is_in_place_group(qty));
  EXPECT_EQ(qty.shared_items.size(), 12U);
  std::vector<std::string> labels;
  for (const Value& item : qty.field_group->group_items) {
    labels.push_back(item.is_text() ? std::string(item.as_text()) : std::string());
  }
  EXPECT_EQ(labels, (std::vector<std::string>{"<1", "1-4", "5-8", "9-12", ">13"}));
  std::vector<std::uint32_t> order;
  for (const PivotItem& item : table.fields()[kGroupedQty].items) {
    order.push_back(item.cache_index);
  }
  EXPECT_EQ(order, (std::vector<std::uint32_t>{0U, 4U, 1U, 2U, 3U}));
}

TEST(PivotRefresh, InPlaceNumericGroupEvaluatesToItsRanges) {
  for (const char* name : kNumericGroupCases) {
    SCOPED_TRACE(name);
    std::optional<Workbook> wb = ReadNumericGroupFixture(name);
    ASSERT_TRUE(wb.has_value());
    const eval::ScopedEvalProfile scope(mac_365_ja_jp_profile());
    const PivotTable& table = PivotAt(*wb);
    const PivotCache* cache = wb->find_pivot_cache(table.pivot_cache_id());
    ASSERT_NE(cache, nullptr);
    // Records keep the source values; only the axis reads the group-item number.
    const pivot::PivotCacheRecord& first = cache->records().front();
    EXPECT_EQ(pivot::cell_value(*cache, first, kGroupedQty), Value::number(1.0));
    EXPECT_EQ(pivot::axis_cell_value(*cache, first, kGroupedQty, /*date1904=*/false), Value::number(1.0));
    EXPECT_EQ(pivot::axis_cell_value(*cache, cache->records().back(), kGroupedQty, /*date1904=*/false),
              Value::number(3.0));
    const pivot::PivotLayoutOptions options =
        pivot::pivot_layout_options_for(mac_365_ja_jp_profile(), TextIndexUnit::kCodePoints);
    auto result =
        pivot::evaluate(table, *cache, options, pivot::PivotFilterEnv{wb->pinned_now(), wb->date1904(), &wb->styles()});
    ASSERT_TRUE(static_cast<bool>(result)) << result.error().message();
    auto cells = pivot::layout(table, result.value(), options);
    ASSERT_TRUE(static_cast<bool>(cells)) << cells.error().message();
    std::map<std::pair<std::uint32_t, std::uint32_t>, Value> shown;
    for (const pivot::PivotCell& cell : cells.value().cells) {
      shown.insert_or_assign({cell.row, cell.col}, cell.item_value.has_value() ? *cell.item_value : cell.value);
    }
    ExpectNumericGroupReport(shown);
    ExpectNumericGroupItems(*wb);
  }
}

TEST(PivotRefresh, InPlaceNumericGroupSurvivesARefresh) {
  for (const char* name : kNumericGroupCases) {
    SCOPED_TRACE(name);
    std::optional<Workbook> wb = ReadNumericGroupFixture(name);
    ASSERT_TRUE(wb.has_value());
    // Clear the report Excel saved so only the engine's refresh can fill it.
    for (std::uint32_t r = 0; r < 10U; ++r) {
      for (std::uint32_t c = 0; c < 2U; ++c) {
        EXPECT_TRUE(static_cast<bool>(wb->set_cell_value(kPivotSheet, r, c, Value::blank())));
      }
    }
    const Expected<void, Error> refreshed =
        wb->refresh_pivot_cache(PivotAt(*wb).pivot_cache_id(), eval::default_registry());
    ASSERT_TRUE(static_cast<bool>(refreshed)) << refreshed.error().message();
    ASSERT_TRUE(static_cast<bool>(wb->ensure_calculated(eval::default_registry())));
    std::map<std::pair<std::uint32_t, std::uint32_t>, Value> shown;
    for (std::uint32_t r = 0; r < 10U; ++r) {
      for (std::uint32_t c = 0; c < 2U; ++c) {
        shown.insert_or_assign({r, c}, wb->sheet(kPivotSheet).resolve_cell_value(r, c));
      }
    }
    ExpectNumericGroupReport(shown);
    ExpectNumericGroupItems(*wb);
    // An .xlsx save lists the group items alone, in the same order.
    Workbook reloaded = SaveAndReload(*wb);
    ExpectNumericGroupItems(reloaded);
  }
}

double DoubleFromBits(std::uint64_t bits) {
  double d = 0.0;
  std::memcpy(&d, &bits, sizeof d);
  return d;
}

// Items the fold joins hash alike, on every pair.
TEST(PivotItemKey, SameItemsHashAlike) {
  const std::vector<std::string> texts = {"abc",      "ABC",          "Abc", "abd",      "",
                                          " abc",     "\xC3\x9F",     "SS",  "\xCE\xA3", "\xCF\x83",
                                          "\xCF\x82", "\xEF\xBC\xA1", "a",   "\xFF",     "\xFF"};
  std::vector<Value> values;
  for (const std::string& text : texts) {
    values.push_back(Value::text(text));
  }
  for (const double d : {0.0, -0.0, 1.5, -1.5, DoubleFromBits(0x7FF8000000000000ULL),
                         DoubleFromBits(0x7FF8000000000001ULL), DoubleFromBits(0xFFF8000000000000ULL)}) {
    values.push_back(Value::number(d));
  }
  values.push_back(Value::boolean(true));
  values.push_back(Value::boolean(false));
  values.push_back(Value::error(ErrorCode::Div0));
  values.push_back(Value::error(ErrorCode::NA));
  values.push_back(Value::picture(PicturePayload{1U, 0U}, 0U));
  values.push_back(Value::picture(PicturePayload{2U, 0U}, 0U));
  values.push_back(Value::blank());
  values.push_back(Value::ref_area(RefArea{}));
  int equal_pairs = 0;
  for (const Value& a : values) {
    for (const bool a_date : {false, true}) {
      for (const Value& b : values) {
        for (const bool b_date : {false, true}) {
          const bool same = pivot::detail::same_item_key(a, a_date, b, b_date);
          if (same) {
            EXPECT_EQ(pivot::detail::item_hash(a, a_date), pivot::detail::item_hash(b, b_date));
          }
          equal_pairs += same ? 1 : 0;
        }
      }
    }
  }
  // The fold joins distinct values, so the hashes agree beyond identical pairs.
  EXPECT_TRUE(pivot::detail::same_item_key(Value::number(0.0), false, Value::number(-0.0), false));
  EXPECT_FALSE(pivot::detail::same_item_key(Value::number(1.5), true, Value::number(1.5), false));
  EXPECT_TRUE(pivot::detail::same_item_key(Value::text("abc"), false, Value::text("ABC"), false));
  EXPECT_TRUE(pivot::detail::same_item_key(Value::blank(), false, Value::ref_area(RefArea{}), false));
  EXPECT_GT(equal_pairs, static_cast<int>(values.size()) * 4);
}

TEST(PivotRefresh, MergedAwayCellsReadBlankAndTopLeftKeepsItsValue) {
  Workbook wb = Book();
  ASSERT_TRUE(static_cast<bool>(wb.add_merge(kDataSheet, MergeRange{1U, 0U, 2U, 0U})));
  // Reaches past the source's last row and right column, so only its in-range cells count.
  ASSERT_TRUE(static_cast<bool>(wb.add_merge(kDataSheet, MergeRange{5U, 1U, 6U, 1U})));
  ASSERT_TRUE(static_cast<bool>(wb.add_merge(kDataSheet, MergeRange{0U, 2U, 0U, 3U})));
  ASSERT_TRUE(static_cast<bool>(wb.add_merge(kDataSheet, MergeRange{3U, 1U, 4U, 2U})));
  const Expected<void, Error> refreshed = Refresh(wb);
  ASSERT_TRUE(static_cast<bool>(refreshed)) << refreshed.error().message();
  const PivotCache& cache = *wb.find_pivot_cache(kCacheId);
  ASSERT_EQ(cache.records().size(), 5U);
  EXPECT_EQ(cache.fields()[kAmt].name, "Amt");
  const auto at = [&cache](std::size_t record, std::size_t field) {
    return pivot::cell_value(cache, cache.records()[record], field);
  };
  EXPECT_EQ(at(0U, 0U).as_text(), "North");
  EXPECT_TRUE(at(1U, 0U).is_blank());
  EXPECT_EQ(at(2U, 0U).as_text(), "East");
  EXPECT_EQ(at(2U, 1U).as_text(), "A");
  EXPECT_TRUE(at(2U, kAmt).is_blank());
  EXPECT_TRUE(at(3U, 1U).is_blank());
  EXPECT_TRUE(at(3U, kAmt).is_blank());
  EXPECT_EQ(at(3U, 0U).as_text(), "North");
  EXPECT_EQ(at(4U, 1U).as_text(), "A");
  EXPECT_EQ(at(4U, kAmt).as_number(), 500.0);
}

}  // namespace
}  // namespace formulon
