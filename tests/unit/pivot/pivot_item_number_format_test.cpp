// Number formats of numeric pivot items after a refresh, per locale: a number item shows General, and a date or
// time item is shown by its parts: short date for whole days only, the locale's long time for a time of day only,
// date with time for both. A number item kept beside a date item of the same serial is its own item and shows General.

#include <cstddef>
#include <cstdint>
#include <memory>
#include <string>
#include <utility>
#include <vector>

#include "eval/function_registry.h"
#include "eval/text_format/display_text.h"
#include "excel_profile.h"
#include "gtest/gtest.h"
#include "io/ooxml_reader.h"
#include "io/ooxml_writer.h"
#include "pivot/pivot_cache.h"
#include "pivot/pivot_table.h"
#include "pivot/pivot_types.h"
#include "styles.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace {

using pivot::PivotAxis;
using pivot::PivotCache;
using pivot::PivotCacheField;
using pivot::PivotCacheRecord;
using pivot::PivotDataField;
using pivot::PivotField;
using pivot::PivotTable;

constexpr std::size_t kDataSheet = 0U;
constexpr std::size_t kPivotSheet = 1U;
constexpr std::uint32_t kCacheId = 1U;

// 2023-03-15 .. 2023-03-18 as 1900-system serials.
constexpr double kMar15 = 45000.0;

struct Report {
  std::vector<std::string> texts;
  std::vector<std::uint32_t> num_fmt_ids;
};

ExcelProfile MacProfile(const std::string& locale) {
  ExcelProfile profile = default_excel_profile();
  EXPECT_TRUE(parse_excel_profile_id("mac-365-" + locale, &profile)) << locale;
  return profile;
}

PivotField Field(const char* name, PivotAxis axis) {
  PivotField field;
  field.source_name = name;
  field.axis = axis;
  return field;
}

// Source F (values in `values`, value r in number format `num_fmt_ids[r]`) / V on the first sheet, a pivot with F
// on rows and the sum of V on `Pivot`, refreshed; the item cells of the report in order, as shown and as stored.
Report RefreshedItems(const std::string& locale, const std::vector<std::uint16_t>& num_fmt_ids,
                      const std::vector<double>& values) {
  Workbook wb = Workbook::create_for_profile(MacProfile(locale));
  EXPECT_TRUE(static_cast<bool>(wb.set_cell_text(kDataSheet, 0U, 0U, "F")));
  EXPECT_TRUE(static_cast<bool>(wb.set_cell_text(kDataSheet, 0U, 1U, "V")));
  for (std::uint32_t r = 0; r < values.size(); ++r) {
    CellXf xf = wb.styles().cell_xfs.empty() ? CellXf{} : wb.styles().cell_xfs.front();
    xf.num_fmt_id = num_fmt_ids[r];
    xf.apply_number_format = num_fmt_ids[r] != 0U;
    const std::uint32_t formatted = intern_cell_xf(wb.mutable_styles(), xf);
    EXPECT_TRUE(static_cast<bool>(wb.set_cell_value(kDataSheet, r + 1U, 0U, Value::number(values[r]))));
    EXPECT_TRUE(static_cast<bool>(wb.set_cell_xf_index(kDataSheet, r + 1U, 0U, formatted)));
    EXPECT_TRUE(static_cast<bool>(wb.set_cell_value(kDataSheet, r + 1U, 1U, Value::number(r + 1.0))));
  }
  auto cache = std::make_unique<PivotCache>();
  cache->set_cache_id(kCacheId);
  cache->mutable_fields().push_back(PivotCacheField{"F", {}});
  cache->mutable_fields().push_back(PivotCacheField{"V", {}});
  cache->mutable_worksheet_source().present = true;
  cache->mutable_worksheet_source().ref = "A1:B" + std::to_string(values.size() + 1U);
  cache->mutable_worksheet_source().sheet = wb.sheet(kDataSheet).name();
  wb.add_pivot_cache(std::move(cache));
  EXPECT_TRUE(static_cast<bool>(wb.add_sheet_entered("Pivot")));
  auto table = std::make_unique<PivotTable>();
  table->set_name("PT");
  table->set_pivot_cache_id(kCacheId);
  table->mutable_fields().push_back(Field("F", PivotAxis::Row));
  table->mutable_fields().push_back(Field("V", PivotAxis::Value));
  table->mutable_row_field_order() = {0U};
  PivotDataField sum;
  sum.name = "Sum of V";
  sum.field_index = 1U;
  table->mutable_data_fields().push_back(std::move(sum));
  table->set_anchor(2U, 0U, 1U, 1U);
  EXPECT_TRUE(static_cast<bool>(wb.add_pivot(kPivotSheet, std::move(table))));
  const Expected<void, Error> refreshed = wb.refresh_pivot_cache(kCacheId, eval::default_registry());
  EXPECT_TRUE(static_cast<bool>(refreshed)) << (refreshed ? std::string() : refreshed.error().message());
  const PivotTable& pivot = *wb.sheet(kPivotSheet).pivot_tables().front();
  if (pivot.projection_pending() || !pivot.projected_extent().has_value()) {
    EXPECT_TRUE(static_cast<bool>(wb.project_pivot(kPivotSheet, 0U, ReportPlacement::kBlock)));
  }
  Report report;
  if (!pivot.projected_extent().has_value()) {
    ADD_FAILURE() << "no report for " << locale;
    return report;
  }
  const pivot::PivotRect& extent = *pivot.projected_extent();
  const Sheet& sheet = wb.sheet(kPivotSheet);
  for (std::uint32_t row = extent.row0; row <= extent.row1; ++row) {
    const Cell* cell = sheet.cell_at(row, extent.col0);
    if (cell == nullptr || !sheet.resolve_cell_value(row, extent.col0).is_number()) {
      continue;
    }
    report.texts.push_back(text_format::format_cell_for_display(wb, sheet, row, extent.col0).text);
    report.num_fmt_ids.push_back(wb.styles().cell_xfs[cell->xf_index].num_fmt_id);
  }
  return report;
}

// The same, every value in number format `num_fmt_id`.
Report RefreshedItems(const std::string& locale, std::uint16_t num_fmt_id, const std::vector<double>& values) {
  return RefreshedItems(locale, std::vector<std::uint16_t>(values.size(), num_fmt_id), values);
}

// What Excel shows after a refresh, and what the engine keeps where that is not yet measured.
struct LocaleRows {
  const char* locale;
  // Items 0.5, 1.5, 2.25, 3 of a field on `0.00`.
  std::vector<std::string> numbers;
  // Items 2023-03-15 .. 2023-03-18 of a field on short date.
  std::vector<std::string> dates;
  // The 2023-03-15 06:00, 03-16 18:00 and 03-17 12:00 items of a field on date-time, then the whole day 03-18.
  std::vector<std::string> date_times;
  // Items 0:00, 6:00, 12:00, 18:00 of a field on a time format, whichever.
  std::vector<std::string> times;
  // Items 0:00:30, 6:00:05, 12:00:01, 18:00:59 of a field on `h:mm AM/PM`.
  std::vector<std::string> seconds;
  // The built-in id a time item is stored in: long time with AM/PM (19) or long time (21).
  std::uint32_t time_id;
  // The same items on General.
  std::vector<std::string> general;
};

const std::vector<LocaleRows>& Rows() {
  static const std::vector<LocaleRows> rows = {
      {"ja_JP",
       {"0.5", "1.5", "2.25", "3"},
       {"2023/3/15", "2023/3/16", "2023/3/17", "2023/3/18"},
       {"2023/3/15 6:00", "2023/3/16 18:00", "2023/3/17 12:00", "2023/3/18"},
       {"0:00:00", "6:00:00", "12:00:00", "18:00:00"},
       {"0:00:30", "6:00:05", "12:00:01", "18:00:59"},
       21U,
       {"0", "0.25", "0.5", "0.75"}},
      {"en_US",
       {"0.5", "1.5", "2.25", "3"},
       {"3/15/23", "3/16/23", "3/17/23", "3/18/23"},
       {"3/15/23 6:00", "3/16/23 18:00", "3/17/23 12:00", "3/18/23"},
       {"12:00:00 AM", "6:00:00 AM", "12:00:00 PM", "6:00:00 PM"},
       {"12:00:30 AM", "6:00:05 AM", "12:00:01 PM", "6:00:59 PM"},
       19U,
       {"0", "0.25", "0.5", "0.75"}},
      {"es_ES",
       {"0,5", "1,5", "2,25", "3"},
       {"15/3/23", "16/3/23", "17/3/23", "18/3/23"},
       {"15/3/23 6:00", "16/3/23 18:00", "17/3/23 12:00", "18/3/23"},
       {"0:00:00", "6:00:00", "12:00:00", "18:00:00"},
       {"0:00:30", "6:00:05", "12:00:01", "18:00:59"},
       21U,
       {"0", "0,25", "0,5", "0,75"}},
      {"es_MX",
       {"0.5", "1.5", "2.25", "3"},
       {"15/03/23", "16/03/23", "17/03/23", "18/03/23"},
       {"15/03/23 6:00", "16/03/23 18:00", "17/03/23 12:00", "18/03/23"},
       {"12:00:00 am", "6:00:00 am", "12:00:00 pm", "6:00:00 pm"},
       {"12:00:30 am", "6:00:05 am", "12:00:01 pm", "6:00:59 pm"},
       19U,
       {"0", "0.25", "0.5", "0.75"}},
      {"de_DE",
       {"0,5", "1,5", "2,25", "3"},
       {"15.03.23", "16.03.23", "17.03.23", "18.03.23"},
       {"15.03.23 06:00", "16.03.23 18:00", "17.03.23 12:00", "18.03.23"},
       {"00:00:00", "06:00:00", "12:00:00", "18:00:00"},
       {"00:00:30", "06:00:05", "12:00:01", "18:00:59"},
       21U,
       {"0", "0,25", "0,5", "0,75"}},
      {"fr_FR",
       {"0,5", "1,5", "2,25", "3"},
       {"15/03/2023", "16/03/2023", "17/03/2023", "18/03/2023"},
       {"15/03/2023 06:00", "16/03/2023 18:00", "17/03/2023 12:00", "18/03/2023"},
       {"00:00:00", "06:00:00", "12:00:00", "18:00:00"},
       {"00:00:30", "06:00:05", "12:00:01", "18:00:59"},
       21U,
       {"0", "0,25", "0,5", "0,75"}},
      {"it_IT",
       {"0,5", "1,5", "2,25", "3"},
       {"15/03/23", "16/03/23", "17/03/23", "18/03/23"},
       {"15/03/23 06:00", "16/03/23 18:00", "17/03/23 12:00", "18/03/23"},
       {"00:00:00", "06:00:00", "12:00:00", "18:00:00"},
       {"00:00:30", "06:00:05", "12:00:01", "18:00:59"},
       21U,
       {"0", "0,25", "0,5", "0,75"}},
      {"pt_BR",
       {"0,5", "1,5", "2,25", "3"},
       {"15/03/2023", "16/03/2023", "17/03/2023", "18/03/2023"},
       {"15/03/2023 06:00", "16/03/2023 18:00", "17/03/2023 12:00", "18/03/2023"},
       {"00:00:00", "06:00:00", "12:00:00", "18:00:00"},
       {"00:00:30", "06:00:05", "12:00:01", "18:00:59"},
       21U,
       {"0", "0,25", "0,5", "0,75"}},
      {"nl_NL",
       {"0,5", "1,5", "2,25", "3"},
       {"15-03-2023", "16-03-2023", "17-03-2023", "18-03-2023"},
       {"15-03-2023 06:00", "16-03-2023 18:00", "17-03-2023 12:00", "18-03-2023"},
       {"00:00:00", "06:00:00", "12:00:00", "18:00:00"},
       {"00:00:30", "06:00:05", "12:00:01", "18:00:59"},
       21U,
       {"0", "0,25", "0,5", "0,75"}},
      {"ru_RU",
       {"0,5", "1,5", "2,25", "3"},
       {"15.03.2023", "16.03.2023", "17.03.2023", "18.03.2023"},
       {"15.03.2023 06:00", "16.03.2023 18:00", "17.03.2023 12:00", "18.03.2023"},
       {"00:00:00", "06:00:00", "12:00:00", "18:00:00"},
       {"00:00:30", "06:00:05", "12:00:01", "18:00:59"},
       21U,
       {"0", "0,25", "0,5", "0,75"}},
      {"ko_KR",
       {"0.5", "1.5", "2.25", "3"},
       {"2023.3.15", "2023.3.16", "2023.3.17", "2023.3.18"},
       {"2023.3.15 6:00", "2023.3.16 18:00", "2023.3.17 12:00", "2023.3.18"},
       {"12:00:00 AM", "6:00:00 AM", "12:00:00 PM", "6:00:00 PM"},
       {"12:00:30 AM", "6:00:05 AM", "12:00:01 PM", "6:00:59 PM"},
       19U,
       {"0", "0.25", "0.5", "0.75"}},
      {"zh_CN",
       {"0.5", "1.5", "2.25", "3"},
       {"2023/3/15", "2023/3/16", "2023/3/17", "2023/3/18"},
       {"2023/3/15 06:00", "2023/3/16 18:00", "2023/3/17 12:00", "2023/3/18"},
       {"00:00:00", "06:00:00", "12:00:00", "18:00:00"},
       {"00:00:30", "06:00:05", "12:00:01", "18:00:59"},
       21U,
       {"0", "0.25", "0.5", "0.75"}},
      {"zh_TW",
       {"0.5", "1.5", "2.25", "3"},
       {"2023/3/15", "2023/3/16", "2023/3/17", "2023/3/18"},
       {"2023/3/15 6:00", "2023/3/16 18:00", "2023/3/17 12:00", "2023/3/18"},
       {"12:00:00 AM", "6:00:00 AM", "12:00:00 PM", "6:00:00 PM"},
       {"12:00:30 AM", "6:00:05 AM", "12:00:01 PM", "6:00:59 PM"},
       19U,
       {"0", "0.25", "0.5", "0.75"}},
      {"th_TH",
       {"0.5", "1.5", "2.25", "3"},
       {"15/3/23", "16/3/23", "17/3/23", "18/3/23"},
       {"15/3/23 06:00", "16/3/23 18:00", "17/3/23 12:00", "18/3/23"},
       {"00:00:00", "06:00:00", "12:00:00", "18:00:00"},
       {"00:00:30", "06:00:05", "12:00:01", "18:00:59"},
       21U,
       {"0", "0.25", "0.5", "0.75"}},
  };
  return rows;
}

TEST(PivotItemNumberFormat, NumberItemsOfAFormattedFieldShowGeneralAfterARefresh) {
  for (const LocaleRows& rows : Rows()) {
    const Report report = RefreshedItems(rows.locale, 2U, {1.5, 2.25, 0.5, 3.0});
    EXPECT_EQ(report.texts, rows.numbers) << rows.locale;
    EXPECT_EQ(report.num_fmt_ids, (std::vector<std::uint32_t>{0U, 0U, 0U, 0U})) << rows.locale;
  }
}

TEST(PivotItemNumberFormat, WholeDayItemsOfADateTimeFieldShowShortDateAfterARefresh) {
  for (const LocaleRows& rows : Rows()) {
    const Report report = RefreshedItems(rows.locale, 22U, {kMar15 + 0.25, kMar15 + 1.75, kMar15 + 2.5, kMar15 + 3.0});
    EXPECT_EQ(report.texts, rows.date_times) << rows.locale;
    EXPECT_EQ(report.num_fmt_ids, (std::vector<std::uint32_t>{22U, 22U, 22U, 14U})) << rows.locale;
  }
}

TEST(PivotItemNumberFormat, ItemsWithATimeOfADateOnlyFieldShowDateTimeAfterARefresh) {
  for (const LocaleRows& rows : Rows()) {
    const Report report = RefreshedItems(rows.locale, 14U, {kMar15 + 0.25, kMar15 + 1.75, kMar15 + 2.5, kMar15 + 3.0});
    EXPECT_EQ(report.texts, rows.date_times) << rows.locale;
    EXPECT_EQ(report.num_fmt_ids, (std::vector<std::uint32_t>{22U, 22U, 22U, 14U})) << rows.locale;
  }
}

TEST(PivotItemNumberFormat, DateItemsOfAShortDateFieldShowShortDateAfterARefresh) {
  for (const LocaleRows& rows : Rows()) {
    const Report report = RefreshedItems(rows.locale, 14U, {kMar15, kMar15 + 1.0, kMar15 + 2.0, kMar15 + 3.0});
    EXPECT_EQ(report.texts, rows.dates) << rows.locale;
    EXPECT_EQ(report.num_fmt_ids, (std::vector<std::uint32_t>{14U, 14U, 14U, 14U})) << rows.locale;
  }
}

TEST(PivotItemNumberFormat, TimeItemsShowTheLocalesLongTimeAfterARefresh) {
  for (const LocaleRows& rows : Rows()) {
    for (const std::uint16_t field_id : {std::uint16_t{18U}, std::uint16_t{20U}, std::uint16_t{21U}}) {
      // Midnight holds no whole day, so it is a time item too.
      const Report report = RefreshedItems(rows.locale, field_id, {0.25, 0.75, 0.5, 0.0});
      EXPECT_EQ(report.texts, rows.times) << rows.locale << " on " << field_id;
      EXPECT_EQ(report.num_fmt_ids, std::vector<std::uint32_t>(4U, rows.time_id)) << rows.locale << " on " << field_id;
    }
  }
}

TEST(PivotItemNumberFormat, TimeItemsShowTheirSecondsAfterARefresh) {
  constexpr double kSecond = 1.0 / 86400.0;
  for (const LocaleRows& rows : Rows()) {
    const Report report =
        RefreshedItems(rows.locale, 18U, {0.25 + 5.0 * kSecond, 0.75 + 59.0 * kSecond, 0.5 + kSecond, 30.0 * kSecond});
    EXPECT_EQ(report.texts, rows.seconds) << rows.locale;
  }
}

TEST(PivotItemNumberFormat, GeneralItemsStayGeneralAfterARefresh) {
  for (const LocaleRows& rows : Rows()) {
    const Report report = RefreshedItems(rows.locale, 0U, {0.25, 0.75, 0.5, 0.0});
    EXPECT_EQ(report.texts, rows.general) << rows.locale;
    EXPECT_EQ(report.num_fmt_ids, (std::vector<std::uint32_t>{0U, 0U, 0U, 0U})) << rows.locale;
  }
}

TEST(PivotItemNumberFormat, DateItemsOfAFieldStartingOnGeneralShowTheirPartsAfterARefresh) {
  // A General 5 above a date-time cell.
  const Report report = RefreshedItems("ja_JP", {0U, 14U}, {5.0, 45306.375});
  EXPECT_EQ(report.texts, (std::vector<std::string>{"5", "2024/1/15 9:00"}));
  EXPECT_EQ(report.num_fmt_ids, (std::vector<std::uint32_t>{0U, 22U}));
}

// Outer / Inner / Amt on the first sheet with Outer typed as dates, under a pivot whose cache still holds the same
// serials as plain numbers; refreshed, so the old number items stay beside the new date items. Outer and Inner go on
// the rows of a tabular report, or on the columns of a compact one.
Workbook NumbersBesideDatesOfTheirSerials(bool outer_shows_all, bool on_columns = false) {
  constexpr double kJan15At9 = 45306.375;
  constexpr double kJan15At15 = 45306.625;
  Workbook wb = Workbook::create_for_profile(MacProfile("ja_JP"));
  EXPECT_TRUE(static_cast<bool>(wb.set_cell_text(kDataSheet, 0U, 0U, "Outer")));
  EXPECT_TRUE(static_cast<bool>(wb.set_cell_text(kDataSheet, 0U, 1U, "Inner")));
  EXPECT_TRUE(static_cast<bool>(wb.set_cell_text(kDataSheet, 0U, 2U, "Amt")));
  CellXf xf = wb.styles().cell_xfs.empty() ? CellXf{} : wb.styles().cell_xfs.front();
  xf.num_fmt_id = 14U;
  xf.apply_number_format = true;
  const std::uint32_t date_xf = intern_cell_xf(wb.mutable_styles(), xf);
  const double outer[] = {kJan15At9, kJan15At9, kJan15At15, kJan15At15};
  const char* inner[] = {"A", "B", "A", "B"};
  for (std::uint32_t r = 0; r < 4U; ++r) {
    EXPECT_TRUE(static_cast<bool>(wb.set_cell_value(kDataSheet, r + 1U, 0U, Value::number(outer[r]))));
    EXPECT_TRUE(static_cast<bool>(wb.set_cell_xf_index(kDataSheet, r + 1U, 0U, date_xf)));
    EXPECT_TRUE(static_cast<bool>(wb.set_cell_text(kDataSheet, r + 1U, 1U, inner[r])));
    EXPECT_TRUE(
        static_cast<bool>(wb.set_cell_value(kDataSheet, r + 1U, 2U, Value::number(r % 2U == 0U ? 10.0 : 20.0))));
  }
  auto cache = std::make_unique<PivotCache>();
  cache->set_cache_id(kCacheId);
  cache->mutable_fields().push_back(PivotCacheField{"Outer", {Value::number(kJan15At9), Value::number(kJan15At15)}});
  cache->mutable_fields()[0].num_fmt_id = 14U;
  cache->mutable_fields().push_back(PivotCacheField{"Inner", {Value::text("A"), Value::text("B")}});
  cache->mutable_fields().push_back(PivotCacheField{"Amt", {}});
  for (std::uint32_t r = 0; r < 4U; ++r) {
    PivotCacheRecord record;
    record.cells = {Value::number(r / 2U), Value::number(r % 2U), Value::number(r % 2U == 0U ? 10.0 : 20.0)};
    record.cell_is_index = {true, true, false};
    cache->mutable_records().push_back(std::move(record));
  }
  cache->mutable_worksheet_source().present = true;
  cache->mutable_worksheet_source().ref = "A1:C5";
  cache->mutable_worksheet_source().sheet = wb.sheet(kDataSheet).name();
  wb.add_pivot_cache(std::move(cache));
  EXPECT_TRUE(static_cast<bool>(wb.add_sheet_entered("Pivot")));
  auto table = std::make_unique<PivotTable>();
  table->set_name("PT");
  table->set_pivot_cache_id(kCacheId);
  const PivotAxis axis = on_columns ? PivotAxis::Col : PivotAxis::Row;
  table->mutable_fields().push_back(Field("Outer", axis));
  table->mutable_fields().push_back(Field("Inner", axis));
  table->mutable_fields().push_back(Field("Amt", PivotAxis::Value));
  table->mutable_fields()[0].show_all = outer_shows_all;
  table->mutable_fields()[1].default_subtotal = false;
  for (std::uint32_t f = 0; f < 2U; ++f) {
    for (std::uint32_t x = 0; x < 2U; ++x) {
      pivot::PivotItem item;
      item.has_cache_index = true;
      item.cache_index = x;
      table->mutable_fields()[f].items.push_back(std::move(item));
    }
  }
  if (on_columns) {
    table->mutable_col_field_order() = {0U, 1U};
  } else {
    table->mutable_row_field_order() = {0U, 1U};
    table->set_layout(pivot::PivotLayout::Tabular);
  }
  PivotDataField sum;
  sum.name = "Sum of Amt";
  sum.field_index = 2U;
  table->mutable_data_fields().push_back(std::move(sum));
  table->set_grand_totals(/*rows=*/false, /*cols=*/false);
  table->set_anchor(2U, 0U, 1U, 1U);
  EXPECT_TRUE(static_cast<bool>(wb.add_pivot(kPivotSheet, std::move(table))));
  const Expected<void, Error> refreshed = wb.refresh_pivot_cache(kCacheId, eval::default_registry());
  EXPECT_TRUE(static_cast<bool>(refreshed)) << (refreshed ? std::string() : refreshed.error().message());
  const PivotTable& pivot = *wb.sheet(kPivotSheet).pivot_tables().front();
  if (pivot.projection_pending() || !pivot.projected_extent().has_value()) {
    EXPECT_TRUE(static_cast<bool>(wb.project_pivot(kPivotSheet, 0U, ReportPlacement::kBlock)));
  }
  return wb;
}

TEST(PivotItemNumberFormat, NumberItemsBesideDatesOfTheirSerialsShowGeneralFirst) {
  const Workbook wb = NumbersBesideDatesOfTheirSerials(/*outer_shows_all=*/true);
  const PivotTable& pivot = *wb.sheet(kPivotSheet).pivot_tables().front();
  ASSERT_TRUE(pivot.projected_extent().has_value());
  const pivot::PivotRect& extent = *pivot.projected_extent();
  const Sheet& sheet = wb.sheet(kPivotSheet);
  std::vector<std::string> texts;
  std::vector<std::uint32_t> item_rows;
  for (std::uint32_t row = extent.row0; row <= extent.row1; ++row) {
    if (sheet.resolve_cell_value(row, extent.col0).is_number()) {
      texts.push_back(text_format::format_cell_for_display(wb, sheet, row, extent.col0).text);
      item_rows.push_back(row);
    }
  }
  EXPECT_EQ(texts, (std::vector<std::string>{"45306.375", "45306.625", "2024/1/15 9:00", "2024/1/15 15:00"}));
  ASSERT_EQ(item_rows.size(), 4U);
  // The number items no longer match a record.
  EXPECT_TRUE(sheet.resolve_cell_value(item_rows[0], extent.col0 + 2U).is_blank());
  const Value dated = sheet.resolve_cell_value(item_rows[2], extent.col0 + 2U);
  ASSERT_TRUE(dated.is_number());
  EXPECT_EQ(dated.as_number(), 10.0);
}

// The `<rowItems>` and `<colItems>` the report of `wb` saves with.
std::pair<std::string, std::string> SavedLines(const Workbook& wb) {
  auto bytes = io::write_ooxml(wb);
  EXPECT_TRUE(static_cast<bool>(bytes));
  if (!bytes) {
    return {};
  }
  auto read = io::read_ooxml(io::ByteSpan{bytes.value().data(), bytes.value().size()});
  EXPECT_TRUE(static_cast<bool>(read));
  if (!read) {
    return {};
  }
  const PivotTable& pivot = *read.value().workbook.sheet(kPivotSheet).pivot_tables().front();
  const std::string& rows = pivot.raw_passthrough_after_row_fields();
  const std::size_t begin = rows.find("<rowItems");
  const std::size_t end = rows.find("</rowItems>");
  std::string row_items;
  if (begin != std::string::npos) {
    row_items = end != std::string::npos ? rows.substr(begin, end + 11U - begin)
                                         : rows.substr(begin, rows.find('>', begin) + 1U - begin);
  }
  return {row_items, pivot.raw_col_items()};
}

constexpr const char* kKeptNumberLines =
    "<i><x/><x/></i><i r=\"1\"><x v=\"1\"/></i><i t=\"default\"><x/></i>"
    "<i><x v=\"1\"/><x/></i><i r=\"1\"><x v=\"1\"/></i><i t=\"default\"><x v=\"1\"/></i>";
constexpr const char* kDateLines =
    "<i><x v=\"2\"/><x/></i><i r=\"1\"><x v=\"1\"/></i><i t=\"default\"><x v=\"2\"/></i>"
    "<i><x v=\"3\"/><x/></i><i r=\"1\"><x v=\"1\"/></i><i t=\"default\"><x v=\"3\"/></i>";

TEST(PivotItemNumberFormat, NumberItemsBesideDatesOfTheirSerialsSaveTheirOwnLines) {
  const auto [rows, cols] = SavedLines(NumbersBesideDatesOfTheirSerials(/*outer_shows_all=*/true));
  EXPECT_EQ(rows, std::string("<rowItems count=\"12\">") + kKeptNumberLines + kDateLines + "</rowItems>");
  EXPECT_EQ(cols, "<colItems count=\"1\"><i/></colItems>");
}

TEST(PivotItemNumberFormat, HiddenNumberItemsBesideDatesOfTheirSerialsLeaveTheDateLines) {
  const auto [rows, cols] = SavedLines(NumbersBesideDatesOfTheirSerials(/*outer_shows_all=*/false));
  EXPECT_EQ(rows, std::string("<rowItems count=\"6\">") + kDateLines + "</rowItems>");
  EXPECT_EQ(cols, "<colItems count=\"1\"><i/></colItems>");
}

TEST(PivotItemNumberFormat, HiddenNumberItemsBesideDatesOfTheirSerialsLeaveTheDateColumnLines) {
  const auto [rows, cols] =
      SavedLines(NumbersBesideDatesOfTheirSerials(/*outer_shows_all=*/false, /*on_columns=*/true));
  EXPECT_EQ(rows, "<rowItems count=\"1\"><i/></rowItems>");
  EXPECT_EQ(cols, std::string("<colItems count=\"6\">") + kDateLines + "</colItems>");
}

}  // namespace
}  // namespace formulon
