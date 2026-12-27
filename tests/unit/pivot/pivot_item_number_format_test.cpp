// Number formats of numeric pivot items after a refresh, per locale: the cache field's format labels date and time
// items only, a number item shows General, and a whole-day item of a calendar-date field shows short date.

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

// Source F (values in `values`, number format `num_fmt_id`) / V on the first sheet, a pivot with F on rows and the
// sum of V on `Pivot`, refreshed; the item cells of the report in order, as shown and as stored.
Report RefreshedItems(const std::string& locale, std::uint16_t num_fmt_id, const std::vector<double>& values) {
  Workbook wb = Workbook::create_for_profile(MacProfile(locale));
  EXPECT_TRUE(static_cast<bool>(wb.set_cell_text(kDataSheet, 0U, 0U, "F")));
  EXPECT_TRUE(static_cast<bool>(wb.set_cell_text(kDataSheet, 0U, 1U, "V")));
  CellXf xf = wb.styles().cell_xfs.empty() ? CellXf{} : wb.styles().cell_xfs.front();
  xf.num_fmt_id = num_fmt_id;
  xf.apply_number_format = num_fmt_id != 0U;
  const std::uint32_t formatted = intern_cell_xf(wb.mutable_styles(), xf);
  for (std::uint32_t r = 0; r < values.size(); ++r) {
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
  EXPECT_TRUE(static_cast<bool>(refreshed)) << (refreshed ? std::string() : refreshed.error().message);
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

// What Excel shows after a refresh, and what the engine keeps where that is not yet measured.
struct LocaleRows {
  const char* locale;
  // Items 0.5, 1.5, 2.25, 3 of a field on `0.00`.
  std::vector<std::string> numbers;
  // Items 2023-03-15 .. 2023-03-18 of a field on short date.
  std::vector<std::string> dates;
  // The 2023-03-15 06:00, 03-16 18:00 and 03-17 12:00 items of a field on date-time, then the whole day 03-18.
  std::vector<std::string> date_times;
  // Items 0:00, 6:00, 12:00, 18:00 of a field on `h:mm AM/PM`.
  std::vector<std::string> times;
  // The same items on General.
  std::vector<std::string> general;
};

const std::vector<LocaleRows>& Rows() {
  static const std::vector<LocaleRows> rows = {
      {"ja_JP",
       {"0.5", "1.5", "2.25", "3"},
       {"2023/3/15", "2023/3/16", "2023/3/17", "2023/3/18"},
       {"2023/3/15 6:00", "2023/3/16 18:00", "2023/3/17 12:00", "2023/3/18"},
       {"12:00 AM", "6:00 AM", "12:00 PM", "6:00 PM"},
       {"0", "0.25", "0.5", "0.75"}},
      {"en_US",
       {"0.5", "1.5", "2.25", "3"},
       {"3/15/23", "3/16/23", "3/17/23", "3/18/23"},
       {"3/15/23 6:00", "3/16/23 18:00", "3/17/23 12:00", "3/18/23"},
       {"12:00 AM", "6:00 AM", "12:00 PM", "6:00 PM"},
       {"0", "0.25", "0.5", "0.75"}},
      {"es_ES",
       {"0,5", "1,5", "2,25", "3"},
       {"15/3/23", "16/3/23", "17/3/23", "18/3/23"},
       {"15/3/23 6:00", "16/3/23 18:00", "17/3/23 12:00", "18/3/23"},
       {"12:00 a.\u202Fm.", "6:00 a.\u202Fm.", "12:00 p.\u202Fm.", "6:00 p.\u202Fm."},
       {"0", "0,25", "0,5", "0,75"}},
      {"es_MX",
       {"0.5", "1.5", "2.25", "3"},
       {"15/03/23", "16/03/23", "17/03/23", "18/03/23"},
       {"15/03/23 6:00", "16/03/23 18:00", "17/03/23 12:00", "18/03/23"},
       {"12:00 am", "6:00 am", "12:00 pm", "6:00 pm"},
       {"0", "0.25", "0.5", "0.75"}},
      {"de_DE",
       {"0,5", "1,5", "2,25", "3"},
       {"15.03.23", "16.03.23", "17.03.23", "18.03.23"},
       {"15.03.23 06:00", "16.03.23 18:00", "17.03.23 12:00", "18.03.23"},
       {"12:00 AM", "6:00 AM", "12:00 PM", "6:00 PM"},
       {"0", "0,25", "0,5", "0,75"}},
      {"fr_FR",
       {"0,5", "1,5", "2,25", "3"},
       {"15/03/2023", "16/03/2023", "17/03/2023", "18/03/2023"},
       {"15/03/2023 06:00", "16/03/2023 18:00", "17/03/2023 12:00", "18/03/2023"},
       {"12:00 AM", "6:00 AM", "12:00 PM", "6:00 PM"},
       {"0", "0,25", "0,5", "0,75"}},
      {"it_IT",
       {"0,5", "1,5", "2,25", "3"},
       {"15/03/23", "16/03/23", "17/03/23", "18/03/23"},
       {"15/03/23 06:00", "16/03/23 18:00", "17/03/23 12:00", "18/03/23"},
       {"12:00 AM", "6:00 AM", "12:00 PM", "6:00 PM"},
       {"0", "0,25", "0,5", "0,75"}},
      {"pt_BR",
       {"0,5", "1,5", "2,25", "3"},
       {"15/03/2023", "16/03/2023", "17/03/2023", "18/03/2023"},
       {"15/03/2023 06:00", "16/03/2023 18:00", "17/03/2023 12:00", "18/03/2023"},
       {"12:00 AM", "6:00 AM", "12:00 PM", "6:00 PM"},
       {"0", "0,25", "0,5", "0,75"}},
      {"nl_NL",
       {"0,5", "1,5", "2,25", "3"},
       {"15-03-2023", "16-03-2023", "17-03-2023", "18-03-2023"},
       {"15-03-2023 06:00", "16-03-2023 18:00", "17-03-2023 12:00", "18-03-2023"},
       {"12:00 AM", "6:00 AM", "12:00 PM", "6:00 PM"},
       {"0", "0,25", "0,5", "0,75"}},
      {"ru_RU",
       {"0,5", "1,5", "2,25", "3"},
       {"15.03.2023", "16.03.2023", "17.03.2023", "18.03.2023"},
       {"15.03.2023 06:00", "16.03.2023 18:00", "17.03.2023 12:00", "18.03.2023"},
       {"12:00 AM", "6:00 AM", "12:00 PM", "6:00 PM"},
       {"0", "0,25", "0,5", "0,75"}},
      {"ko_KR",
       {"0.5", "1.5", "2.25", "3"},
       {"2023.3.15", "2023.3.16", "2023.3.17", "2023.3.18"},
       {"2023.3.15 6:00", "2023.3.16 18:00", "2023.3.17 12:00", "2023.3.18"},
       {"12:00 AM", "6:00 AM", "12:00 PM", "6:00 PM"},
       {"0", "0.25", "0.5", "0.75"}},
      {"zh_CN",
       {"0.5", "1.5", "2.25", "3"},
       {"2023/3/15", "2023/3/16", "2023/3/17", "2023/3/18"},
       {"2023/3/15 06:00", "2023/3/16 18:00", "2023/3/17 12:00", "2023/3/18"},
       {"12:00 AM", "6:00 AM", "12:00 PM", "6:00 PM"},
       {"0", "0.25", "0.5", "0.75"}},
      {"zh_TW",
       {"0.5", "1.5", "2.25", "3"},
       {"2023/3/15", "2023/3/16", "2023/3/17", "2023/3/18"},
       {"2023/3/15 6:00", "2023/3/16 18:00", "2023/3/17 12:00", "2023/3/18"},
       {"12:00 AM", "6:00 AM", "12:00 PM", "6:00 PM"},
       {"0", "0.25", "0.5", "0.75"}},
      {"th_TH",
       {"0.5", "1.5", "2.25", "3"},
       {"15/3/23", "16/3/23", "17/3/23", "18/3/23"},
       {"15/3/23 06:00", "16/3/23 18:00", "17/3/23 12:00", "18/3/23"},
       {"12:00 AM", "6:00 AM", "12:00 PM", "6:00 PM"},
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
    // Items with a time of day keep the field's format.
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

TEST(PivotItemNumberFormat, TimeItemsKeepTheFieldFormatAfterARefresh) {
  for (const LocaleRows& rows : Rows()) {
    // Midnight is a whole day too, but a time-only field shows no calendar date.
    const Report report = RefreshedItems(rows.locale, 18U, {0.25, 0.75, 0.5, 0.0});
    EXPECT_EQ(report.texts, rows.times) << rows.locale;
    EXPECT_EQ(report.num_fmt_ids, (std::vector<std::uint32_t>{18U, 18U, 18U, 18U})) << rows.locale;
  }
}

TEST(PivotItemNumberFormat, GeneralItemsStayGeneralAfterARefresh) {
  for (const LocaleRows& rows : Rows()) {
    const Report report = RefreshedItems(rows.locale, 0U, {0.25, 0.75, 0.5, 0.0});
    EXPECT_EQ(report.texts, rows.general) << rows.locale;
    EXPECT_EQ(report.num_fmt_ids, (std::vector<std::uint32_t>{0U, 0U, 0U, 0U})) << rows.locale;
  }
}

}  // namespace
}  // namespace formulon
