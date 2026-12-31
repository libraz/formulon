// Stable C ABI PivotTable authoring and cache tests.

#include <cmath>
#include <iterator>
#include <limits>
#include <string>
#include <vector>

#include "formulon_c_out_index.h"
#include "formulon_c_pivot_test_helpers.h"
#include "pivot/pivot_cache.h"
#include "pivot/pivot_types.h"
#include "utils/date_time.h"
#include "workbook.h"

namespace {

// A NaN date-group bound leaves it to the data.
constexpr double kAutoBound = std::numeric_limits<double>::quiet_NaN();

}  // namespace

TEST(FormulonCApiPivot, CreatePivotFromScratch) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::uint32_t cache_id = 0;
  std::size_t pivot_index = 0;
  ASSERT_EQ(BuildScratchPivot(wb.handle, &cache_id, &pivot_index), 0) << fm_get_last_error_message();

  std::size_t cache_count = 0;
  ASSERT_EQ(fm_workbook_get_pivot_cache_count(wb.handle, &cache_count), 0);
  EXPECT_EQ(cache_count, 1U);

  std::size_t pivot_count = 0;
  ASSERT_EQ(fm_sheet_get_pivot_count(wb.handle, 0, &pivot_count), 0);
  EXPECT_EQ(pivot_count, 1U);

  std::size_t records = 0;
  ASSERT_EQ(fm_workbook_get_pivot_cache_record_count(wb.handle, cache_id, &records), 0);
  EXPECT_EQ(records, 4U);

  PivotCellsGuard projected;
  ASSERT_EQ(fm_sheet_get_pivot_layout(wb.handle, 0, pivot_index, &projected.handle), 0) << fm_get_last_error_message();

  const std::vector<fm_pivot_cell_info_t> cells = CollectCells(projected.handle);
  ASSERT_FALSE(cells.empty());

  // North (regions 0, 2) sum = 400; South (regions 1, 3) sum = 600.
  // Grand total = 1000.
  bool saw_north = false;
  bool saw_south = false;
  bool saw_grand = false;
  for (const fm_pivot_cell_info_t& c : cells) {
    if (c.kind == FM_PIVOT_CELL_KIND_DATA && c.value.kind == FM_VALUE_KIND_NUMBER) {
      if (c.value.u.number == 400.0) {
        saw_north = true;
      } else if (c.value.u.number == 600.0) {
        saw_south = true;
      }
    }
    if (c.kind == FM_PIVOT_CELL_KIND_GRAND_TOTAL && c.value.kind == FM_VALUE_KIND_NUMBER &&
        c.value.u.number == 1000.0) {
      saw_grand = true;
    }
  }
  EXPECT_TRUE(saw_north);
  EXPECT_TRUE(saw_south);
  EXPECT_TRUE(saw_grand);
}

TEST(FormulonCApiPivot, SaveRejectsAPivotCacheWithNoWorksheetSource) {
  // The failure this replaces was silent: the package saved, validated
  // against the schema, and round-tripped through our own reader, and only
  // Excel -- offering to repair it -- ever said otherwise. A host has no
  // way to discover that from the API, so the save has to say it.
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::uint32_t cache_id = 0;
  std::size_t pivot_index = 0;
  ASSERT_EQ(BuildScratchPivot(wb.handle, &cache_id, &pivot_index), 0) << fm_get_last_error_message();

  ASSERT_EQ(SetPivotCacheWorksheetSource(wb.handle, cache_id, /*present=*/0, nullptr, nullptr, nullptr), 0)
      << fm_get_last_error_message();

  BufferGuard saved;
  EXPECT_NE(fm_workbook_save(wb.handle, FM_WORKBOOK_FORMAT_XLSX, &saved.data, &saved.len), 0)
      << "a cache with no source must not save silently";
  EXPECT_NE(std::string(fm_get_last_error_message()).find("worksheet source"), std::string::npos)
      << "message must name what is missing: " << fm_get_last_error_message();

  // Restoring the source makes the same workbook savable again, so the
  // check is about the cache's state and not about some other damage.
  ASSERT_EQ(SetPivotCacheWorksheetSource(wb.handle, cache_id, /*present=*/1, "A1:B5", "Sheet1", nullptr), 0);
  BufferGuard retry;
  EXPECT_EQ(fm_workbook_save(wb.handle, FM_WORKBOOK_FORMAT_XLSX, &retry.data, &retry.len), 0)
      << fm_get_last_error_message();
}

TEST(FormulonCApiPivot, SavedScratchPivotEmitsLocationRequiredDefaults) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  ASSERT_EQ(fm_workbook_set_profile_id(wb.handle, "win-365-ja_JP"), 0);
  std::uint32_t cache_id = 0;
  std::size_t pivot_index = 0;
  ASSERT_EQ(BuildScratchPivot(wb.handle, &cache_id, &pivot_index), 0) << fm_get_last_error_message();

  ASSERT_EQ(fm_sheet_set_pivot_anchor(wb.handle, 0, pivot_index, 0U, 3U), 0) << fm_get_last_error_message();

  BufferGuard saved;
  ASSERT_EQ(fm_workbook_save(wb.handle, FM_WORKBOOK_FORMAT_XLSX, &saved.data, &saved.len), 0)
      << fm_get_last_error_message();
  const std::vector<std::uint8_t> package(saved.data, saved.data + saved.len);
  const std::string pivot_xml = ExtractZipEntry(package, "xl/pivotTables/pivotTable1.xml");
  ASSERT_FALSE(pivot_xml.empty());
  EXPECT_NE(pivot_xml.find("<location ref=\"D1:E4\" firstHeaderRow=\"1\" firstDataRow=\"1\" firstDataCol=\"1\"/>"),
            std::string::npos)
      << "xml=" << pivot_xml;
}

TEST(FormulonCApiPivot, SavedPivotLocationRefCoversTheProjectedGrid) {
  // `fm_sheet_add_pivot` installs a 1x1 placeholder span and nothing
  // revises it as fields are added, so a pivot built purely through the C
  // surface used to save a `ref` describing a single cell. Excel opens such
  // a file cleanly and recognises the pivot, then terminates the moment the
  // report is refreshed -- the defect is invisible to a round trip and has
  // to be pinned on the emitted bytes.
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  ASSERT_EQ(fm_workbook_set_profile_id(wb.handle, "win-365-ja_JP"), 0);
  std::uint32_t cache_id = 0;
  std::size_t pivot_index = 0;
  ASSERT_EQ(BuildScratchPivot(wb.handle, &cache_id, &pivot_index), 0) << fm_get_last_error_message();

  // Deliberately no `fm_sheet_set_pivot_anchor`: this is the path a host
  // takes when it never reasons about the report's extent at all.
  PivotCellsGuard projected;
  ASSERT_EQ(fm_sheet_get_pivot_layout(wb.handle, 0, pivot_index, &projected.handle), 0) << fm_get_last_error_message();
  std::uint32_t top = 0;
  std::uint32_t left = 0;
  std::uint32_t rows = 0;
  std::uint32_t cols = 0;
  ASSERT_EQ(PivotLayoutExtent(projected.handle, &top, &left, &rows, &cols), 0);
  ASSERT_GT(rows, 1U) << "projection must be larger than the placeholder for this test to mean anything";
  ASSERT_GT(cols, 1U);

  BufferGuard saved;
  ASSERT_EQ(fm_workbook_save(wb.handle, FM_WORKBOOK_FORMAT_XLSX, &saved.data, &saved.len), 0)
      << fm_get_last_error_message();
  const std::vector<std::uint8_t> package(saved.data, saved.data + saved.len);
  const std::string pivot_xml = ExtractZipEntry(package, "xl/pivotTables/pivotTable1.xml");
  ASSERT_FALSE(pivot_xml.empty());

  // Anchored at D1, projected 4 rows x 2 cols -> D1:E4.
  EXPECT_NE(pivot_xml.find("<location ref=\"D1:E4\""), std::string::npos) << "xml=" << pivot_xml;
  EXPECT_EQ(pivot_xml.find("<location ref=\"D1\""), std::string::npos) << "xml=" << pivot_xml;
}

TEST(FormulonCApiPivot, PivotCacheMutationInvalidatesMemoisedLayout) {
  // fm_sheet_get_pivot_layout memoises the pivot's evaluated result. A cache
  // mutation must invalidate that memo so a re-layout reflects the change
  // instead of returning the stale projection.
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::uint32_t cache_id = 0;
  std::size_t pivot_index = 0;
  ASSERT_EQ(BuildScratchPivot(wb.handle, &cache_id, &pivot_index), 0) << fm_get_last_error_message();

  auto has_data_value = [](fm_pivot_report_t* handle, double want) -> bool {
    for (const fm_pivot_cell_info_t& c : CollectCells(handle)) {
      if (c.kind == FM_PIVOT_CELL_KIND_DATA && c.value.kind == FM_VALUE_KIND_NUMBER && c.value.u.number == want) {
        return true;
      }
    }
    return false;
  };

  // Baseline: North (records 0, 2 = 100 + 300) sums to 400.
  {
    PivotCellsGuard projected;
    ASSERT_EQ(fm_sheet_get_pivot_layout(wb.handle, 0, pivot_index, &projected.handle), 0)
        << fm_get_last_error_message();
    EXPECT_TRUE(has_data_value(projected.handle, 400.0));
  }

  // Bump record 0's amount (field index 1) from 100 to 1100 (+1000).
  ASSERT_EQ(fm_workbook_set_pivot_cache_record_number(wb.handle, cache_id, 0, 1, 1100.0), 0)
      << fm_get_last_error_message();

  // Re-layout must reflect the mutated cache: North is now 1100 + 300 = 1400,
  // and the stale 400 must be gone.
  {
    PivotCellsGuard projected;
    ASSERT_EQ(fm_sheet_get_pivot_layout(wb.handle, 0, pivot_index, &projected.handle), 0)
        << fm_get_last_error_message();
    EXPECT_TRUE(has_data_value(projected.handle, 1400.0)) << "layout returned a stale memoised projection";
    EXPECT_FALSE(has_data_value(projected.handle, 400.0)) << "stale North value survived the cache mutation";
  }
}

TEST(FormulonCApiPivot, PivotMutationsInvalidateGetPivotDataFormula) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::uint32_t cache_id = 0;
  std::size_t pivot_index = 0;
  ASSERT_EQ(BuildScratchPivot(wb.handle, &cache_id, &pivot_index), 0) << fm_get_last_error_message();

  // A1 is outside the report at D1, so this exercises the normal formula
  // dependency path rather than reading a projected pivot cell directly.
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 0, 0, "=GETPIVOTDATA(\"Sum of Amount\",D1,\"Region\",\"North\")"), 0);
  ASSERT_EQ(fm_workbook_recalc(wb.handle), 0);

  auto get_a1 = [&]() {
    fm_value_t value{};
    EXPECT_EQ(fm_sheet_get_value(wb.handle, 0, 0, 0, &value), 0);
    return value;
  };
  fm_value_t value = get_a1();
  ASSERT_EQ(value.kind, FM_VALUE_KIND_NUMBER);
  EXPECT_EQ(value.u.number, 400.0);

  ASSERT_EQ(fm_workbook_set_pivot_cache_record_number(wb.handle, cache_id, 0, 1, 1100.0), 0)
      << fm_get_last_error_message();
  ASSERT_EQ(fm_workbook_recalc(wb.handle), 0);
  value = get_a1();
  ASSERT_EQ(value.kind, FM_VALUE_KIND_NUMBER);
  EXPECT_EQ(value.u.number, 1400.0);

  fm_pivot_data_field_t average_spec = FM_STRUCT_INIT(fm_pivot_data_field_t);
  average_spec.name = "Sum of Amount";
  average_spec.field_index = 1U;
  average_spec.aggregation = FM_PIVOT_AGGREGATION_AVERAGE;
  average_spec.number_format = "";
  average_spec.show_as = FM_PIVOT_SHOW_VALUES_AS_NORMAL;
  average_spec.has_show_as_base_field = 0;
  average_spec.has_show_as_base_item = 0;
  ASSERT_EQ(fm_sheet_set_pivot_data_field(wb.handle, 0, pivot_index, 0, &average_spec), 0)
      << fm_get_last_error_message();
  ASSERT_EQ(fm_workbook_recalc(wb.handle), 0);
  value = get_a1();
  ASSERT_EQ(value.kind, FM_VALUE_KIND_NUMBER);
  EXPECT_EQ(value.u.number, 700.0);

  // Keeping this formula's result warm before removal proves that the
  // successful lifecycle mutation itself dirties formula cells.
  ASSERT_EQ(fm_sheet_remove_pivot(wb.handle, 0, pivot_index), 0) << fm_get_last_error_message();
  ASSERT_EQ(fm_workbook_recalc(wb.handle), 0);
  value = get_a1();
  ASSERT_EQ(value.kind, FM_VALUE_KIND_ERROR);
  EXPECT_EQ(value.u.error_code, static_cast<std::int32_t>(formulon::ErrorCode::Ref));
}

TEST(FormulonCApiPivot, LoadedPivotCacheMutationReprojectsAuthoredLocation) {
  WorkbookGuard original;
  ASSERT_EQ(fm_workbook_create_default(&original.handle), 0);
  ASSERT_EQ(fm_workbook_set_profile_id(original.handle, "win-365-ja_JP"), 0);
  std::uint32_t cache_id = 0;
  std::size_t pivot_index = 0;
  ASSERT_EQ(BuildScratchPivot(original.handle, &cache_id, &pivot_index), 0) << fm_get_last_error_message();
  FillScratchSource(original.handle);

  BufferGuard saved;
  ASSERT_EQ(fm_workbook_save(original.handle, FM_WORKBOOK_FORMAT_XLSX, &saved.data, &saved.len), 0)
      << fm_get_last_error_message();

  WorkbookGuard loaded;
  ASSERT_EQ(fm_workbook_load(saved.data, saved.len, nullptr, &loaded.handle), 0) << fm_get_last_error_message();
  ASSERT_EQ(fm_workbook_set_profile_id(loaded.handle, "win-365-ja_JP"), 0);
  EXPECT_NE(SavedPivotXml(loaded.handle).find("<location ref=\"D1:E4\""), std::string::npos);

  // The loaded location is marked authored. Add a new shared item and record
  // so the evaluated report grows by one row; saving must then use the new
  // projected extent instead of preserving the stale authored ref.
  ASSERT_EQ(fm_workbook_add_pivot_cache_field_shared_item_text(loaded.handle, cache_id, 0, "West", ignored_index()), 0)
      << fm_get_last_error_message();
  std::size_t new_record = 99;
  ASSERT_EQ(fm_workbook_add_pivot_cache_record(loaded.handle, cache_id, &new_record), 0) << fm_get_last_error_message();
  ASSERT_EQ(fm_workbook_set_pivot_cache_record_number(loaded.handle, cache_id, new_record, 0, 2.0), 0)
      << fm_get_last_error_message();
  ASSERT_EQ(fm_workbook_set_pivot_cache_record_number(loaded.handle, cache_id, new_record, 1, 500.0), 0)
      << fm_get_last_error_message();

  PivotCellsGuard projected;
  ASSERT_EQ(fm_sheet_get_pivot_layout(loaded.handle, 0, 0, &projected.handle), 0) << fm_get_last_error_message();
  std::uint32_t top = 0;
  std::uint32_t left = 0;
  std::uint32_t rows = 0;
  std::uint32_t cols = 0;
  ASSERT_EQ(PivotLayoutExtent(projected.handle, &top, &left, &rows, &cols), 0);
  EXPECT_EQ(top, 0U);
  EXPECT_EQ(left, 3U);
  EXPECT_EQ(rows, 5U);
  EXPECT_EQ(cols, 2U);

  const std::string pivot_xml = SavedPivotXml(loaded.handle);
  EXPECT_NE(pivot_xml.find("<location ref=\"D1:E5\""), std::string::npos) << pivot_xml;
}

TEST(FormulonCApiPivot, PivotCacheSharedItemsAcceptErrorValues) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::uint32_t cache_id = 0;
  std::size_t pivot_index = 0;
  ASSERT_EQ(BuildScratchPivot(wb.handle, &cache_id, &pivot_index), 0) << fm_get_last_error_message();

  std::size_t count = 0;
  ASSERT_EQ(fm_workbook_get_pivot_cache_field_shared_item_count(wb.handle, cache_id, 0, &count), 0);
  EXPECT_EQ(count, 2U);

  ASSERT_EQ(fm_workbook_add_pivot_cache_field_shared_item_error(wb.handle, cache_id, 0, 1,
                                                                ignored_index()),  // ErrorCode::Div0
            0)
      << fm_get_last_error_message();
  ASSERT_EQ(fm_workbook_get_pivot_cache_field_shared_item_count(wb.handle, cache_id, 0, &count), 0);
  EXPECT_EQ(count, 3U);
}

TEST(FormulonCApiPivot, PivotCacheSharedItemAddsReportTheStoredIndex) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::uint32_t cache_id = 0;
  std::size_t pivot_index = 0;
  ASSERT_EQ(BuildScratchPivot(wb.handle, &cache_id, &pivot_index), 0) << fm_get_last_error_message();
  std::size_t first = 99U;
  ASSERT_EQ(fm_workbook_add_pivot_cache_field_shared_item_number(wb.handle, cache_id, 0, 7.0, &first), 0);
  std::size_t count = 0;
  ASSERT_EQ(fm_workbook_get_pivot_cache_field_shared_item_count(wb.handle, cache_id, 0, &count), 0);
  EXPECT_EQ(first, count - 1U);
  std::size_t second = 99U;
  ASSERT_EQ(fm_workbook_add_pivot_cache_field_shared_item_bool(wb.handle, cache_id, 0, 1, &second), 0);
  EXPECT_EQ(second, first + 1U);
  EXPECT_EQ(fm_workbook_add_pivot_cache_field_shared_item_blank(wb.handle, cache_id, 0, nullptr),
            static_cast<fm_status_t>(formulon::FormulonErrorCode::kBindingNullPointer));
  ASSERT_EQ(fm_workbook_get_pivot_cache_field_shared_item_count(wb.handle, cache_id, 0, &count), 0);
  EXPECT_EQ(count, second + 1U) << "a refused add stores nothing";
}

TEST(FormulonCApiPivot, PivotCacheBoolValuesTakeZeroOrOne) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::uint32_t cache_id = 0;
  std::size_t pivot_index = 0;
  ASSERT_EQ(BuildScratchPivot(wb.handle, &cache_id, &pivot_index), 0) << fm_get_last_error_message();
  std::size_t before = 0;
  ASSERT_EQ(fm_workbook_get_pivot_cache_field_shared_item_count(wb.handle, cache_id, 0, &before), 0);
  EXPECT_EQ(fm_workbook_add_pivot_cache_field_shared_item_bool(wb.handle, cache_id, 0, 2, ignored_index()),
            FM_STATUS_INVALID_ARGUMENT);
  std::size_t count = 0;
  ASSERT_EQ(fm_workbook_get_pivot_cache_field_shared_item_count(wb.handle, cache_id, 0, &count), 0);
  EXPECT_EQ(count, before);

  EXPECT_EQ(fm_workbook_set_pivot_cache_record_bool(wb.handle, cache_id, 0, 1, 2), FM_STATUS_INVALID_ARGUMENT);
  fm_value_t value{};
  ASSERT_EQ(fm_workbook_get_pivot_cache_record_value(wb.handle, cache_id, 0, 1, &value), 0);
  EXPECT_EQ(value.kind, FM_VALUE_KIND_NUMBER);
  EXPECT_EQ(fm_workbook_set_pivot_cache_record_bool(wb.handle, cache_id, 0, 1, 1), 0) << fm_get_last_error_message();
}

TEST(FormulonCApiPivot, PivotCacheRecordSettersCheckTheHandleBeforeTheValue) {
  const auto null_pointer = static_cast<fm_status_t>(formulon::FormulonErrorCode::kBindingNullPointer);
  EXPECT_EQ(fm_workbook_set_pivot_cache_record_bool(nullptr, 1, 0, 0, 2), null_pointer);
  EXPECT_EQ(fm_workbook_set_pivot_cache_record_number(nullptr, 1, 0, 0, std::numeric_limits<double>::infinity()),
            null_pointer);
  EXPECT_EQ(fm_workbook_set_pivot_cache_record_date(nullptr, 1, 0, 0, std::numeric_limits<double>::quiet_NaN()),
            null_pointer);
  EXPECT_EQ(fm_workbook_set_pivot_cache_record_error(nullptr, 1, 0, 0, -1), null_pointer);
}

TEST(FormulonCApiPivot, PivotFieldItemVisibleTakesZeroOrOne) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::uint32_t cache_id = 0;
  std::size_t pivot_index = 0;
  ASSERT_EQ(BuildScratchPivot(wb.handle, &cache_id, &pivot_index), 0) << fm_get_last_error_message();
  ASSERT_EQ(fm_sheet_clear_pivot_field_items(wb.handle, 0, pivot_index, 0), 0);

  EXPECT_EQ(fm_sheet_add_pivot_field_item(wb.handle, 0, pivot_index, 0, "North", 2, ignored_index()),
            FM_STATUS_INVALID_ARGUMENT);
  EXPECT_EQ(fm_sheet_add_pivot_field_item_by_cache_index(wb.handle, 0, pivot_index, 0, 1U, 2, ignored_index()),
            FM_STATUS_INVALID_ARGUMENT);
  std::size_t count = 99;
  ASSERT_EQ(fm_sheet_get_pivot_field_item_count(wb.handle, 0, pivot_index, 0, &count), 0);
  EXPECT_EQ(count, 0U);

  EXPECT_EQ(fm_sheet_add_pivot_field_item(wb.handle, 0, pivot_index, 0, "North", 1, ignored_index()), 0)
      << fm_get_last_error_message();
  EXPECT_EQ(fm_sheet_add_pivot_field_item_by_cache_index(wb.handle, 0, pivot_index, 0, 1U, 1, ignored_index()), 0)
      << fm_get_last_error_message();
}

TEST(FormulonCApiPivot, PivotCacheSharedItemValueReadsEachKind) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::uint32_t cache_id = 0;
  std::size_t pivot_index = 0;
  ASSERT_EQ(BuildScratchPivot(wb.handle, &cache_id, &pivot_index), 0) << fm_get_last_error_message();

  ASSERT_EQ(fm_workbook_add_pivot_cache_field_shared_item_number(wb.handle, cache_id, 0, 45292.0, ignored_index()), 0);
  ASSERT_EQ(fm_workbook_add_pivot_cache_field_shared_item_bool(wb.handle, cache_id, 0, 1, ignored_index()), 0);
  ASSERT_EQ(fm_workbook_add_pivot_cache_field_shared_item_blank(wb.handle, cache_id, 0, ignored_index()), 0);
  ASSERT_EQ(fm_workbook_add_pivot_cache_field_shared_item_error(wb.handle, cache_id, 0, 1, ignored_index()),
            0);  // ErrorCode::Div0

  fm_value_t v{};
  ASSERT_EQ(fm_workbook_get_pivot_cache_field_shared_item_value(wb.handle, cache_id, 0, 0, &v), 0)
      << fm_get_last_error_message();
  ASSERT_EQ(v.kind, FM_VALUE_KIND_TEXT);
  EXPECT_STREQ(v.u.text, "North");
  ASSERT_EQ(fm_workbook_get_pivot_cache_field_shared_item_value(wb.handle, cache_id, 0, 1, &v), 0);
  ASSERT_EQ(v.kind, FM_VALUE_KIND_TEXT);
  EXPECT_STREQ(v.u.text, "South");
  ASSERT_EQ(fm_workbook_get_pivot_cache_field_shared_item_value(wb.handle, cache_id, 0, 2, &v), 0);
  ASSERT_EQ(v.kind, FM_VALUE_KIND_NUMBER);
  EXPECT_EQ(v.u.number, 45292.0);
  ASSERT_EQ(fm_workbook_get_pivot_cache_field_shared_item_value(wb.handle, cache_id, 0, 3, &v), 0);
  ASSERT_EQ(v.kind, FM_VALUE_KIND_BOOL);
  EXPECT_EQ(v.u.boolean, 1);
  ASSERT_EQ(fm_workbook_get_pivot_cache_field_shared_item_value(wb.handle, cache_id, 0, 4, &v), 0);
  EXPECT_EQ(v.kind, FM_VALUE_KIND_BLANK);
  ASSERT_EQ(fm_workbook_get_pivot_cache_field_shared_item_value(wb.handle, cache_id, 0, 5, &v), 0);
  ASSERT_EQ(v.kind, FM_VALUE_KIND_ERROR);
  EXPECT_EQ(v.u.error_code, 1);
}

TEST(FormulonCApiPivot, PivotCacheSharedItemValueRejectsBadArguments) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::uint32_t cache_id = 0;
  std::size_t pivot_index = 0;
  ASSERT_EQ(BuildScratchPivot(wb.handle, &cache_id, &pivot_index), 0) << fm_get_last_error_message();

  const auto null_ptr = static_cast<fm_status_t>(formulon::FormulonErrorCode::kBindingNullPointer);
  fm_value_t v{};
  EXPECT_EQ(fm_workbook_get_pivot_cache_field_shared_item_value(wb.handle, cache_id, 0, 2, &v),
            FM_STATUS_INDEX_OUT_OF_RANGE);
  EXPECT_EQ(fm_workbook_get_pivot_cache_field_shared_item_value(wb.handle, cache_id, 99, 0, &v),
            FM_STATUS_INDEX_OUT_OF_RANGE);
  EXPECT_EQ(fm_workbook_get_pivot_cache_field_shared_item_value(wb.handle, cache_id, 0, 0, nullptr), null_ptr);
  EXPECT_EQ(fm_workbook_get_pivot_cache_field_shared_item_value(nullptr, cache_id, 0, 0, &v), null_ptr);
}

TEST(FormulonCApiPivot, PivotCacheSharedItemIndexToleratesOutOfDomainNumbers) {
  // `BuildScratchPivot` leaves `cell_is_index` empty, so "Region" (field 0)
  // reads its numeric cells as indices into its two shared items. A number
  // written before the items were added can be any finite double, so the layout
  // below is the point where an out-of-domain index would be narrowed. It must
  // resolve to a blank label rather than reading past the shared items or
  // trapping the instance.
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::uint32_t cache_id = 0;
  std::size_t pivot_index = 0;
  ASSERT_EQ(BuildScratchPivot(wb.handle, &cache_id, &pivot_index), 0) << fm_get_last_error_message();

  const double bad_indices[] = {
      -1.0, 1e30,
      4.3e9,  // Past the wasm32 `size_t` range.
      2.0,    // One past the last shared item.
  };
  for (const double bad : bad_indices) {
    // The setter refuses the first three.
    wb.handle->workbook().mutable_pivot_caches()[0]->mutable_records()[0].cells[0] = formulon::Value::number(bad);
    PivotCellsGuard projected;
    ASSERT_EQ(fm_sheet_get_pivot_layout(wb.handle, 0, pivot_index, &projected.handle), 0)
        << fm_get_last_error_message();
    EXPECT_FALSE(CollectCells(projected.handle).empty());
  }

  // A valid index still resolves after all of that.
  ASSERT_EQ(fm_workbook_set_pivot_cache_record_number(wb.handle, cache_id, 0, 0, 0.0), 0)
      << fm_get_last_error_message();
  PivotCellsGuard projected;
  ASSERT_EQ(fm_sheet_get_pivot_layout(wb.handle, 0, pivot_index, &projected.handle), 0) << fm_get_last_error_message();
  bool saw_north_total = false;
  for (const fm_pivot_cell_info_t& c : CollectCells(projected.handle)) {
    if (c.kind == FM_PIVOT_CELL_KIND_DATA && c.value.kind == FM_VALUE_KIND_NUMBER && c.value.u.number == 400.0) {
      saw_north_total = true;
    }
  }
  EXPECT_TRUE(saw_north_total);
}

TEST(FormulonCApiPivot, PivotCacheWorksheetSourceRoundTripsThroughApi) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::uint32_t cache_id = 0;
  std::size_t pivot_index = 0;
  ASSERT_EQ(BuildScratchPivot(wb.handle, &cache_id, &pivot_index), 0) << fm_get_last_error_message();

  int32_t present = -1;
  const char* ref = nullptr;
  const char* sheet = nullptr;
  const char* name = nullptr;
  // `BuildScratchPivot` installs a source because a cache without one
  // cannot be saved. Clear it here so the absent state this test is about
  // is established by the test rather than inherited from the helper.
  ASSERT_EQ(SetPivotCacheWorksheetSource(wb.handle, cache_id, 0, nullptr, nullptr, nullptr), 0);
  ASSERT_EQ(GetPivotCacheWorksheetSource(wb.handle, cache_id, &present, &ref, &sheet, &name), 0);
  EXPECT_EQ(present, 0);
  EXPECT_EQ(ref, nullptr);
  EXPECT_EQ(sheet, nullptr);
  EXPECT_EQ(name, nullptr);

  ASSERT_EQ(SetPivotCacheWorksheetSource(wb.handle, cache_id, 1, "$A$1:$C$5", "Data", nullptr), 0)
      << fm_get_last_error_message();
  ASSERT_EQ(GetPivotCacheWorksheetSource(wb.handle, cache_id, &present, &ref, &sheet, &name), 0);
  EXPECT_EQ(present, 1);
  EXPECT_STREQ(ref, "$A$1:$C$5");
  EXPECT_STREQ(sheet, "Data");
  EXPECT_EQ(name, nullptr);

  ASSERT_EQ(SetPivotCacheWorksheetSource(wb.handle, cache_id, 0, "ignored", "ignored", "ignored"), 0);
  ASSERT_EQ(GetPivotCacheWorksheetSource(wb.handle, cache_id, &present, &ref, &sheet, &name), 0);
  EXPECT_EQ(present, 0);
  EXPECT_EQ(ref, nullptr);
  EXPECT_EQ(sheet, nullptr);
  EXPECT_EQ(name, nullptr);
}

TEST(FormulonCApiPivot, PivotReportLayoutRoundTripsThroughApi) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::uint32_t cache_id = 0;
  std::size_t pivot_index = 0;
  ASSERT_EQ(BuildScratchPivot(wb.handle, &cache_id, &pivot_index), 0) << fm_get_last_error_message();

  int32_t layout = FM_PIVOT_REPORT_LAYOUT_TABULAR;
  ASSERT_EQ(fm_sheet_get_pivot_report_layout(wb.handle, 0, pivot_index, &layout), 0);
  EXPECT_EQ(layout, FM_PIVOT_REPORT_LAYOUT_COMPACT);

  ASSERT_EQ(fm_sheet_set_pivot_report_layout(wb.handle, 0, pivot_index, FM_PIVOT_REPORT_LAYOUT_TABULAR), 0);
  ASSERT_EQ(fm_sheet_get_pivot_report_layout(wb.handle, 0, pivot_index, &layout), 0);
  EXPECT_EQ(layout, FM_PIVOT_REPORT_LAYOUT_TABULAR);

  ASSERT_EQ(fm_sheet_set_pivot_report_layout(wb.handle, 0, pivot_index, FM_PIVOT_REPORT_LAYOUT_OUTLINE), 0);
  ASSERT_EQ(fm_sheet_get_pivot_report_layout(wb.handle, 0, pivot_index, &layout), 0);
  EXPECT_EQ(layout, FM_PIVOT_REPORT_LAYOUT_OUTLINE);

  // The setter accepts a raw int32_t so FFI callers can probe the complete
  // invalid domain without constructing an out-of-domain C enum.
  const std::int32_t invalid_layouts[] = {
      99,
      std::numeric_limits<std::int32_t>::min(),
      std::numeric_limits<std::int32_t>::max(),
  };
  for (const std::int32_t raw : invalid_layouts) {
    EXPECT_EQ(fm_sheet_set_pivot_report_layout(wb.handle, 0, pivot_index, raw),
              static_cast<fm_status_t>(formulon::FormulonErrorCode::kInvalidArgument))
        << raw;
  }
}

TEST(FormulonCApiPivot, ScalarEnumMutatorsRejectRawValuesWithoutMutation) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::uint32_t cache_id = 0;
  std::size_t pivot_index = 0;
  ASSERT_EQ(BuildScratchPivot(wb.handle, &cache_id, &pivot_index), 0) << fm_get_last_error_message();

  BufferGuard before;
  ASSERT_EQ(fm_workbook_save(wb.handle, FM_WORKBOOK_FORMAT_XLSX, &before.data, &before.len), 0)
      << fm_get_last_error_message();
  const std::vector<std::uint8_t> snapshot(before.data, before.data + before.len);
  const std::int32_t invalid[] = {99, std::numeric_limits<std::int32_t>::min(),
                                  std::numeric_limits<std::int32_t>::max()};
  const fm_status_t expected = static_cast<fm_status_t>(formulon::FormulonErrorCode::kInvalidArgument);
  for (const std::int32_t raw : invalid) {
    EXPECT_EQ(fm_sheet_set_pivot_field_axis(wb.handle, 0, pivot_index, 0, raw), expected) << raw;
    EXPECT_EQ(fm_sheet_set_pivot_field_subtotal_functions(wb.handle, 0, pivot_index, 0, &raw, 1), expected) << raw;
    EXPECT_EQ(SetPivotFieldSort(wb.handle, 0, pivot_index, 0, raw, nullptr), expected) << raw;
    // 99 alone is a valid period mask (bits 1, 2, 32, 64), so an unknown bit is added.
    EXPECT_EQ(SetPivotFieldDateGroup(wb.handle, 0, pivot_index, 0, static_cast<std::uint32_t>(raw) | 0x80U,
                                     FM_PIVOT_CALENDAR_GREGORIAN, 1, kAutoBound, kAutoBound),
              expected)
        << raw;
    EXPECT_EQ(
        SetPivotFieldDateGroup(wb.handle, 0, pivot_index, 0, FM_PIVOT_PERIOD_YEARS, raw, 1, kAutoBound, kAutoBound),
        expected)
        << raw;
  }

  BufferGuard after;
  ASSERT_EQ(fm_workbook_save(wb.handle, FM_WORKBOOK_FORMAT_XLSX, &after.data, &after.len), 0)
      << fm_get_last_error_message();
  EXPECT_EQ(std::vector<std::uint8_t>(after.data, after.data + after.len), snapshot);
}

namespace {

// Row-label texts of the projected layout, in row order.
std::vector<std::string> RowLabels(fm_workbook_t* wb, std::size_t pivot_index) {
  PivotCellsGuard projected;
  EXPECT_EQ(fm_sheet_get_pivot_layout(wb, 0, pivot_index, &projected.handle), 0) << fm_get_last_error_message();
  std::vector<std::string> labels;
  for (const fm_pivot_cell_info_t& cell : CollectCells(projected.handle)) {
    if (cell.kind == FM_PIVOT_CELL_KIND_ROW_LABEL && cell.value.kind == FM_VALUE_KIND_TEXT) {
      labels.emplace_back(cell.value.u.text);
    }
  }
  return labels;
}

}  // namespace

TEST(FormulonCApiPivot, ManualSortKeepsItemOrderThroughSaveAndReload) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  ASSERT_EQ(fm_workbook_set_profile_id(wb.handle, "win-365-ja_JP"), 0);
  std::uint32_t cache_id = 0;
  std::size_t pivot_index = 0;
  ASSERT_EQ(BuildScratchPivot(wb.handle, &cache_id, &pivot_index), 0) << fm_get_last_error_message();
  FillScratchSource(wb.handle);

  // Shared items are North, South; the items are added in the opposite order.
  ASSERT_EQ(fm_sheet_clear_pivot_field_items(wb.handle, 0, pivot_index, 0), 0);
  ASSERT_EQ(fm_sheet_add_pivot_field_item(wb.handle, 0, pivot_index, 0, "South", 1, ignored_index()), 0);
  ASSERT_EQ(fm_sheet_add_pivot_field_item(wb.handle, 0, pivot_index, 0, "North", 1, ignored_index()), 0);
  ASSERT_EQ(SetPivotFieldSort(wb.handle, 0, pivot_index, 0, FM_PIVOT_SORT_ORDER_ASCENDING, nullptr), 0);
  EXPECT_EQ(RowLabels(wb.handle, pivot_index), (std::vector<std::string>{"North", "South"}));

  ASSERT_EQ(SetPivotFieldSort(wb.handle, 0, pivot_index, 0, FM_PIVOT_SORT_ORDER_MANUAL, nullptr), 0)
      << fm_get_last_error_message();
  EXPECT_EQ(RowLabels(wb.handle, pivot_index), (std::vector<std::string>{"South", "North"}));

  const std::string xml = SavedPivotXml(wb.handle);
  EXPECT_EQ(xml.find("sortType"), std::string::npos) << xml;
  EXPECT_NE(xml.find("<item x=\"1\"/><item x=\"0\"/>"), std::string::npos) << xml;

  BufferGuard saved;
  ASSERT_EQ(fm_workbook_save(wb.handle, FM_WORKBOOK_FORMAT_XLSX, &saved.data, &saved.len), 0)
      << fm_get_last_error_message();
  WorkbookGuard loaded;
  ASSERT_EQ(fm_workbook_load(saved.data, saved.len, nullptr, &loaded.handle), 0) << fm_get_last_error_message();
  ASSERT_EQ(fm_workbook_set_profile_id(loaded.handle, "win-365-ja_JP"), 0);
  EXPECT_EQ(RowLabels(loaded.handle, 0), (std::vector<std::string>{"South", "North"}));

  // Leaving manual order returns to label order and spells it out.
  ASSERT_EQ(SetPivotFieldSort(wb.handle, 0, pivot_index, 0, FM_PIVOT_SORT_ORDER_ASCENDING, nullptr), 0);
  EXPECT_EQ(RowLabels(wb.handle, pivot_index), (std::vector<std::string>{"North", "South"}));
  EXPECT_NE(SavedPivotXml(wb.handle).find("sortType=\"ascending\""), std::string::npos);
}

// Zero is the OOXML default `manual`; the rest follow `ST_FieldSortType`.
TEST(FormulonCApiPivot, SortOrderOrdinalsStartAtTheSchemaDefault) {
  EXPECT_EQ(FM_PIVOT_SORT_ORDER_MANUAL, 0);
  EXPECT_EQ(FM_PIVOT_SORT_ORDER_ASCENDING, 1);
  EXPECT_EQ(FM_PIVOT_SORT_ORDER_DESCENDING, 2);
}

TEST(FormulonCApiPivot, DescendingSortWritesItsSchemaToken) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::uint32_t cache_id = 0;
  std::size_t pivot_index = 0;
  ASSERT_EQ(BuildScratchPivot(wb.handle, &cache_id, &pivot_index), 0) << fm_get_last_error_message();
  ASSERT_EQ(SetPivotFieldSort(wb.handle, 0, pivot_index, 0, FM_PIVOT_SORT_ORDER_DESCENDING, nullptr), 0)
      << fm_get_last_error_message();
  EXPECT_EQ(RowLabels(wb.handle, pivot_index), (std::vector<std::string>{"South", "North"}));
  EXPECT_NE(SavedPivotXml(wb.handle).find("sortType=\"descending\""), std::string::npos);
}

TEST(FormulonCApiPivot, ManualSortRejectsAByFieldKeyWithoutMutation) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::uint32_t cache_id = 0;
  std::size_t pivot_index = 0;
  ASSERT_EQ(BuildScratchPivot(wb.handle, &cache_id, &pivot_index), 0) << fm_get_last_error_message();

  BufferGuard before;
  ASSERT_EQ(fm_workbook_save(wb.handle, FM_WORKBOOK_FORMAT_XLSX, &before.data, &before.len), 0)
      << fm_get_last_error_message();
  const std::vector<std::uint8_t> snapshot(before.data, before.data + before.len);
  const fm_status_t expected = static_cast<fm_status_t>(formulon::FormulonErrorCode::kInvalidArgument);
  EXPECT_EQ(SetPivotFieldSort(wb.handle, 0, pivot_index, 0, FM_PIVOT_SORT_ORDER_MANUAL, "Sum of Amount"), expected);
  EXPECT_EQ(SetPivotFieldSort(wb.handle, 0, pivot_index, 0, 3, nullptr), expected);
  EXPECT_EQ(SetPivotFieldSort(wb.handle, 0, pivot_index, 0, -1, nullptr), expected);
  // An empty key is the same as no key.
  EXPECT_EQ(SetPivotFieldSort(wb.handle, 0, pivot_index, 0, FM_PIVOT_SORT_ORDER_MANUAL, ""), 0);

  BufferGuard after;
  ASSERT_EQ(SetPivotFieldSort(wb.handle, 0, pivot_index, 0, FM_PIVOT_SORT_ORDER_ASCENDING, nullptr), 0);
  ASSERT_EQ(fm_workbook_save(wb.handle, FM_WORKBOOK_FORMAT_XLSX, &after.data, &after.len), 0)
      << fm_get_last_error_message();
  EXPECT_EQ(std::vector<std::uint8_t>(after.data, after.data + after.len), snapshot);
}

namespace {

// Date / Amount records (2024-01-01, 2025-01-01, 2024-06-01, 2025-06-01 with
// 100..400), shown by a pivot with Date on rows and the sum of Amount.
void BuildDatePivot(fm_workbook_t* wb, bool date1904, std::uint32_t* out_cache_id, std::size_t* out_pivot_index,
                    std::size_t* out_date_field) {
  std::uint32_t& cache_id = *out_cache_id;
  std::size_t& pivot_index = *out_pivot_index;
  const double dates[] = {
      formulon::date_time::serial_from_ymd(2024, 1U, 1U, date1904),
      formulon::date_time::serial_from_ymd(2025, 1U, 1U, date1904),
      formulon::date_time::serial_from_ymd(2024, 6U, 1U, date1904),
      formulon::date_time::serial_from_ymd(2025, 6U, 1U, date1904),
  };
  const double amounts[] = {100.0, 200.0, 300.0, 400.0};

  ASSERT_EQ(fm_workbook_add_pivot_cache(wb, 0, &cache_id), 0) << fm_get_last_error_message();
  ASSERT_EQ(SetPivotCacheWorksheetSource(wb, cache_id, 1, "A1:B5", "Sheet1", nullptr), 0)
      << fm_get_last_error_message();
  std::size_t date_cache_field = 99;
  std::size_t amount_cache_field = 99;
  ASSERT_EQ(fm_workbook_add_pivot_cache_field(wb, cache_id, "Date", &date_cache_field), 0)
      << fm_get_last_error_message();
  ASSERT_EQ(fm_workbook_add_pivot_cache_field(wb, cache_id, "Amount", &amount_cache_field), 0)
      << fm_get_last_error_message();
  for (std::size_t record = 0; record < std::size(dates); ++record) {
    std::size_t record_index = 99;
    ASSERT_EQ(fm_workbook_add_pivot_cache_record(wb, cache_id, &record_index), 0) << fm_get_last_error_message();
    ASSERT_EQ(fm_workbook_set_pivot_cache_record_date(wb, cache_id, record_index, date_cache_field, dates[record]), 0)
        << fm_get_last_error_message();
    ASSERT_EQ(
        fm_workbook_set_pivot_cache_record_number(wb, cache_id, record_index, amount_cache_field, amounts[record]), 0)
        << fm_get_last_error_message();
  }

  ASSERT_EQ(AddPivot(wb, 0, "PT", cache_id, 0U, 3U, &pivot_index), 0) << fm_get_last_error_message();
  // The pivot carries one field per cache field, at the cache field's index.
  std::size_t& date_field = *out_date_field;
  date_field = date_cache_field;
  ASSERT_EQ(fm_sheet_set_pivot_field_axis(wb, 0, pivot_index, date_field, FM_PIVOT_AXIS_ROW), 0)
      << fm_get_last_error_message();
  ASSERT_EQ(SetPivotFieldSubtotalTop(wb, 0, pivot_index, date_field, 0), 0) << fm_get_last_error_message();
  const std::uint32_t row_order[] = {static_cast<std::uint32_t>(date_field)};
  ASSERT_EQ(fm_sheet_set_pivot_row_field_order(wb, 0, pivot_index, row_order, 1U), 0) << fm_get_last_error_message();
  const std::size_t amount_field = amount_cache_field;
  ASSERT_EQ(fm_sheet_set_pivot_field_axis(wb, 0, pivot_index, amount_field, FM_PIVOT_AXIS_VALUE), 0)
      << fm_get_last_error_message();
  ASSERT_EQ(SetPivotFieldSubtotalTop(wb, 0, pivot_index, amount_field, 0), 0) << fm_get_last_error_message();
  fm_pivot_data_field_t data_spec = FM_STRUCT_INIT(fm_pivot_data_field_t);
  data_spec.name = "Sum of Amount";
  data_spec.field_index = static_cast<std::uint32_t>(amount_field);
  data_spec.aggregation = FM_PIVOT_AGGREGATION_SUM;
  data_spec.number_format = "";
  data_spec.show_as = FM_PIVOT_SHOW_VALUES_AS_NORMAL;
  data_spec.has_show_as_base_field = 0;
  data_spec.has_show_as_base_item = 0;
  std::size_t data_field = 99;
  ASSERT_EQ(fm_sheet_add_pivot_data_field(wb, 0, pivot_index, &data_spec, &data_field), 0)
      << fm_get_last_error_message();
}

}  // namespace

TEST(FormulonCApiPivot, AFieldJoiningAnAxisListsItsItemsInDisplayOrder) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::uint32_t cache_id = 0;
  std::size_t pivot_index = 0;
  std::size_t date_field = 0;
  BuildDatePivot(wb.handle, /*date1904=*/false, &cache_id, &pivot_index, &date_field);
  if (HasFatalFailure()) {
    return;
  }
  // Shared items keep record order (2024-01, 2025-01, 2024-06, 2025-06); the
  // field's items list them ascending, and an item can be edited at once.
  std::size_t count = 0;
  ASSERT_EQ(fm_sheet_get_pivot_field_item_count(wb.handle, 0, pivot_index, date_field, &count), 0);
  ASSERT_EQ(count, 4U);
  const std::uint32_t expected[] = {0U, 2U, 1U, 3U};
  for (std::size_t i = 0; i < count; ++i) {
    SCOPED_TRACE(i);
    fm_pivot_item_info_t item = FM_STRUCT_INIT(fm_pivot_item_info_t);
    ASSERT_EQ(fm_sheet_get_pivot_field_item_at(wb.handle, 0, pivot_index, date_field, i, &item), 0);
    EXPECT_EQ(item.has_cache_index, 1);
    EXPECT_EQ(item.cache_index, expected[i]);
  }
}

TEST(FormulonCApiPivot, ItemsAddedAfterClearingSetTheLayoutOrder) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::uint32_t cache_id = 0;
  std::size_t pivot_index = 0;
  ASSERT_EQ(BuildScratchPivot(wb.handle, &cache_id, &pivot_index), 0) << fm_get_last_error_message();
  ASSERT_EQ(RowLabels(wb.handle, pivot_index), (std::vector<std::string>{"North", "South"}));

  // With no sort stated the report follows the items order, as Excel does for a field without sortType.
  ASSERT_EQ(fm_sheet_clear_pivot_field_items(wb.handle, 0, pivot_index, 0), 0);
  ASSERT_EQ(fm_sheet_add_pivot_field_item_by_cache_index(wb.handle, 0, pivot_index, 0, 1U, 1, ignored_index()), 0);
  ASSERT_EQ(fm_sheet_add_pivot_field_item_by_cache_index(wb.handle, 0, pivot_index, 0, 0U, 1, ignored_index()), 0);
  EXPECT_EQ(RowLabels(wb.handle, pivot_index), (std::vector<std::string>{"South", "North"}));
  EXPECT_EQ(SavedPivotXml(wb.handle).find("sortType"), std::string::npos);

  // A stated sort still wins over the items order.
  ASSERT_EQ(SetPivotFieldSort(wb.handle, 0, pivot_index, 0, FM_PIVOT_SORT_ORDER_ASCENDING, nullptr), 0);
  EXPECT_EQ(RowLabels(wb.handle, pivot_index), (std::vector<std::string>{"North", "South"}));
  ASSERT_EQ(fm_sheet_clear_pivot_field_items(wb.handle, 0, pivot_index, 0), 0);
  ASSERT_EQ(fm_sheet_add_pivot_field_item(wb.handle, 0, pivot_index, 0, "South", 1, ignored_index()), 0);
  ASSERT_EQ(fm_sheet_add_pivot_field_item(wb.handle, 0, pivot_index, 0, "North", 1, ignored_index()), 0);
  EXPECT_EQ(RowLabels(wb.handle, pivot_index), (std::vector<std::string>{"North", "South"}));
}

// Items are addressed by position, so a page selection, a show-as base item or a format over the cleared items would
// mean other items once the list is filled in another order.
TEST(FormulonCApiPivot, ClearingItemsDropsWhatAddressesThemByPosition) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::uint32_t cache_id = 0;
  std::size_t pivot_index = 0;
  ASSERT_EQ(BuildScratchPivot(wb.handle, &cache_id, &pivot_index), 0) << fm_get_last_error_message();
  formulon::pivot::PivotTable& table = *wb.handle->workbook().sheet(0).mutable_pivot_tables()[pivot_index];
  formulon::pivot::PivotPageField page;
  page.field_index = 0U;
  page.item_index = 1U;
  table.mutable_page_fields().push_back(page);
  formulon::pivot::PivotDataField& data_field = table.mutable_data_fields()[0];
  data_field.show_as = formulon::pivot::ShowValuesAs::PercentOf;
  data_field.show_as_base_field = 0U;
  data_field.show_as_base_item = 1U;
  formulon::pivot::PivotTableAreaReference reference;
  reference.field = 0U;
  formulon::pivot::PivotFormat whole_field;
  whole_field.area.references.push_back(reference);
  reference.items = {1U};
  formulon::pivot::PivotFormat one_item;
  one_item.area.references.push_back(reference);
  table.mutable_formats().push_back(whole_field);
  table.mutable_formats().push_back(one_item);

  ASSERT_EQ(fm_sheet_clear_pivot_field_items(wb.handle, 0, pivot_index, 0), 0) << fm_get_last_error_message();
  EXPECT_FALSE(table.page_fields()[0].item_index.has_value());
  EXPECT_EQ(table.data_fields()[0].show_as_base_field, 0U);
  EXPECT_FALSE(table.data_fields()[0].show_as_base_item.has_value());
  ASSERT_EQ(table.formats().size(), 1U);
  EXPECT_TRUE(table.formats()[0].area.references[0].items.empty());
}

TEST(FormulonCApiPivot, ListedItemsRefuseDuplicatesAndClearingAllowsACustomOrder) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::uint32_t cache_id = 0;
  std::size_t pivot_index = 0;
  ASSERT_EQ(BuildScratchPivot(wb.handle, &cache_id, &pivot_index), 0) << fm_get_last_error_message();
  // Region (field 0) joined the rows and lists North and South.
  auto count_items = [&]() {
    std::size_t count = 99;
    EXPECT_EQ(fm_sheet_get_pivot_field_item_count(wb.handle, 0, pivot_index, 0, &count), 0);
    return count;
  };
  ASSERT_EQ(count_items(), 2U);

  // A shared item the field already lists is refused and nothing changes.
  EXPECT_EQ(fm_sheet_add_pivot_field_item(wb.handle, 0, pivot_index, 0, "North", 1, ignored_index()),
            FM_STATUS_ALREADY_EXISTS);
  EXPECT_EQ(fm_sheet_add_pivot_field_item_by_cache_index(wb.handle, 0, pivot_index, 0, 1U, 1, ignored_index()),
            FM_STATUS_ALREADY_EXISTS);
  EXPECT_EQ(count_items(), 2U);

  // Clearing does not re-list; adding in the wanted order sets the order.
  ASSERT_EQ(fm_sheet_clear_pivot_field_items(wb.handle, 0, pivot_index, 0), 0);
  ASSERT_EQ(count_items(), 0U);
  ASSERT_EQ(fm_sheet_add_pivot_field_item(wb.handle, 0, pivot_index, 0, "South", 1, ignored_index()), 0);
  ASSERT_EQ(fm_sheet_add_pivot_field_item(wb.handle, 0, pivot_index, 0, "North", 1, ignored_index()), 0);
  ASSERT_EQ(count_items(), 2U);
  const std::uint32_t expected[] = {1U, 0U};
  for (std::size_t i = 0; i < 2U; ++i) {
    SCOPED_TRACE(i);
    fm_pivot_item_info_t item = FM_STRUCT_INIT(fm_pivot_item_info_t);
    ASSERT_EQ(fm_sheet_get_pivot_field_item_at(wb.handle, 0, pivot_index, 0, i, &item), 0);
    EXPECT_EQ(item.has_cache_index, 1);
    EXPECT_EQ(item.cache_index, expected[i]);
  }

  // A label that binds no shared item still appends.
  ASSERT_EQ(fm_sheet_add_pivot_field_item(wb.handle, 0, pivot_index, 0, "West", 1, ignored_index()), 0);
  EXPECT_EQ(count_items(), 3U);
}

TEST(FormulonCApiPivot, DateGroupRejectsBadArgumentsWithoutMutation) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::uint32_t cache_id = 0;
  std::size_t pivot_index = 0;
  std::size_t date_field = 0;
  BuildDatePivot(wb.handle, /*date1904=*/false, &cache_id, &pivot_index, &date_field);
  if (HasFatalFailure()) {
    return;
  }

  BufferGuard before;
  ASSERT_EQ(fm_workbook_save(wb.handle, FM_WORKBOOK_FORMAT_XLSX, &before.data, &before.len), 0)
      << fm_get_last_error_message();
  const std::vector<std::uint8_t> snapshot(before.data, before.data + before.len);
  const fm_status_t expected = static_cast<fm_status_t>(formulon::FormulonErrorCode::kInvalidArgument);
  const double jan1 = formulon::date_time::serial_from_ymd(2024, 1U, 1U);

  // No period, or a bit past the years.
  EXPECT_EQ(SetPivotFieldDateGroup(wb.handle, 0, pivot_index, date_field, 0U, FM_PIVOT_CALENDAR_GREGORIAN, 1,
                                   kAutoBound, kAutoBound),
            expected);
  EXPECT_EQ(SetPivotFieldDateGroup(wb.handle, 0, pivot_index, date_field, FM_PIVOT_PERIOD_YEARS | 128U,
                                   FM_PIVOT_CALENDAR_GREGORIAN, 1, kAutoBound, kAutoBound),
            expected);
  // A zero interval, and an interval with a period besides days.
  EXPECT_EQ(SetPivotFieldDateGroup(wb.handle, 0, pivot_index, date_field, FM_PIVOT_PERIOD_DAYS,
                                   FM_PIVOT_CALENDAR_GREGORIAN, /*interval_days=*/0, kAutoBound, kAutoBound),
            expected);
  EXPECT_EQ(SetPivotFieldDateGroup(wb.handle, 0, pivot_index, date_field, FM_PIVOT_PERIOD_DAYS | FM_PIVOT_PERIOD_MONTHS,
                                   FM_PIVOT_CALENDAR_GREGORIAN, /*interval_days=*/7, kAutoBound, kAutoBound),
            expected);
  // A start after the end, compared before flooring.
  EXPECT_EQ(SetPivotFieldDateGroup(wb.handle, 0, pivot_index, date_field, FM_PIVOT_PERIOD_DAYS,
                                   FM_PIVOT_CALENDAR_GREGORIAN, 7, jan1 + 1.0, jan1),
            expected);
  EXPECT_EQ(SetPivotFieldDateGroup(wb.handle, 0, pivot_index, date_field, FM_PIVOT_PERIOD_DAYS,
                                   FM_PIVOT_CALENDAR_GREGORIAN, 7, jan1 + 0.9, jan1 + 0.1),
            expected);
  BufferGuard after;
  ASSERT_EQ(fm_workbook_save(wb.handle, FM_WORKBOOK_FORMAT_XLSX, &after.data, &after.len), 0)
      << fm_get_last_error_message();
  EXPECT_EQ(std::vector<std::uint8_t>(after.data, after.data + after.len), snapshot);

  // A field holding anything but dates. The text joins the field's shared
  // items, so the refusal is checked against a save taken after the write.
  ASSERT_EQ(fm_workbook_set_pivot_cache_record_text(wb.handle, cache_id, 0, 0, "n/a"), 0)
      << fm_get_last_error_message();
  BufferGuard with_text;
  ASSERT_EQ(fm_workbook_save(wb.handle, FM_WORKBOOK_FORMAT_XLSX, &with_text.data, &with_text.len), 0)
      << fm_get_last_error_message();
  EXPECT_EQ(SetPivotFieldDateGroup(wb.handle, 0, pivot_index, date_field, FM_PIVOT_PERIOD_YEARS,
                                   FM_PIVOT_CALENDAR_GREGORIAN, 1, kAutoBound, kAutoBound),
            static_cast<fm_status_t>(formulon::FormulonErrorCode::kPreconditionFailed));
  BufferGuard refused;
  ASSERT_EQ(fm_workbook_save(wb.handle, FM_WORKBOOK_FORMAT_XLSX, &refused.data, &refused.len), 0)
      << fm_get_last_error_message();
  EXPECT_EQ(std::vector<std::uint8_t>(refused.data, refused.data + refused.len),
            std::vector<std::uint8_t>(with_text.data, with_text.data + with_text.len));
}

TEST(FormulonCApiPivot, DateGroupRejectsInvalidSerialBoundsWithoutMutation) {
  const fm_status_t expected = static_cast<fm_status_t>(formulon::FormulonErrorCode::kInvalidArgument);
  for (const bool date1904 : {false, true}) {
    WorkbookGuard wb;
    ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
    if (date1904) {
      wb.handle->workbook().set_date1904(true);
    }
    std::uint32_t cache_id = 0;
    std::size_t pivot_index = 0;
    std::size_t date_field = 0;
    BuildDatePivot(wb.handle, date1904, &cache_id, &pivot_index, &date_field);
    if (HasFatalFailure()) {
      return;
    }
    ASSERT_EQ(SetPivotFieldDateGroup(wb.handle, 0, pivot_index, date_field, FM_PIVOT_PERIOD_YEARS,
                                     FM_PIVOT_CALENDAR_GREGORIAN, 1, kAutoBound, kAutoBound),
              0)
        << fm_get_last_error_message();

    auto has_data_value = [&](fm_pivot_report_t* cells, double want) {
      for (const fm_pivot_cell_info_t& cell : CollectCells(cells)) {
        if (cell.kind == FM_PIVOT_CELL_KIND_DATA && cell.value.kind == FM_VALUE_KIND_NUMBER &&
            cell.value.u.number == want) {
          return true;
        }
      }
      return false;
    };
    {
      PivotCellsGuard projected;
      ASSERT_EQ(fm_sheet_get_pivot_layout(wb.handle, 0, pivot_index, &projected.handle), 0)
          << fm_get_last_error_message();
      EXPECT_TRUE(LayoutHasText(wb.handle, pivot_index, "2024"));
      EXPECT_TRUE(LayoutHasText(wb.handle, pivot_index, "2025"));
      EXPECT_TRUE(has_data_value(projected.handle, 400.0));
      EXPECT_TRUE(has_data_value(projected.handle, 600.0));
    }

    BufferGuard before;
    ASSERT_EQ(fm_workbook_save(wb.handle, FM_WORKBOOK_FORMAT_XLSX, &before.data, &before.len), 0)
        << fm_get_last_error_message();
    const std::vector<std::uint8_t> snapshot(before.data, before.data + before.len);
    const double last_valid = formulon::date_time::serial_from_ymd(9999, 12U, 31U, date1904);
    const double invalid[] = {
        -2.0,
        -0.1,
        std::numeric_limits<double>::infinity(),
        -std::numeric_limits<double>::infinity(),
        last_valid + 1.0,
        std::numeric_limits<double>::max(),
    };
    for (const double raw : invalid) {
      EXPECT_EQ(SetPivotFieldDateGroup(wb.handle, 0, pivot_index, date_field, FM_PIVOT_PERIOD_DAYS,
                                       FM_PIVOT_CALENDAR_GREGORIAN, 7, raw, 70.0),
                expected)
          << "invalid start=" << raw << " date1904=" << date1904;
      EXPECT_EQ(SetPivotFieldDateGroup(wb.handle, 0, pivot_index, date_field, FM_PIVOT_PERIOD_DAYS,
                                       FM_PIVOT_CALENDAR_GREGORIAN, 7, 0.0, raw),
                expected)
          << "invalid end=" << raw << " date1904=" << date1904;
    }

    // Force the memoised result through the cache mutation path before
    // re-evaluating. The successful no-op write also proves the rejected
    // setters did not leave the field in an invalid state.
    ASSERT_EQ(fm_workbook_set_pivot_cache_record_number(wb.handle, cache_id, 0, 1, 100.0), 0)
        << fm_get_last_error_message();
    {
      PivotCellsGuard projected;
      ASSERT_EQ(fm_sheet_get_pivot_layout(wb.handle, 0, pivot_index, &projected.handle), 0)
          << fm_get_last_error_message();
      EXPECT_TRUE(LayoutHasText(wb.handle, pivot_index, "2024"));
      EXPECT_TRUE(LayoutHasText(wb.handle, pivot_index, "2025"));
      EXPECT_TRUE(has_data_value(projected.handle, 400.0));
      EXPECT_TRUE(has_data_value(projected.handle, 600.0));
    }

    BufferGuard after;
    ASSERT_EQ(fm_workbook_save(wb.handle, FM_WORKBOOK_FORMAT_XLSX, &after.data, &after.len), 0)
        << fm_get_last_error_message();
    EXPECT_EQ(std::vector<std::uint8_t>(after.data, after.data + after.len), snapshot);
  }
}

TEST(FormulonCApiPivot, StructEnumMutatorsRejectRawValuesWithoutMutation) {
  // The struct-taking twins of the scalar mutators above must enforce the
  // same domains. Without that, an out-of-domain `axis` collapses onto
  // `PivotAxis::Row` and an out-of-domain `show_as` onto `Normal`, and
  // the call reports success on a pivot that means something else.
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::uint32_t cache_id = 0;
  std::size_t pivot_index = 0;
  ASSERT_EQ(BuildScratchPivot(wb.handle, &cache_id, &pivot_index), 0) << fm_get_last_error_message();

  BufferGuard before;
  ASSERT_EQ(fm_workbook_save(wb.handle, FM_WORKBOOK_FORMAT_XLSX, &before.data, &before.len), 0)
      << fm_get_last_error_message();
  const std::vector<std::uint8_t> snapshot(before.data, before.data + before.len);
  const fm_status_t expected = static_cast<fm_status_t>(formulon::FormulonErrorCode::kInvalidArgument);

  EXPECT_EQ(fm_sheet_set_pivot_field_axis(wb.handle, 0, pivot_index, 0, 99), expected);

  fm_pivot_data_field_t df_spec = FM_STRUCT_INIT(fm_pivot_data_field_t);
  df_spec.name = "Total";
  df_spec.field_index = 1;
  SetRawEnum(&df_spec.aggregation, 99);
  std::size_t df_index = 99U;
  EXPECT_EQ(fm_sheet_add_pivot_data_field(wb.handle, 0, pivot_index, &df_spec, &df_index), expected);
  EXPECT_EQ(fm_sheet_set_pivot_data_field(wb.handle, 0, pivot_index, 0, &df_spec), expected);

  df_spec.aggregation = FM_PIVOT_AGGREGATION_SUM;
  SetRawEnum(&df_spec.show_as, 99);
  EXPECT_EQ(fm_sheet_add_pivot_data_field(wb.handle, 0, pivot_index, &df_spec, &df_index), expected);
  EXPECT_EQ(fm_sheet_set_pivot_data_field(wb.handle, 0, pivot_index, 0, &df_spec), expected);

  BufferGuard after;
  ASSERT_EQ(fm_workbook_save(wb.handle, FM_WORKBOOK_FORMAT_XLSX, &after.data, &after.len), 0)
      << fm_get_last_error_message();
  EXPECT_EQ(std::vector<std::uint8_t>(after.data, after.data + after.len), snapshot);
}

TEST(FormulonCApiPivot, PivotProjectionUsesWorkbookLocaleAndReportLayout) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  ASSERT_EQ(fm_workbook_set_profile_id(wb.handle, "win-365-ja_JP"), 0);
  std::uint32_t cache_id = 0;
  std::size_t pivot_index = 0;
  ASSERT_EQ(BuildScratchPivot(wb.handle, &cache_id, &pivot_index), 0) << fm_get_last_error_message();

  ASSERT_EQ(fm_sheet_set_pivot_report_layout(wb.handle, 0, pivot_index, FM_PIVOT_REPORT_LAYOUT_TABULAR), 0);

  PivotCellsGuard projected;
  ASSERT_EQ(fm_sheet_get_pivot_layout(wb.handle, 0, pivot_index, &projected.handle), 0) << fm_get_last_error_message();
  std::uint32_t top = 0;
  std::uint32_t left = 0;
  std::uint32_t rows = 0;
  std::uint32_t cols = 0;
  ASSERT_EQ(PivotLayoutExtent(projected.handle, &top, &left, &rows, &cols), 0);
  EXPECT_EQ(cols, 2U);  // Tabular exposes its two row-field columns.

  bool saw_japanese_total = false;
  const std::size_t cell_count = count_of(fm_pivot_report_get_cell_count, projected.handle);
  for (std::size_t i = 0; i < cell_count; ++i) {
    fm_pivot_cell_info_t cell = FM_STRUCT_INIT(fm_pivot_cell_info_t);
    ASSERT_EQ(fm_pivot_report_get_cell_at(projected.handle, i, &cell), 0);
    if (cell.value.kind == FM_VALUE_KIND_TEXT && cell.value.u.text != nullptr &&
        std::string_view(cell.value.u.text) == "総計") {
      saw_japanese_total = true;
    }
  }
  EXPECT_TRUE(saw_japanese_total);
}

TEST(FormulonCApiPivot, PivotCacheErrorSettersRejectInvalidErrorCodes) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::uint32_t cache_id = 0;
  std::size_t pivot_index = 0;
  ASSERT_EQ(BuildScratchPivot(wb.handle, &cache_id, &pivot_index), 0) << fm_get_last_error_message();

  EXPECT_EQ(fm_workbook_add_pivot_cache_field_shared_item_error(wb.handle, cache_id, 0, -1, ignored_index()),
            static_cast<fm_status_t>(formulon::FormulonErrorCode::kInvalidArgument));
  EXPECT_EQ(fm_workbook_add_pivot_cache_field_shared_item_error(wb.handle, cache_id, 0, 999, ignored_index()),
            static_cast<fm_status_t>(formulon::FormulonErrorCode::kInvalidArgument));
  EXPECT_EQ(fm_workbook_set_pivot_cache_record_error(wb.handle, cache_id, 0, 1, -1),
            static_cast<fm_status_t>(formulon::FormulonErrorCode::kInvalidArgument));
  EXPECT_EQ(fm_workbook_set_pivot_cache_record_error(wb.handle, cache_id, 0, 1, 999),
            static_cast<fm_status_t>(formulon::FormulonErrorCode::kInvalidArgument));
}

TEST(FormulonCApiPivot, PivotCacheRecordSettersRejectOutOfRangeFieldIndex) {
  // BuildScratchPivot declares two cache fields (Region=0, Amount=1), so
  // field_index 2 is the first out-of-range value. A large / wrapping field_index
  // must be rejected before `grow_record_cells` resizes `field_index + 1`
  // cells — otherwise SIZE_MAX wraps to 0 and the subsequent cell write lands
  // out of bounds.
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::uint32_t cache_id = 0;
  std::size_t pivot_index = 0;
  ASSERT_EQ(BuildScratchPivot(wb.handle, &cache_id, &pivot_index), 0) << fm_get_last_error_message();

  const std::size_t kFieldCount = 2;
  const std::size_t kMax = static_cast<std::size_t>(-1);

  // In-range write still succeeds (guards against an over-tight bound).
  EXPECT_EQ(fm_workbook_set_pivot_cache_record_number(wb.handle, cache_id, 0, kFieldCount - 1, 1.0), 0);

  // field_index == field_count and beyond are rejected on every setter.
  EXPECT_EQ(fm_workbook_set_pivot_cache_record_number(wb.handle, cache_id, 0, kFieldCount, 1.0),
            FM_STATUS_INDEX_OUT_OF_RANGE);
  EXPECT_EQ(fm_workbook_set_pivot_cache_record_number(wb.handle, cache_id, 0, kMax, 1.0), FM_STATUS_INDEX_OUT_OF_RANGE);
  EXPECT_EQ(fm_workbook_set_pivot_cache_record_text(wb.handle, cache_id, 0, kMax, "x"), FM_STATUS_INDEX_OUT_OF_RANGE);
  EXPECT_EQ(fm_workbook_set_pivot_cache_record_bool(wb.handle, cache_id, 0, kMax, 1), FM_STATUS_INDEX_OUT_OF_RANGE);
  EXPECT_EQ(fm_workbook_set_pivot_cache_record_blank(wb.handle, cache_id, 0, kMax), FM_STATUS_INDEX_OUT_OF_RANGE);
  EXPECT_EQ(fm_workbook_set_pivot_cache_record_error(wb.handle, cache_id, 0, kMax, 0), FM_STATUS_INDEX_OUT_OF_RANGE);
}

TEST(FormulonCApiPivot, FieldAxisKeepsRowAndColumnOrdersInStep) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  ASSERT_EQ(fm_workbook_set_profile_id(wb.handle, "win-365-ja_JP"), 0);
  std::uint32_t cache_id = 0;
  std::size_t pivot_index = 0;
  ASSERT_EQ(BuildScratchPivot(wb.handle, &cache_id, &pivot_index), 0) << fm_get_last_error_message();
  const std::string kRegionRows = "<rowFields count=\"1\"><field x=\"0\"/></rowFields>";
  const std::string kRegionCols = "<colFields count=\"1\"><field x=\"0\"/></colFields>";
  // The helper adds Region on the row axis and then restates the same order.
  std::string xml = SavedPivotXml(wb.handle);
  EXPECT_NE(xml.find(kRegionRows), std::string::npos) << xml;

  // A field added on the row axis is placed without an explicit order.
  ASSERT_EQ(fm_sheet_clear_pivot_fields(wb.handle, 0, pivot_index), 0);
  const std::size_t region = 0;
  const std::size_t amount = 1;
  ASSERT_EQ(fm_sheet_set_pivot_field_axis(wb.handle, 0, pivot_index, region, FM_PIVOT_AXIS_ROW), 0)
      << fm_get_last_error_message();
  ASSERT_EQ(SetPivotFieldSubtotalTop(wb.handle, 0, pivot_index, region, 1), 0) << fm_get_last_error_message();
  ASSERT_EQ(fm_sheet_set_pivot_field_axis(wb.handle, 0, pivot_index, amount, FM_PIVOT_AXIS_VALUE), 0)
      << fm_get_last_error_message();
  fm_pivot_data_field_t sum = FM_STRUCT_INIT(fm_pivot_data_field_t);
  sum.name = "Sum of Amount";
  sum.field_index = static_cast<std::uint32_t>(amount);
  sum.aggregation = FM_PIVOT_AGGREGATION_SUM;
  ASSERT_EQ(fm_sheet_add_pivot_data_field(wb.handle, 0, pivot_index, &sum, ignored_index()), 0)
      << fm_get_last_error_message();
  EXPECT_EQ(RowLabels(wb.handle, pivot_index), (std::vector<std::string>{"North", "South"}));

  // Moving the field, twice, lists it once in the new order only.
  ASSERT_EQ(fm_sheet_set_pivot_field_axis(wb.handle, 0, pivot_index, region, FM_PIVOT_AXIS_COLUMN), 0);
  ASSERT_EQ(fm_sheet_set_pivot_field_axis(wb.handle, 0, pivot_index, region, FM_PIVOT_AXIS_COLUMN), 0);
  xml = SavedPivotXml(wb.handle);
  EXPECT_EQ(xml.find("<rowFields"), std::string::npos) << xml;
  EXPECT_NE(xml.find(kRegionCols), std::string::npos) << xml;

  // Off both axes, then back onto the rows.
  ASSERT_EQ(fm_sheet_set_pivot_field_axis(wb.handle, 0, pivot_index, region, FM_PIVOT_AXIS_VALUE), 0);
  xml = SavedPivotXml(wb.handle);
  EXPECT_EQ(xml.find("<rowFields"), std::string::npos) << xml;
  EXPECT_EQ(xml.find("<colFields"), std::string::npos) << xml;
  ASSERT_EQ(fm_sheet_set_pivot_field_axis(wb.handle, 0, pivot_index, region, FM_PIVOT_AXIS_ROW), 0);
  EXPECT_NE(SavedPivotXml(wb.handle).find(kRegionRows), std::string::npos);

  // Setting an order moves its fields onto that axis and drops the rest.
  const auto region_index = static_cast<std::uint32_t>(region);
  ASSERT_EQ(fm_sheet_set_pivot_column_field_order(wb.handle, 0, pivot_index, &region_index, 1U), 0);
  xml = SavedPivotXml(wb.handle);
  EXPECT_EQ(xml.find("<rowFields"), std::string::npos) << xml;
  EXPECT_NE(xml.find(kRegionCols), std::string::npos) << xml;
  ASSERT_EQ(fm_sheet_set_pivot_column_field_order(wb.handle, 0, pivot_index, nullptr, 0U), 0);
  xml = SavedPivotXml(wb.handle);
  EXPECT_EQ(xml.find("<colFields"), std::string::npos) << xml;
  EXPECT_EQ(xml.find("axis=\"axisCol\""), std::string::npos) << xml;

  const std::uint32_t twice[] = {region_index, region_index};
  EXPECT_EQ(fm_sheet_set_pivot_row_field_order(wb.handle, 0, pivot_index, twice, 2U),
            static_cast<fm_status_t>(formulon::FormulonErrorCode::kInvalidArgument));
  EXPECT_EQ(SavedPivotXml(wb.handle).find("<rowFields"), std::string::npos);
}

// ---------------------------------------------------------------------------
// Date cache items
// ---------------------------------------------------------------------------

namespace {

constexpr fm_status_t kInvalidArgumentStatus = static_cast<fm_status_t>(formulon::FormulonErrorCode::kInvalidArgument);
constexpr fm_status_t kNullPointerStatus = static_cast<fm_status_t>(formulon::FormulonErrorCode::kBindingNullPointer);

// A cache of "When" (row axis) and "Amt" (value axis) with one pivot, so it saves.
void BuildDatePivot(fm_workbook_t* wb, std::uint32_t* out_cache_id) {
  ASSERT_EQ(fm_workbook_add_pivot_cache(wb, 0, out_cache_id), 0) << fm_get_last_error_message();
  ASSERT_EQ(SetPivotCacheWorksheetSource(wb, *out_cache_id, 1, "A1:B5", "Sheet1", nullptr), 0);
  for (const char* name : {"When", "Amt"}) {
    std::size_t idx = 99;
    ASSERT_EQ(fm_workbook_add_pivot_cache_field(wb, *out_cache_id, name, &idx), 0) << fm_get_last_error_message();
  }
  std::size_t pivot = 99;
  ASSERT_EQ(AddPivot(wb, 0, "PT", *out_cache_id, 0U, 3U, &pivot), 0) << fm_get_last_error_message();
  const fm_pivot_axis_t axes[] = {FM_PIVOT_AXIS_ROW, FM_PIVOT_AXIS_VALUE};
  for (std::size_t i = 0; i < 2; ++i) {
    ASSERT_EQ(fm_sheet_set_pivot_field_axis(wb, 0, pivot, i, axes[i]), 0) << fm_get_last_error_message();
    ASSERT_EQ(SetPivotFieldSubtotalTop(wb, 0, pivot, i, 0), 0) << fm_get_last_error_message();
  }
  const std::uint32_t rows[] = {0U};
  ASSERT_EQ(fm_sheet_set_pivot_row_field_order(wb, 0, pivot, rows, 1U), 0);
  fm_pivot_data_field_t df = FM_STRUCT_INIT(fm_pivot_data_field_t);
  df.name = "Sum of Amt";
  df.field_index = 1U;
  df.aggregation = FM_PIVOT_AGGREGATION_SUM;
  df.number_format = "";
  df.show_as = FM_PIVOT_SHOW_VALUES_AS_NORMAL;
  df.has_show_as_base_field = 0;
  df.has_show_as_base_item = 0;
  std::size_t df_index = 99;
  ASSERT_EQ(fm_sheet_add_pivot_data_field(wb, 0, pivot, &df, &df_index), 0) << fm_get_last_error_message();
}

std::string SavedCachePart(fm_workbook_t* wb, const char* path) {
  BufferGuard saved;
  EXPECT_EQ(fm_workbook_save(wb, FM_WORKBOOK_FORMAT_XLSX, &saved.data, &saved.len), 0) << fm_get_last_error_message();
  return ExtractZipEntry(std::vector<std::uint8_t>(saved.data, saved.data + saved.len), path);
}

}  // namespace

TEST(FormulonCApiPivot, PivotCacheDateSharedItemsReadBackAsDates) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::uint32_t cache_id = 0;
  BuildDatePivot(wb.handle, &cache_id);

  // A plain number before the date, one after it, and a text item.
  ASSERT_EQ(fm_workbook_add_pivot_cache_field_shared_item_number(wb.handle, cache_id, 0, 45292.0, ignored_index()), 0);
  ASSERT_EQ(fm_workbook_add_pivot_cache_field_shared_item_date(wb.handle, cache_id, 0, 45292.5, ignored_index()), 0)
      << fm_get_last_error_message();
  ASSERT_EQ(fm_workbook_add_pivot_cache_field_shared_item_number(wb.handle, cache_id, 0, 45293.0, ignored_index()), 0);
  ASSERT_EQ(fm_workbook_add_pivot_cache_field_shared_item_text(wb.handle, cache_id, 0, "x", ignored_index()), 0);

  const std::int32_t expected[] = {0, 1, 0, 0};
  for (std::size_t i = 0; i < 4; ++i) {
    std::int32_t is_date = -1;
    ASSERT_EQ(fm_workbook_is_pivot_cache_field_shared_item_date(wb.handle, cache_id, 0, i, &is_date), 0)
        << fm_get_last_error_message();
    EXPECT_EQ(is_date, expected[i]) << i;
  }
  fm_value_t v{};
  ASSERT_EQ(fm_workbook_get_pivot_cache_field_shared_item_value(wb.handle, cache_id, 0, 1, &v), 0);
  ASSERT_EQ(v.kind, FM_VALUE_KIND_NUMBER);
  EXPECT_EQ(v.u.number, 45292.5);

  std::int32_t is_date = -1;
  EXPECT_EQ(fm_workbook_is_pivot_cache_field_shared_item_date(wb.handle, cache_id, 0, 4, &is_date),
            FM_STATUS_INDEX_OUT_OF_RANGE);
  EXPECT_EQ(fm_workbook_is_pivot_cache_field_shared_item_date(wb.handle, cache_id, 9, 0, &is_date),
            FM_STATUS_INDEX_OUT_OF_RANGE);
  EXPECT_EQ(fm_workbook_is_pivot_cache_field_shared_item_date(wb.handle, 9999U, 0, 0, &is_date), FM_STATUS_NOT_FOUND);
  EXPECT_EQ(fm_workbook_is_pivot_cache_field_shared_item_date(wb.handle, cache_id, 0, 0, nullptr), kNullPointerStatus);
  EXPECT_EQ(fm_workbook_is_pivot_cache_field_shared_item_date(nullptr, cache_id, 0, 0, &is_date), kNullPointerStatus);
  EXPECT_EQ(fm_workbook_add_pivot_cache_field_shared_item_date(nullptr, cache_id, 0, 45292.0, ignored_index()),
            kNullPointerStatus);
  EXPECT_EQ(fm_workbook_add_pivot_cache_field_shared_item_date(wb.handle, cache_id, 9, 45292.0, ignored_index()),
            FM_STATUS_INDEX_OUT_OF_RANGE);
  EXPECT_EQ(fm_workbook_add_pivot_cache_field_shared_item_date(wb.handle, 9999U, 0, 45292.0, ignored_index()),
            FM_STATUS_NOT_FOUND);
  EXPECT_EQ(fm_workbook_set_pivot_cache_record_date(nullptr, cache_id, 0, 0, 45292.0), kNullPointerStatus);
  EXPECT_EQ(fm_workbook_set_pivot_cache_record_date(wb.handle, cache_id, 0, 0, 45292.0), FM_STATUS_INDEX_OUT_OF_RANGE);
  size_t record = 0;
  ASSERT_EQ(fm_workbook_add_pivot_cache_record(wb.handle, cache_id, &record), 0);
  EXPECT_EQ(fm_workbook_set_pivot_cache_record_date(wb.handle, cache_id, record, 9, 45292.0),
            FM_STATUS_INDEX_OUT_OF_RANGE);
  EXPECT_EQ(fm_workbook_set_pivot_cache_record_date(wb.handle, cache_id, record + 1, 0, 45292.0),
            FM_STATUS_INDEX_OUT_OF_RANGE);
  size_t count = 0;
  ASSERT_EQ(fm_workbook_get_pivot_cache_field_shared_item_count(wb.handle, cache_id, 0, &count), 0);
  EXPECT_EQ(count, 4U);
}

TEST(FormulonCApiPivot, PivotCacheDateSerialBoundsAreValidated) {
  struct System {
    int32_t date1904;
    double last_day;       // largest accepted floor
    double just_past_end;  // smallest rejected value
    bool has_sixty;
  };
  const System systems[] = {{0, 2958465.99, 2958466.0, true}, {1, 2957003.5, 2957004.0, false}};
  for (const System& sys : systems) {
    SCOPED_TRACE(sys.date1904);
    WorkbookGuard wb;
    ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
    ASSERT_EQ(fm_workbook_set_date1904(wb.handle, sys.date1904), 0);
    std::uint32_t cache_id = 0;
    BuildDatePivot(wb.handle, &cache_id);
    size_t record = 0;
    ASSERT_EQ(fm_workbook_add_pivot_cache_record(wb.handle, cache_id, &record), 0);
    ASSERT_EQ(fm_workbook_set_pivot_cache_record_number(wb.handle, cache_id, record, 0, 7.0), 0);

    const double bad[] = {std::numeric_limits<double>::quiet_NaN(),
                          std::numeric_limits<double>::infinity(),
                          -std::numeric_limits<double>::infinity(),
                          -1.0,
                          -0.5,
                          sys.just_past_end,
                          sys.just_past_end + 1.0};
    for (const double serial : bad) {
      SCOPED_TRACE(serial);
      EXPECT_EQ(fm_workbook_add_pivot_cache_field_shared_item_date(wb.handle, cache_id, 0, serial, ignored_index()),
                kInvalidArgumentStatus);
      EXPECT_EQ(fm_workbook_set_pivot_cache_record_date(wb.handle, cache_id, record, 0, serial),
                kInvalidArgumentStatus);
    }
    // Nothing was mutated by the rejections.
    size_t count = 99;
    ASSERT_EQ(fm_workbook_get_pivot_cache_field_shared_item_count(wb.handle, cache_id, 0, &count), 0);
    EXPECT_EQ(count, 0U);
    // The axis field's items are derived at save, so the 7 shows up in the definition.
    const std::string def = SavedCachePart(wb.handle, "xl/pivotCache/pivotCacheDefinition1.xml");
    const std::string records = SavedCachePart(wb.handle, "xl/pivotCache/pivotCacheRecords1.xml");
    EXPECT_NE(def.find("<n v=\"7\"/>"), std::string::npos) << def;
    EXPECT_EQ(def.find("<d "), std::string::npos) << def;
    EXPECT_EQ(records.find("<d "), std::string::npos) << records;

    std::vector<double> good = {0.0, -0.0, 0.5, 1.0, 59.0, 61.0, sys.last_day};
    if (sys.has_sixty) {
      good.push_back(60.0);
    }
    for (const double serial : good) {
      SCOPED_TRACE(serial);
      // -0 is the same date as 0, so the field already holds it.
      const int added_status = std::signbit(serial) ? FM_STATUS_ALREADY_EXISTS : 0;
      EXPECT_EQ(fm_workbook_add_pivot_cache_field_shared_item_date(wb.handle, cache_id, 0, serial, ignored_index()),
                added_status)
          << fm_get_last_error_message();
      EXPECT_EQ(fm_workbook_set_pivot_cache_record_date(wb.handle, cache_id, record, 0, serial), 0)
          << fm_get_last_error_message();
    }
    ASSERT_EQ(fm_workbook_get_pivot_cache_field_shared_item_count(wb.handle, cache_id, 0, &count), 0);
    EXPECT_EQ(count, good.size() - 1U);
  }
}

TEST(FormulonCApiPivot, PivotCacheRecordDateOnSharedFieldIsInline) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::uint32_t cache_id = 0;
  BuildDatePivot(wb.handle, &cache_id);

  // Record 0 carries the date before the field has any shared item.
  size_t r0 = 0;
  size_t r1 = 0;
  size_t r2 = 0;
  ASSERT_EQ(fm_workbook_add_pivot_cache_record(wb.handle, cache_id, &r0), 0);
  ASSERT_EQ(fm_workbook_set_pivot_cache_record_date(wb.handle, cache_id, r0, 0, 45292.0), 0)
      << fm_get_last_error_message();
  ASSERT_EQ(fm_workbook_set_pivot_cache_record_number(wb.handle, cache_id, r0, 1, 1.0), 0);
  ASSERT_EQ(fm_workbook_add_pivot_cache_field_shared_item_number(wb.handle, cache_id, 0, 10.0, ignored_index()), 0);
  ASSERT_EQ(fm_workbook_add_pivot_cache_field_shared_item_number(wb.handle, cache_id, 0, 20.0, ignored_index()), 0);
  // Record 1 indexes a shared item; record 2 sets a date after the items exist.
  ASSERT_EQ(fm_workbook_add_pivot_cache_record(wb.handle, cache_id, &r1), 0);
  ASSERT_EQ(fm_workbook_set_pivot_cache_record_number(wb.handle, cache_id, r1, 0, 1.0), 0);
  ASSERT_EQ(fm_workbook_set_pivot_cache_record_number(wb.handle, cache_id, r1, 1, 2.0), 0);
  ASSERT_EQ(fm_workbook_add_pivot_cache_record(wb.handle, cache_id, &r2), 0);
  ASSERT_EQ(fm_workbook_set_pivot_cache_record_number(wb.handle, cache_id, r2, 0, 0.0), 0);
  ASSERT_EQ(fm_workbook_set_pivot_cache_record_date(wb.handle, cache_id, r2, 0, 45296.0), 0);
  ASSERT_EQ(fm_workbook_set_pivot_cache_record_number(wb.handle, cache_id, r2, 1, 3.0), 0);

  const std::string records = SavedCachePart(wb.handle, "xl/pivotCache/pivotCacheRecords1.xml");
  EXPECT_NE(records.find("<r><d v=\"2024-01-01T00:00:00\"/><n v=\"1\"/></r>"), std::string::npos) << records;
  EXPECT_NE(records.find("<r><x v=\"1\"/><n v=\"2\"/></r>"), std::string::npos) << records;
  EXPECT_NE(records.find("<r><d v=\"2024-01-05T00:00:00\"/><n v=\"3\"/></r>"), std::string::npos) << records;
}

TEST(FormulonCApiPivot, PivotCacheDateItemsSaveWithExcelHints) {
  {
    WorkbookGuard wb;
    ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
    std::uint32_t cache_id = 0;
    BuildDatePivot(wb.handle, &cache_id);
    for (const double serial : {45300.0, 45292.0, 45296.0}) {
      ASSERT_EQ(fm_workbook_add_pivot_cache_field_shared_item_date(wb.handle, cache_id, 0, serial, ignored_index()), 0);
    }
    const std::string def = SavedCachePart(wb.handle, "xl/pivotCache/pivotCacheDefinition1.xml");
    EXPECT_NE(def.find("<sharedItems containsSemiMixedTypes=\"0\" containsNonDate=\"0\" containsDate=\"1\" "
                       "containsString=\"0\" minDate=\"2024-01-01T00:00:00\" maxDate=\"2024-01-10T00:00:00\" "
                       "count=\"3\"><d v=\"2024-01-09T00:00:00\"/><d v=\"2024-01-01T00:00:00\"/>"
                       "<d v=\"2024-01-05T00:00:00\"/></sharedItems>"),
              std::string::npos)
        << def;
  }
  {
    // Dates beside plain numbers: no date bounds, and the field is mixed.
    WorkbookGuard wb;
    ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
    std::uint32_t cache_id = 0;
    BuildDatePivot(wb.handle, &cache_id);
    ASSERT_EQ(fm_workbook_add_pivot_cache_field_shared_item_date(wb.handle, cache_id, 0, 45292.0, ignored_index()), 0);
    ASSERT_EQ(fm_workbook_add_pivot_cache_field_shared_item_number(wb.handle, cache_id, 0, 2.5, ignored_index()), 0);
    const std::string def = SavedCachePart(wb.handle, "xl/pivotCache/pivotCacheDefinition1.xml");
    EXPECT_NE(def.find("<sharedItems containsSemiMixedTypes=\"0\" containsDate=\"1\" containsString=\"0\" "
                       "containsMixedTypes=\"1\" count=\"2\"><d v=\"2024-01-01T00:00:00\"/><n v=\"2.5\"/>"),
              std::string::npos)
        << def;
  }
}

TEST(FormulonCApiPivot, SetFieldSubtotalFunctionsReplacesTheSet) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::uint32_t cache_id = 0;
  std::size_t pivot_index = 0;
  ASSERT_EQ(BuildScratchPivot(wb.handle, &cache_id, &pivot_index), 0) << fm_get_last_error_message();

  const std::int32_t sum_count[] = {FM_PIVOT_AGGREGATION_SUM, FM_PIVOT_AGGREGATION_COUNT};
  ASSERT_EQ(fm_sheet_set_pivot_field_subtotal_functions(wb.handle, 0, pivot_index, 0, sum_count, 2), 0)
      << fm_get_last_error_message();
  fm_pivot_field_info_t info = FM_STRUCT_INIT(fm_pivot_field_info_t);
  ASSERT_EQ(fm_sheet_get_pivot_field_at(wb.handle, 0, pivot_index, 0, &info), 0);
  EXPECT_EQ(info.subtotal_functions, (1U << FM_PIVOT_AGGREGATION_SUM) | (1U << FM_PIVOT_AGGREGATION_COUNT));

  const std::int32_t max_only[] = {FM_PIVOT_AGGREGATION_MAX};
  ASSERT_EQ(fm_sheet_set_pivot_field_subtotal_functions(wb.handle, 0, pivot_index, 0, max_only, 1), 0);
  ASSERT_EQ(fm_sheet_get_pivot_field_at(wb.handle, 0, pivot_index, 0, &info), 0);
  EXPECT_EQ(info.subtotal_functions, 1U << FM_PIVOT_AGGREGATION_MAX);

  // A duplicate is refused and leaves the set as it was.
  const std::int32_t twice[] = {FM_PIVOT_AGGREGATION_SUM, FM_PIVOT_AGGREGATION_SUM};
  EXPECT_EQ(fm_sheet_set_pivot_field_subtotal_functions(wb.handle, 0, pivot_index, 0, twice, 2),
            FM_STATUS_INVALID_ARGUMENT);
  ASSERT_EQ(fm_sheet_get_pivot_field_at(wb.handle, 0, pivot_index, 0, &info), 0);
  EXPECT_EQ(info.subtotal_functions, 1U << FM_PIVOT_AGGREGATION_MAX);

  ASSERT_EQ(fm_sheet_set_pivot_field_subtotal_functions(wb.handle, 0, pivot_index, 0, nullptr, 0), 0);
  ASSERT_EQ(fm_sheet_get_pivot_field_at(wb.handle, 0, pivot_index, 0, &info), 0);
  EXPECT_EQ(info.subtotal_functions, 0U);
}

TEST(FormulonCApiPivot, CacheRecordValueReadsWhatTheSettersWrite) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::uint32_t cache_id = 0;
  std::size_t pivot_index = 0;
  ASSERT_EQ(BuildScratchPivot(wb.handle, &cache_id, &pivot_index), 0) << fm_get_last_error_message();

  fm_value_t value{};
  // Region lists its items, so the number written is a position and reads as the item there.
  ASSERT_EQ(fm_workbook_get_pivot_cache_record_value(wb.handle, cache_id, 1, 0, &value), 0);
  ASSERT_EQ(value.kind, FM_VALUE_KIND_TEXT);
  EXPECT_STREQ(value.u.text, "South");
  ASSERT_EQ(fm_workbook_set_pivot_cache_record_text(wb.handle, cache_id, 1, 0, "North"), 0);
  ASSERT_EQ(fm_workbook_get_pivot_cache_record_value(wb.handle, cache_id, 1, 0, &value), 0);
  ASSERT_EQ(value.kind, FM_VALUE_KIND_TEXT);
  EXPECT_STREQ(value.u.text, "North");
  ASSERT_EQ(fm_workbook_get_pivot_cache_record_value(wb.handle, cache_id, 0, 1, &value), 0);
  ASSERT_EQ(value.kind, FM_VALUE_KIND_NUMBER);
  EXPECT_EQ(value.u.number, 100.0);

  ASSERT_EQ(fm_workbook_set_pivot_cache_record_number(wb.handle, cache_id, 0, 1, 42.0), 0);
  ASSERT_EQ(fm_workbook_get_pivot_cache_record_value(wb.handle, cache_id, 0, 1, &value), 0);
  EXPECT_EQ(value.u.number, 42.0);
  ASSERT_EQ(fm_workbook_set_pivot_cache_record_bool(wb.handle, cache_id, 0, 1, 1), 0);
  ASSERT_EQ(fm_workbook_get_pivot_cache_record_value(wb.handle, cache_id, 0, 1, &value), 0);
  EXPECT_EQ(value.kind, FM_VALUE_KIND_BOOL);
  ASSERT_EQ(fm_workbook_set_pivot_cache_record_blank(wb.handle, cache_id, 0, 1), 0);
  ASSERT_EQ(fm_workbook_get_pivot_cache_record_value(wb.handle, cache_id, 0, 1, &value), 0);
  EXPECT_EQ(value.kind, FM_VALUE_KIND_BLANK);

  EXPECT_EQ(fm_workbook_get_pivot_cache_record_value(wb.handle, cache_id, 4, 0, &value), FM_STATUS_INDEX_OUT_OF_RANGE);
  EXPECT_EQ(fm_workbook_get_pivot_cache_record_value(wb.handle, cache_id, 0, 2, &value), FM_STATUS_INDEX_OUT_OF_RANGE);
}

// A record cell reads as the report reads it: the item at its position, Blank where no item is.
TEST(FormulonCApiPivot, CacheRecordPositionsReadAsTheItemsTheyName) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::uint32_t cache_id = 0;
  ASSERT_EQ(fm_workbook_add_pivot_cache(wb.handle, 0, &cache_id), 0);
  ASSERT_EQ(fm_workbook_add_pivot_cache_field(wb.handle, cache_id, "When", ignored_index()), 0);
  ASSERT_EQ(fm_workbook_add_pivot_cache_field_shared_item_text(wb.handle, cache_id, 0, "none", ignored_index()), 0);
  ASSERT_EQ(fm_workbook_add_pivot_cache_field_shared_item_date(wb.handle, cache_id, 0, 45658.0, ignored_index()), 0);
  ASSERT_EQ(fm_workbook_add_pivot_cache_record(wb.handle, cache_id, ignored_index()), 0);
  fm_value_t value{};
  std::int32_t is_date = 9;
  const auto read = [&] {
    EXPECT_EQ(fm_workbook_get_pivot_cache_record_value(wb.handle, cache_id, 0, 0, &value), 0);
    EXPECT_EQ(fm_workbook_is_pivot_cache_record_value_date(wb.handle, cache_id, 0, 0, &is_date), 0);
  };
  ASSERT_EQ(fm_workbook_set_pivot_cache_record_number(wb.handle, cache_id, 0, 0, 1.0), 0);
  read();
  ASSERT_EQ(value.kind, FM_VALUE_KIND_NUMBER);
  EXPECT_EQ(value.u.number, 45658.0);
  EXPECT_EQ(is_date, 1);
  for (const double position : {2.0, 4294967295.0}) {
    SCOPED_TRACE(position);
    ASSERT_EQ(fm_workbook_set_pivot_cache_record_number(wb.handle, cache_id, 0, 0, position), 0);
    read();
    EXPECT_EQ(value.kind, FM_VALUE_KIND_BLANK);
    EXPECT_EQ(is_date, 0);
  }
  // A date is a value, not a position.
  ASSERT_EQ(fm_workbook_set_pivot_cache_record_date(wb.handle, cache_id, 0, 0, 1.0), 0);
  read();
  ASSERT_EQ(value.kind, FM_VALUE_KIND_NUMBER);
  EXPECT_EQ(value.u.number, 1.0);
  EXPECT_EQ(is_date, 1);

  // Without its items a cell written by number reads as the number, and a position read from a file as Blank.
  ASSERT_EQ(fm_workbook_set_pivot_cache_record_number(wb.handle, cache_id, 0, 0, 1.0), 0);
  std::vector<bool>& flags = wb.handle->workbook().mutable_pivot_caches()[0]->mutable_records()[0].cell_is_index;
  flags.clear();
  ASSERT_EQ(fm_workbook_clear_pivot_cache_field_shared_items(wb.handle, cache_id, 0), 0);
  read();
  EXPECT_EQ(value.kind, FM_VALUE_KIND_NUMBER);
  EXPECT_EQ(is_date, 0);
  flags.assign(1U, true);
  read();
  EXPECT_EQ(value.kind, FM_VALUE_KIND_BLANK);
  EXPECT_EQ(is_date, 0);
}

// The file formats hold a position as an unsigned 32-bit integer, so a number that is none is refused.
TEST(FormulonCApiPivot, ARecordPositionIsAWholeNumberFromZero) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::uint32_t cache_id = 0;
  ASSERT_EQ(fm_workbook_add_pivot_cache(wb.handle, 0, &cache_id), 0);
  ASSERT_EQ(fm_workbook_add_pivot_cache_field(wb.handle, cache_id, "Region", ignored_index()), 0);
  ASSERT_EQ(fm_workbook_add_pivot_cache_field(wb.handle, cache_id, "Amount", ignored_index()), 0);
  ASSERT_EQ(fm_workbook_add_pivot_cache_field_shared_item_text(wb.handle, cache_id, 0, "East", ignored_index()), 0);
  ASSERT_EQ(fm_workbook_add_pivot_cache_record(wb.handle, cache_id, ignored_index()), 0);
  fm_value_t value{};
  ASSERT_EQ(fm_workbook_set_pivot_cache_record_number(wb.handle, cache_id, 0, 0, -0.0), 0);
  for (const double number : {-1.0, -0.5, 1.9, 4294967296.0}) {
    SCOPED_TRACE(number);
    EXPECT_EQ(fm_workbook_set_pivot_cache_record_number(wb.handle, cache_id, 0, 0, number), FM_STATUS_INVALID_ARGUMENT);
    ASSERT_EQ(fm_workbook_get_pivot_cache_record_value(wb.handle, cache_id, 0, 0, &value), 0);
    ASSERT_EQ(value.kind, FM_VALUE_KIND_TEXT);
    EXPECT_STREQ(value.u.text, "East");
    // Without shared items the number is the value itself.
    EXPECT_EQ(fm_workbook_set_pivot_cache_record_number(wb.handle, cache_id, 0, 1, number), 0);
  }
  for (const double number : {1.0, 4294967295.0}) {
    SCOPED_TRACE(number);
    EXPECT_EQ(fm_workbook_set_pivot_cache_record_number(wb.handle, cache_id, 0, 0, number), 0);
    ASSERT_EQ(fm_workbook_get_pivot_cache_record_value(wb.handle, cache_id, 0, 0, &value), 0);
    EXPECT_EQ(value.kind, FM_VALUE_KIND_BLANK);
  }
}

TEST(FormulonCApiPivot, ARecordPositionPastTheItemsHoldsBackNewReportsUntilRewritten) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::uint32_t cache_id = 0;
  ASSERT_EQ(BuildScratchPivot(wb.handle, &cache_id, nullptr), 0) << fm_get_last_error_message();
  std::size_t other = 99;
  ASSERT_EQ(fm_workbook_set_pivot_cache_record_number(wb.handle, cache_id, 0, 0, 2.0), 0);
  EXPECT_EQ(AddPivot(wb.handle, 0, "Other", cache_id, 10U, 10U, &other), FM_STATUS_PRECONDITION_FAILED);
  ASSERT_EQ(fm_workbook_set_pivot_cache_record_number(wb.handle, cache_id, 0, 0, 0.0), 0);
  EXPECT_EQ(AddPivot(wb.handle, 0, "Other", cache_id, 10U, 10U, &other), 0) << fm_get_last_error_message();
}

TEST(FormulonCApiPivot, PivotNamesAreUniquePerSheetIgnoringCase) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::uint32_t cache_id = 0;
  std::size_t pivot_index = 0;
  ASSERT_EQ(BuildScratchPivot(wb.handle, &cache_id, &pivot_index), 0) << fm_get_last_error_message();  // "PT"

  std::size_t other = 99;
  EXPECT_EQ(AddPivot(wb.handle, 0, "pt", cache_id, 10U, 10U, &other), FM_STATUS_ALREADY_EXISTS);
  ASSERT_EQ(AddPivot(wb.handle, 0, "Other", cache_id, 10U, 10U, &other), 0) << fm_get_last_error_message();

  EXPECT_EQ(fm_sheet_rename_pivot(wb.handle, 0, other, "Pt"), FM_STATUS_ALREADY_EXISTS);
  // A pivot may be renamed to a case variant of its own name.
  EXPECT_EQ(fm_sheet_rename_pivot(wb.handle, 0, other, "OTHER"), 0) << fm_get_last_error_message();
}

// A slicer or timeline cache names its pivot tables by sheet id and name, so a rename reaches it.
TEST(FormulonCApiPivot, RenamingAPivotRenamesItInItsSlicersAndTimelines) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::uint32_t cache_id = 0;
  std::size_t pivot_index = 0;
  ASSERT_EQ(BuildScratchPivot(wb.handle, &cache_id, &pivot_index), 0) << fm_get_last_error_message();  // "PT"
  formulon::Workbook& book = wb.handle->workbook();
  book.sheet(0).set_source_sheet_id(2U);
  struct CachePart {
    std::string path;
    std::string rel_type;
    std::string root;
  };
  const std::string relationships = "http://schemas.microsoft.com/office/";
  const std::vector<CachePart> parts = {
      {"xl/slicerCaches/slicerCache1.xml", relationships + "2007/relationships/slicerCache", "slicerCacheDefinition"},
      {"xl/timelineCaches/timelineCache1.xml", relationships + "2011/relationships/timelineCache",
       "timelineCacheDefinition"}};
  std::vector<formulon::UnknownRelationship> rels;
  for (const CachePart& part : parts) {
    // The second table is one of the same name on another sheet.
    const std::string xml = "<" + part.root +
                            " name=\"C\" sourceName=\"Region\"><pivotTables><pivotTable tabId=\"2\" name=\"PT\"/>"
                            "<pivotTable tabId=\"3\" name=\"PT\"/></pivotTables></" +
                            part.root + ">";
    ASSERT_TRUE(book.add_passthrough_part(
        formulon::PassthroughPart(part.path, "application/xml", std::vector<std::uint8_t>(xml.begin(), xml.end()))));
    rels.push_back({"rId" + std::to_string(90U + rels.size()), part.rel_type, part.path, false});
  }
  book.set_unknown_workbook_rels(rels);

  ASSERT_EQ(fm_sheet_rename_pivot(wb.handle, 0, pivot_index, "Sales"), 0) << fm_get_last_error_message();
  for (const CachePart& expected : parts) {
    SCOPED_TRACE(expected.path);
    std::string bytes;
    for (const formulon::PassthroughPart& part : book.passthrough_parts()) {
      if (part.path == expected.path) {
        bytes.assign(part.bytes.begin(), part.bytes.end());
      }
    }
    EXPECT_NE(bytes.find("tabId=\"2\" name=\"Sales\""), std::string::npos) << bytes;
    EXPECT_NE(bytes.find("tabId=\"3\" name=\"PT\""), std::string::npos) << bytes;
  }
}

TEST(FormulonCApiPivot, ANewCacheTakesNoIdOfACacheKeptOutsideTheModel) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  formulon::Workbook& book = wb.handle->workbook();
  std::uint32_t cache_id = 0;
  book.set_unmodelled_pivot_caches({{4U, "rId7"}});
  ASSERT_EQ(fm_workbook_add_pivot_cache(wb.handle, 0U, &cache_id), 0);
  EXPECT_EQ(cache_id, 5U);

  book.set_workbook_ext_lst_xml(
      "<extLst><ext uri=\"{876F7934-8845-4945-9796-88D515C7AA90}\" "
      "xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\"><x14:pivotCaches>"
      "<pivotCache cacheId=\"9\" r:id=\"rId3\"/></x14:pivotCaches></ext></extLst>");
  ASSERT_EQ(fm_workbook_add_pivot_cache(wb.handle, 0U, &cache_id), 0);
  EXPECT_EQ(cache_id, 10U);
  for (const std::uint32_t kept : {4U, 9U}) {
    EXPECT_EQ(fm_workbook_add_pivot_cache(wb.handle, kept, &cache_id), FM_STATUS_ALREADY_EXISTS) << kept;
  }
  ASSERT_EQ(fm_workbook_add_pivot_cache(wb.handle, 7U, &cache_id), 0);
  EXPECT_EQ(cache_id, 7U);
}

TEST(FormulonCApiPivot, RemovingAPivotCacheRemovesTheSlicersOverIt) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::uint32_t cache_id = 0;
  std::size_t pivot_index = 0;
  ASSERT_EQ(BuildScratchPivot(wb.handle, &cache_id, &pivot_index), 0) << fm_get_last_error_message();
  const formulon::Workbook& book = wb.handle->workbook();
  ASSERT_NO_FATAL_FAILURE(AddPivotSlicers(wb.handle->workbook(), cache_id, {"Region", "Amount"}));
  std::uint32_t other_cache = 0;
  ASSERT_EQ(fm_workbook_add_pivot_cache(wb.handle, 0U, &other_cache), 0);

  // Neither a refused removal nor another cache's removal touches them.
  EXPECT_NE(fm_workbook_remove_pivot_cache(wb.handle, cache_id), 0);
  ASSERT_EQ(fm_workbook_remove_pivot_cache(wb.handle, other_cache), 0);
  EXPECT_EQ(PivotSlicerCaches(book), (std::vector<std::string>{"Slicer_Region", "Slicer_Amount"}));

  ASSERT_EQ(fm_sheet_remove_pivot(wb.handle, 0U, pivot_index), 0) << fm_get_last_error_message();
  ASSERT_EQ(fm_workbook_remove_pivot_cache(wb.handle, cache_id), 0) << fm_get_last_error_message();
  EXPECT_TRUE(PivotSlicerCaches(book).empty());
}

TEST(FormulonCApiPivot, SlicersKeepTheirCacheWhenThePivotLeaves) {
  for (const bool by_column_delete : {false, true}) {
    SCOPED_TRACE(by_column_delete);
    WorkbookGuard wb;
    ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
    std::uint32_t cache_id = 0;
    std::size_t pivot_index = 0;
    ASSERT_EQ(BuildScratchPivot(wb.handle, &cache_id, &pivot_index), 0) << fm_get_last_error_message();
    FillScratchSource(wb.handle);
    ASSERT_NO_FATAL_FAILURE(AddPivotSlicers(wb.handle->workbook(), cache_id, {"Region"}));
    ASSERT_EQ(by_column_delete ? fm_sheet_delete_columns(wb.handle, 0U, 3U, 6U)
                               : fm_sheet_remove_pivot(wb.handle, 0U, pivot_index),
              0)
        << fm_get_last_error_message();
    EXPECT_EQ(PivotSlicerCaches(wb.handle->workbook()), (std::vector<std::string>{"Slicer_Region"}));

    // The saved book lists the cache in the workbook extension alone, and so does a save of the reloaded one.
    WorkbookGuard reloaded;
    for (WorkbookGuard* const source : {&wb, &reloaded}) {
      BufferGuard saved;
      ASSERT_EQ(fm_workbook_save(source->handle, FM_WORKBOOK_FORMAT_XLSX, &saved.data, &saved.len), 0)
          << fm_get_last_error_message();
      const std::vector<std::uint8_t> package(saved.data, saved.data + saved.len);
      const std::string workbook_xml = ExtractZipEntry(package, "xl/workbook.xml");
      EXPECT_NE(workbook_xml.find("<extLst><ext uri=\"{876F7934-8845-4945-9796-88D515C7AA90}\""), std::string::npos)
          << workbook_xml;
      EXPECT_EQ(CountOccurrences(workbook_xml, "<pivotCache "), 1U) << workbook_xml;
      EXPECT_EQ(CountOccurrences(workbook_xml, "<pivotCaches>"), 0U) << workbook_xml;
      EXPECT_FALSE(ExtractZipEntry(package, "xl/pivotCache/pivotCacheDefinition1.xml").empty());
      const std::string cache_xml = ExtractZipEntry(package, "xl/slicerCaches/slicerCache1.xml");
      EXPECT_NE(cache_xml.find("Slicer_Region"), std::string::npos) << cache_xml;
      EXPECT_EQ(cache_xml.find("pivotTable"), std::string::npos) << cache_xml;
      if (source == &wb) {
        ASSERT_EQ(fm_workbook_load(saved.data, saved.len, nullptr, &reloaded.handle), 0) << fm_get_last_error_message();
      }
    }
  }
}

TEST(FormulonCApiPivot, ClearingACachesFieldsRemovesTheSlicersOverThem) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::uint32_t cache_id = 0;
  ASSERT_EQ(BuildScratchPivot(wb.handle, &cache_id, nullptr), 0) << fm_get_last_error_message();
  ASSERT_NO_FATAL_FAILURE(AddPivotSlicers(wb.handle->workbook(), cache_id, {"Region", "Amount"}));
  ASSERT_EQ(fm_workbook_clear_pivot_cache_fields(wb.handle, cache_id), 0) << fm_get_last_error_message();
  EXPECT_TRUE(PivotSlicerCaches(wb.handle->workbook()).empty());
}

TEST(FormulonCApiPivot, ARefreshThatLosesAFieldRemovesTheSlicersOverIt) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::uint32_t cache_id = 0;
  ASSERT_EQ(BuildScratchPivot(wb.handle, &cache_id, nullptr), 0) << fm_get_last_error_message();
  FillScratchSource(wb.handle);
  const formulon::Workbook& book = wb.handle->workbook();
  ASSERT_NO_FATAL_FAILURE(AddPivotSlicers(wb.handle->workbook(), cache_id, {"Region", "Amount"}));

  // A header of another case still names the field.
  ASSERT_EQ(fm_sheet_set_text(wb.handle, 0U, 0U, 0U, "REGION"), 0);
  ASSERT_EQ(fm_workbook_refresh_pivot_cache(wb.handle, cache_id), 0) << fm_get_last_error_message();
  EXPECT_EQ(PivotSlicerCaches(book), (std::vector<std::string>{"Slicer_Region", "Slicer_Amount"}));

  ASSERT_EQ(fm_sheet_set_text(wb.handle, 0U, 0U, 0U, "Area"), 0);
  ASSERT_EQ(fm_workbook_refresh_pivot_cache(wb.handle, cache_id), 0) << fm_get_last_error_message();
  EXPECT_EQ(PivotSlicerCaches(book), (std::vector<std::string>{"Slicer_Amount"}));
}

TEST(FormulonCApiPivotFieldsFromCache, FieldCountEqualsCacheFieldCount) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::uint32_t cache_id = 0;
  ASSERT_EQ(fm_workbook_add_pivot_cache(wb.handle, 0, &cache_id), 0);
  for (const char* name : {"Region", "Amount", "Qty"}) {
    ASSERT_EQ(fm_workbook_add_pivot_cache_field(wb.handle, cache_id, name, ignored_index()), 0);
  }
  std::size_t pivot_index = 99;
  ASSERT_EQ(AddPivot(wb.handle, 0, "PT", cache_id, 0U, 5U, &pivot_index), 0) << fm_get_last_error_message();
  std::size_t count = 0;
  ASSERT_EQ(fm_sheet_get_pivot_field_count(wb.handle, 0, pivot_index, &count), 0);
  ASSERT_EQ(count, 3U) << "a new pivot carries one field per cache field";
  fm_pivot_field_info_t info = FM_STRUCT_INIT(fm_pivot_field_info_t);
  ASSERT_EQ(fm_sheet_get_pivot_field_at(wb.handle, 0, pivot_index, 1, &info), 0);
  EXPECT_STREQ(info.source_name, "Amount");
  EXPECT_EQ(info.axis, FM_PIVOT_AXIS_ABSENT);

  // A cache field added later reaches every pivot on the cache, unplaced.
  std::size_t added = 99;
  ASSERT_EQ(fm_workbook_add_pivot_cache_field(wb.handle, cache_id, "Date", &added), 0) << fm_get_last_error_message();
  EXPECT_EQ(added, 3U);
  ASSERT_EQ(fm_sheet_get_pivot_field_count(wb.handle, 0, pivot_index, &count), 0);
  EXPECT_EQ(count, 4U);
  ASSERT_EQ(fm_sheet_get_pivot_field_at(wb.handle, 0, pivot_index, added, &info), 0);
  EXPECT_STREQ(info.source_name, "Date");
  EXPECT_EQ(info.axis, FM_PIVOT_AXIS_ABSENT);
  EXPECT_EQ(fm_workbook_add_pivot_cache_field(wb.handle, cache_id + 100U, "X", ignored_index()), FM_STATUS_NOT_FOUND);
}

TEST(FormulonCApiPivotFieldsFromCache, ClearFieldsMovesEveryFieldOffEveryAxis) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::uint32_t cache_id = 0;
  std::size_t pivot_index = 0;
  ASSERT_EQ(BuildScratchPivot(wb.handle, &cache_id, &pivot_index), 0) << fm_get_last_error_message();
  ASSERT_EQ(fm_sheet_clear_pivot_fields(wb.handle, 0, pivot_index), 0) << fm_get_last_error_message();
  std::size_t count = 0;
  ASSERT_EQ(fm_sheet_get_pivot_field_count(wb.handle, 0, pivot_index, &count), 0);
  ASSERT_EQ(count, 2U) << "the fields stay";
  for (std::size_t i = 0; i < count; ++i) {
    fm_pivot_field_info_t info = FM_STRUCT_INIT(fm_pivot_field_info_t);
    ASSERT_EQ(fm_sheet_get_pivot_field_at(wb.handle, 0, pivot_index, i, &info), 0);
    EXPECT_EQ(info.axis, FM_PIVOT_AXIS_ABSENT) << "field " << i;
  }
  std::size_t data_fields = 99;
  ASSERT_EQ(fm_sheet_get_pivot_data_field_count(wb.handle, 0, pivot_index, &data_fields), 0);
  EXPECT_EQ(data_fields, 0U) << "the values area empties too";
  std::size_t rows = 99;
  ASSERT_EQ(fm_sheet_get_pivot_row_field_order(wb.handle, 0, pivot_index, nullptr, 0, &rows), 0);
  EXPECT_EQ(rows, 0U);
  ASSERT_EQ(fm_sheet_set_pivot_field_axis(wb.handle, 0, pivot_index, 0, FM_PIVOT_AXIS_ROW), 0)
      << fm_get_last_error_message();
}

TEST(FormulonCApiPivotRenameEmpty, EmptyIsInvalidArgument) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::uint32_t cache_id = 0;
  std::size_t pivot_index = 0;
  ASSERT_EQ(BuildScratchPivot(wb.handle, &cache_id, &pivot_index), 0) << fm_get_last_error_message();
  EXPECT_EQ(fm_sheet_rename_pivot(wb.handle, 0, pivot_index, ""), FM_STATUS_INVALID_ARGUMENT);
  const char* name = nullptr;
  ASSERT_EQ(fm_sheet_get_pivot_name(wb.handle, 0, pivot_index, &name), 0);
  EXPECT_STREQ(name, "PT") << "a refused rename keeps the name";
  std::size_t other = 99;
  EXPECT_EQ(AddPivot(wb.handle, 0, "", cache_id, 10U, 10U, &other), FM_STATUS_INVALID_ARGUMENT);
}

TEST(FormulonCApiPivotCacheNoSource, SaveSucceeds) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::uint32_t cache_id = 0;
  ASSERT_EQ(fm_workbook_add_pivot_cache(wb.handle, 0, &cache_id), 0);
  ASSERT_EQ(fm_workbook_add_pivot_cache_field(wb.handle, cache_id, "Region", ignored_index()), 0);
  {
    // A cache no pivot draws from is not written.
    BufferGuard saved;
    ASSERT_EQ(fm_workbook_save(wb.handle, FM_WORKBOOK_FORMAT_XLSX, &saved.data, &saved.len), 0)
        << fm_get_last_error_message();
    mz_zip_archive reader{};
    ASSERT_NE(mz_zip_reader_init_mem(&reader, saved.data, saved.len, 0), MZ_FALSE);
    EXPECT_LT(mz_zip_reader_locate_file(&reader, "xl/pivotCache/pivotCacheDefinition1.xml", nullptr, 0), 0);
    mz_zip_reader_end(&reader);
  }
  std::size_t pivot_index = 99;
  ASSERT_EQ(AddPivot(wb.handle, 0, "PT", cache_id, 0U, 3U, &pivot_index), 0) << fm_get_last_error_message();
  BufferGuard refused;
  EXPECT_EQ(fm_workbook_save(wb.handle, FM_WORKBOOK_FORMAT_XLSX, &refused.data, &refused.len),
            FM_STATUS_IO_WRITE_FAILED);
}
